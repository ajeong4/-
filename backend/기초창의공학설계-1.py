import json
import os
import time

import pandas as pd
from google import genai
from google.genai import errors
from pydantic import BaseModel

# ==========================================
# [설정] API 키
# - 가장 안전한 방법: 환경변수 GEMINI_API_KEY 에 넣어두기워
#   (PowerShell:  $env:GEMINI_API_KEY="새로_발급받은_키")
# - 환경변수를 안 쓰면 아래 따옴표 안에 직접 입력 (코드를 공유/업로드할 땐 주의!)
# ==========================================
GEMINI_API_KEY = "AQ.Ab8RN6JEAD-89fxC4KlmC-QphbS8ugaHpKg9Kwr1nBEfiTFt5A"

# 사용할 모델 (앞에서부터 순서대로 시도, 실패하면 다음 모델로 넘어감)
CANDIDATE_MODELS = [
    "gemini-3.6-flash",
    "gemini-3.5-flash",
    "gemini-3.5-flash-lite",
]


# ==========================================
# [스키마 정의] Gemini Structured Output용
# ==========================================
class RecommendedCourse(BaseModel):
    강좌번호: str
    교과목명: str
    추천이유: str


class AIRecommendationResponse(BaseModel):
    recommendations: list[RecommendedCourse]


# ==========================================
# [4.1] 관심분야 키워드 수신 및 CSV(또는 XLS) 강의 조회
# ==========================================
def load_and_prepare_courses(
    file_path: str,
    campus_filter: str | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    정제된 CSV 또는 원본 XLS 파일을 읽어 AI 추천에 필요한 핵심 컬럼만 추출합니다.
    campus_filter: None이면 모든 캠퍼스(대구+상주), "대구캠퍼스"/"상주캠퍼스"면 해당 캠퍼스만.
    반환값: (전체 정보 DataFrame, AI에 보낼 요약 DataFrame)
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"강의 시간표 파일을 찾을 수 없습니다: {file_path}")

    if file_path.endswith(".csv"):
        df = pd.read_csv(file_path)
    else:
        # 원본 엑셀 파일 기준 4번째 행(index=3)이 헤더
        df = pd.read_excel(file_path, header=3)

    # 컬럼명 줄바꿈(\n) 제거
    df.columns = [str(col).replace("\n", "").strip() for col in df.columns]

    # 필수 컬럼 존재 확인 (없으면 원인을 바로 알 수 있게)
    for required in ["강좌번호", "교과목명"]:
        if required not in df.columns:
            raise KeyError(
                f"'{required}' 컬럼을 찾을 수 없습니다. 현재 컬럼: {list(df.columns)}"
            )

    # 결측치 제거 및 '개설취소' 강의 제거
    df = df.dropna(subset=["강좌번호", "교과목명"])
    if "비고" in df.columns:
        df = df[df["비고"].fillna("") != "개설취소"]

    # 캠퍼스 필터링 (None이면 전체 캠퍼스 포함)
    if campus_filter and "캠퍼스구분" in df.columns:
        df = df[df["캠퍼스구분"] == campus_filter]

    # 강좌번호를 문자열로 통일 (숫자로 읽혀서 비교가 안 되는 문제 방지)
    df["강좌번호"] = df["강좌번호"].astype(str).str.strip()

    df = df.reset_index(drop=True)

    # AI 분석에 유의미한 핵심 컬럼만 선택 (토큰 절약)
    target_cols = [
        "강좌번호", "교과목명", "캠퍼스구분", "학점", "대분류", "교과구분",
        "개설대학", "개설학과", "교수명", "원격수업여부", "비고",
    ]
    available_cols = [c for c in target_cols if c in df.columns]

    return df, df[available_cols].fillna("")


# ==========================================
# [4.2] Gemini API 호출 (503 재시도 + 예비 모델 전환)
# ==========================================
def request_gemini_recommendations(
    user_keyword: str,
    course_summary_df: pd.DataFrame,
) -> list[dict]:
    """
    사용자 관심분야 키워드와 강의 목록을 Gemini API에 전달하여 추천 과목 리스트를 받습니다.
    """
    env_key = os.environ.get("GEMINI_API_KEY")
    if env_key:
        api_key, key_source = env_key, "환경변수(GEMINI_API_KEY)"
    else:
        api_key, key_source = GEMINI_API_KEY, "코드 상단 GEMINI_API_KEY"
    api_key = api_key.strip().strip("\"'")  # 공백/따옴표가 섞여 들어간 경우 제거

    # 어떤 키를 쓰는지 확인용 (키 전체는 출력하지 않음)
    if len(api_key) > 8:
        print(f"[키 확인] 출처: {key_source} | {api_key[:4]}...{api_key[-4:]} (길이 {len(api_key)})")

    if not api_key or api_key.startswith("여기에"):
        raise ValueError(
            "API 키가 설정되지 않았습니다. GEMINI_API_KEY 환경변수 또는 코드 상단의 "
            "GEMINI_API_KEY 값을 확인하세요."
        )

    client = genai.Client(api_key=api_key)
    courses_json = course_summary_df.to_json(orient="records", force_ascii=False)

    prompt = f"""
    너는 대학교 수강신청 과목 추천 도우미야.
    아래 [개설 강좌 목록]에서 사용자의 [관심분야 및 요청사항]과 가장 잘 어울리는 강좌를 최대 5개까지 추천해줘.

    규칙:
    1. 반드시 [개설 강좌 목록]에 실제로 존재하는 '강좌번호'와 '교과목명'만 정확히 반환할 것.
    2. 각 과목별로 사용자의 관심사와 연결되는 구체적인 '추천이유'를 1~2문장으로 작성할 것.
    3. 비고란에 특정 학과 수강불가 등 제한사항이 있다면 추천 이유에 함께 안내할 것.
    4. 강좌의 '캠퍼스구분'이 사용자 요청과 다르면 추천 이유에 어느 캠퍼스 강좌인지 함께 안내할 것.

    [관심분야 및 요청사항]
    {user_keyword}

    [개설 강좌 목록]
    {courses_json}
    """

    last_error = None

    for model_name in CANDIDATE_MODELS:
        for attempt in range(3):
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=prompt,
                    config={
                        "response_mime_type": "application/json",
                        "response_schema": AIRecommendationResponse,
                        "temperature": 0.2,
                    },
                )
                parsed = json.loads(response.text)
                return parsed.get("recommendations", [])

            except errors.ServerError as e:
                # 503 등 서버 혼잡: 잠시 후 같은 모델로 재시도
                last_error = e
                print(f"[{model_name}] 서버 혼잡({e.code}), 2초 후 재시도합니다... ({attempt + 1}/3)")
                time.sleep(2)

            except errors.ClientError as e:
                # 404(모델 없음), 400/403(키 문제) 등: 재시도해도 소용없으니 다음 모델로
                last_error = e
                print(f"[{model_name}] 사용 불가({e.code}): {e}")
                break

            except json.JSONDecodeError as e:
                # 응답이 JSON이 아닌 경우: 재시도
                last_error = e
                print(f"[{model_name}] 응답 JSON 파싱 실패, 재시도합니다... ({attempt + 1}/3)")
                time.sleep(1)

    raise RuntimeError(
        f"Gemini API에서 추천 결과를 가져오지 못했습니다. 마지막 오류: {last_error}"
    )


# ==========================================
# [4.3] 추천 결과 검증 및 프론트엔드/장바구니 전달용 데이터 생성
# ==========================================
def _clean(value, default=""):
    """결측치(NaN)를 기본값으로 바꿔주는 헬퍼"""
    return default if pd.isna(value) else value


def verify_and_format_recommendations(
    raw_recommendations: list[dict],
    full_df: pd.DataFrame,
) -> list[dict]:
    """
    Gemini가 반환한 강좌번호가 실제 데이터(full_df)에 존재하는지 대조(검증)하고,
    프론트엔드(강의 장바구니)에서 바로 쓸 수 있도록 원본 강좌 상세 정보와 병합합니다.
    """
    verified_results = []
    seen_codes = set()  # 중복 추천 방지

    for item in raw_recommendations:
        code = str(item.get("강좌번호", "")).strip()

        if code in seen_codes:
            continue

        matched = full_df[full_df["강좌번호"] == code]
        if matched.empty:
            print(f"[검증 실패] 존재하지 않는 강좌번호라 제외합니다: {code}")
            continue

        row = matched.iloc[0].to_dict()
        seen_codes.add(code)

        credit = row.get("학점")
        verified_results.append({
            "강좌번호": code,
            "교과목명": _clean(row.get("교과목명")),
            "캠퍼스": _clean(row.get("캠퍼스구분")),
            "학점": int(credit) if pd.notna(credit) else 0,
            "교과구분": _clean(row.get("교과구분")),
            "개설학과": _clean(row.get("개설학과")),
            "교수명": _clean(row.get("교수명")),
            "시간": str(_clean(row.get("시간"))).replace("\n", ", "),
            "강의실": _clean(row.get("강의실")),
            "비고": _clean(row.get("비고")),
            "추천이유": item.get("추천이유", ""),
        })

    return verified_results


# ==========================================
# 통합 실행 함수 (프론트엔드에서 호출할 메인 인터페이스)
# ==========================================
def get_ai_course_recommendations(
    file_path: str,
    user_keyword: str,
    campus: str | None = None,  # None=전체, "대구캠퍼스", "상주캠퍼스"
) -> list[dict]:
    full_df, summary_df = load_and_prepare_courses(file_path, campus_filter=campus)
    raw_recs = request_gemini_recommendations(user_keyword, summary_df)
    return verify_and_format_recommendations(raw_recs, full_df)


# --- 단독 실행 블록: 키워드를 직접 입력받아 추천 ---
def print_recommendations(results: list[dict]) -> None:
    """추천 결과를 보기 좋게 출력합니다."""
    if not results:
        print("\n조건에 맞는 추천 강좌를 찾지 못했습니다. 키워드를 바꿔서 다시 시도해보세요.")
        return

    print(f"\n===== 추천 강좌 {len(results)}개 =====")
    for i, r in enumerate(results, 1):
        print(f"\n[{i}] {r['교과목명']} ({r['강좌번호']})")
        print(f"    캠퍼스: {r['캠퍼스']} | 학점: {r['학점']} | 구분: {r['교과구분']} | 학과: {r['개설학과']}")
        print(f"    교수: {r['교수명']} | 시간: {r['시간']} | 강의실: {r['강의실']}")
        if r["비고"]:
            print(f"    비고: {r['비고']}")
        print(f"    추천이유: {r['추천이유']}")


if __name__ == "__main__":
    # 코드 파일과 같은 폴더에 엑셀 파일이 있도록 경로 자동 지정
    base_dir = os.path.dirname(os.path.abspath(__file__))
    sample_file = os.path.join(
        base_dir, "2026학년도 겨울계절수업 및 디딤돌수업 개설강좌 수업시간표_수정.xls"
    )

    # 캠퍼스 선택 (1: 전체, 2: 대구, 3: 상주)
    campus_options = {"1": None, "2": "대구캠퍼스", "3": "상주캠퍼스"}
    choice = input("캠퍼스 선택 - 1: 전체(대구+상주)  2: 대구  3: 상주  [기본 1] > ").strip() or "1"
    campus = campus_options.get(choice)

    # 강의 파일은 한 번만 읽어두고, 키워드만 바꿔가며 반복 추천
    full_df, summary_df = load_and_prepare_courses(sample_file, campus_filter=campus)
    print(f"강의 {len(full_df)}개를 불러왔습니다. (캠퍼스: {campus or '전체'})")
    if "캠퍼스구분" in full_df.columns:
        print("캠퍼스별 강의 수:", full_df["캠퍼스구분"].value_counts().to_dict())

    print("관심분야나 요청사항을 입력하세요. (종료: q 또는 엔터만 입력)")
    while True:
        keyword = input("\n관심분야 입력 > ").strip()
        if keyword.lower() in ("", "q", "quit", "exit"):
            print("종료합니다.")
            break

        try:
            raw_recs = request_gemini_recommendations(keyword, summary_df)
            results = verify_and_format_recommendations(raw_recs, full_df)
            print_recommendations(results)
        except Exception as e:
            print(f"\n추천 중 오류가 발생했습니다: {e}")
