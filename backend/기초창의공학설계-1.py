import json
import os
import re
import time
import unicodedata

import pandas as pd
from google import genai
from google.genai import errors
from pydantic import BaseModel

# ==========================================
# [설정] API 키
# - 가장 안전한 방법: 환경변수 GEMINI_API_KEY 에 넣어두기
#   (PowerShell:  $env:GEMINI_API_KEY="새로_발급받은_키")
# - 환경변수를 안 쓰면 아래 따옴표 안에 직접 입력 (코드를 공유/업로드할 땐 주의!)
# ==========================================
GEMINI_API_KEY = "새로_발급받은_키"

# 사용할 모델 (앞에서부터 순서대로 시도, 실패하면 다음 모델로 넘어감)
CANDIDATE_MODELS = [
    "gemini-3.6-flash",
    "gemini-3.5-flash",
    "gemini-3.5-flash-lite",
]

# 시간표 파일 찾기 설정
# 파일 이름이 정확히 같지 않아도, 이름에 아래 키워드가 들어있는 엑셀 파일을 자동으로 찾습니다.
# (이 코드가 있는 폴더 → 내 PC의 '다운로드' 폴더 순서로 검색)
DATA_KEYWORDS = ["교양", "전공"]   # 교양/교직/일선 파일 1개 + 전공 파일 1개

# 강의 목록 텍스트가 이 글자 수를 넘으면 '2단계 추천'을 사용합니다.
#  1단계: 과목(분반 합침) 목록만 보내 후보 과목을 고름  ->  2단계: 후보 과목의 분반만 보내 최종 추천
# (무료 요금제는 분당 입력 토큰 한도가 있어서, 큰 목록을 한 번에 보내면 429 오류가 납니다.)
TWO_STAGE_THRESHOLD_CHARS = 60_000
STAGE1_PICK_COUNT = 20


def find_data_files(base_dir: str) -> list[str]:
    """
    파일 이름에 DATA_KEYWORDS와 '시간표'가 들어있는 엑셀/CSV 파일을 자동으로 찾습니다.
    같은 키워드가 여러 개 있으면 가장 최근 파일을 씁니다.
    """
    search_dirs = [base_dir, os.path.join(os.path.expanduser("~"), "Downloads")]
    exts = (".xlsx", ".xls", ".csv")
    found = []

    for keyword in DATA_KEYWORDS:
        candidates = []
        for d in search_dirs:
            if not os.path.isdir(d):
                continue
            for name in os.listdir(d):
                norm = unicodedata.normalize("NFC", name)  # 한글 자모 분리 문제 방지
                if name.startswith("~$") or not norm.lower().endswith(exts):
                    continue
                if keyword in norm and "시간표" in norm:
                    candidates.append(os.path.join(d, name))
        if not candidates:
            listing = [unicodedata.normalize("NFC", n) for n in os.listdir(base_dir)]
            raise FileNotFoundError(
                f"이름에 '{keyword}'와 '시간표'가 들어간 엑셀 파일을 찾지 못했습니다.\n"
                f"검색한 폴더: {search_dirs}\n"
                f"{base_dir} 안의 파일 목록: {listing}"
            )
        found.append(max(candidates, key=os.path.getmtime))
    return found


# ==========================================
# [스키마 정의] Gemini Structured Output용
# ==========================================
class RecommendedCourse(BaseModel):
    강좌번호: str
    교과목명: str
    추천이유: str


class AIRecommendationResponse(BaseModel):
    recommendations: list[RecommendedCourse]


class CandidateCodes(BaseModel):
    과목코드: list[str]   # 강좌번호 앞 8자리 (예: CLTR0003)


# ==========================================
# [4.1] 관심분야 키워드 수신 및 엑셀/CSV 강의 조회
# ==========================================
def _read_one_file(file_path: str) -> pd.DataFrame:
    """
    엑셀/CSV 한 개를 읽습니다.
    '강좌번호'가 들어있는 행을 자동으로 찾아 헤더로 쓰기 때문에,
    파일마다 헤더 위치(3번째 줄, 4번째 줄 등)가 달라도 상관없습니다.
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"강의 시간표 파일을 찾을 수 없습니다: {file_path}")

    if file_path.lower().endswith(".csv"):
        raw = pd.read_csv(file_path, header=None)
    else:
        raw = pd.read_excel(file_path, header=None)

    header_idx = None
    for i in range(min(20, len(raw))):
        cells = [str(c).replace("\n", "").replace(" ", "") for c in raw.iloc[i].tolist()]
        if "강좌번호" in cells:
            header_idx = i
            break
    if header_idx is None:
        raise KeyError(f"'강좌번호' 헤더 행을 찾을 수 없습니다: {file_path}")

    df = raw.iloc[header_idx + 1:].copy()
    # 컬럼명 줄바꿈(\n) 제거
    df.columns = [str(c).replace("\n", "").strip() for c in raw.iloc[header_idx].tolist()]
    # 이름 없는 빈 컬럼 제거
    df = df.loc[:, [c for c in df.columns if c and c != "nan" and not c.startswith("Unnamed")]]

    # 파일 이름으로 '교과구분'이 비어있는 행의 기본값 결정
    default_category = "전공" if "전공" in os.path.basename(file_path) else "교양"
    if "교과구분" not in df.columns:
        df["교과구분"] = None
    df["교과구분"] = df["교과구분"].fillna(default_category)

    return df.reset_index(drop=True)


def load_and_prepare_courses(
    file_paths: list[str] | str,
    campus_filter: str | None = None,   # None=전체, "대구캠퍼스", "상주캠퍼스"
    category_filter: str | None = None, # None=전체, "교양"(교양/교직/일반선택), "전공"
    dept_filter: str | None = None,     # 전공 강의만 단과대/학과/전공 이름으로 필터 (부분 일치)
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    여러 시간표 파일을 합치고 필터링한 뒤, AI 추천에 필요한 핵심 컬럼만 추출합니다.
    반환값: (전체 정보 DataFrame, AI에 보낼 요약 DataFrame)
    """
    if isinstance(file_paths, str):
        file_paths = [file_paths]

    df = pd.concat([_read_one_file(p) for p in file_paths], ignore_index=True)

    for required in ["강좌번호", "교과목명"]:
        if required not in df.columns:
            raise KeyError(f"'{required}' 컬럼을 찾을 수 없습니다. 현재 컬럼: {list(df.columns)}")

    # 결측치 제거, 중복 강좌 제거
    df = df.dropna(subset=["강좌번호", "교과목명"])
    df["강좌번호"] = df["강좌번호"].astype(str).str.strip()
    df = df.drop_duplicates(subset=["강좌번호"])

    # '개설취소' 및 '본교생 수강 불가'(타대학생 대상 분반) 강의 제거
    if "비고" in df.columns:
        note = df["비고"].fillna("").astype(str)
        df = df[~note.str.contains("개설취소|본교생 수강 불가")]

    # 캠퍼스 필터링
    if campus_filter and "캠퍼스구분" in df.columns:
        df = df[df["캠퍼스구분"] == campus_filter]

    # 교과구분 필터링 (교양 = 교양/교직/일반선택 전부)
    if category_filter == "전공":
        df = df[df["교과구분"] == "전공"]
    elif category_filter == "교양":
        df = df[df["교과구분"] != "전공"]

    # 학과 필터링: 교양은 다른 학과 이름으로 열리는 경우가 많으므로 '전공' 강의에만 적용
    if dept_filter:
        match_cols = [c for c in ["개설대학", "개설학과", "개설전공및분반"] if c in df.columns]
        is_match = pd.Series(False, index=df.index)
        for c in match_cols:
            is_match |= df[c].fillna("").astype(str).str.contains(dept_filter, regex=False)
        df = df[(df["교과구분"] != "전공") | is_match]

    df = df.reset_index(drop=True)

    # AI에게 보낼 핵심 컬럼 (토큰 절약)
    target_cols = [
        "강좌번호", "교과목명", "학점", "학년", "교과구분", "캠퍼스구분",
        "개설대학", "개설학과", "개설전공및분반", "시간", "비고",
    ]
    available_cols = [c for c in target_cols if c in df.columns]

    return df, df[available_cols].fillna("")


def _to_compact_text(course_summary_df: pd.DataFrame) -> str:
    """
    강의 목록을 'A|B|C' 형태의 한 줄짜리 텍스트로 압축합니다.
    (JSON보다 글자 수가 훨씬 적어서 4천 개가 넘는 강의도 보낼 수 있습니다.)
    """
    header = "강좌번호|교과목명|학점|학년|교과구분|캠퍼스|개설학과(전공/분반)|시간|비고"
    lines = [header]
    for r in course_summary_df.to_dict(orient="records"):
        dept = str(r.get("개설학과", ""))
        major = str(r.get("개설전공및분반", ""))
        if major:
            dept = f"{dept}({major})"
        time_text = str(r.get("시간", "")).replace("\n", "/")
        fields = [
            r.get("강좌번호", ""), r.get("교과목명", ""), r.get("학점", ""), r.get("학년", ""),
            r.get("교과구분", ""), r.get("캠퍼스구분", ""), dept, time_text, r.get("비고", ""),
        ]
        lines.append("|".join(str(f).replace("|", "/").strip() for f in fields))
    return "\n".join(lines)


# ==========================================
# [4.2] Gemini API 호출 (429 대기 · 503 재시도 · 예비 모델 전환 · 2단계 추천)
# ==========================================
def _get_api_key() -> str:
    env_key = os.environ.get("GEMINI_API_KEY")
    if env_key:
        api_key, key_source = env_key, "환경변수(GEMINI_API_KEY)"
    else:
        api_key, key_source = GEMINI_API_KEY, "코드 상단 GEMINI_API_KEY"
    api_key = api_key.strip().strip("\"'")  # 공백/따옴표가 섞여 들어간 경우 제거

    if not api_key or api_key.startswith("여기에"):
        raise ValueError(
            "API 키가 설정되지 않았습니다. GEMINI_API_KEY 환경변수 또는 코드 상단의 "
            "GEMINI_API_KEY 값을 확인하세요."
        )
    # 어떤 키를 쓰는지 확인용 (키 전체는 출력하지 않음)
    print(f"[키 확인] 출처: {key_source} | {api_key[:4]}...{api_key[-4:]} (길이 {len(api_key)})")
    return api_key


def _retry_delay_seconds(error_text: str) -> float | None:
    """429 오류 메시지에서 '몇 초 뒤 재시도' 값을 꺼냅니다."""
    m = re.search(r"retry in ([\d.]+)s", error_text) or re.search(r"retryDelay'?\"?: ?'?\"?(\d+)s", error_text)
    return float(m.group(1)) if m else None


def _generate_json(client, prompt: str, schema) -> dict:
    """
    모델을 순서대로 시도하며 JSON 응답을 받아옵니다.
    - 503(서버 혼잡): 2초 후 재시도
    - 429(분당 한도 초과): 안내된 시간만큼 기다렸다가 재시도
    - 그 외 4xx(모델 없음, 키 오류 등): 다음 모델로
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
                        "response_schema": schema,
                        "temperature": 0.2,
                    },
                )
                return json.loads(response.text)

            except errors.ServerError as e:
                last_error = e
                print(f"[{model_name}] 서버 혼잡({e.code}), 2초 후 재시도합니다... ({attempt + 1}/3)")
                time.sleep(2)

            except errors.ClientError as e:
                last_error = e
                if e.code == 429:
                    delay = _retry_delay_seconds(str(e))
                    if delay is not None and delay <= 70 and attempt < 2:
                        print(f"[{model_name}] 분당 사용량 한도 초과(429), {delay + 1:.0f}초 기다린 뒤 재시도합니다...")
                        time.sleep(delay + 1)
                        continue
                    print(f"[{model_name}] 사용량 한도 초과(429). 다음 모델로 넘어갑니다.")
                else:
                    print(f"[{model_name}] 사용 불가({e.code}): {e}")
                break

            except json.JSONDecodeError as e:
                last_error = e
                print(f"[{model_name}] 응답 JSON 파싱 실패, 재시도합니다... ({attempt + 1}/3)")
                time.sleep(1)

    raise RuntimeError(f"Gemini API에서 추천 결과를 가져오지 못했습니다. 마지막 오류: {last_error}")


def _to_course_level_text(course_summary_df: pd.DataFrame) -> str:
    """분반을 합쳐 '과목' 단위로 압축한 목록 (1단계용). 한 과목 = 한 줄."""
    df = course_summary_df.copy()
    df["과목코드"] = df["강좌번호"].str[:8]
    lines = ["과목코드|교과목명|학점|교과구분|개설학과|원격"]
    for code, g in df.groupby("과목코드", sort=False):
        first = g.iloc[0]
        depts = [d for d in dict.fromkeys(g["개설학과"].astype(str)) if d][:3]
        remote = "원격" if g["비고"].astype(str).str.contains("원격").any() else ""
        fields = [code, first["교과목명"], first.get("학점", ""), first.get("교과구분", ""), "/".join(depts), remote]
        lines.append("|".join(str(f).replace("|", "/").strip() for f in fields))
    return "\n".join(lines)


def request_gemini_recommendations(
    user_keyword: str,
    course_summary_df: pd.DataFrame,
) -> list[dict]:
    """
    사용자 관심분야 키워드와 강의 목록을 Gemini API에 전달하여 추천 과목 리스트를 받습니다.
    강의 목록이 크면 자동으로 2단계(후보 과목 선정 -> 분반 선택)로 진행합니다.
    """
    client = genai.Client(api_key=_get_api_key())
    courses_text = _to_compact_text(course_summary_df)

    # ---- 1단계: 목록이 크면 후보 과목부터 좁히기
    if len(courses_text) > TWO_STAGE_THRESHOLD_CHARS:
        print(f"[2단계 추천] 강의 목록이 커서({len(courses_text):,}자) 먼저 후보 과목을 고릅니다...")
        stage1_prompt = f"""
        너는 대학교 수강신청 과목 추천 도우미야.
        아래 [과목 목록]에서 사용자의 [관심분야 및 요청사항]과 관련 있는 과목을 최대 {STAGE1_PICK_COUNT}개 골라줘.
        목록은 첫 줄이 컬럼명이고, 한 줄이 과목 하나이며 값은 '|'로 구분되어 있어.
        '원격' 칸에 '원격'이 있으면 원격수업이 있는 과목이야.
        반드시 목록에 실제로 있는 '과목코드'만 반환할 것.

        [관심분야 및 요청사항]
        {user_keyword}

        [과목 목록]
        {_to_course_level_text(course_summary_df)}
        """
        picked = _generate_json(client, stage1_prompt, CandidateCodes).get("과목코드", [])
        picked = {str(c).strip()[:8] for c in picked}

        mask = course_summary_df["강좌번호"].str[:8].isin(picked)
        if not mask.any():
            print("[2단계 추천] 유효한 후보 과목이 없어서 추천을 중단합니다.")
            return []
        course_summary_df = course_summary_df[mask]
        courses_text = _to_compact_text(course_summary_df)
        print(f"[2단계 추천] 후보 과목 {len(picked)}개 / 분반 {len(course_summary_df)}개로 좁혔습니다.")

    # ---- 최종 추천
    prompt = f"""
    너는 대학교 수강신청 과목 추천 도우미야.
    아래 [개설 강좌 목록]에서 사용자의 [관심분야 및 요청사항]과 가장 잘 어울리는 강좌를 최대 5개까지 추천해줘.

    [개설 강좌 목록]은 첫 줄이 컬럼명이고, 한 줄이 강좌 하나이며 값은 '|'로 구분되어 있어.

    규칙:
    1. 반드시 [개설 강좌 목록]에 실제로 존재하는 '강좌번호'와 '교과목명'만 정확히 반환할 것. 목록에 없는 강좌번호를 만들어내지 말 것.
    2. 각 과목별로 사용자의 관심사와 연결되는 구체적인 '추천이유'를 1~2문장으로 작성할 것.
    3. 비고란에 제한사항이 있다면 추천 이유에 함께 안내할 것.
    4. 비고에 '원격'이 들어간 강좌는 원격수업이야. 사용자가 원격수업을 원하면 우선 고려할 것.
    5. '캠퍼스'가 사용자 요청과 다르거나 여러 캠퍼스가 섞여 있다면 어느 캠퍼스 강좌인지 추천 이유에 안내할 것.
    6. 같은 과목의 여러 분반 중에서는 사용자 요청(요일, 시간 등)에 가장 잘 맞는 분반 하나만 추천할 것.

    [관심분야 및 요청사항]
    {user_keyword}

    [개설 강좌 목록]
    {courses_text}
    """
    return _generate_json(client, prompt, AIRecommendationResponse).get("recommendations", [])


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
        matched = full_df[full_df["강좌번호"] == code]

        if matched.empty:
            # 강좌번호는 틀렸어도 과목명이 목록과 정확히 일치하면 그 과목의 첫 분반으로 복구
            name = str(item.get("교과목명", "")).strip()
            by_name = full_df[full_df["교과목명"].astype(str).str.strip() == name] if name else full_df.iloc[0:0]
            if by_name.empty:
                print(f"[검증 실패] 존재하지 않는 강좌번호라 제외합니다: {code}")
                continue
            matched = by_name.iloc[[0]]
            new_code = matched.iloc[0]["강좌번호"]
            print(f"[복구] {code} 는 없는 번호여서 과목명 '{name}' 기준으로 {new_code} 로 대체했습니다.")
            code = new_code

        if code in seen_codes:
            continue

        row = matched.iloc[0].to_dict()
        seen_codes.add(code)

        credit = pd.to_numeric(row.get("학점"), errors="coerce")
        time_text = str(_clean(row.get("시간"))).replace("\n", ", ")
        verified_results.append({
            "강좌번호": code,
            "교과목명": _clean(row.get("교과목명")),
            "캠퍼스": _clean(row.get("캠퍼스구분")),
            "학점": int(credit) if pd.notna(credit) else 0,
            "학년": _clean(row.get("학년")),
            "교과구분": _clean(row.get("교과구분")),
            "개설대학": _clean(row.get("개설대학")),
            "개설학과": _clean(row.get("개설학과")),
            "개설전공및분반": _clean(row.get("개설전공및분반")),
            "교수명": _clean(row.get("교수명")),
            "시간": time_text if time_text else "시간 미정/원격",
            "강의실": _clean(row.get("강의실")),
            "비고": _clean(row.get("비고")),
            "추천이유": item.get("추천이유", ""),
        })

    return verified_results


# ==========================================
# 통합 실행 함수 (프론트엔드에서 호출할 메인 인터페이스)
# ==========================================
def get_ai_course_recommendations(
    file_paths: list[str] | str,
    user_keyword: str,
    campus: str | None = None,    # None=전체, "대구캠퍼스", "상주캠퍼스"
    category: str | None = None,  # None=전체, "교양", "전공"
    dept: str | None = None,      # 전공 강의 학과/단과대 필터 (예: "컴퓨터")
) -> list[dict]:
    full_df, summary_df = load_and_prepare_courses(
        file_paths, campus_filter=campus, category_filter=category, dept_filter=dept
    )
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
        print(f"    캠퍼스: {r['캠퍼스']} | 학점: {r['학점']} | 학년: {r['학년']} | 구분: {r['교과구분']}")
        print(f"    개설: {r['개설대학']} {r['개설학과']} {r['개설전공및분반']}".rstrip())
        print(f"    교수: {r['교수명']} | 시간: {r['시간']} | 강의실: {r['강의실']}")
        if r["비고"]:
            print(f"    비고: {r['비고']}")
        print(f"    추천이유: {r['추천이유']}")


if __name__ == "__main__":
    # 시간표 파일은 이 코드와 같은 폴더에 있다고 가정
    base_dir = os.path.dirname(os.path.abspath(__file__))
    file_paths = find_data_files(base_dir)
    print("사용할 시간표 파일:")
    for fp in file_paths:
        print("  -", os.path.basename(fp))

    # 1) 캠퍼스 선택
    campus_options = {"1": None, "2": "대구캠퍼스", "3": "상주캠퍼스"}
    choice = input("캠퍼스 선택 - 1: 전체(대구+상주)  2: 대구  3: 상주  [기본 1] > ").strip() or "1"
    campus = campus_options.get(choice)

    # 2) 교과구분 선택
    category_options = {"1": None, "2": "교양", "3": "전공"}
    choice = input("과목 종류 - 1: 전체  2: 교양/교직/일반선택  3: 전공  [기본 1] > ").strip() or "1"
    category = category_options.get(choice)

    # 3) (선택) 전공 강의를 내 학과/단과대로 제한
    dept = None
    if category != "교양":
        dept = input("전공을 특정 학과/단과대로 제한하려면 이름 입력 (예: 컴퓨터, IT대학 / 건너뛰기: 엔터) > ").strip() or None

    # 강의 파일은 한 번만 읽어두고, 키워드만 바꿔가며 반복 추천
    full_df, summary_df = load_and_prepare_courses(
        file_paths, campus_filter=campus, category_filter=category, dept_filter=dept
    )
    print(f"\n강의 {len(full_df)}개를 불러왔습니다. "
          f"(캠퍼스: {campus or '전체'} / 종류: {category or '전체'} / 학과: {dept or '제한 없음'})")
    if "캠퍼스구분" in full_df.columns:
        print("캠퍼스별 강의 수:", full_df["캠퍼스구분"].value_counts().to_dict())

    print("\n관심분야나 요청사항을 입력하세요. (종료: q 또는 엔터만 입력)")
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