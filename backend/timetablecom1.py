"""
시간/교시 충돌 판정 + 시간표 자동 조합

입력: get_ai_course_recommendations() 가 반환하는 list[dict]
      (각 dict에 '강좌번호', '교과목명', '학점', '시간' 등이 있어야 함)
출력: 조건을 만족하는 시간표 조합 목록 (백엔드 전달용 dict / JSON)

'시간' 문자열 지원 형식 (여러 개 섞여 있어도 됨)
  - 교시 형식 : "월1,2, 수3"   "월 1~2교시, 수 3교시"
  - 시각 형식 : "월 09:00-10:30, 수 09:00-10:30"
※ 한 데이터 안에서 교시와 시각을 섞어 쓰면 비교가 안 되므로 한 가지로 통일하세요.
"""

import json
import re
from dataclasses import dataclass
from typing import Callable, Optional

DAY_CHARS = "월화수목금토일"
_DAY_BLOCK = re.compile(rf"([{DAY_CHARS}])([^{DAY_CHARS}]*)")
_CLOCK = re.compile(r"(\d{1,2}):(\d{2})\s*[-~–]\s*(\d{1,2}):(\d{2})")
_RANGE = re.compile(r"(\d+)\s*[-~–]\s*(\d+)")
_NUM = re.compile(r"\d+")


# ==========================================
# 1. 시간/교시 충돌 판정
# ==========================================
@dataclass(frozen=True)
class Meeting:
    """수업 1회분: 요일 + [start, end) 구간 (교시면 p ~ p+1, 시각이면 분 단위)"""
    day: str
    start: int
    end: int


def extract_meetings(time_text: str) -> list[Meeting]:
    """[강의 시간 추출] '월1,2, 수3' → [Meeting('월',1,2), Meeting('월',2,3), Meeting('수',3,4)]"""
    meetings: list[Meeting] = []
    for day, body in _DAY_BLOCK.findall(str(time_text or "")):
        clocks = list(_CLOCK.finditer(body))
        if clocks:
            for m in clocks:
                start = int(m[1]) * 60 + int(m[2])
                end = int(m[3]) * 60 + int(m[4])
                meetings.append(Meeting(day, start, end))
            continue

        periods: set[int] = set()
        for a, b in _RANGE.findall(body):          # "1~3" → 1,2,3
            periods.update(range(int(a), int(b) + 1))
        periods.update(int(n) for n in _NUM.findall(_RANGE.sub(" ", body)))
        meetings.extend(Meeting(day, p, p + 1) for p in sorted(periods))
    return meetings


def is_same_day(m1: Meeting, m2: Meeting) -> bool:
    """[동일 요일 확인]"""
    return m1.day == m2.day


def is_period_overlap(m1: Meeting, m2: Meeting) -> bool:
    """[교시 중복 확인] 같은 요일에서 구간이 겹치는지"""
    return is_same_day(m1, m2) and m1.start < m2.end and m2.start < m1.end


def _meetings_of(course: dict) -> list[Meeting]:
    cached = course.get("_meetings")
    return cached if cached is not None else extract_meetings(course.get("시간", ""))


def has_conflict(course_a: dict, course_b: dict) -> bool:
    """[충돌 여부 반환] 두 강의의 시간이 하나라도 겹치면 True"""
    return any(
        is_period_overlap(a, b)
        for a in _meetings_of(course_a)
        for b in _meetings_of(course_b)
    )


def find_conflicts(courses: list[dict]) -> list[tuple[str, str]]:
    """[전체 시간 충돌 검사] 시간표 내 충돌하는 강좌번호 쌍을 모두 반환 (없으면 [])"""
    conflicts = []
    for i in range(len(courses)):
        for j in range(i + 1, len(courses)):
            if has_conflict(courses[i], courses[j]):
                conflicts.append((courses[i]["강좌번호"], courses[j]["강좌번호"]))
    return conflicts


def has_any_conflict(courses: list[dict]) -> bool:
    return bool(find_conflicts(courses))


# ==========================================
# 2. 시간표 자동 조합
# ==========================================
def _credit(course: dict):
    """학점을 숫자로 변환 (0.5 같은 소수 학점도 유지, 정수면 int)"""
    try:
        value = float(course.get("학점", 0))
    except (TypeError, ValueError):
        return 0
    return int(value) if value.is_integer() else value


def prepare_candidates(courses: list[dict]) -> list[dict]:
    """원본을 건드리지 않고 시간 파싱 결과(_meetings)를 미리 붙여 둠 (속도용)"""
    prepared = []
    for c in courses:
        item = dict(c)
        if c.get("_meetings") is None:                  # 외부에서 파싱해 준 경우 그대로 사용
            item["_meetings"] = extract_meetings(c.get("시간", ""))
        prepared.append(item)
    return prepared


def group_by_subject(courses: list[dict]) -> list[list[dict]]:
    """[중복 과목 검사 준비] 같은 교과목명(=다른 분반)끼리 묶음"""
    groups: dict[str, list[dict]] = {}
    for c in courses:
        key = c.get("course_id") or c.get("교과목명", "")
        groups.setdefault(str(key).strip(), []).append(c)
    return list(groups.values())


def calc_total_credits(courses: list[dict]) -> int:
    """[조합별 총학점 계산]"""
    return sum(_credit(c) for c in courses)


def check_credit_condition(total: int, min_credits: int, max_credits: int) -> bool:
    """[목표 학점 조건 검사]"""
    return min_credits <= total <= max_credits


def generate_timetables(
    courses: list[dict],
    min_credits: int = 1,
    max_credits: int = 21,
    max_results: int = 200,
) -> list[list[dict]]:
    """
    [강의 조합 생성 + 중복 과목 제외 + 시간 충돌 조합 제외 + 학점 조건 검사]

    과목(교과목명)별로 '선택 안 함 / 분반 하나 선택'을 백트래킹으로 탐색하며,
    - 같은 과목의 다른 분반은 동시에 선택하지 않고
    - 시간이 겹치면 그 가지를 바로 잘라내고
    - 최대 학점을 넘으면 가지를 잘라냅니다.
    조합 폭발을 막기 위해 max_results 개에서 멈춥니다.
    """
    groups = group_by_subject(prepare_candidates(courses))

    # 남은 과목을 전부 골라도 최소 학점에 못 미치면 가지치기하기 위한 누적 상한
    suffix_max = [0] * (len(groups) + 1)
    for i in range(len(groups) - 1, -1, -1):
        suffix_max[i] = suffix_max[i + 1] + max(_credit(c) for c in groups[i])

    results: list[list[dict]] = []
    chosen: list[dict] = []
    visited = 0
    MAX_NODES = 500_000                                 # 후보가 매우 많을 때의 안전장치

    def dfs(i: int, credits) -> None:
        nonlocal visited
        visited += 1
        if len(results) >= max_results or visited > MAX_NODES:
            return
        if credits + suffix_max[i] < min_credits:
            return
        if i == len(groups):
            if chosen and check_credit_condition(credits, min_credits, max_credits):
                results.append(list(chosen))
            return

        for section in groups[i]:                       # 이 과목의 분반 하나 선택
            c = _credit(section)
            if credits + c > max_credits:
                continue
            if any(has_conflict(section, picked) for picked in chosen):
                continue
            chosen.append(section)
            dfs(i + 1, credits + c)
            chosen.pop()

        dfs(i + 1, credits)                             # 이 과목은 선택 안 함

    dfs(0, 0)
    return results


# ==========================================
# 3. 결과 데이터 전달
# ==========================================
def build_response(timetables: list[list[dict]]) -> dict:
    """[최종 시간표 목록 생성] 내부용 키(_meetings)를 제거하고 백엔드용 dict로 정리"""
    items = []
    for idx, tt in enumerate(timetables, 1):
        clean = [{k: v for k, v in c.items() if not k.startswith("_")} for c in tt]
        items.append({
            "id": idx,
            "총학점": calc_total_credits(tt),
            "강의수": len(tt),
            "강의목록": clean,
        })
    return {"count": len(items), "timetables": items}


def deliver_to_backend(
    response: dict,
    sender: Optional[Callable[[str], object]] = None,
) -> str:
    """
    [결과 데이터 전달] JSON 문자열을 만들어 sender 로 넘깁니다.
    sender 예) lambda payload: requests.post(URL, data=payload,
                                headers={"Content-Type": "application/json"})
    sender 가 없으면 JSON 문자열만 반환합니다.
    """
    payload = json.dumps(response, ensure_ascii=False)
    if sender:
        sender(payload)
    return payload


# ==========================================
# 통합 실행 함수
# ==========================================
def build_timetables(
    recommended_courses: list[dict],
    min_credits: int,
    max_credits: int,
    max_results: int = 200,
) -> dict:
    timetables = generate_timetables(
        recommended_courses, min_credits, max_credits, max_results
    )
    return build_response(timetables)


if __name__ == "__main__":
    # 샘플 데이터 (실제로는 get_ai_course_recommendations() 의 반환값을 넣으면 됩니다)
    sample = [
        {"강좌번호": "1001", "교과목명": "파이썬", "학점": 3, "시간": "월1,2, 수1"},
        {"강좌번호": "1002", "교과목명": "파이썬", "학점": 3, "시간": "목1,2,3"},   # 같은 과목 다른 분반
        {"강좌번호": "2001", "교과목명": "통계학", "학점": 3, "시간": "월2,3"},    # 1001과 월2 충돌
        {"강좌번호": "3001", "교과목명": "영어회화", "학점": 2, "시간": "화1,2"},
        {"강좌번호": "4001", "교과목명": "AI개론", "학점": 3, "시간": "금5,6"},
    ]

    # 연동 예시:
    # from your_recommender import get_ai_course_recommendations
    # sample = get_ai_course_recommendations(파일경로, "데이터 분석에 관심 있어요")

    print("충돌 검사 1001 vs 2001:", has_conflict(sample[0], sample[2]))   # True
    print("충돌 검사 1001 vs 3001:", has_conflict(sample[0], sample[3]))   # False

    result = build_timetables(sample, min_credits=6, max_credits=9)
    print(f"\n조건을 만족하는 시간표 {result['count']}개")
    for tt in result["timetables"]:
        names = ", ".join(f"{c['교과목명']}({c['강좌번호']})" for c in tt["강의목록"])
        print(f"  #{tt['id']} {tt['총학점']}학점 | {names}")

    print("\n[백엔드 전달용 JSON 미리보기]")
    print(deliver_to_backend(result)[:200], "...")