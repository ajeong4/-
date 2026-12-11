"""
시간표 자동 조합 알고리즘 (backend.py 연결 포함)

[실행 경로 1] backend.py 와 연결 — 앱/백엔드가 사용하는 경로
    payload = backend.prepare_algorithm_input(courses, 장바구니_ID, 추천_ID, ...)
    result  = backend.run_scheduler(payload, timetablecom2.make_combinations)

    make_combinations(payload) : 백엔드 payload(장바구니 + 추천 후보) → 강좌번호 목록의 리스트
    → 내부에서 build_timetables() 로 조합하고, 추천 강의 포함 수가 많은 순으로 정렬한다.

[실행 경로 2] 엑셀 단독 실행 — backend.py 없이 추천 리스트 + 엑셀로 바로 조합
    build_timetables_from_excel(추천 리스트, 엑셀 경로, 최소학점, 최대학점)
    → 엑셀의 다른 강의로 빈 시간을 채운다. (결과 강의가 payload 후보 밖일 수 있으므로
       backend.run_scheduler 의 알고리즘으로는 쓸 수 없다.)

두 경로 모두 핵심 함수 build_timetables(강의 목록, 추천 ID, 최소학점, 최대학점) 를 거친다.

'시간' 문자열 지원 형식 (엑셀 단독 실행에서 사용)
  - 반교시 형식 : "월 5A,5B\n월 6A,6B"  (학교 엑셀 형식, 1A=0, 1B=1, 2A=2 ...)
  - 교시 형식   : "월1,2, 수3"   "월 1~2교시, 수 3교시"
  - 시각 형식   : "월 09:00-10:30, 수 09:00-10:30"
※ 한 데이터 안에서 서로 다른 형식을 섞으면 비교가 안 되므로 한 가지로 통일하세요.
"""

import re
from dataclasses import dataclass
from typing import Optional

DAY_CHARS = "월화수목금토일"
_DAY_BLOCK = re.compile(rf"([{DAY_CHARS}])([^{DAY_CHARS}]*)")
_CLOCK = re.compile(r"(\d{1,2}):(\d{2})\s*[-~–]\s*(\d{1,2}):(\d{2})")
_RANGE = re.compile(r"(\d+)\s*[-~–]\s*(\d+)")
_NUM = re.compile(r"\d+")
_HALF = re.compile(r"(\d{1,2})\s*([ABab])")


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

        half_slots = {(int(n) - 1) * 2 + (ab.upper() == "B") for n, ab in _HALF.findall(body)}
        if half_slots:                                  # 학교 엑셀 형식: 5A,5B → 반교시 슬롯
            meetings.extend(Meeting(day, h, h + 1) for h in sorted(half_slots))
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


def check_credit_condition(total: float, min_credits: float, max_credits: float) -> bool:
    """[목표 학점 조건 검사]"""
    return min_credits <= total <= max_credits


def count_recommended(timetable: list[dict], recommended_ids) -> int:
    """[추천 과목 포함 수 계산] 시간표 하나에 Gemini 추천 강의가 몇 개 들어 있는지 센다."""
    rec = set(recommended_ids)
    return sum(1 for c in timetable if c.get("강좌번호") in rec)


def sort_by_recommendation(timetables: list[list[dict]], recommended_ids) -> list[list[dict]]:
    """
    [추천 과목 우선순위 정렬] 추천 강의가 많이 포함된 시간표 먼저, 같으면 총학점이 많은 순.
    정렬은 안정 정렬이라 동점이면 탐색에서 나온 순서가 유지된다.
    """
    return sorted(
        timetables,
        key=lambda t: (-count_recommended(t, recommended_ids), -calc_total_credits(t)),
    )


def filter_valid_timetables(
    timetables: list[list[dict]], min_credits: float, max_credits: float
) -> list[list[dict]]:
    """
    [전체 시간 충돌 검사 + 목표 학점 조건 최종 확인]
    조합이 완성된 뒤 시간표마다 한 번 더 확인해서, 통과한 것만 돌려준다.
      - has_any_conflict(): 시간표 안의 모든 강의 쌍 사이에 시간 충돌이 없는지
      - check_credit_condition(): 총학점이 최소~최대 범위 안인지
    탐색 도중의 가지치기가 놓친 것이 있어도 잘못된 시간표가 결과로 나가지 않게 하는 안전장치다.
    """
    return [
        t for t in timetables
        if not has_any_conflict(t)
        and check_credit_condition(calc_total_credits(t), min_credits, max_credits)
    ]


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
    return filter_valid_timetables(results, min_credits, max_credits)


# ==========================================
# 2-B. 강의 엑셀 파일 기반 조합 (추천 목록 + 엑셀 전체 강의)
#
#   - 엑셀 파일      : 시간표를 짜는 데 쓸 '전체 강의 풀'
#   - 추천 목록      : 기초창의공학설계.py 의 출력(list[dict]) 또는 강좌번호 list[str]
#                      → 시간표에 우선 포함시키고, 부족한 학점은 엑셀의 다른 강의로 채움
# ==========================================
def _norm(value) -> str:
    """헤더 비교용: 공백/줄바꿈 제거 ('강좌\\n번호' → '강좌번호')"""
    return re.sub(r"\s+", "", str(value))


def _course_id_of(lecture_id: str) -> str:
    """'CLTR0195-001' → 'CLTR0195' (분반을 뺀 과목 코드)"""
    return lecture_id.split("-")[0] if "-" in lecture_id else lecture_id


def load_courses_from_excel(
    excel_path,
    campus: Optional[str] = "대구캠퍼스",
    header_row: Optional[int] = None,
) -> tuple[list[dict], list[dict]]:
    """
    [강의 엑셀 읽기] 학교 시간표 엑셀(.xls/.xlsx)에서 조합에 쓸 강의 풀을 만듭니다.

    campus     : "대구캠퍼스" 등 (None 이면 전체 캠퍼스)
    header_row : 제목 줄 번호(1부터). None 이면 '강좌번호/교과목명' 이 있는 줄을 자동 탐색
    반환       : (강의 목록, 제외된 행 목록)
    제외 사유  : 개설취소 / 시간 정보 없음·해석 불가 / 학점 오류 / 강좌번호 중복
    """
    import pandas as pd

    try:
        raw = pd.read_excel(excel_path, header=None, dtype=object)
    except ImportError as error:        # .xls 는 xlrd 필요
        raise ImportError(f"엑셀을 읽을 패키지가 없습니다 (.xls → xlrd, .xlsx → openpyxl): {error}") from error

    if header_row is None:
        for i in range(min(15, len(raw))):
            names = {_norm(v) for v in raw.iloc[i].tolist() if not pd.isna(v)}
            if {"강좌번호", "교과목명"} <= names:
                header_row = i + 1
                break
        else:
            raise ValueError("엑셀에서 '강좌번호', '교과목명' 제목 줄을 찾지 못했습니다.")

    header = ["" if pd.isna(v) else _norm(v) for v in raw.iloc[header_row - 1].tolist()]
    col = {name: i for i, name in enumerate(header) if name}
    missing = [n for n in ("강좌번호", "교과목명", "학점", "시간") if n not in col]
    if missing:
        raise ValueError(f"엑셀에 필요한 컬럼이 없습니다: {missing} (현재: {list(col)})")

    def cell(values, name):
        i = col.get(name)
        if i is None or i >= len(values) or pd.isna(values[i]):
            return ""
        return str(values[i]).strip()

    courses, skipped = [], []
    for values in raw.iloc[header_row:].values.tolist():
        lecture_id, name = cell(values, "강좌번호"), cell(values, "교과목명")
        if not lecture_id or not name:
            continue                                            # 빈 줄
        if "개설취소" in _norm(cell(values, "비고")):
            skipped.append({"강좌번호": lecture_id, "사유": "개설취소"})
            continue
        campus_name = cell(values, "캠퍼스구분")
        if campus and "캠퍼스구분" in col and campus_name != campus:
            continue                                            # 다른 캠퍼스는 조용히 제외
        time_text = cell(values, "시간")
        meetings = extract_meetings(time_text)
        if not meetings:
            skipped.append({"강좌번호": lecture_id, "사유": "시간 정보 없음/해석 불가"})
            continue
        try:
            credit = float(cell(values, "학점"))
            if credit < 0:
                raise ValueError
        except ValueError:
            skipped.append({"강좌번호": lecture_id, "사유": "학점 오류"})
            continue
        courses.append({
            "강좌번호": lecture_id,
            "course_id": _course_id_of(lecture_id),
            "교과목명": name,
            "학점": int(credit) if credit.is_integer() else credit,
            "교수명": cell(values, "교수명"),
            "시간": time_text,
            "강의실": cell(values, "강의실"),
            "캠퍼스": campus_name,
            "교과구분": cell(values, "교과구분"),
            "개설학과": cell(values, "개설학과"),
            "비고": cell(values, "비고"),
            "_meetings": meetings,
        })

    # 같은 강좌번호가 여러 행이면 어느 것이 맞는지 알 수 없으므로 모두 제외
    counts: dict[str, int] = {}
    for c in courses:
        counts[c["강좌번호"]] = counts.get(c["강좌번호"], 0) + 1
    duplicated = {k for k, n in counts.items() if n > 1}
    for k in sorted(duplicated):
        skipped.append({"강좌번호": k, "사유": "강좌번호 중복"})
    return [c for c in courses if c["강좌번호"] not in duplicated], skipped


def _search_fill(groups, start_credits, min_credits, max_credits, limit, node_budget):
    """
    추천 강의(base)만으로 학점이 모자랄 때, 엑셀의 다른 강의로 채우는 백트래킹.
    groups 는 base 와 충돌하지 않는 강의만 모아 과목별로 묶은 것입니다.
    반환: (채울 강의 조합 목록, 방문 노드 수)
    """
    suffix_max = [0] * (len(groups) + 1)
    for i in range(len(groups) - 1, -1, -1):
        suffix_max[i] = suffix_max[i + 1] + max(_credit(c) for c in groups[i])

    found: list[list[dict]] = []
    chosen: list[dict] = []
    visited = 0

    def dfs(i: int, credits) -> None:
        nonlocal visited
        visited += 1
        if len(found) >= limit or visited > node_budget:
            return
        if credits + suffix_max[i] < min_credits:
            return
        if i == len(groups):
            if chosen and check_credit_condition(credits, min_credits, max_credits):
                found.append(list(chosen))
            return
        for section in groups[i]:
            c = _credit(section)
            if credits + c > max_credits:
                continue
            if any(has_conflict(section, picked) for picked in chosen):
                continue
            chosen.append(section)
            dfs(i + 1, credits + c)
            chosen.pop()
        dfs(i + 1, credits)

    dfs(0, start_credits)
    return found, visited


def generate_timetables_from_pool(
    pool: list[dict],
    recommended_ids=(),
    min_credits: float = 1,
    max_credits: float = 21,
    min_recommended: Optional[int] = None,
    max_results: int = 200,
    max_nodes: int = 500_000,
) -> list[list[dict]]:
    """
    [엑셀 강의 풀 + 추천 목록으로 시간표 조합]

    1단계: 추천 강의끼리 가능한 조합(base)을 만듭니다. (분반 하나씩, 시간 충돌 없음)
           추천 강의를 많이 포함한 base 부터 처리합니다.
    2단계: 각 base 와 충돌하지 않는 '엑셀의 다른 강의'로 부족한 학점을 채웁니다.
           한 base 가 결과를 독점하지 않도록 base 당 결과 수를 나눠 제한합니다.
    3단계: 완성된 시간표를 filter_valid_timetables() 로 한 번 더 검사(전체 충돌 + 학점 조건)합니다.

    min_recommended : 시간표에 반드시 들어가야 하는 추천 과목 수 (기본: 추천이 있으면 1, 없으면 0)
    정렬            : 추천 강의가 많은 순 → 총학점이 많은 순
    """
    prepared = prepare_candidates(pool)
    rec_ids = set(recommended_ids)
    rec_groups = group_by_subject([c for c in prepared if c["강좌번호"] in rec_ids])
    others = [c for c in prepared if c["강좌번호"] not in rec_ids]

    if min_recommended is None:
        min_recommended = 1 if rec_groups else 0
    min_recommended = max(0, min(min_recommended, len(rec_groups)))

    # --- 1단계: 추천 강의 조합(base) ---
    bases: list[tuple[list[dict], float]] = []
    picked: list[dict] = []

    def pick(i: int, credits) -> None:
        if len(picked) + (len(rec_groups) - i) < min_recommended:
            return
        if i == len(rec_groups):
            bases.append((list(picked), credits))
            return
        for section in rec_groups[i]:
            c = _credit(section)
            if credits + c > max_credits:
                continue
            if any(has_conflict(section, p) for p in picked):
                continue
            picked.append(section)
            pick(i + 1, credits + c)
            picked.pop()
        pick(i + 1, credits)

    pick(0, 0)
    bases.sort(key=lambda b: -len(b[0]))                 # 추천 많이 포함한 조합 먼저

    # --- 2단계: 다른 강의로 빈 시간/학점 채우기 ---
    plans = []                                           # base 하나당 채우기 계획
    for base, base_credits in bases:
        base_courses = {c["course_id"] for c in base}
        fillers = [
            c for c in others
            if c["course_id"] not in base_courses
            and base_credits + _credit(c) <= max_credits
            and not any(has_conflict(c, b) for b in base)        # 기존 수업과 시간이 겹치지 않는 강의만
        ]
        plans.append({
            "base": base,
            "credits": base_credits,
            "alone": bool(base) and check_credit_condition(base_credits, min_credits, max_credits),   # 추천만으로 이미 충족
            "groups": group_by_subject(fillers),
            "found": [],
        })

    # base 마다 먼저 균등한 개수(limit)만 찾고, 총 개수가 모자라면 잘린 base 에 한해 limit 를 2배로 늘려 재탐색.
    # (한 base 가 결과를 독점하지 않게 하되, 전체가 max_results 에 못 미치는데 일부가 잘리는 일은 없게 함)
    limit = max(1, -(-max_results // max(1, len(plans))))      # 올림 나눗셈
    budget = max_nodes
    searching = plans
    while searching and budget > 0:
        truncated = []
        for plan in searching:
            if not plan["groups"]:
                continue
            found, used = _search_fill(
                plan["groups"], plan["credits"], min_credits, max_credits, limit, budget
            )
            budget -= used
            plan["found"] = found
            if len(found) >= limit:                              # limit 에서 멈췄으면 더 있을 수 있음
                truncated.append(plan)
        total = sum(p["alone"] + len(p["found"]) for p in plans)
        if total >= max_results or limit >= max_results:
            break
        searching, limit = truncated, limit * 2

    results: list[list[dict]] = []
    for plan in plans:
        if plan["alone"]:
            results.append(list(plan["base"]))
        results.extend(plan["base"] + fill for fill in plan["found"])
    results = filter_valid_timetables(results, min_credits, max_credits)     # 전체 충돌 검사 + 학점 조건 최종 확인
    return sort_by_recommendation(results, rec_ids)[:max_results]


def _recommended_ids(recommended) -> list[str]:
    """추천 목록(list[dict] 또는 list[str])에서 강좌번호만 뽑습니다."""
    ids = []
    for item in recommended or []:
        code = item.get("강좌번호") if isinstance(item, dict) else item
        code = str(code or "").strip()
        if code and code not in ids:
            ids.append(code)
    return ids


def build_timetables(
    courses: list[dict],
    recommended_ids=(),
    min_credits: float = 1,
    max_credits: float = 21,
    min_recommended: Optional[int] = None,
    max_results: int = 200,
) -> dict:
    """
    [핵심 함수] 강의 풀 + 추천 강의 → 시간표 조합 → 결과 정리

    courses         : 조합에 쓸 강의 목록 (list[dict], '강좌번호'/'course_id'/'학점'/_meetings 필요)
    recommended_ids : 추천 강의의 강좌번호 목록 (list[str] 또는 추천 결과 list[dict])
    반환            : {"count", "timetables": [{"id","총학점","강의수","추천포함수","강의목록"}]}

    백엔드 연결(make_combinations)과 엑셀 단독 실행(build_timetables_from_excel)이
    모두 이 함수를 거치므로, 어느 경로로 실행해도 같은 규칙이 적용된다.
    """
    rec_ids = _recommended_ids(recommended_ids)
    timetables = generate_timetables_from_pool(
        courses, rec_ids, min_credits, max_credits, min_recommended, max_results
    )
    return build_response(timetables, rec_ids)


def build_timetables_from_excel(
    recommended_courses,
    excel_path,
    min_credits: float = 1,
    max_credits: float = 21,
    campus: Optional[str] = "대구캠퍼스",
    min_recommended: Optional[int] = None,
    max_results: int = 200,
    header_row: Optional[int] = None,
) -> dict:
    """
    [엑셀 단독 실행] AI 추천 결과 리스트 + 강의 엑셀 파일 → 시간표 조합
    (backend.py 를 거치지 않는 경로. 이전 버전의 build_timetables 가 하던 일)

    recommended_courses : get_ai_course_recommendations() 의 반환값(list[dict]) 또는 강좌번호 list[str]
    excel_path          : 강의 시간표 엑셀 파일
    campus              : 엑셀에서 사용할 캠퍼스 (None 이면 전체)
    반환                : {"count", "timetables": [...], "warnings": [...], "skipped": [...]}
    """
    pool, skipped = load_courses_from_excel(excel_path, campus, header_row)
    in_pool = {c["강좌번호"] for c in pool}
    rec_ids = _recommended_ids(recommended_courses)

    warnings = []
    missing = [r for r in rec_ids if r not in in_pool]
    if missing:
        warnings.append(f"추천 강의 {len(missing)}개는 강의 풀에 없어 제외했습니다 "
                        f"(캠퍼스 필터/개설취소/시간 없음 등): {', '.join(missing)}")
    rec_ids = [r for r in rec_ids if r in in_pool]

    response = build_timetables(pool, rec_ids, min_credits, max_credits, min_recommended, max_results)
    if not response["timetables"]:
        warnings.append("조건을 만족하는 시간표가 없습니다. 학점 범위를 넓히거나 추천 강의를 바꿔 보세요.")
    response["warnings"] = warnings
    response["skipped"] = skipped
    return response


# ==========================================
# 3. 결과 데이터 정리
# ==========================================
def build_response(timetables: list[list[dict]], recommended_ids=()) -> dict:
    """[최종 시간표 목록 생성] 내부용 키(_meetings)를 제거하고 백엔드용 dict로 정리"""
    rec = set(recommended_ids)
    items = []
    for idx, tt in enumerate(timetables, 1):
        clean = []
        for c in tt:
            row = {k: v for k, v in c.items() if not k.startswith("_")}
            if rec:
                row["추천여부"] = c.get("강좌번호") in rec
            clean.append(row)
        item = {"id": idx, "총학점": calc_total_credits(tt), "강의수": len(tt), "강의목록": clean}
        if rec:
            item["추천포함수"] = sum(1 for c in tt if c.get("강좌번호") in rec)
        items.append(item)
    return {"count": len(items), "timetables": items}


# ==========================================
# 4. 백엔드 연결 (backend.py 의 run_scheduler 가 호출하는 부분)
#
#   backend.run_scheduler(payload, algorithm) 은  algorithm(payload) -> list[list[강좌번호]]  를 요구한다.
#   - payload["candidates"]    : 장바구니 + 추천 강의 (백엔드 형식: lecture_id, course_id, meetings ...)
#   - payload["constraints"]   : min_credits, max_credits, excluded_days
#   - payload["recommended_ids"]: 사용자가 수락한 AI 추천 강좌번호
#   반환한 강좌번호는 반드시 payload["candidates"] 안에 있어야 하고, 백엔드가 충돌/학점/중복을 다시 검증한다.
# ==========================================
def payload_to_courses(payload: dict) -> list[dict]:
    """
    [백엔드 → 알고리즘 형식 변환] payload["candidates"] 를 이 모듈이 쓰는 강의 dict 로 바꾼다.
    백엔드가 이미 해석해 둔 (요일, 반교시 슬롯) 을 그대로 Meeting 으로 옮기므로 시간 문자열을 다시 파싱하지 않는다.
    """
    try:
        candidates = payload["candidates"]
        constraints = payload["constraints"]
        constraints["min_credits"], constraints["max_credits"]          # 존재 확인
        excluded_days = set(constraints.get("excluded_days", []))
    except (KeyError, TypeError, AttributeError) as error:
        raise ValueError(f"payload 형식이 올바르지 않습니다 (candidates, constraints[min_credits, max_credits] 필요): {error}") from error

    courses = []
    for c in candidates:
        if any(m["day"] in excluded_days for m in c["meetings"]):
            continue                                            # 공강 요일 수업은 방어적으로 한 번 더 제외
        courses.append({
            "강좌번호": c["lecture_id"],
            "course_id": c["course_id"],
            "교과목명": c["name"],
            "학점": c["credits"],
            "교수명": c.get("professor", ""),
            "시간": c.get("time_text", ""),
            "_meetings": [
                Meeting(DAY_CHARS[m["day"]], slot, slot + 1)    # 요일 index → 요일 글자, 반교시 슬롯 그대로
                for m in c["meetings"] for slot in m["slots"]
            ],
        })
    return courses


def make_combinations(payload: dict, max_results: int = 200) -> list[list[str]]:
    """
    [백엔드 연결 함수] backend.run_scheduler(payload, make_combinations) 가 호출한다.

    입력 : backend.prepare_algorithm_input() 의 반환값 (payload)
    처리 : 장바구니 + 추천 후보 → build_timetables() 로 시간표 조합 (추천 강의 우선)
    출력 : 강좌번호 목록의 리스트  예) [["CLTR0195-001", "WELF0205-001"], ["CLTR0268-001"], ...]
           추천 강의가 많이 포함된 시간표가 앞에 온다. 모든 ID 는 payload["candidates"] 안의 것이다.

    장바구니 강의는 '후보'이지 '반드시 포함'이 아니므로 추천 강의를 강제하지 않는다 (min_recommended=0).
    """
    courses = payload_to_courses(payload)                # 형식이 잘못된 payload 는 여기서 ValueError
    constraints = payload["constraints"]
    result = build_timetables(
        courses,
        payload.get("recommended_ids", []),
        constraints["min_credits"],
        constraints["max_credits"],
        min_recommended=0,
        max_results=max_results,
    )
    return [[course["강좌번호"] for course in tt["강의목록"]] for tt in result["timetables"]]


if __name__ == "__main__":
    import argparse
    import json

    parser = argparse.ArgumentParser(description="시간표 자동 조합")
    commands = parser.add_subparsers(dest="command", required=True)

    ex = commands.add_parser("excel", help="강의 엑셀 + 추천 목록으로 조합 (backend.py 없이 단독 실행)")
    ex.add_argument("excel", help="강의 시간표 엑셀 파일 (.xls / .xlsx)")
    ex.add_argument("--rec", default="", help="추천 강좌번호를 쉼표로 구분 (예: CLTR0195-001,CLTR0268-001)")
    ex.add_argument("--min", dest="min_credits", type=float, default=6, help="최소 학점")
    ex.add_argument("--max", dest="max_credits", type=float, default=9, help="최대 학점")
    ex.add_argument("--campus", default="대구캠퍼스", help="캠퍼스 (전체는 all)")
    ex.add_argument("--top", type=int, default=10, help="화면에 출력할 시간표 개수")

    pl = commands.add_parser("payload", help="backend.py prepare 가 만든 algorithm_input.json 으로 조합")
    pl.add_argument("payload", help="algorithm_input.json 경로")
    pl.add_argument("--top", type=int, default=10, help="화면에 출력할 시간표 개수")

    args = parser.parse_args()

    if args.command == "excel":
        result = build_timetables_from_excel(
            [r for r in args.rec.split(",") if r.strip()],
            args.excel,
            min_credits=args.min_credits,
            max_credits=args.max_credits,
            campus=None if args.campus == "all" else args.campus,
        )
        print(f"조건을 만족하는 시간표 {result['count']}개 (엑셀에서 제외된 행 {len(result['skipped'])}개)")
        for w in result["warnings"]:
            print("WARNING:", w)
        for tt in result["timetables"][: args.top]:
            names = ", ".join(
                f"{'★' if c.get('추천여부') else ''}{c['교과목명']}({c['강좌번호']})" for c in tt["강의목록"]
            )
            print(f"  #{tt['id']} {tt['총학점']}학점 추천 {tt.get('추천포함수', 0)}개 | {names}")
    else:
        with open(args.payload, encoding="utf-8-sig") as stream:
            payload = json.load(stream)
        combos = make_combinations(payload)
        print(f"조합 {len(combos)}개 (후보 {len(payload['candidates'])}개, 추천 {len(payload.get('recommended_ids', []))}개)")
        for ids in combos[: args.top]:
            print("  ", ids)