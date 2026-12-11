"""
프론트엔드와 백엔드의 연결 지점입니다. app.py 는 이 파일의 함수만 호출합니다.

    get_courses()                                  -> list[Course]
    generate_timetables(selected_ids, conditions)  -> dict
    recommend(keywords)                            -> dict

백엔드 파일 위치
    기본값은 이 폴더의 형제 폴더인 ../backend 입니다.
    다른 위치라면 환경변수 BACKEND_DIR 로 지정합니다.

사용하는 백엔드 함수
    backend.py
        preprocess_excel()          엑셀 정제 (.xls, .xlsx 여러 파일을 합쳐서 읽음)
        prepare_algorithm_input()   1차 필터링 (공강 요일, 학점)
        run_scheduler()             조합 결과 검증
    timetablecom2.py  (ALGORITHM_MODULE)
        make_combinations(payload)  조합 알고리즘 -> [[lecture_id, ...], ...]
    기초창의공학설계-1.py  (RECOMMENDER_FILE, Gemini 추천)
        get_ai_course_recommendations()

프론트엔드에는 조합 알고리즘이나 대체(임시) 동작이 없습니다.
백엔드 함수가 없거나 실패하면 화면에 오류 내용을 그대로 보여줍니다.

------------------------------------------------------------------
프론트엔드 강의 형식 (Course)
------------------------------------------------------------------
백엔드 키 이름은 아래처럼 바꿔서 사용합니다. 백엔드 키 이름이 바뀌면
_to_front() 함수만 수정하면 됩니다.

{
    "id": "CLTR0195-001",       # 백엔드 lecture_id (강좌번호)
    "code": "CLTR0195",         # 백엔드 course_id
    "section": "001",
    "name": "C/C++프로그래밍기초",
    "professor": "하숙정",
    "credits": 3,
    "category": "전공기반",      # 엑셀 '교과구분'
    "campus": "대구캠퍼스",
    "room": "...",
    "notes": "...",              # 엑셀 '비고'
    "meetings": [{"day": 0, "slots": [8, 9, 10]}],  # day 0=월, slot 0=1A, 1=1B, 2=2A ...
    "time_text": "월~금 5A~8B",   # 화면 표시용
}
------------------------------------------------------------------
"""

import importlib
import importlib.util
import os
import re
import sys
import tempfile
from functools import lru_cache
from pathlib import Path

DAYS = ["월", "화", "수", "목", "금"]
FIRST_CLASS = (9, 0)   # 1A 시작 시각 (09:00). 반 교시 1칸 = 30분
SLOT_MINUTES = 30

BACKEND_DIR = Path(os.environ.get("BACKEND_DIR", Path(__file__).resolve().parent.parent / "backend"))
sys.path.insert(0, str(BACKEND_DIR))
import backend  # noqa: E402  (backend/backend.py)

# 백엔드 파일 이름이 바뀌면 아래 두 줄만 고치면 됩니다.
ALGORITHM_MODULE = "timetablecom2"            # backend/timetablecom2.py
RECOMMENDER_FILE = "기초창의공학설계-1.py"     # backend 폴더의 Gemini 추천 파일


# ---------------- 내부 도우미 ----------------
def slot_name(slot):
    return f"{slot // 2 + 1}{'AB'[slot % 2]}"


def slot_clock(slot):
    """반 교시 slot 의 시작 시각 'HH:MM'"""
    minutes = FIRST_CLASS[0] * 60 + FIRST_CLASS[1] + slot * SLOT_MINUTES
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def short_room(room):
    """'산격동 캠퍼스  IT대학5호관 101' -> 'IT대학5호관 101'"""
    return re.sub(r"^\S*\s*캠퍼스\s*", "", room or "").strip()


def _ranges(slots):
    slots = sorted(slots)
    out, start = [], slots[0]
    for a, b in zip(slots, slots[1:] + [None]):
        if b != a + 1:
            out.append(slot_name(start) if start == a else f"{slot_name(start)}~{slot_name(a)}")
            start = b
    return ",".join(out)


def _time_text(meetings):
    """[{day, slots}] -> '월~금 5A~8B' 처럼 짧게 표시합니다."""
    by_text = {}
    for m in meetings:
        by_text.setdefault(_ranges(m["slots"]), []).append(m["day"])
    parts = []
    for text, days in by_text.items():
        days = sorted(days)
        if len(days) > 2 and days == list(range(days[0], days[-1] + 1)):
            day_text = f"{backend.DAY_NAMES[days[0]]}~{backend.DAY_NAMES[days[-1]]}"
        else:
            day_text = ",".join(backend.DAY_NAMES[d] for d in days)
        parts.append(f"{day_text} {text}")
    return " / ".join(parts)


def _to_front(c):
    credits = c["credits"]
    return {
        "id": c["lecture_id"],
        "code": c["course_id"],
        "section": c["section"],
        "name": c["name"],
        "professor": c["professor"],
        "credits": int(credits) if float(credits).is_integer() else credits,
        "category": c["metadata"].get("교과구분", ""),
        "campus": c["campus"],
        "room": short_room(c["room"]),
        "notes": c["notes"],
        "meetings": c["meetings"],
        "time_text": _time_text(c["meetings"]),
    }


def data_files():
    """backend 폴더(하위 폴더 포함)의 강의 엑셀 파일을 모두 찾습니다. (.xls, .xlsx 전부, 이름순)"""
    try:
        files = backend.resolve_excel_sources(BACKEND_DIR)
    except (FileNotFoundError, ValueError):
        found = ", ".join(p.name for p in BACKEND_DIR.iterdir()) if BACKEND_DIR.exists() else "폴더 없음"
        raise FileNotFoundError(f"강의 엑셀 파일(.xls 또는 .xlsx)이 없습니다: {BACKEND_DIR} (현재 들어 있는 파일: {found})")
    return [str(p) for p in files]


@lru_cache(maxsize=1)
def _load():
    """모든 엑셀을 한 번만 정제해 합쳐 두고 재사용합니다."""
    csv_path = Path(tempfile.gettempdir()) / "timetable_cleaned.csv"
    report = backend.preprocess_excel(data_files(), csv_path)  # 파일마다 제목 줄 자동 인식
    return report["courses"], report["summary"]


# ---------------- app.py 가 호출하는 함수 ----------------
def get_courses():
    """전체 강의 목록 (정제 통과한 강의만)."""
    return [_to_front(c) for c in _load()[0]]


def load_summary():
    """정제 결과 요약 (모든 파일 합계): {'input_rows', 'accepted', 'rejected', 'excluded', 'files', 'skipped_duplicate'}"""
    return _load()[1]


def generate_timetables(selected_ids, conditions):
    """
    conditions = {"free_days": ["금"], "min_credits": 12, "max_credits": 18}
    반환 = {"timetables": [[Course, ...], ...], "warnings": [...], "excluded": [...]}
    """
    raw = _load()[0]
    payload = backend.prepare_algorithm_input(
        raw, list(selected_ids),
        excluded_days=[DAYS.index(d) for d in conditions.get("free_days", [])],
        min_credits=conditions.get("min_credits", 0),
        max_credits=conditions.get("max_credits", 21),
    )
    result = backend.run_scheduler(payload, _algorithm())
    names = {c["lecture_id"]: c["name"] for c in raw}
    return {
        "timetables": [[_to_front(c) for c in s["courses"]] for s in result["schedules"]],
        "warnings": result["warnings"],
        "excluded": [{"name": names.get(e["lecture_id"], e["lecture_id"]), **e}
                     for e in payload["excluded_courses"]],
    }


def _algorithm():
    """백엔드의 조합 알고리즘 함수 make_combinations(payload) 를 가져옵니다."""
    try:
        module = importlib.import_module(ALGORITHM_MODULE)
    except ImportError as error:
        raise ValueError(f"조합 알고리즘 파일 backend/{ALGORITHM_MODULE}.py 를 불러오지 못했습니다. ({error})") from error
    function = getattr(module, "make_combinations", None)
    if function is None:
        raise ValueError(f"backend/{ALGORITHM_MODULE}.py 에 make_combinations(payload) 함수가 없습니다. "
                         "알고리즘 담당자에게 이 함수를 추가해 달라고 요청하십시오.")
    return function


def _recommender():
    """backend 폴더의 Gemini 추천 파일을 불러옵니다."""
    path = BACKEND_DIR / RECOMMENDER_FILE
    if not path.exists():
        raise ImportError(f"Gemini 추천 파일이 없습니다: backend/{RECOMMENDER_FILE}")
    spec = importlib.util.spec_from_file_location("gemini_recommender", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def recommend(keywords):
    """
    반환 = {"items": [{"course": Course, "reason": str}, ...], "notice": 안내 문구 또는 None}

    API 키는 백엔드 Gemini 파일이 읽습니다 (환경변수 GEMINI_API_KEY).
    호출에 실패하면 추천 없이 오류 내용을 notice 로 돌려줍니다.
    """
    by_id = {c["id"]: c for c in get_courses()}
    try:
        raw = _recommender().get_ai_course_recommendations(data_files(), keywords, campus=None)
    except Exception as error:  # 키, 네트워크, 패키지 문제 등
        return {"items": [], "notice": f"AI 추천을 불러오지 못했습니다. ({error})"}
    items = [{"course": by_id[r["강좌번호"]], "reason": r.get("추천이유", "")}
             for r in raw if r.get("강좌번호") in by_id]
    missing = len(raw) - len(items)
    notice = f"AI가 추천한 강의 중 {missing}개는 현재 강의 목록에 없어 표시하지 않았습니다." if missing else None
    return {"items": items, "notice": notice}
