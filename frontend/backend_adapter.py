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
        preprocess_excel()          엑셀 정제 (.xls, .xlsx 모두 가능)
        prepare_algorithm_input()   1차 필터링 (공강 요일, 학점)
        run_scheduler()             조합 결과 검증
    timetablecom1.py
        make_combinations()         조합 알고리즘 (없으면 temp_algorithm.py 사용)
    기초창의공학설계.py (Gemini 추천)
        get_ai_course_recommendations()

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

import importlib.util
import os
import re
import sys
import tempfile
from functools import lru_cache
from pathlib import Path

import temp_algorithm

DAYS = ["월", "화", "수", "목", "금"]
FIRST_CLASS = (9, 0)   # 1A 시작 시각 (09:00). 반 교시 1칸 = 30분
SLOT_MINUTES = 30

BACKEND_DIR = Path(os.environ.get("BACKEND_DIR", Path(__file__).resolve().parent.parent / "backend"))
sys.path.insert(0, str(BACKEND_DIR))
import backend  # noqa: E402  (backend/backend.py)

try:  # 알고리즘 담당자의 조합 알고리즘
    from timetablecom1 import make_combinations as ALGORITHM  # noqa: E402
except ImportError:
    ALGORITHM = temp_algorithm.make_combinations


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


def data_file():
    """backend 폴더(하위 폴더 포함)의 강의 엑셀 파일을 찾습니다. (.xlsx 우선, 없으면 .xls)"""
    files = [p for p in BACKEND_DIR.rglob("*")
             if p.is_file() and p.suffix.lower() in (".xlsx", ".xls") and not p.name.startswith("~$")]
    if files:
        files.sort(key=lambda p: (p.suffix.lower() != ".xlsx", str(p)))
        return files[0]
    found = ", ".join(p.name for p in BACKEND_DIR.iterdir()) if BACKEND_DIR.exists() else "폴더 없음"
    raise FileNotFoundError(f"강의 엑셀 파일(.xls 또는 .xlsx)이 없습니다: {BACKEND_DIR} (현재 들어 있는 파일: {found})")


@lru_cache(maxsize=1)
def _load():
    """엑셀을 한 번만 정제해 두고 재사용합니다."""
    csv_path = Path(tempfile.gettempdir()) / "timetable_cleaned.csv"
    report = backend.preprocess_excel(data_file(), csv_path)  # 제목 줄은 자동 인식
    return report["courses"], report["summary"]


# ---------------- app.py 가 호출하는 함수 ----------------
def get_courses():
    """전체 강의 목록 (정제 통과한 강의만)."""
    return [_to_front(c) for c in _load()[0]]


def load_summary():
    """정제 결과 요약: {'input_rows', 'accepted', 'rejected', 'excluded'}"""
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
    result = backend.run_scheduler(payload, ALGORITHM)
    names = {c["lecture_id"]: c["name"] for c in raw}
    return {
        "timetables": [[_to_front(c) for c in s["courses"]] for s in result["schedules"]],
        "warnings": result["warnings"],
        "excluded": [{"name": names.get(e["lecture_id"], e["lecture_id"]), **e}
                     for e in payload["excluded_courses"]],
    }


def _find_gemini_module():
    """backend 폴더에서 get_ai_course_recommendations 가 있는 파일을 찾아 불러옵니다."""
    for path in sorted(BACKEND_DIR.glob("*.py")):
        if path.name == "backend.py":
            continue
        if "def get_ai_course_recommendations" in path.read_text(encoding="utf-8", errors="ignore"):
            spec = importlib.util.spec_from_file_location("gemini_recommender", path)
            module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(module)
            return module
    raise ImportError("Gemini 추천 파일을 찾을 수 없습니다.")


def _keyword_search(keywords, by_id):
    words = [w for w in keywords.replace(",", " ").split() if w]
    found, seen = [], set()
    for c in by_id.values():
        text = " ".join([c["name"], c["category"], c["notes"]])
        hits = [w for w in words if w in text]
        if hits and c["code"] not in seen:
            seen.add(c["code"])
            found.append({"course": c, "reason": f"'{', '.join(hits)}' 키워드가 포함된 과목입니다."})
    return found[:6]


def recommend(keywords):
    """
    반환 = {"items": [{"course": Course, "reason": str}, ...],
            "source": "gemini" 또는 "keyword", "notice": 안내 문구 또는 None}

    API 키는 백엔드 Gemini 파일의 설정을 그대로 따릅니다.
    (환경변수 GEMINI_API_KEY 가 있으면 그 값, 없으면 백엔드 코드에 적힌 키)
    호출에 실패하면 단순 키워드 검색 결과를 대신 보여줍니다.
    """
    by_id = {c["id"]: c for c in get_courses()}
    try:
        gemini = _find_gemini_module()
        raw = gemini.get_ai_course_recommendations(str(data_file()), keywords, campus=None)
    except Exception as error:  # 네트워크, 키, 패키지 문제 등
        return {"items": _keyword_search(keywords, by_id), "source": "keyword",
                "notice": f"AI 추천을 불러오지 못해 단순 키워드 검색 결과를 표시합니다. ({error})"}
    items = [{"course": by_id[r["강좌번호"]], "reason": r.get("추천이유", "")}
             for r in raw if r.get("강좌번호") in by_id]
    return {"items": items, "source": "gemini", "notice": None}
