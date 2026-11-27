"""University schedule backend: cleaning, first-pass filtering, and handoff.

This file does NOT implement Gemini or the schedule-combination algorithm.
All comments are intentionally detailed so beginners can edit the program.
"""

import argparse  # Expose clean/prepare commands in the VS Code terminal.
import csv  # Write properly quoted CSV, including multiline class times.
import json  # Store structured meetings inside CSV and produce frontend JSON.
import math  # Reject infinity/NaN rather than producing invalid JSON numbers.
import re  # Match the university's day/half-period notation without guessing.
from collections import Counter  # Detect ambiguous, duplicated lecture IDs.
from copy import deepcopy  # Isolate teammate callbacks from the original payload.
from decimal import Decimal, InvalidOperation  # Validate decimal credits exactly.
from pathlib import Path  # Handle Windows and other operating-system paths.
from zipfile import BadZipFile  # .xlsx files are ZIP containers; detect corrupt files.
from openpyxl.utils.exceptions import InvalidFileException  # Explain invalid workbooks.

# Only Excel reading needs an external package; other imports are built into Python.
from openpyxl import load_workbook

# Python uses zero-based indexes: Monday=0, Friday=4, Sunday=6.
DAY_NAMES = "월화수목금토일"


def parse_time(raw_time: str) -> list[dict]:
    """Convert '월 1A,1B\n수 2A' into day indexes and half-period slots.

    1A=0, 1B=1, 2A=2, 2B=3, and so on. These are NOT clock times.
    Reject unknown formats instead of making an unsafe conflict calculation.
    """
    text = str(raw_time).strip()  # Preserve all meaningful text for validation.
    matches = list(re.finditer(r"([월화수목금토일])(?:요일)?\s*", text))
    if not matches or text[:matches[0].start()].strip():  # Every block needs a day.
        raise ValueError("Missing/unsupported class time; expected e.g. 월 1A,1B")
    grouped = {}  # Each day maps to a set, which removes repeated slots safely.
    for index, match in enumerate(matches):  # Read every day block, not just the first.
        end = matches[index + 1].start() if index + 1 < len(matches) else len(text)
        periods = text[match.end():end].strip()  # Extract only this day's periods.
        if not re.fullmatch(r"[1-9]\d*[AB](?:\s*,\s*[1-9]\d*[AB])*", periods):
            raise ValueError(f"Unsupported period notation: {periods!r}")
        day = DAY_NAMES.index(match.group(1))  # Convert the Korean day to an integer.
        slots = grouped.setdefault(day, set())  # Reuse the set for repeated day lines.
        for token in periods.split(","):  # Process each individual A/B period.
            token = token.strip()  # Spaces around commas do not affect meaning.
            slot = (int(token[:-1]) - 1) * 2 + (token[-1] == "B")
            slots.add(slot)  # Do not expand ranges or infer missing A/B halves.
    return [{"day": day, "slots": sorted(slots)} for day, slots in sorted(grouped.items())]


def format_time(meetings: list[dict]) -> str:
    """Create one predictable, readable time string from parsed meetings."""
    lines = []  # Collect one line per teaching day.
    for meeting in meetings:  # Meetings have already been sorted by parse_time().
        periods = [f"{slot // 2 + 1}{'AB'[slot % 2]}" for slot in meeting["slots"]]
        lines.append(f"{DAY_NAMES[meeting['day']]} {','.join(periods)}")
    return "\n".join(lines)  # CSV quoting preserves embedded newlines correctly.


# Change these aliases if your university changes its Excel column headings.
HEADER_ALIASES = {
    "강좌번호": "lecture_id", "lecture_id": "lecture_id",
    "교과목명": "name", "과목명": "name", "name": "name",
    "학점": "credits", "credits": "credits",
    "교수명": "professor", "professor": "professor",
    "시간": "raw_time", "수업시간": "raw_time", "raw_time": "raw_time",
    "강의실": "room", "room": "room",
    "캠퍼스구분": "campus", "campus": "campus",
    "개설학과": "department", "department": "department",
    "비고": "notes", "notes": "notes",
    "원격수업여부": "remote", "remote": "remote",
}
REQUIRED_COLUMNS = {"lecture_id", "name", "credits", "professor", "raw_time"}
# The portion before '-' identifies the subject; the suffix identifies its section.
LECTURE_ID_PATTERN = re.compile(r"([A-Za-z][A-Za-z0-9]*)-(\d+)")
CSV_FIELDS = [
    "lecture_id", "course_id", "section", "name", "credits", "professor",
    "time_text", "raw_time", "meetings", "room", "campus", "department",
    "notes", "remote", "metadata",
]


def _text(value) -> str:
    """Convert a cell to trimmed text; a missing cell becomes an empty string."""
    return "" if value is None else str(value).strip()


def _number(value, label: str) -> Decimal:
    """Require a finite, nonnegative number; reject booleans and blank cells."""
    try:
        number = Decimal(_text(value))  # Decimal rejects 'True' and empty text.
    except InvalidOperation as error:
        raise ValueError(f"{label} must be a number: {value!r}") from error
    if not number.is_finite() or number < 0 or not math.isfinite(float(number)):
        raise ValueError(f"{label} must be finite and nonnegative: {value!r}")
    return number  # Keep decimal arithmetic exact until creating JSON numbers.


def _remote_flag(value) -> bool | None:
    """Keep missing remote status unknown; reject unrecognized nonempty flags."""
    text = _text(value).lower()
    if not text:  # Blank is not documented as equivalent to 'N' in the source.
        return None
    if text in {"y", "yes", "true", "1", "예"}:
        return True
    if text in {"n", "no", "false", "0", "아니오"}:
        return False
    raise ValueError(f"Unknown remote flag: {value!r}; update _remote_flag() if needed")


def _course_from_row(row: dict, metadata: dict) -> dict:
    """Validate one lecture and create the shared backend/algorithm dictionary."""
    if row.get("_excel_errors"):  # Do not accept spreadsheet errors as course text.
        raise ValueError(f"Excel error in cells: {', '.join(row['_excel_errors'])}")
    lecture_id = _text(row.get("lecture_id"))  # Preserve spelling and section zeros.
    match = LECTURE_ID_PATTERN.fullmatch(lecture_id)  # Do not silently repair IDs.
    if match is None:
        raise ValueError(f"Invalid lecture ID: {lecture_id!r}; expected CLTR0195-001")
    name = _text(row.get("name"))  # Subject names are needed by the frontend and AI.
    if not name:
        raise ValueError("Missing course name")
    credits = _number(row.get("credits"), "credits")  # Missing credits are not zero.
    raw_time = _text(row.get("raw_time"))  # Retain the school's original notation.
    meetings = parse_time(raw_time)  # Even remote courses may have scheduled times.
    return {
        "lecture_id": lecture_id,  # Exact section-specific ID used by checkboxes.
        "course_id": match.group(1),  # Used to prevent two sections of one subject.
        "section": match.group(2),  # A string keeps leading zeros, e.g. '001'.
        "name": name,  # Human-readable subject title.
        "credits": float(credits),  # JSON numeric value for frontend display.
        "professor": _text(row.get("professor")) or "미정",  # Explicit fallback.
        "time_text": format_time(meetings),  # Normalized, readable timetable text.
        "raw_time": raw_time,  # Unmodified teaching-time content for auditing.
        "meetings": meetings,  # Integer day/slot data for conflict detection.
        "room": _text(row.get("room")),  # Optional classroom/location.
        "campus": _text(row.get("campus")),  # Preserve cross-campus information.
        "department": _text(row.get("department")),  # Optional offering department.
        "notes": _text(row.get("notes")),  # Preserve enrolment restrictions.
        "remote": _remote_flag(row.get("remote")),  # True/False, or None if unspecified.
        "metadata": metadata,  # Preserve ALL source columns, including unknown ones.
    }


def preprocess_excel(input_path, output_path, *, sheet=None, header_row=1) -> dict:
    """Read .xlsx, clean lectures, save UTF-8-BOM CSV, and return an audit report.

    header_row is Excel's ONE-based header row. sheet defaults to the first sheet.
    Invalid rows are reported, not silently accepted; cancelled rows are excluded.
    Missing professor names are warnings. Unknown/blank teaching times are errors.
    Duplicate lecture IDs are ALL rejected, because choosing one would be a guess.
    """
    source, destination = Path(input_path), Path(output_path)  # Accept str or Path.
    report_path = destination.with_suffix(".issues.json")  # Companion audit file.
    if source.suffix.lower() != ".xlsx":  # Legacy binary .xls needs conversion first.
        raise ValueError("Input must be .xlsx; convert .xls using Excel first")
    if destination.suffix.lower() != ".csv":
        raise ValueError("Output must have a .csv extension")
    if source.resolve() in {destination.resolve(), report_path.resolve()}:
        raise ValueError("Output must not overwrite the source workbook")
    if type(header_row) is not int or header_row < 1:  # Reject booleans as row numbers.
        raise ValueError("header_row must be a positive integer")
    book = load_workbook(source, read_only=True, data_only=True)  # Never edit source.
    try:
        if sheet is not None and sheet not in book.sheetnames:
            raise ValueError(f"Unknown sheet {sheet!r}; choose from {book.sheetnames}")
        worksheet = book[sheet] if sheet is not None else book.worksheets[0]
        iterator = worksheet.iter_rows(min_row=header_row, values_only=False)
        header_cells = next(iterator, ())  # Cell types distinguish Excel errors from text.
        if any(cell.data_type == "e" for cell in header_cells):
            raise ValueError("Excel error in column headings; repair the workbook first")
        headers = [cell.value for cell in header_cells]
        normalized = [re.sub(r"\s+", "", _text(cell)) for cell in headers]
        named_headers = [name for name in normalized if name]  # Ignore empty columns.
        if len(named_headers) != len(set(named_headers)):
            raise ValueError("Duplicate normalized Excel column names")
        mapped = [HEADER_ALIASES.get(name) for name in normalized]
        known = [name for name in mapped if name is not None]
        if len(known) != len(set(known)):  # E.g. both 과목명 and 교과목명 are ambiguous.
            raise ValueError("Multiple Excel columns map to the same standard field")
        missing = REQUIRED_COLUMNS - set(known)
        if missing:
            raise ValueError(f"Missing required Excel columns: {', '.join(sorted(missing))}")
        rows = []  # Store original row numbers so errors can be found in Excel.
        for row_number, excel_cells in enumerate(iterator, start=header_row + 1):
            cells = [cell.value for cell in excel_cells]  # Keep cell types until checked.
            if not any(_text(cell) for cell in cells):  # Ignore truly empty rows.
                continue
            row = {key: cells[index] for index, key in enumerate(mapped) if key}
            row["_excel_errors"] = [cell.coordinate for cell in excel_cells if cell.data_type == "e"]
            metadata = {key: _text(cells[index]) for index, key in enumerate(normalized) if key}
            rows.append((row_number, row, metadata))
    finally:
        book.close()  # Release Excel's file handle even when validation fails.

    counts = Counter(_text(row.get("lecture_id")) for _, row, _ in rows)
    courses, issues = [], []  # Accepted records and human-readable audit entries.
    summary = {"input_rows": len(rows), "accepted": 0, "rejected": 0, "excluded": 0}
    for row_number, row, metadata in rows:
        lecture_id = _text(row.get("lecture_id"))
        issue = {"row": row_number, "lecture_id": lecture_id}  # Shared audit details.
        if "개설취소" in re.sub(r"\s+", "", _text(row.get("notes"))):
            issues.append({**issue, "severity": "excluded", "reason": "Cancelled course"})
            summary["excluded"] += 1
            continue  # Cancelled lectures must not reach recommendations/scheduling.
        try:
            if lecture_id and counts[lecture_id] > 1:
                raise ValueError("Duplicate lecture ID; all rows with this ID are rejected")
            course = _course_from_row(row, metadata)  # One invalid row must not stop others.
        except ValueError as error:
            issues.append({**issue, "severity": "error", "reason": str(error)})
            summary["rejected"] += 1
            continue
        if not _text(row.get("professor")):
            issues.append({**issue, "severity": "warning", "reason": "Missing professor; using 미정"})
        courses.append(course)  # Keep all sections; do not merge by course name.
    summary["accepted"] = len(courses)
    destination.parent.mkdir(parents=True, exist_ok=True)  # Make output folder if needed.
    with destination.open("w", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=CSV_FIELDS)  # Fixed shared schema.
        writer.writeheader()  # Always write headers, even when no courses survive.
        for course in courses:
            record = dict(course)  # Avoid replacing in-memory lists with JSON strings.
            for field in ("meetings", "metadata"):
                record[field] = json.dumps(record[field], ensure_ascii=False, allow_nan=False)
            record["remote"] = json.dumps(record["remote"])  # Explicit true/false/null text.
            writer.writerow(record)  # csv handles commas, quotes, and line breaks.
    report = {"summary": summary, "issues": issues}  # Save the compact audit separately.
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    return {**report, "courses": courses}  # Caller can directly use the cleaned records.


def load_courses_csv(path) -> list[dict]:
    """Reload CSV produced by this module, restoring structured Python values."""
    courses = []
    with Path(path).open(encoding="utf-8-sig", newline="") as stream:
        reader = csv.DictReader(stream)  # Column order does not affect field lookup.
        if len(reader.fieldnames or []) != len(CSV_FIELDS) or set(reader.fieldnames or []) != set(CSV_FIELDS):
            raise ValueError("CSV schema mismatch/duplicate header; regenerate with preprocess_excel()")
        for line, record in enumerate(reader, start=2):
            try:
                if None in record or any(value is None for value in record.values()):
                    raise ValueError("CSV row has extra or missing cells")
                metadata = json.loads(record["metadata"])  # Recover original Excel fields.
                if not isinstance(metadata, dict):
                    raise ValueError("metadata must be an object")
                if record["remote"] not in {"true", "false", "null"}:
                    raise ValueError("remote must be true, false, or null")
                record["remote"] = json.loads(record["remote"])  # Restore bool or None.
                course = _course_from_row(record, metadata)  # Recheck required fields.
                if any(record[key] != course[key] for key in ("course_id", "section", "time_text")):
                    raise ValueError("Stored IDs/times disagree with original lecture data")
                if json.loads(record["meetings"]) != course["meetings"]:
                    raise ValueError("Stored meetings disagree with original class times")
            except (ValueError, TypeError, KeyError) as error:
                raise ValueError(f"Invalid cleaned CSV record {line}: {error}") from error
            courses.append(course)
    if len({course["lecture_id"] for course in courses}) != len(courses):
        raise ValueError("Duplicate lecture IDs in cleaned CSV")
    return courses


def _checked_ids(values, label: str, known_ids: set) -> list[str]:
    """Validate exact section IDs BEFORE looking them up; remove repeat selections."""
    if not isinstance(values, (list, tuple)):
        raise ValueError(f"{label} must be a list of lecture IDs, not a single string")
    result = []
    for value in values:
        if not isinstance(value, str) or not LECTURE_ID_PATTERN.fullmatch(value):
            raise ValueError(f"Invalid {label} lecture ID: {value!r}")
        if value not in known_ids:
            raise ValueError(f"Unknown {label} lecture ID: {value!r}")
        if value not in result:  # Preserve input order without duplicate selections.
            result.append(value)
    return result


def prepare_algorithm_input(courses: list[dict], selected_ids, recommended_ids=(), *,
                            friday_off=False, excluded_days=(), min_credits=0,
                            max_credits=21, interests="") -> dict:
    """Merge basket/recommendations, filter forbidden days, and prepare a payload.

    This is FIRST-PASS filtering, not a schedule generator. The total minimum
    credit condition belongs to combinations, NEVER individual lectures.
    Pass only AI recommendations the user opted into as recommended_ids.
    Selecting a lecture here means 'candidate', not 'must be in every schedule'.
    """
    minimum = _number(min_credits, "min_credits")
    maximum = _number(max_credits, "max_credits")
    if minimum > maximum:
        raise ValueError("min_credits must not exceed max_credits")
    if type(friday_off) is not bool:
        raise ValueError("friday_off must be a boolean, not text")
    if not isinstance(excluded_days, (list, tuple, set)):
        raise ValueError("excluded_days must contain integer day indexes")
    if any(type(day) is not int or day not in range(7) for day in excluded_days):
        raise ValueError("excluded_days must contain integers from 0 (월) to 6 (일)")
    if not isinstance(interests, str):
        raise ValueError("interests must be a string")
    days = set(excluded_days) | ({4} if friday_off else set())
    known_ids = {course["lecture_id"] for course in courses}
    if len(known_ids) != len(courses):
        raise ValueError("Catalog contains duplicate lecture IDs")
    selected = _checked_ids(selected_ids, "selected", known_ids)
    recommended = _checked_ids(recommended_ids, "recommended", known_ids)
    requested = set(selected) | set(recommended)  # Union, not duplicate concatenation.
    candidates, excluded, warnings = [], [], []
    for course in courses:  # Preserve the CSV/catalog order for stable results.
        if course["lecture_id"] not in requested:
            continue
        reason = None
        if any(meeting["day"] in days for meeting in course["meetings"]):
            reason = "Class meets on an excluded day"
        elif _number(course["credits"], "credits") > maximum:
            reason = "This lecture alone exceeds max_credits"
        if reason is not None:
            excluded.append({"lecture_id": course["lecture_id"], "reason": reason})
            continue
        # Copy before adding a flag so we never modify the original catalog.
        candidates.append({**course, "is_recommended": course["lecture_id"] in recommended})
    surviving_ids = {course["lecture_id"] for course in candidates}
    if not candidates:
        warnings.append("No candidates remain; choose lectures or relax excluded days/credits.")
    # At most ONE section of each course can be chosen, so sum subject-wise maxima.
    per_subject = {}
    for course in candidates:
        credit = _number(course["credits"], "credits")
        per_subject[course["course_id"]] = max(per_subject.get(course["course_id"], Decimal(0)), credit)
    if sum(per_subject.values(), Decimal(0)) < minimum:
        warnings.append("Even ignoring time conflicts, candidates cannot reach min_credits.")
    return {
        "candidates": candidates,  # Forward this list to the algorithm teammate.
        "constraints": {
            "min_credits": float(minimum), "max_credits": float(maximum),
            "excluded_days": sorted(days), "friday_off": 4 in days,
        },
        "recommended_ids": [value for value in recommended if value in surviving_ids],
        "interests": interests.strip(),  # Keep keywords available for the AI module.
        "excluded_courses": excluded,  # Explain why chosen candidates disappeared.
        "warnings": warnings,  # These are diagnostics, not proof of feasibility.
    }


def format_algorithm_results(combinations: list[list[str]], payload: dict) -> dict:
    """Turn a teammate's list of ID combinations into JSON-ready frontend data.

    The teammate generates the combinations. This boundary check only verifies
    each returned combination; it does not search for or generate schedules.
    Raise ValueError on invalid output instead of displaying an unsafe timetable.
    """
    if not isinstance(combinations, list):
        raise ValueError("Algorithm must return a list of lists of lecture IDs")
    catalog = {course["lecture_id"]: course for course in payload["candidates"]}
    constraints = payload["constraints"]  # Use the exact conditions sent to the algorithm.
    minimum = _number(constraints["min_credits"], "min_credits")
    maximum = _number(constraints["max_credits"], "max_credits")
    recommended = set(payload["recommended_ids"])
    schedules, seen = [], set()  # Prevent duplicate schedules in different ID orders.
    for combination in combinations:
        if not isinstance(combination, list):
            raise ValueError("Each returned schedule must be a list of lecture IDs")
        ids = _checked_ids(combination, "algorithm result", set(catalog))
        if len(ids) != len(combination):
            raise ValueError("Algorithm repeated a lecture inside one schedule")
        chosen = [catalog[lecture_id] for lecture_id in ids]
        if len({course["course_id"] for course in chosen}) != len(chosen):
            raise ValueError("Algorithm selected two sections of the same subject")
        occupied = set()  # Compare exact (day, half-period) pairs, not whole periods.
        for course in chosen:
            for meeting in course["meetings"]:
                if meeting["day"] in constraints["excluded_days"]:
                    raise ValueError("Algorithm returned a lecture on an excluded day")
                slots = {(meeting["day"], slot) for slot in meeting["slots"]}
                if occupied & slots:
                    raise ValueError("Algorithm returned overlapping class times")
                occupied.update(slots)
        total = sum((_number(course["credits"], "credits") for course in chosen), Decimal(0))
        if not minimum <= total <= maximum:
            raise ValueError("Algorithm returned a schedule outside the credit bounds")
        key = tuple(sorted(ids))  # Treat [A, B] and [B, A] as the same schedule.
        if key in seen:
            continue
        seen.add(key)
        schedules.append({
            "courses": deepcopy(chosen), "total_credits": float(total),
            "recommended_count": len(set(ids) & recommended),
        })
    # Stable sorting keeps the teammate's order when recommendation counts tie.
    schedules.sort(key=lambda schedule: schedule["recommended_count"], reverse=True)
    for index, schedule in enumerate(schedules, start=1):
        schedule["id"] = index  # Frontend-friendly numbering after sorting.
    return {"schedules": schedules, "count": len(schedules), "warnings": list(payload["warnings"])}


def run_scheduler(payload: dict, algorithm) -> dict:
    """Call the real teammate function: algorithm(payload) -> list[list[str]]."""
    combinations = algorithm(deepcopy(payload))  # Callback may mutate its own copy.
    return format_algorithm_results(combinations, payload)  # Validate and serialize values.


def main(argv=None) -> int:
    """Parse command-line arguments; imported modules do not run this automatically."""
    parser = argparse.ArgumentParser(description="Clean university lectures and prepare scheduler input.")
    commands = parser.add_subparsers(dest="command", required=True)  # Pick one operation.
    clean = commands.add_parser("clean", help="Convert school .xlsx into cleaned .csv")
    clean.add_argument("input", type=Path, help="School .xlsx workbook")
    clean.add_argument("-o", "--output", type=Path, required=True, help="Destination .csv")
    clean.add_argument("--sheet", default=None, help="Sheet name; default is first sheet")
    clean.add_argument("--header-row", type=int, default=1, help="Excel header row (1-based)")
    prepare = commands.add_parser("prepare", help="Merge/filter candidates from request JSON")
    prepare.add_argument("csv", type=Path, help="CSV created by the clean command")
    prepare.add_argument("--request", type=Path, required=True, help="User selections/conditions JSON")
    prepare.add_argument("-o", "--output", type=Path, required=True, help="Algorithm payload .json")
    args = parser.parse_args(argv)
    try:
        if args.command == "clean":
            report = preprocess_excel(args.input, args.output, sheet=args.sheet, header_row=args.header_row)
            print(json.dumps(report["summary"], ensure_ascii=True))  # Works in older Windows terminals.
            print(f"CSV: {args.output}; audit: {args.output.with_suffix('.issues.json')}")
        else:
            if args.output.suffix.lower() != ".json":
                raise ValueError("Prepared output must have a .json extension")
            if args.output.resolve() in {args.csv.resolve(), args.request.resolve()}:
                raise ValueError("Output must not overwrite CSV or request JSON")
            request = json.loads(args.request.read_text(encoding="utf-8-sig"))
            if not isinstance(request, dict):
                raise ValueError("Request JSON must be an object")
            courses = load_courses_csv(args.csv)
            payload = prepare_algorithm_input(courses, **request)  # Same API used by the frontend.
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False), encoding="utf-8")
            print(f"Candidates: {len(payload['candidates'])}; excluded: {len(payload['excluded_courses'])}")
            for warning in payload["warnings"]:
                print(f"WARNING: {warning}")  # Empty results are explained, not hidden.
            print(f"Algorithm input: {args.output}")
    except (OSError, ValueError, TypeError, BadZipFile, InvalidFileException) as error:
        parser.error(str(error))  # Print actionable error text and exit with status 2.
    return 0  # Row-level clean issues are in the audit; file-level failures exit 2.


if __name__ == "__main__":  # Only execute the CLI when this file is run directly.
    raise SystemExit(main())  # Return the command's status to the VS Code terminal.
