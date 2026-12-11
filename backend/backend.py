"""University schedule backend: cleaning, first-pass filtering, and handoff.

This file does NOT implement Gemini or the schedule-combination algorithm.
No third-party packages are required. Only the Python standard library is used.
The table readers support binary XLS and ZIP/XML XLSX, not every Excel feature.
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
from zipfile import BadZipFile, ZipFile  # Read .xlsx ZIP archives without installation.
from xml.etree import ElementTree as ET  # Parse workbook XML using built-in Python.
import posixpath  # ZIP member names always use forward slashes, even on Windows.
from urllib.parse import unquote, urlsplit  # Resolve internal workbook relationships.
import sys  # Locate this project's sibling module even under isolated Python (-I).

# xls_reader.py is OUR local source file, not a package to install or download.
sys.path.insert(0, str(Path(__file__).resolve().parent))
from xls_reader import OLE_SIGNATURE, read_xls_rows, resolve_excel_sources

# The agreed university workbook is the default input, beside these Python files.
BASE_DIR = Path(__file__).resolve().parent
SOURCE_FILENAME = "2026학년도 겨울계절수업 및 디딤돌수업 개설강좌 수업시간표_수정.xls"
DEFAULT_INPUT = BASE_DIR  # A folder: every .xls/.xlsx inside is loaded. Pass files to pick some.
DEFAULT_CSV = BASE_DIR / "cleaned_courses.csv"
DEFAULT_REQUEST = BASE_DIR / "basket_request.json"
DEFAULT_ALGO_INPUT = BASE_DIR / "algorithm_input.json"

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
    if text in {"y", "yes", "true", "1", "1.0", "예"}:
        return True
    if text in {"n", "no", "false", "0", "0.0", "아니오"}:
        return False
    raise ValueError(f"Unknown remote flag: {value!r}; update _remote_flag() if needed")


def _truthy_flag(value) -> bool:
    """Return True for positive Y/True/1 indicators in optional Excel columns."""
    return _text(value).lower() in {"y", "yes", "true", "1", "1.0", "예"}

def _build_notes(raw_notes: str, remote: bool | None, metadata: dict) -> str:
    """Combine 비고 with key course attributes (remote, language, grade, etc.)."""
    parts = []
    if remote is True:
        parts.append("원격수업")
    language = _text(metadata.get("강의언어") or metadata.get("language"))
    if language:
        parts.append(f"강의언어: {language}")
    grade = _text(metadata.get("학년") or metadata.get("grade"))
    if grade and grade != "*":
        grade_clean = grade[:-2] if grade.endswith(".0") else grade
        parts.append(f"대상학년: {grade_clean}학년")
    major_section = _text(metadata.get("개설전공및분반"))
    if major_section:
        parts.append(f"전공/분반: {major_section}")
    if _truthy_flag(metadata.get("팀티칭여부")):
        parts.append("팀티칭")
    if _truthy_flag(metadata.get("해외우수교수초빙강의")):
        parts.append("해외우수교수초빙강의")
    original = _text(raw_notes)
    if original:
        parts.append(original)
    return " | ".join(dict.fromkeys(parts))  # Deduplicate while preserving order.


def _course_from_row(row: dict, metadata: dict, *, enrich_notes: bool = True) -> dict:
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
    remote = _remote_flag(row.get("remote"))  # True/False, or None if unspecified.
    notes = _build_notes(row.get("notes"), remote, metadata) if enrich_notes else _text(row.get("notes"))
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
        "notes": notes,  # Enriched remarks: remote, language, classification, restrictions.
        "remote": remote,  # True/False, or None if unspecified.
        "metadata": metadata,  # Preserve ALL source columns, including unknown ones.
    }


# Resource guards for this small table reader, not limits of the XLSX format.
MAX_XML_BYTES = 64 * 1024 * 1024  # Maximum uncompressed bytes for any parsed XML part.
MAX_ARCHIVE_BYTES = 256 * 1024 * 1024  # Maximum total uncompressed workbook contents.
MAX_CELLS = 1_000_000  # Maximum selected-sheet cells; avoid huge in-memory tables.


def _xml_part(archive: ZipFile, name: str):
    """Read one XML member of the workbook; never extract ZIP files to disk."""
    try:
        info = archive.getinfo(name)
        if info.file_size > MAX_XML_BYTES:
            raise ValueError(f"XLSX XML part exceeds MAX_XML_BYTES: {name}")
        content = archive.read(info)
    except KeyError as error:
        raise ValueError(f"Missing XLSX component: {name}") from error
    # XLSX parts do not need DTDs or entities. Removing NUL bytes also detects
    # declarations in UTF-16/32 XML without relying on a third-party XML parser.
    declarations = content.replace(b"\x00", b"").upper()
    if b"<!DOCTYPE" in declarations or b"<!ENTITY" in declarations:
        raise ValueError("DTD/entity declarations are not supported in XLSX XML")
    return ET.fromstring(content)  # ElementTree is included with Python.


def _part_path(base: str, target: str) -> str:
    """Resolve only internal ZIP links; do not follow network or filesystem URLs."""
    parsed = urlsplit(target)
    decoded = unquote(parsed.path)
    if parsed.scheme or parsed.netloc or parsed.query or parsed.fragment or "\\" in decoded:
        raise ValueError(f"Unsupported XLSX relationship target: {target!r}")
    result = posixpath.normpath(decoded.lstrip("/") if decoded.startswith("/") else posixpath.join(posixpath.dirname(base), decoded))
    if result in {"", ".", ".."} or result.startswith("../"):
        raise ValueError(f"Relationship escapes workbook archive: {target!r}")
    return result


def _relationships(archive: ZipFile, part: str) -> dict:
    """Read relationships so worksheet filenames are not assumed to be sheet1.xml."""
    name = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels") if part else "_rels/.rels"
    root = _xml_part(archive, name)
    result = {}
    for element in root.findall("{*}Relationship"):
        relation = element.attrib
        if not all(relation.get(key) for key in ("Id", "Type", "Target")) or relation["Id"] in result:
            raise ValueError("Missing/duplicate XLSX relationship fields")
        if relation.get("TargetMode", "Internal") != "Internal":
            raise ValueError("External XLSX relationships are not supported")
        result[relation["Id"]] = relation
    return result


def _xlsx_text(element) -> str:
    """Read plain or rich text; ignore pronunciation/phonetic annotations."""
    if element is None:
        return ""
    parts = []
    for child in element:
        if child.tag.rsplit("}", 1)[-1] == "t":
            parts.append(child.text or "")
        elif child.tag.rsplit("}", 1)[-1] == "r":
            parts.extend(item.text or "" for item in child.findall("{*}t"))
    text = "".join(parts)  # Preserve Korean, spaces, and line breaks in actual text.
    # Excel may encode carriage returns as _x000D_. Decode ONCE so escaped
    # literal patterns such as _x005F_x0041_ do not accidentally become 'A'.
    text = re.sub(r"_x([0-9A-Fa-f]{4})_", lambda match: chr(int(match.group(1), 16)), text)
    return text.encode("utf-16-le", errors="surrogatepass").decode("utf-16-le")


def _xlsx_value(cell, strings: list[str]):
    """Decode one Excel cell and indicate spreadsheet errors/missing formula caches."""
    kind = cell.get("t", "n")
    value = cell.find("{*}v")
    cached = value.text if value is not None else None
    if cell.find("{*}f") is not None and cached is None:
        return None, True  # Python does not calculate Excel formulas.
    if kind == "inlineStr":
        return _xlsx_text(cell.find("{*}is")), False
    if kind == "s":
        if cached is None or not re.fullmatch(r"[0-9]+", cached) or int(cached) >= len(strings):
            raise ValueError(f"Invalid shared-string index in cell {cell.get('r')}")
        return strings[int(cached)], False
    if kind == "b":
        if cached not in {"0", "1"}:
            raise ValueError(f"Invalid boolean cell: {cell.get('r')}")
        return cached == "1", False
    if kind == "e":
        return cached or "Excel error", True
    if kind not in {"n", "str", "d"}:
        raise ValueError(f"Unsupported XLSX cell type {kind!r}")
    return cached, False  # Numeric text is validated by _number() when used as credits.


def read_xlsx_rows(path, *, sheet=None) -> list[tuple]:
    """Read sparse rows as (Excel row number, {column index: value}, errors).

    XLSX is a ZIP containing XML. Read the workbook's links, optional shared
    strings, then the selected worksheet. Styles, drawings, and macros are not run.
    Column indexes are zero-based; Excel row numbers remain one-based for auditing.
    """
    with ZipFile(path) as archive:
        members = archive.infolist()
        if sum(member.file_size for member in members) > MAX_ARCHIVE_BYTES:
            raise ValueError("Workbook exceeds MAX_ARCHIVE_BYTES (uncompressed)")
        if len({member.filename for member in members}) != len(members):
            raise ValueError("Duplicate ZIP member names in XLSX workbook")
        package_rels = _relationships(archive, "")
        office = next((rel for rel in package_rels.values() if rel.get("Type", "").endswith("/officeDocument")), None)
        if office is None:
            raise ValueError("Not a supported XLSX workbook: missing workbook relationship")
        workbook_name = _part_path("", office["Target"])
        workbook = _xml_part(archive, workbook_name)
        relations = _relationships(archive, workbook_name)
        choices = {}
        for item in workbook.findall("{*}sheets/{*}sheet"):
            relationship_id = next((value for key, value in item.attrib.items() if key.endswith("}id")), None)
            relation = relations.get(relationship_id, {})
            if relation.get("Type", "").endswith("/worksheet"):
                choices[item.get("name")] = relation
        if not choices or (sheet is not None and sheet not in choices):
            raise ValueError(f"Unknown/unsupported sheet {sheet!r}; choose from {list(choices)}")
        selected = choices[next(iter(choices)) if sheet is None else sheet]
        string_rel = next((rel for rel in relations.values() if rel.get("Type", "").endswith("/sharedStrings")), None)
        strings = []
        if string_rel:
            string_table = _xml_part(archive, _part_path(workbook_name, string_rel["Target"]))
            strings = [_xlsx_text(item) for item in string_table.findall("{*}si")]
        worksheet = _xml_part(archive, _part_path(workbook_name, selected["Target"]))
        rows, previous_row, cell_count = [], 0, 0
        for element in worksheet.findall("{*}sheetData/{*}row"):
            row_number = int(element.get("r", previous_row + 1))
            if not previous_row < row_number <= 1048576:  # Excel's worksheet row limit.
                raise ValueError("Duplicate, out-of-order, or invalid XLSX row number")
            values, errors, next_column = {}, [], 0
            for cell in element.findall("{*}c"):
                cell_count += 1
                if cell_count > MAX_CELLS:
                    raise ValueError("Selected sheet exceeds MAX_CELLS")
                reference = cell.get("r")
                if reference:
                    match = re.fullmatch(r"([A-Z]+)([1-9][0-9]*)", reference)
                    if match is None or int(match.group(2)) != row_number:
                        raise ValueError(f"Invalid cell coordinate: {reference}")
                    column = 0
                    for letter in match.group(1):
                        column = column * 26 + ord(letter) - ord("A") + 1
                    column -= 1  # Excel's A=1 becomes Python's index 0.
                else:
                    column = next_column  # Some writers omit explicit cell references.
                if not 0 <= column < 16384 or column in values:  # XFD is Excel's last column.
                    raise ValueError(f"Duplicate or out-of-range XLSX cell: {reference}")
                value, is_error = _xlsx_value(cell, strings)
                values[column] = value
                if is_error:
                    errors.append(reference or f"row {row_number}, column {column + 1}")
                next_column = column + 1
            rows.append((row_number, values, errors))
            previous_row = row_number
        return rows


def read_excel_rows(path, *, sheet=None):
    """Dispatch by file signature: binary XLS and ZIP/XML XLSX need different readers."""
    with Path(path).open("rb") as stream:
        signature = stream.read(8)
    if signature == OLE_SIGNATURE:
        return read_xls_rows(path, sheet=sheet)
    if signature.startswith(b"PK\x03\x04"):
        return read_xlsx_rows(path, sheet=sheet)
    raise ValueError("Expected a normal binary .xls or ZIP/XML .xlsx workbook")


def _clean_workbook(source: Path, sheet=None, header_row=None) -> tuple:
    """Clean ONE workbook; return (courses, issues, summary). Nothing is written to disk.

    header_row is Excel's ONE-based header row; None detects it within the first 50 rows.
    Invalid rows are reported, not silently accepted; cancelled rows are excluded.
    Duplicate lecture IDs INSIDE this workbook are ALL rejected (choosing one is a guess).
    """
    table = read_excel_rows(source, sheet=sheet)  # Binary XLS or ZIP/XML XLSX.
    if header_row is None:
        candidates = []
        for number, cells, errors in table:
            if number > 50:
                break
            fields = {HEADER_ALIASES.get(re.sub(r"\s+", "", _text(value))) for value in cells.values()}
            if not errors and REQUIRED_COLUMNS <= fields:
                candidates.append(number)
        if len(candidates) != 1:
            raise ValueError("Cannot find one unambiguous header in the first 50 rows; set --header-row explicitly")
        header_row = candidates[0]
    header_values, header_errors = next(((values, errors) for number, values, errors in table if number == header_row), ({}, []))
    if header_errors:
        raise ValueError("Excel error in column headings; repair the workbook first")
    width = max(header_values, default=-1) + 1  # Sparse column indexes are zero-based.
    normalized = [re.sub(r"\s+", "", _text(header_values.get(index))) for index in range(width)]
    named_headers = [name for name in normalized if name]
    if len(named_headers) != len(set(named_headers)):
        raise ValueError("Duplicate normalized Excel column names")
    mapped = [HEADER_ALIASES.get(name) for name in normalized]
    known = [name for name in mapped if name is not None]
    if len(known) != len(set(known)):
        raise ValueError("Multiple Excel columns map to the same standard field")
    missing = REQUIRED_COLUMNS - set(known)
    if missing:
        raise ValueError(f"Missing required Excel columns: {', '.join(sorted(missing))}")
    rows = []
    for row_number, cells, errors in table:
        if row_number <= header_row or not any(_text(value) for value in cells.values()):
            continue
        row = {key: cells.get(index) for index, key in enumerate(mapped) if key}
        row["_excel_errors"] = errors  # Preserve error cells and formulas without cached values.
        metadata = {key: _text(cells.get(index)) for index, key in enumerate(normalized) if key}
        rows.append((row_number, row, metadata))

    counts = Counter(_text(row.get("lecture_id")) for _, row, _ in rows)
    courses, issues = [], []  # Accepted records and human-readable audit entries.
    summary = {"input_rows": len(rows), "accepted": 0, "rejected": 0, "excluded": 0}
    for row_number, row, metadata in rows:
        lecture_id = _text(row.get("lecture_id"))
        issue = {"file": source.name, "row": row_number, "lecture_id": lecture_id}  # Shared audit details.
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
        course["metadata"] = {**course["metadata"], "_source_file": source.name}  # Remember origin.
        courses.append(course)  # Keep all sections; do not merge by course name.
    summary["accepted"] = len(courses)
    return courses, issues, summary


def preprocess_excel(input_path, output_path, *, sheet=None, header_row=None) -> dict:
    """Read one OR MANY XLS/XLSX workbooks, clean lectures, save one CSV, return an audit report.

    input_path may be a single workbook, a folder (searched recursively for
    .xls/.xlsx), or a list of files/folders. Every workbook is cleaned on its own
    (header row detected per file), then the results are concatenated in order.

    A lecture ID that already came from an EARLIER workbook is skipped in later ones
    and reported as a warning ("first file wins"), because lecture IDs repeat from
    term to term. Only combine workbooks of the SAME term to avoid losing lectures.
    sheet/header_row apply to every workbook. A workbook that cannot be read raises
    an error that names the file, so no catalog is published incomplete.
    """
    sources = resolve_excel_sources(input_path)
    destination = Path(output_path)  # Accept str or Path.
    report_path = destination.with_suffix(".issues.json")  # Companion audit file.
    if destination.suffix.lower() != ".csv":
        raise ValueError("Output must have a .csv extension")
    if {source.resolve() for source in sources} & {destination.resolve(), report_path.resolve()}:
        raise ValueError("Output must not overwrite the source workbook")
    if header_row is not None and (type(header_row) is not int or header_row < 1):
        raise ValueError("header_row must be None (automatic) or a positive integer")
    courses, issues, files = [], [], []
    summary = {"input_rows": 0, "accepted": 0, "rejected": 0, "excluded": 0}
    first_file = {}  # lecture_id -> name of the workbook that supplied it.
    for source in sources:
        try:
            found, found_issues, file_summary = _clean_workbook(source, sheet, header_row)
        except (OSError, ValueError, BadZipFile, ET.ParseError) as error:
            raise ValueError(f"{source.name}: {error}") from error
        kept = []
        for course in found:
            owner = first_file.get(course["lecture_id"])
            if owner is not None:
                found_issues.append({"file": source.name, "row": None, "lecture_id": course["lecture_id"],
                                     "severity": "warning",
                                     "reason": f"Already loaded from {owner}; skipped in this file"})
                file_summary["accepted"] -= 1
                file_summary["skipped_duplicate"] = file_summary.get("skipped_duplicate", 0) + 1
                continue
            first_file[course["lecture_id"]] = source.name
            kept.append(course)
        courses.extend(kept)
        issues.extend(found_issues)
        files.append({"file": source.name, **file_summary})
        for key in summary:
            summary[key] += file_summary[key]
    summary["files"] = len(sources)
    summary["skipped_duplicate"] = sum(f.get("skipped_duplicate", 0) for f in files)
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
    report = {"summary": summary, "files": files, "issues": issues}  # Save the compact audit separately.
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
                course = _course_from_row(record, metadata, enrich_notes=False)  # Keep saved notes.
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
    clean = commands.add_parser("clean", help="Clean one or more .xls/.xlsx workbooks (files and/or folders)")
    clean.add_argument("input", nargs="*", type=Path, default=[DEFAULT_INPUT], help="Workbook files and/or folders; defaults to every workbook beside backend.py")
    clean.add_argument("-o", "--output", type=Path, default=DEFAULT_CSV, help="Destination .csv (default: cleaned_courses.csv)")
    clean.add_argument("--sheet", default=None, help="Sheet name; default is first sheet")
    clean.add_argument("--header-row", type=int, default=None, help="Excel header row (1-based); automatically detected if omitted")
    prepare = commands.add_parser("prepare", help="Merge/filter candidates from request JSON")
    prepare.add_argument("csv", type=Path, default=DEFAULT_CSV, help="CSV created by the clean command")
    prepare.add_argument("--request", type=Path, default=DEFAULT_REQUEST, required=True, help="User selections/conditions JSON")
    prepare.add_argument("-o", "--output", type=Path, default=DEFAULT_ALGO_INPUT, required=True, help="Algorithm payload .json")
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
    except (OSError, ValueError, TypeError, BadZipFile, ET.ParseError) as error:
        parser.error(str(error))  # Print actionable error text and exit with status 2.
    return 0  # Row-level clean issues are in the audit; file-level failures exit 2.


if __name__ == "__main__":  # Only execute the CLI when this file is run directly.
    raise SystemExit(main())  # Return the command's status to the VS Code terminal.
