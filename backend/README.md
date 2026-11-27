here is the format used for the "algorithm_input.json" file. the backend.py file will output this json file after it is done running. the algorithm file will need to read this and make the combinations.


FieldTypeExampleRules & Usagelecture_idstring"CLTR0195-001"Primary unique key ([A-Za-z][A-Za-z0-9]*-\d+). Use this for checkboxes, basket state, and algorithm output.course_idstring"CLTR0195"Subject code before -. Two lectures with the same course_id cannot appear in the same schedule.sectionstring"001"Section code after -. Kept as a string to preserve leading zeros.namestring"글쓰기"Course title for UI display.creditsnumber3.0Non-negative float.professorstring"홍길동"Defaults to "미정" if blank in the school spreadsheet.time_textstring"월 1A,1B\n수 2B"Normalized display string, one line per day.raw_timestring"월 1A,1B\n수 2B"Original unmodified time string from Excel.meetingsarray[{"day": 0, "slots": [0, 1]}]Structured schedule used for time-conflict checks and timetable grid rendering.roomstring"인문관 204"Classroom ("" if blank).campusstring"대구"Campus info ("" if blank).departmentstring"교양교육원"Offering department ("" if blank).notesstring"타과제한"Restrictions/remarks ("" if blank; not auto-enforced).remoteboolean | nullnulltrue (remote), false (in-person), or null (unspecified). Never treat null as false.metadataobject{"강좌번호": "CLTR0195-001", ...}All original Excel columns preserved as string -> string.is_recommendedbooleanfalseAdded only after filtering (present in payload.candidates and final schedules, absent in the raw catalog).   Example JSON lecture object (inside payload.candidates and final schedules):JSON{
  "lecture_id": "CLTR0195-001",
  "course_id": "CLTR0195",
  "section": "001",
  "name": "글쓰기",
  "credits": 3.0,
  "professor": "홍길동",
  "time_text": "월 1A,1B\n수 2B",
  "raw_time": "월 1A,1B\n수 2B",
  "meetings": [
    { "day": 0, "slots": [0, 1] },
    { "day": 2, "slots": [3] }
  ],
  "room": "인문관 204",
  "campus": "대구",
  "department": "교양교육원",
  "notes": "",
  "remote": false,
  "metadata": {
    "강좌번호": "CLTR0195-001",
    "교과목명": "글쓰기"
  },
  "is_recommended": false
}
Core encoding conventions shared by both teammates:Day indexes (day): 0=월, 1=화, 2=수, 3=목, 4=금, 5=토, 6=일.Half-period indexes (slots): Zero-based half-periods—1A=0, 1B=1, 2A=2, 2B=3, calculated as (period - 1) * 2 + (1 if B else 0). These are not clock times.Remote classes still occupy time: If remote is true, its meetings slots still count toward time conflicts.Reading cleaned_courses.csv directly: Saved as UTF-8 with BOM (utf-8-sig) with the 15 base columns; meetings, metadata, and remote are JSON-encoded strings (remote is strictly "true", "false", or "null").   
