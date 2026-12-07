# 자동 시간표 생성기 - 프론트엔드 (2차 수정본)

## 폴더 위치
이 `frontend` 폴더를 저장소의 `backend` 폴더 옆에 둡니다.

```
(저장소)/
├─ backend/
│   ├─ backend.py
│   ├─ 기초창의공학설계.py          (Gemini 추천)
│   ├─ timetablecom1.py             (조합 알고리즘)
│   ├─ xls_reader.py
│   └─ (강의 엑셀 파일 .xlsx 또는 .xls)
└─ frontend/
    ├─ app.py
    ├─ backend_adapter.py
    ├─ temp_algorithm.py
    ├─ timetable_view.py
    ├─ requirements.txt
    └─ .streamlit/config.toml
```

## 실행 방법
```bash
cd frontend
pip install -r requirements.txt
streamlit run app.py
```
브라우저가 자동으로 열립니다. 열리지 않으면 http://localhost:8501 에 접속하십시오.

## AI 추천 (Gemini)
API 키는 백엔드의 Gemini 파일(`기초창의공학설계.py`)에 적힌 설정을 그대로 사용합니다.
환경변수 `GEMINI_API_KEY`가 설정되어 있으면 그 값을 우선 사용합니다.
호출에 실패하면 단순 키워드 검색으로 대신 동작합니다.

## 파일 역할
| 파일 | 역할 |
|---|---|
| `app.py` | 화면 전체 |
| `backend_adapter.py` | 백엔드 함수 호출과 데이터 형식 변환 (백엔드 키 이름이 바뀌면 `_to_front()`만 수정) |
| `temp_algorithm.py` | 임시 조합 알고리즘 (실제 알고리즘이 완성되면 교체) |
| `timetable_view.py` | 시간표 그리드(반 교시 단위)와 PNG/PDF 저장 |
| `.streamlit/config.toml` | 색상 테마 |

## 조합 알고리즘
`backend/timetablecom1.py`의 `make_combinations()`를 사용합니다.
이 파일이 없으면 `temp_algorithm.py`(임시 알고리즘)를 대신 사용합니다.

## 참고
- 엑셀 파일은 `backend` 폴더에 있는 `.xls` 또는 `.xlsx`를 자동으로 찾습니다. 제목 줄 위치도 자동으로 인식합니다.
- 백엔드 폴더가 다른 곳에 있으면 환경변수 `BACKEND_DIR`로 경로를 지정합니다.
