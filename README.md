# 자동 시간표 생성기 - 프론트엔드 (3차 수정본)

## 폴더 위치
이 `frontend` 폴더를 저장소의 `backend` 폴더 옆에 둡니다.

```
(저장소)/
├─ backend/
│   ├─ backend.py
│   ├─ 기초창의공학설계-1.py        (Gemini 추천)
│   ├─ timetablecom2.py             (조합 알고리즘)
│   ├─ xls_reader.py
│   └─ (강의 엑셀 파일 .xlsx 또는 .xls)
└─ frontend/
    ├─ app.py
    ├─ backend_adapter.py
    ├─ timetable_view.py
    ├─ requirements.txt
    └─ .streamlit/config.toml
```

## 실행 방법
CMD창에서 다음을 실행하거나,
```bash
cd frontend
pip install -r requirements.txt
streamlit run app.py
```
start.bat 을 더블 클릭하면 실행됩니다.
브라우저가 자동으로 열립니다. 열리지 않으면 http://localhost:8501 에 접속하십시오.

## AI 추천 (Gemini)
API 키는 환경변수 `GEMINI_API_KEY`로 설정합니다. 코드에 키를 적지 않습니다.

```powershell
# Windows PowerShell (같은 창에서 streamlit run 실행)
$env:GEMINI_API_KEY="발급받은_키"
```
API키를 발급받는 방법은 다음과 같습니다:
https://manual.themango.co.kr/gemini_api

호출에 실패하면 추천 탭에 오류 내용이 표시됩니다. (대체 검색 기능은 없습니다)

## 파일 역할
| 파일 | 역할 |
|---|---|
| `app.py` | 화면 전체 |
| `backend_adapter.py` | 백엔드 함수 호출과 데이터 형식 변환 (백엔드 키 이름이 바뀌면 `_to_front()`만 수정) |
| `timetable_view.py` | 시간표 그리드(반 교시 단위)와 PNG/PDF 저장 |
| `.streamlit/config.toml` | 색상 테마 |

## 조합 알고리즘
`backend/timetablecom2.py`의 `make_combinations(payload)`를 사용합니다.
프론트엔드에는 조합 알고리즘이 없습니다. 이 함수가 없으면 시간표 생성 시 오류 안내가 표시됩니다.
파일 이름이 바뀌면 `backend_adapter.py`의 `ALGORITHM_MODULE`, `RECOMMENDER_FILE`만 고칩니다.

## 참고
- 엑셀 파일은 `backend` 폴더에 있는 `.xls` 또는 `.xlsx`를 자동으로 찾습니다. 제목 줄 위치도 자동으로 인식합니다.
- 백엔드 폴더가 다른 곳에 있으면 환경변수 `BACKEND_DIR`로 경로를 지정합니다.
