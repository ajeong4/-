# 자동 시간표 생성기 - 프론트엔드 (2차 수정본)

## 폴더 위치
이 `frontend` 폴더를 저장소의 `backend` 폴더 옆에 둡니다.

```
(저장소)/
├─ backend/
│   ├─ backend.py
│   ├─ 기초창의공학설계.py          (Gemini 추천)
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
API 키는 코드에 쓰지 않고 환경변수로 설정합니다. 키가 없으면 단순 키워드 검색으로 대신 동작합니다.

```powershell
# Windows PowerShell (같은 창에서 streamlit run 실행)
$env:GEMINI_API_KEY="발급받은_키"
```
```bash
# macOS / Linux
export GEMINI_API_KEY="발급받은_키"
```

## 파일 역할
| 파일 | 역할 |
|---|---|
| `app.py` | 화면 전체 |
| `backend_adapter.py` | 백엔드 함수 호출과 데이터 형식 변환 (백엔드 키 이름이 바뀌면 `_to_front()`만 수정) |
| `temp_algorithm.py` | 임시 조합 알고리즘 (실제 알고리즘이 완성되면 교체) |
| `timetable_view.py` | 시간표 그리드(반 교시 단위)와 PNG/PDF 저장 |
| `.streamlit/config.toml` | 색상 테마 |

## 실제 조합 알고리즘으로 교체하는 방법
`backend_adapter.py`의 `generate_timetables()` 안에서
`temp_algorithm.make_combinations` 를 실제 함수로 바꾸면 됩니다.
실제 함수는 `payload`를 받아 강좌번호 묶음 리스트를 반환해야 합니다.

```python
def 알고리즘(payload) -> list[list[str]]:
    return [["CLTR0195-001", "CLTR0411-002"], ...]
```

## 참고
- 엑셀 제목 줄 위치는 `backend_adapter.py`의 `HEADER_ROW`(현재 4)로 설정합니다.
- `.xls` 파일은 실행할 때 자동으로 `.xlsx`로 변환해서 `backend.py`에 전달합니다.
- 백엔드 폴더가 다른 곳에 있으면 환경변수 `BACKEND_DIR`로 경로를 지정합니다.
