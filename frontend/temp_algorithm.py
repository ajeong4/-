"""
조합 알고리즘 연결 파일.

backend_adapter.py 는 temp_algorithm.make_combinations 를 호출한다.
실제 알고리즘은 timetablecom2.py 에 있으므로 여기서는 그 함수를 그대로 가져다 쓴다.
(알고리즘 파일을 다른 것으로 바꿀 때는 아래 import 한 줄만 고치면 된다.)

    입력: payload  (backend.prepare_algorithm_input() 의 반환값)
    출력: 강좌번호 묶음의 리스트   예) [["CLTR0195-001", "WELF0205-001"], ...]
"""

from timetablecom2 import make_combinations  # noqa: F401  (backend_adapter 가 이 이름으로 호출)