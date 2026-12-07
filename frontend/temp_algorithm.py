"""
임시 조합 알고리즘입니다.

알고리즘 담당자의 코드가 완성되면 이 파일을 교체하면 됩니다.
backend.run_scheduler(payload, algorithm) 이 요구하는 형식을 그대로 따릅니다.

    입력: payload  (backend.prepare_algorithm_input() 의 반환값)
          payload["candidates"]  : 후보 강의 목록
          payload["constraints"] : {"min_credits", "max_credits", "excluded_days", ...}
    출력: 강좌번호 묶음의 리스트
          예) [["CLTR0195-001", "CLTR0411-002"], ["CLTR0268-001"], ...]

규칙
  - 같은 과목(course_id)의 분반은 하나만 선택합니다.
  - 수업 시간(요일, 반 교시)이 겹치지 않아야 합니다.
  - 총 학점이 min_credits 이상, max_credits 이하여야 합니다.
"""

MAX_RESULTS = 200


def make_combinations(payload):
    constraints = payload["constraints"]
    lo, hi = constraints["min_credits"], constraints["max_credits"]

    groups = {}
    for course in payload["candidates"]:
        groups.setdefault(course["course_id"], []).append(course)
    group_list = list(groups.values())

    results = []

    def slots_of(course):
        return {(m["day"], s) for m in course["meetings"] for s in m["slots"]}

    def search(i, chosen, used, credits):
        if len(results) >= MAX_RESULTS or credits > hi:
            return
        if i == len(group_list):
            if chosen and lo <= credits <= hi:
                results.append([c["lecture_id"] for c in chosen])
            return
        for course in group_list[i]:
            slots = slots_of(course)
            if used & slots:
                continue
            chosen.append(course)
            search(i + 1, chosen, used | slots, credits + course["credits"])
            chosen.pop()
        search(i + 1, chosen, used, credits)  # 이 과목은 선택하지 않음

    search(0, [], set(), 0)
    # 학점이 많은 조합을 먼저 보여줍니다.
    credit = {c["lecture_id"]: c["credits"] for c in payload["candidates"]}
    results.sort(key=lambda ids: -sum(credit[i] for i in ids))
    return results
