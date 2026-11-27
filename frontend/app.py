import pandas as pd
import streamlit as st

import backend_adapter as backend
from timetable_view import export, to_html

st.set_page_config(page_title="자동 시간표 생성기", layout="wide")

# 백엔드가 보내는 영어 안내 문구를 화면용 한국어로 바꿉니다.
MESSAGES = {
    "No candidates remain; choose lectures or relax excluded days/credits.":
        "조건을 만족하는 후보 강의가 없습니다. 공강 요일이나 학점 조건을 완화하십시오.",
    "Even ignoring time conflicts, candidates cannot reach min_credits.":
        "담은 강의를 모두 들어도 최소 학점을 채울 수 없습니다.",
    "Class meets on an excluded day": "공강 요일에 수업이 있습니다.",
    "This lecture alone exceeds max_credits": "이 강의만으로 최대 학점을 초과합니다.",
}

st.html("""
<style>
[data-testid="stHeader"]{background:transparent;height:2.5rem}
.block-container{padding-top:3.5rem;padding-bottom:3rem;max-width:1280px}
[data-testid="stSidebar"]{background:#FFFFFF;border-right:1px solid #E5E9F2}
.app-header{background:linear-gradient(120deg,#3B5BDB 0%,#5C7CFA 100%);color:#fff;
  border-radius:16px;padding:24px 30px;margin:0 0 18px;display:flex;flex-wrap:wrap;gap:16px;
  justify-content:space-between;align-items:center}
.app-header h1{font-size:24px;font-weight:800;margin:0;color:#fff;padding:0;line-height:1.3}
.app-header p{margin:6px 0 0;opacity:.88;font-size:14px}
.app-stats{display:flex;gap:10px}
.app-stat{background:rgba(255,255,255,.16);border-radius:12px;padding:8px 16px;text-align:center;min-width:86px}
.app-stat b{display:block;font-size:20px;line-height:1.3}
.app-stat span{font-size:12px;opacity:.88}
.sec-title{font-size:16px;font-weight:700;color:#1F2937;margin-bottom:2px}
.sec-desc{font-size:13px;color:#6B7280;margin-bottom:10px}
.badge{display:inline-block;font-size:11px;font-weight:600;padding:1px 8px;border-radius:999px;
  background:#EDF2FF;color:#3B5BDB;margin-left:4px;vertical-align:middle}
.item-name{font-weight:600;font-size:14px;color:#1F2937}
.item-meta{font-size:12px;color:#6B7280;margin-top:2px}
.item-reason{font-size:13px;color:#374151;margin-top:6px}
.list-row{padding:8px 0;border-bottom:1px solid #F0F2F7}
.side-brand{font-size:17px;font-weight:800;color:#3B5BDB}
.side-sub{font-size:12px;color:#6B7280;margin-bottom:12px}
.total-box{background:#EDF2FF;border-radius:10px;padding:10px 14px;margin-top:10px;
  display:flex;justify-content:space-between;color:#3B5BDB;font-weight:700}
.result-bar{text-align:center;font-size:15px;color:#374151;padding-top:6px}
.result-bar b{color:#3B5BDB}
</style>
""")

ss = st.session_state
ss.setdefault("cart", [])
ss.setdefault("editor_ver", 0)
ss.setdefault("result", None)
ss.setdefault("idx", 0)

try:
    courses = backend.get_courses()
except Exception as error:
    st.error(f"강의 데이터를 불러오지 못했습니다. backend 폴더와 엑셀 파일을 확인하십시오.\n\n{error}")
    st.stop()
by_id = {c["id"]: c for c in courses}
ss.cart = [cid for cid in ss.cart if cid in by_id]


def add(cid):
    if cid not in ss.cart:
        ss.cart.append(cid)


def remove(cid):
    if cid in ss.cart:
        ss.cart.remove(cid)
        ss.editor_ver += 1


def clear():
    ss.cart = []
    ss.editor_ver += 1


def section(title, desc=None):
    st.markdown(f'<div class="sec-title">{title}</div>'
                + (f'<div class="sec-desc">{desc}</div>' if desc else ""), unsafe_allow_html=True)


def course_meta(c):
    return f'{c["professor"]} · {c["credits"]}학점 · {c["time_text"]}'


cart_credits = sum(by_id[c]["credits"] for c in ss.cart)
timetables = ss.result["timetables"] if ss.result else []

# ---------- 사이드바 ----------
with st.sidebar:
    st.markdown('<div class="side-brand">수강 바구니</div>'
                '<div class="side-sub">담은 강의는 시간표 생성의 후보로 사용됩니다.</div>',
                unsafe_allow_html=True)
    if not ss.cart:
        st.caption("담은 강의가 없습니다.")
    for cid in ss.cart:
        c = by_id[cid]
        left, right = st.columns([5, 1], vertical_alignment="center")
        left.markdown(f'<div class="item-name">{c["name"]}<span class="badge">{c["section"]}</span></div>'
                      f'<div class="item-meta">{course_meta(c)}</div>', unsafe_allow_html=True)
        right.button("삭제", key=f"rm_{cid}", on_click=remove, args=(cid,), type="tertiary")
    if ss.cart:
        st.markdown(f'<div class="total-box"><span>학점 합계</span><span>{cart_credits}학점</span></div>',
                    unsafe_allow_html=True)
        st.write("")
        st.button("전체 비우기", on_click=clear, width="stretch")

# ---------- 헤더 ----------
st.html(f"""
<div class="app-header">
  <div>
    <h1>자동 시간표 생성기</h1>
    <p>듣고 싶은 강의를 담고 조건을 설정하면, 가능한 시간표 조합을 생성합니다.</p>
  </div>
  <div class="app-stats">
    <div class="app-stat"><b>{len(ss.cart)}</b><span>담은 강의</span></div>
    <div class="app-stat"><b>{cart_credits}</b><span>담은 학점</span></div>
    <div class="app-stat"><b>{len(timetables)}</b><span>생성된 시간표</span></div>
  </div>
</div>
""")

tab1, tab2, tab3 = st.tabs(["1. 강의 담기", "2. AI 추천", "3. 시간표 생성"])

# ---------- 1. 강의 담기 ----------
with tab1:
    with st.container(border=True):
        summary = backend.load_summary()
        section("전체 강의 목록",
                f"총 {len(courses)}개 강의입니다. 강의명, 교수명 또는 강좌번호로 검색한 뒤 담기 칸을 체크하십시오. "
                "같은 과목의 분반을 여러 개 담으면 시간이 맞는 분반을 골라 조합합니다.")
        q = st.text_input("검색", placeholder="예: 프로그래밍, 하숙정, CLTR0195",
                          label_visibility="collapsed").strip()
        shown = [c for c in courses if not q or q in c["name"] or q in c["professor"] or q in c["id"]]
        if not shown:
            st.info("검색 결과가 없습니다.")
        else:
            df = pd.DataFrame([{
                "담기": c["id"] in ss.cart,
                "강의명": c["name"],
                "분반": c["section"],
                "교수명": c["professor"],
                "학점": c["credits"],
                "시간": c["time_text"],
                "구분": c["category"],
                "캠퍼스": c["campus"],
                "비고": c["notes"],
                "_id": c["id"],
            } for c in shown])
            edited = st.data_editor(
                df, hide_index=True, width="stretch", height=480,
                column_config={"_id": None, "담기": st.column_config.CheckboxColumn("담기", width="small")},
                disabled=[col for col in df.columns if col != "담기"],
                key=f"editor_{ss.editor_ver}_{q}",
            )
            changed = False
            for _, row in edited.iterrows():
                if row["담기"] and row["_id"] not in ss.cart:
                    ss.cart.append(row["_id"]); changed = True
                elif not row["담기"] and row["_id"] in ss.cart:
                    ss.cart.remove(row["_id"]); changed = True
            if changed:
                st.rerun()
        if summary["rejected"] or summary["excluded"]:
            st.caption(f"엑셀 {summary['input_rows']}개 행 중 개설취소 {summary['excluded']}개, "
                       f"정보 오류 {summary['rejected']}개는 목록에서 제외되었습니다.")

# ---------- 2. AI 추천 ----------
with tab2:
    with st.container(border=True):
        section("관심 분야 기반 강의 추천", "관심 분야나 요청사항을 입력하면 관련 강의를 추천합니다.")
        k1, k2 = st.columns([5, 1], vertical_alignment="bottom")
        kw = k1.text_input("관심 분야", placeholder="예: 인공지능, 프로그래밍 입문, 글쓰기")
        if k2.button("추천받기", type="primary", width="stretch"):
            if not kw.strip():
                st.warning("관심 분야를 입력하십시오.")
            else:
                with st.spinner("추천 강의를 찾는 중입니다..."):
                    ss.recs = backend.recommend(kw.strip())
    recs = ss.get("recs")
    if recs:
        if recs["notice"]:
            st.info(recs["notice"])
        if not recs["items"]:
            st.info("관련 강의를 찾지 못했습니다. 다른 표현으로 입력하십시오.")
        for r in recs["items"]:
            c = r["course"]
            with st.container(border=True):
                left, right = st.columns([5, 1], vertical_alignment="center")
                left.markdown(f'<div class="item-name">{c["name"]}<span class="badge">{c["category"]}</span></div>'
                              f'<div class="item-meta">{course_meta(c)}</div>'
                              f'<div class="item-reason">{r["reason"]}</div>', unsafe_allow_html=True)
                if c["id"] in ss.cart:
                    right.button("담김", key=f"rec_{c['id']}", disabled=True, width="stretch")
                else:
                    right.button("담기", key=f"rec_{c['id']}", on_click=add, args=(c["id"],), width="stretch")

# ---------- 3. 시간표 생성 ----------
with tab3:
    with st.container(border=True):
        section("생성 조건", "공강으로 비울 요일과 학점 범위를 설정하십시오.")
        c1, c2, c3 = st.columns([2, 1, 1])
        free_days = c1.multiselect("공강 요일", backend.DAYS, placeholder="선택 안 함")
        min_cr = c2.number_input("최소 학점", 0, 30, 3)
        max_cr = c3.number_input("최대 학점", 0, 30, 9)

        if st.button("시간표 생성", type="primary", width="stretch"):
            if not ss.cart:
                st.error("담은 강의가 없습니다. 먼저 '1. 강의 담기'에서 강의를 담으십시오.")
            elif min_cr > max_cr:
                st.error("최소 학점은 최대 학점보다 클 수 없습니다.")
            else:
                conditions = {"free_days": free_days, "min_credits": int(min_cr), "max_credits": int(max_cr)}
                try:
                    with st.spinner("가능한 조합을 찾는 중입니다..."):
                        ss.result = backend.generate_timetables(ss.cart, conditions)
                    ss.idx = 0
                    st.rerun()
                except ValueError as error:
                    st.error(f"시간표를 생성하지 못했습니다. ({error})")

    result = ss.result
    if result is not None:
        for w in result["warnings"]:
            st.warning(MESSAGES.get(w, w))
        if result["excluded"]:
            with st.expander(f"조건 때문에 제외된 강의 {len(result['excluded'])}개"):
                for e in result["excluded"]:
                    st.markdown(f'<div class="list-row"><div class="item-name">{e["name"]}</div>'
                                f'<div class="item-meta">{MESSAGES.get(e["reason"], e["reason"])}</div></div>',
                                unsafe_allow_html=True)
        tts = result["timetables"]
        if not tts:
            st.warning("조건에 맞는 시간표가 없습니다. 강의를 더 담거나 조건을 변경하십시오.")
        else:
            ss.idx = min(ss.idx, len(tts) - 1)
            tt = tts[ss.idx]
            credits = sum(c["credits"] for c in tt)
            with st.container(border=True):
                nav1, nav2, nav3 = st.columns([1, 3, 1])
                if nav1.button("이전", width="stretch", disabled=ss.idx == 0):
                    ss.idx -= 1; st.rerun()
                if nav3.button("다음", width="stretch", disabled=ss.idx == len(tts) - 1):
                    ss.idx += 1; st.rerun()
                nav2.markdown(f'<div class="result-bar">시간표 <b>{ss.idx + 1}</b> / {len(tts)}'
                              f' &nbsp;·&nbsp; 총 <b>{credits}</b>학점</div>', unsafe_allow_html=True)

            left, right = st.columns([3, 1])
            with left:
                st.html(to_html(tt))
            with right:
                with st.container(border=True):
                    section("포함된 강의")
                    for c in tt:
                        st.markdown(f'<div class="list-row"><div class="item-name">{c["name"]}</div>'
                                    f'<div class="item-meta">{c["section"]}분반 · {c["professor"]} · '
                                    f'{c["credits"]}학점</div><div class="item-meta">{c["time_text"]}</div></div>',
                                    unsafe_allow_html=True)
                with st.container(border=True):
                    section("내보내기", "현재 시간표를 파일로 저장합니다.")
                    title = f"시간표 ({credits}학점)"
                    st.download_button("PNG로 저장", export(tt, "png", title),
                                       file_name=f"시간표_{ss.idx + 1}.png", mime="image/png", width="stretch")
                    st.download_button("PDF로 저장", export(tt, "pdf", title),
                                       file_name=f"시간표_{ss.idx + 1}.pdf", mime="application/pdf", width="stretch")
