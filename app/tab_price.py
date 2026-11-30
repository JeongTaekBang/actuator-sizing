"""탭 3 가격 — ICO 원가, 고객 배수, 제안가, 과거 판매가, 최종 단가(사용자가 정한다), 합계·마진.

값은 모두 세션이 낸다(화면은 계산하지 않는다). 최종 단가는 표에서 고치고 [단가 반영]을 누르거나,
태그를 골라 한 줄씩 넣는다(자동 조작·키보드용 길). 넣은 단가는 입력 시트 [결정] Final Unit Price 칸에 쓴다.
"""
from __future__ import annotations

import pandas as pd
import streamlit as st

from app import state

FINAL = "최종 단가 (KRW)"
SHOW = ["Tag No", "Model", "Q'ty", "ICO 원가 (KRW)", "배수", "제안가 (KRW)", "구성 (값이 붙는 옵션)", "같은 구성 최근가 (KRW)",
        "같은 구성 최근 판매", "같은 고객 같은 구성 최근가 (KRW)", "같은 구성 판매 (최저~최고, 중앙값, 건수)",
        "같은 모델 판매 (같은 구성·다른 구성·구성 모름·기어·밸브)", FINAL, "금액 (KRW)", "최종/ICO", "마진율", "확인 사항"]
MONEY = ["ICO 원가 (KRW)", "제안가 (KRW)", "같은 구성 최근가 (KRW)", "같은 고객 같은 구성 최근가 (KRW)", "금액 (KRW)"]


def render(sess) -> None:
    if not sess.has_workbook or not sess.selections:
        st.info("워크북을 열고 [사이징 실행]을 누르면 가격이 나온다.")
        return
    if sess.stale:
        st.warning("입력이 바뀌어 결과가 낡았다 — [사이징 실행] 뒤에 단가를 넣는다.")
    st.error("내부용 — ICO 원가·고객 배수·과거 판매가가 들어 있다. 고객에게 보내지 않는다.", icon="🔒")
    for line in sess.price_header():
        st.caption(line)
    st.markdown(f"**합계** {sess.price_summary_text()}")
    rows = sess.price_rows()
    ids = [r["tag_id"] for r in rows]
    df = pd.DataFrame(rows)[SHOW]
    config = {c: st.column_config.NumberColumn(c, format="localized") for c in MONEY}
    config[FINAL] = st.column_config.NumberColumn(FINAL, min_value=0, step=1000, format="localized",
                                                  help="원 단위. 비우면 미입력")
    config["마진율"] = st.column_config.NumberColumn("마진율", format="percent", help="(최종 − ICO) ÷ 최종")
    config["최종/ICO"] = st.column_config.NumberColumn("최종/ICO", format="%.3f")
    config["확인 사항"] = st.column_config.TextColumn(width="large")
    key = f"price_ed_{sess.revision('results')}"
    st.data_editor(df, key=key, hide_index=True, width="stretch", column_config=config, placeholder="",
                   disabled=[c for c in SHOW if c != FINAL])
    edits = (st.session_state.get(key) or {}).get("edited_rows") or {}
    c1, c2, c3 = st.columns([1, 2, 3], vertical_alignment="center")
    c1.button("단가 반영", key="btn_price_apply", disabled=sess.stale or not edits, on_click=_apply, args=(sess, key, ids))
    c2.button("빈 최종 단가에 제안가 넣기", key="btn_accept", disabled=sess.stale, on_click=state.act,
              args=(sess.accept_proposals,), kwargs={"ok": "제안가를 최종 단가 {r}줄에 넣었다"})
    c3.caption(f"반영하지 않은 단가 {len(edits)}줄" if edits else "표의 최종 단가 칸을 고친 뒤 [단가 반영]")

    label = {r["tag_id"]: f"{r['Tag No']} ({r['시트']} {r['행']}행)" for r in rows}     # 바뀌지 않는 글자 (tab_result 참고)
    with st.container(border=True):
        st.markdown("**한 줄씩 넣기**")
        c1, c2, c3 = st.columns([3, 2, 1], vertical_alignment="bottom")
        c1.selectbox("태그", ids, key="price_tag", format_func=label.get)
        c2.number_input("최종 단가 (KRW)", min_value=0, step=1000, value=None, key="price_in", format="%d")
        c3.button("단가 적용", key="btn_price_one", disabled=sess.stale, width="stretch", on_click=_apply_one,
                  args=(sess,))
    with st.expander("태그별 과거 판매 (so_domestic, 같은 모델 — ✓ = 같은 구성)"):
        tid = st.selectbox("태그", ids, key="hist_tag", format_func=label.get)
        hist = sess.sales_history(tid)
        if hist:
            st.dataframe(pd.DataFrame(hist), hide_index=True, width="stretch",
                         column_config={"단가 (KRW)": st.column_config.NumberColumn(format="localized")})
        else:
            st.caption("같은 모델의 과거 판매가 없다")


def _apply(sess, key: str, ids: list[str]) -> None:
    edits = (st.session_state.get(key) or {}).get("edited_rows") or {}
    prices = {ids[int(pos)]: ch[FINAL] for pos, ch in edits.items() if FINAL in ch}
    state.act(sess.set_prices, prices, ok="최종 단가 {r}줄을 반영했다")


def _apply_one(sess) -> None:
    tid = st.session_state.get("price_tag")
    v = st.session_state.get("price_in")
    p = state.act(sess.set_price, tid, v)
    if p is not None:
        state.flash("success", f"{p.tag}: 최종 단가 {state.won(p.final_unit)}원 (금액 {state.won(p.amount)}원)")
