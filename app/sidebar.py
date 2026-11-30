"""사이드바 — 워크북(원본·작업 사본), 사이징 상수(Project 시트에 다시 쓴다), [사이징 실행], 저장, 자료 상태."""
from __future__ import annotations

import streamlit as st

from app import state


def render(sess) -> None:
    with st.sidebar:
        st.header("NOAH 액추에이터 사이징")
        if sess.has_workbook:
            _workbook(sess)
            _constants(sess)
        else:
            st.info("**1 입력** 탭에서 워크북을 연다.")
        _data_status(sess)


def _workbook(sess) -> None:
    info = sess.autosave_info()
    proj = sess.loaded.project
    st.markdown(f"**{proj.customer or '(고객 빈 칸)'}**  \n{proj.subject or ''} {proj.quote_ref or ''}")
    st.caption(f"원본: {info['source'] or '(업로드) ' + sess.source_name}")
    st.caption(f"작업 사본: {info['path']}")
    st.caption(f"원본과 다른 칸 {info['changed']}개" + (f" · 자동 저장 {info['at']}" if info["at"] else ""))
    if info["error"]:
        st.warning(f"자동 저장 실패: {info['error']}")
    st.button("사이징 실행", key="btn_run", type="primary", width="stretch",
              on_click=state.act, args=(sess.run,), kwargs={"ok": "사이징·독립 검증·가격 제안을 마쳤다"})
    if sess.stale:
        st.caption("결과가 없거나 입력이 바뀌었다 — [사이징 실행]")
    c1, c2 = st.columns(2)
    c1.button("원래 파일에 저장", key="btn_save_src", disabled=sess.source is None, width="stretch",
              help="결과 시트와 바뀐 칸(결정·입력·상수)을 원본 워크북에 쓴다. 엑셀에 열려 있으면 쓰지 않고 알린다",
              on_click=state.act, args=(sess.save_to_source,), kwargs={"ok": "원래 파일에 저장했다: {r}"})
    c2.download_button("결과 워크북 받기", data=sess.result_bytes, file_name=sess.result_file_name(),
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="dl_result", on_click="ignore", width="stretch")


def _widget_value(field, v):
    if field["choices"]:
        return v if v in field["choices"] else field["choices"][0]
    return "" if v is None else (f"{v:g}" if isinstance(v, float) else str(v))


def _constants(sess) -> None:
    """사이징 상수의 원본은 Project 시트다. 폼을 내면 그 칸에 다시 쓴다(docs/DESIGN.md 데이터 입력)."""
    fields = sess.constant_fields()
    view = sess.project_view()
    if st.session_state.get("c_rev") != view["revision"]:          # 위젯을 만들기 전에만 채운다
        for f in fields:
            st.session_state[f"c_{f['key']}"] = _widget_value(f, view["values"].get(f["key"]))
        st.session_state["c_rev"] = view["revision"]
    with st.expander("사이징 상수 (Project 시트)", expanded=False):
        with st.form("constants", border=False):
            for f in fields:
                if f["choices"]:
                    st.selectbox(f["label"], f["choices"], key=f"c_{f['key']}", help=f["help"] or None)
                else:
                    st.text_input(f["label"], key=f"c_{f['key']}", help=f["help"] or None)
            st.form_submit_button("Project 시트에 쓰기", on_click=_submit_constants, args=(sess, fields))


def _submit_constants(sess, fields) -> None:
    values = {f["key"]: st.session_state.get(f"c_{f['key']}") for f in fields}
    state.act(sess.set_project_values, values, ok="사이징 상수 {r}칸을 Project 시트에 썼다 — [사이징 실행]")


def _data_status(sess) -> None:
    with st.expander("자료 상태", expanded=False):
        ds = sess.data_status()
        st.markdown("빈 칸 (부서별): " + " · ".join(f"{d} {n}" for d, n in ds.blanks.items())
                    + f" · 출처 충돌 {ds.conflicts}")
        st.caption(f"가격표: {ds.price_book}")
        st.caption(ds.supplement)
        st.caption(ds.terms)
        st.caption(ds.history)
