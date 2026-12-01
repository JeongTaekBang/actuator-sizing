"""사이드바 — 프로젝트(새로·열기·올리기·내려받기), [사이징 실행], [결과 워크북 받기], 자료 상태.

프로젝트는 앱 프로젝트 파일(JSON)에 자동 저장된다(%LOCALAPPDATA%\\actuator-sizing\\projects). 엑셀에는 쓰지 않는다.
"""
from __future__ import annotations

import streamlit as st

from app import state


def render(sess) -> None:
    with st.sidebar:
        st.header("NOAH 액추에이터 사이징")
        _project(sess)
        if sess.has_project:
            _run(sess)
        _data_status(sess)


def _project(sess) -> None:
    if sess.has_project:
        info = sess.project_info()
        st.markdown(f"**{info['name']}**" + (f"  \n{info['customer']}" if info["customer"] else ""))
        c = info["counts"]
        st.caption(f"Part-turn {c['PT']}줄 · Multi-turn {c['MT']}줄"
                   + (f" · 가져온 엑셀 {info['source']}" if info["source"] else ""))
        st.caption(f"프로젝트 파일: {info['path'] or '(저장하지 않음)'}"
                   + (f" · 자동 저장 {info['saved_at']}" if info["saved_at"] else ""))
        if info["error"]:
            st.warning(f"자동 저장 실패: {info['error']}")
        st.download_button("프로젝트 파일 받기 (.json)", data=sess.project_bytes, file_name=sess.project_file_name(),
                           mime="application/json", key="dl_project", on_click="ignore", width="stretch")
    with st.expander("프로젝트 — 새로 만들기·열기·올리기", expanded=not sess.has_project):
        c1, c2 = st.columns([3, 2], vertical_alignment="bottom")
        c1.text_input("새 프로젝트 이름", key="new_name", placeholder="예: 에스제이브이 수원 EPC")
        c2.button("새 프로젝트", key="btn_new", width="stretch", on_click=_new, args=(sess,))
        for i, r in enumerate(sess.recent_projects()):
            c1, c2 = st.columns([4, 1], vertical_alignment="center")
            c1.markdown(f"**{r['name']}** · {r['lines']}줄  \n{r['saved_at']} {r['customer']}")
            c2.button("열기", key=f"btn_open_{i}", on_click=state.act, args=(sess.open_project, r["path"]),
                      kwargs={"ok": "프로젝트를 열었다 — 결과를 다시 돌렸다: {r}"})
        n = st.session_state.get("proj_upload_n", 0)
        st.file_uploader("프로젝트 파일 올리기 (.json)", type=["json"], key=f"proj_upload_{n}", on_change=_upload,
                         args=(sess, f"proj_upload_{n}"))


def _new(sess) -> None:
    state.act(sess.new_project, st.session_state.get("new_name", ""),
              ok="새 프로젝트를 만들었다 — 1 일반 설정을 정하고 2 밸브 입력에서 엑셀을 가져온다")


def _upload(sess, key) -> None:
    f = st.session_state.get(key)
    if f is None:
        return
    state.act(sess.open_project_bytes, f.name, f.getvalue(), ok="올린 프로젝트 파일을 열었다 — 사본: {r}")
    st.session_state["proj_upload_n"] = st.session_state.get("proj_upload_n", 0) + 1   # 새 key로 업로더를 비운다


def _run(sess) -> None:
    has_lines = any(sess.project_info()["counts"].values())
    st.button("사이징 실행", key="btn_run", type="primary", width="stretch", disabled=not has_lines,
              on_click=state.act, args=(sess.run,), kwargs={"ok": "사이징·독립 검증·가격 제안을 마쳤다"})
    if not has_lines:
        st.caption("밸브 줄이 없다 — 2 밸브 입력에서 엑셀을 가져온다")
    elif sess.stale:
        st.caption("결과가 없거나 입력·설정이 바뀌었다 — [사이징 실행]")
    st.download_button("결과 워크북 받기 (.xlsx)", data=sess.export_results_bytes, file_name=sess.result_file_name(),
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key="dl_result", on_click="ignore", width="stretch", disabled=not has_lines,
                       help="선정·검증·대안·빈 칸·가격 시트 (내부용 — ICO 원가가 들어 있다)")


def _data_status(sess) -> None:
    with st.expander("자료 상태", expanded=False):
        ds = sess.data_status()
        st.markdown("빈 칸 (부서별): " + " · ".join(f"{d} {n}" for d, n in ds.blanks.items())
                    + f" · 출처 충돌 {ds.conflicts}")
        st.caption(f"가격표: {ds.price_book}")
        st.caption(ds.supplement)
        st.caption(ds.terms)
        st.caption(ds.history)
