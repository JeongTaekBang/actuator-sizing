"""탭 2 밸브 입력 — 엑셀 가져오기(AX Import from Excel), 빈 양식 받기, Part-turn / Multi-turn 편집기.

엑셀은 읽기만 한다. 편집기에서 고친 값은 프로젝트 파일에 남는다(엑셀에 다시 쓰지 않는다). 시트가 분류한다.
편집기 열 = 밸브 열 + '구성' 열(전원·방폭·IP·제어 옵션 — 일반 설정과 다를 때만, AX Actuator details).
편집기 바탕 표는 리비전마다 한 번 만들고 key에 리비전을 붙인다. [입력 반영]은 편집기 상태를 그대로 세션에 넘긴다.
"""
from __future__ import annotations

import pandas as pd
import streamlit as st

from app import state

NAMES = {"PT": "Part-turn", "MT": "Multi-turn"}
MOTION = {"PT": "part-turn (90°)", "MT": "multi-turn"}
INFO_COLS = ["행", "확인"]


def render(sess) -> None:
    _import(sess)
    if not sess.has_project:
        return
    st.divider()
    kinds = list(sess.KINDS)
    filled = [k for k in kinds if sess.lines_table(k).rows]          # 줄이 있는 시트를 먼저 연다
    tabs = st.tabs([NAMES[k] for k in kinds], key="input_tabs", default=NAMES[(filled or kinds)[0]])
    for tab, kind in zip(tabs, kinds):
        with tab:
            _editor(sess, kind)


def _import(sess) -> None:
    st.subheader("엑셀 가져오기")
    has_lines = sess.has_project and any(sess.project_info()["counts"].values())
    st.caption("밸브 데이터 엑셀(빈 양식 templates/valve_input.xlsx)을 읽기만 한다. 열린 프로젝트가 없으면 파일 이름으로 "
               "새 프로젝트를 만들고, 있으면 그 프로젝트의 밸브 줄을 바꾼다(일반 설정은 그대로).")
    blocked = False
    if has_lines:
        blocked = not st.checkbox("이 프로젝트의 밸브 줄을 새 엑셀로 바꾼다 (고른 모델·단가도 지운다)", key="import_replace")
    c1, c2 = st.columns([5, 1], vertical_alignment="bottom")
    c1.text_input("로컬 경로 (탐색기 '경로로 복사'를 그대로 붙여도 된다)", key="import_path",
                  placeholder=r"C:\...\밸브 데이터.xlsx")
    c2.button("가져오기", key="btn_import", width="stretch", disabled=blocked, on_click=_import_path, args=(sess,))
    n = st.session_state.get("upload_n", 0)
    st.file_uploader("또는 올리기 (.xlsx)", type=["xlsx"], key=f"upload_{n}", disabled=blocked,
                     on_change=_import_upload, args=(sess, f"upload_{n}"))
    st.download_button("빈 양식 받기 (templates/valve_input.xlsx)", data=sess.blank_template(),
                       file_name="valve_input.xlsx", key="dl_template", on_click="ignore")


def _import_path(sess) -> None:
    state.act(sess.import_path, st.session_state.get("import_path", ""), ok="{r}")
    st.session_state["import_replace"] = False


def _import_upload(sess, key) -> None:
    f = st.session_state.get(key)
    if f is None:
        return
    state.act(sess.import_excel, f.name, f.getvalue(), ok="{r}")
    st.session_state["upload_n"] = st.session_state.get("upload_n", 0) + 1      # 새 key로 업로더를 비운다
    st.session_state["import_replace"] = False


def _frame(table) -> pd.DataFrame:
    rows = [{"행": r.line, "확인": " / ".join(r.issues), **r.values} for r in table.rows]
    df = pd.DataFrame(rows, columns=INFO_COLS + table.columns, dtype=object)
    # 모든 칸을 글자 열로 둔다: '< 15'와 30이 섞인 열, 모두 빈 열도 편집할 수 있게 (형은 세션이 정한다)
    df = df.astype({c: "string" for c in INFO_COLS[1:] + table.columns})
    return df.astype({"행": "Int64"})


def _editor(sess, kind: str) -> None:
    t = sess.lines_table(kind)
    short = kind.lower()
    frames = st.session_state.setdefault("frames", {})
    if frames.get(kind, (None,))[0] != (id(sess), t.revision):
        frames[kind] = ((id(sess), t.revision), _frame(t))
    base = frames[kind][1]
    bad = [r for r in t.rows if r.issues]
    st.caption(f"{len(t.rows)}줄 · 확인할 줄 {len(bad)} · 이 시트의 줄은 {MOTION[kind]}로 계산한다 · "
               "'구성' 열(전원·방폭·IP·제어 옵션)은 일반 설정과 다를 때만 적는다")
    key = f"ed_{short}_{t.revision}"
    config = {c: st.column_config.TextColumn(c) for c in t.columns}
    config["행"] = st.column_config.NumberColumn("행", help="가져온 엑셀의 행 번호 (줄 열쇠)", format="%d")
    st.data_editor(base, key=key, num_rows="dynamic", hide_index=True, disabled=INFO_COLS, column_config=config,
                   width="stretch", placeholder="")
    edits = st.session_state.get(key) or {}
    pending = sum(len(v) for v in (edits.get("edited_rows") or {}).values()) + len(edits.get("added_rows") or []) \
        + len(edits.get("deleted_rows") or [])
    c1, c2 = st.columns([1, 4], vertical_alignment="center")
    c1.button("입력 반영", key=f"btn_apply_{short}", on_click=_apply, args=(sess, kind, t.revision, key),
              disabled=not pending)
    c2.caption(f"반영하지 않은 편집 {pending}건" if pending else "편집하면 [입력 반영]으로 프로젝트에 쓴다 (엑셀은 그대로)")
    if bad:
        st.markdown("**확인할 줄**\n" + "\n".join(
            f"- {NAMES[kind]} {r.line}행 ({r.values.get('Tag No') or '—'}): " + " / ".join(r.issues) for r in bad))


def _apply(sess, kind: str, revision: int, key: str) -> None:
    edits = st.session_state.get(key) or {}
    state.act(sess.apply_line_edits, kind, revision, edits.get("edited_rows") or {}, edits.get("added_rows") or [],
              edits.get("deleted_rows") or [], ok=NAMES[kind] + ": {r}칸을 반영했다 — 결과가 낡았다. [사이징 실행]")
