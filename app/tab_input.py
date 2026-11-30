"""탭 1 입력 — 워크북 열기(경로·업로드), 빈 양식, Part-turn / Multi-turn 편집기.

편집기 바탕 표는 리비전마다 한 번 만들고 key에 리비전을 붙인다. [입력 반영]은 편집기 상태(바뀐 칸·더한 줄·지운 줄)를
그대로 세션에 넘긴다. 성공하면 리비전이 올라 새 편집기가 생긴다. 결정 열(선택 모델·최종 단가)은 결과·가격 탭에서 바꾼다.
"""
from __future__ import annotations

import pandas as pd
import streamlit as st

from app import state

SHORT = {"Part-turn": "pt", "Multi-turn": "mt"}
INFO_COLS = ["행", "분류", "확인"]


def render(sess) -> None:
    _open(sess)
    if not sess.has_workbook:
        return
    st.divider()
    filled = [s for s in sess.SHEETS if sess.input_table(s).rows]          # 줄이 있는 시트를 먼저 연다
    for tab, sheet in zip(st.tabs(list(sess.SHEETS), key="input_tabs", default=(filled or sess.SHEETS)[0]), sess.SHEETS):
        with tab:
            _editor(sess, sheet)


def _open(sess) -> None:
    st.subheader("워크북 열기")
    st.caption("원본은 읽기만 한다. 자동 저장 폴더에 사본을 만들어 그 사본에서 작업하고, 원본은 사이드바 "
               "[원래 파일에 저장]에서만 바뀐다.")
    c1, c2 = st.columns([5, 1], vertical_alignment="bottom")
    c1.text_input("로컬 경로 (탐색기 '경로로 복사'를 그대로 붙여도 된다)", key="open_path",
                  placeholder=r"C:\...\프로젝트 워크북.xlsx")
    c2.button("열기", key="btn_open", width="stretch", on_click=_open_path, args=(sess,))
    n = st.session_state.get("upload_n", 0)
    st.file_uploader("또는 올리기 (.xlsx)", type=["xlsx"], key=f"upload_{n}", on_change=_open_upload,
                     args=(sess, f"upload_{n}"))
    st.download_button("빈 양식 받기 (templates/project_input.xlsx)", data=sess.blank_template(),
                       file_name="project_input.xlsx", key="dl_template", on_click="ignore")
    recent = sess.recent_autosaves()
    if recent:
        with st.expander(f"최근 자동 저장 사본 ({len(recent)}) — 새로고침 뒤 이어서 하기"):
            for i, r in enumerate(recent):
                c1, c2 = st.columns([5, 1], vertical_alignment="center")
                c1.markdown(f"{r['saved_at']} · **{r['name']}**  \n`{r['path']}`")
                c2.button("이어서 열기", key=f"btn_reopen_{i}", on_click=state.act, args=(sess.open_autosave, r["path"]),
                          kwargs={"ok": "자동 저장 사본을 다시 열었다: {r}"})


def _open_path(sess) -> None:
    state.act(sess.open, st.session_state.get("open_path", ""), ok="열었다 — 작업 사본: {r}")


def _open_upload(sess, key) -> None:
    f = st.session_state.get(key)
    if f is None:
        return
    state.act(sess.open_bytes, f.name, f.getvalue(), ok="올린 워크북을 열었다 — 작업 사본: {r}")
    st.session_state["upload_n"] = st.session_state.get("upload_n", 0) + 1      # 새 key로 업로더를 비운다


def _frame(table) -> pd.DataFrame:
    rows = []
    for r in table.rows:
        mark = f"⚠ {r.motion} (시트와 다르다)" if r.wrong_sheet else r.motion
        rows.append({"행": r.line, "분류": mark, "확인": " / ".join(r.issues), **r.values})
    df = pd.DataFrame(rows, columns=INFO_COLS + table.columns, dtype=object)
    # 모든 칸을 글자 열로 둔다: '< 15'와 30이 섞인 열, 모두 빈 열도 편집할 수 있게 (형은 세션이 되쓸 때 정한다)
    df = df.astype({c: "string" for c in INFO_COLS[1:] + table.columns})
    return df.astype({"행": "Int64"})


def _editor(sess, sheet: str) -> None:
    t = sess.input_table(sheet)
    short = SHORT[sheet]
    frames = st.session_state.setdefault("frames", {})
    if frames.get(sheet, (None,))[0] != (id(sess), t.revision):
        frames[sheet] = ((id(sess), t.revision), _frame(t))
    base = frames[sheet][1]
    bad = [r for r in t.rows if r.issues or r.wrong_sheet]
    st.caption(f"{len(t.rows)}줄 · 문제 있는 줄 {len(bad)} · 밸브 Type으로 part-turn·multi-turn을 나눈다 "
               "(Ball·Butterfly·Plug → Part-turn, Gate·Globe → Multi-turn)")
    key = f"ed_{short}_{t.revision}"
    config = {c: st.column_config.TextColumn(c) for c in t.columns}
    config["행"] = st.column_config.NumberColumn("행", help="워크북 행 번호", format="%d")
    st.data_editor(base, key=key, num_rows="dynamic", hide_index=True, disabled=INFO_COLS, column_config=config,
                   width="stretch", placeholder="")
    edits = st.session_state.get(key) or {}
    pending = sum(len(v) for v in (edits.get("edited_rows") or {}).values()) + len(edits.get("added_rows") or []) \
        + len(edits.get("deleted_rows") or [])
    c1, c2 = st.columns([1, 4], vertical_alignment="center")
    c1.button("입력 반영", key=f"btn_apply_{short}", on_click=_apply, args=(sess, sheet, t.revision, key),
              disabled=not pending)
    c2.caption(f"반영하지 않은 편집 {pending}건" if pending else "편집하면 [입력 반영]으로 작업 사본에 쓴다")
    if bad:
        st.markdown("**확인할 줄**\n" + "\n".join(
            f"- {sheet} {r.line}행 ({r.values.get('Tag No') or '—'}): "
            + (" / ".join(r.issues) or f"{r.motion} 밸브인데 {sheet} 시트에 있다") for r in bad))


def _apply(sess, sheet: str, revision: int, key: str) -> None:
    edits = st.session_state.get(key) or {}
    state.act(sess.apply_edits, sheet, revision, edits.get("edited_rows") or {}, edits.get("added_rows") or [],
              edits.get("deleted_rows") or [], ok=sheet + ": {r}칸을 반영했다 — 결과가 낡았다. [사이징 실행]")
