"""화면 상태 — 세션 하나(st.session_state["sess"]), 콜백 감싸기, 알림.

규칙: 세션을 바꾸는 호출은 모두 버튼·폼의 콜백(act) 안에서만 한다. 본문은 세션이 준 결과를 읽기만 한다.
그래서 화면을 다시 그릴 때 사이징이 다시 돌지 않는다. 콜백은 본문보다 먼저 돌아 같은 실행에서 새 결과가 보인다.
"""
from __future__ import annotations

import streamlit as st

from sizing.service import SessionError, SizingSession, SourceChanged, WorkbookLocked

SESSION = "sess"


def session() -> SizingSession:
    if SESSION not in st.session_state:
        st.session_state[SESSION] = SizingSession.for_screen()
    return st.session_state[SESSION]


def flash(level: str, text: str) -> None:
    st.session_state.setdefault("flash", []).append((level, text))


def show_flash(box) -> None:
    for level, text in st.session_state.pop("flash", []):
        getattr(box, level)(text)


def act(fn, *args, ok: str | None = None, **kw):
    """콜백에서 세션을 바꾼다. 실패는 화면 맨 위에 알린다(예외로 화면이 죽지 않는다). ok의 {r}은 돌려받은 값."""
    try:
        r = fn(*args, **kw)
    except (SessionError, WorkbookLocked, SourceChanged, PermissionError, OSError) as e:
        flash("error", str(e))
        return None
    if ok:
        flash("success", ok.format(r=r))
    return r


def won(v) -> str:
    """금액 글자 (원 단위, 천 단위 쉼표). 계산은 하지 않는다."""
    return "—" if v is None else f"{v:,.0f}"
