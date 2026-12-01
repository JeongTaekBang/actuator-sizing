"""탭 1 일반 설정 — AX(RQM) 전동 사이징 툴의 General 탭 자리 (볼트 Inside Sales Guide (Electric) Appendix 4).

- 기본값: 새 줄과 빈 '구성' 칸에 쓰는 전원·주파수·IP·방폭·주위온도 (AX Default values)
- 계열: 어떤 액추에이터를 후보로 볼지 (AX Actuator selection)
- 사이징 상수: SF·토크 마진·설정 토크 단위·작동시간 여유·부족 허용오차 (AX Safety factors)
- 견적 머리말, 작동시간 허용범위(고급)
폼마다 [적용]을 누르면 프로젝트 파일에 쓰고 결과는 낡음이 된다. 값의 해석·검사는 세션이 한다(화면은 글자를 넘긴다).
"""
from __future__ import annotations

import streamlit as st

from app import state

TITLES = {
    "defaults": "기본값 — 새 줄과 빈 구성 칸에 쓴다",
    "pt": "Part-turn — 계열과 사이징 상수",
    "mt": "Multi-turn — 계열과 사이징 상수",
    "header": "견적 머리말",
    "advanced": "고급",
}
MOV_NOTE = ("NOAH MOV 관행 = SF 1.5 · 토크 마진 10% · 설정 토크 5% 올림 · 작동시간 여유 10% · 설계 토크 최소 2 kg·m "
            "(견적서 양식-2 72개 태그에서 찾은 값, 확인필요). 아래 칸은 '직접 입력'일 때만 쓴다.")


def _widget_value(f, v):
    if f["kind"] == "families":
        return [x.strip().upper() for x in str(v or "").split(",") if x.strip()]
    if f["kind"] == "preset":
        return v if v in f["choices"] else f["choices"][0]
    if v is None:
        return ""
    return f"{v:g}" if isinstance(v, float) else str(v)


def _seed(sess) -> None:
    """위젯을 만들기 전에만 프로젝트 값으로 채운다(설정이 바뀐 리비전마다 한 번)."""
    rev = sess.revision("settings")
    if st.session_state.get("s_rev") == (id(sess), rev):
        return
    values = sess.settings_values()
    for group in TITLES:
        for f in sess.settings_fields(group):
            st.session_state[f"s_{f['key']}"] = _widget_value(f, values.get(f["key"]))
    st.session_state["s_rev"] = (id(sess), rev)


def _field(f) -> None:
    key = f"s_{f['key']}"
    if f["kind"] == "families":
        st.multiselect(f["label"], f["choices"], key=key, format_func=lambda c: f["labels"].get(c, c),
                       help=f["help"] or None)
    elif f["kind"] == "preset":
        st.selectbox(f["label"], f["choices"], key=key, help=f["help"] or None)
    else:
        st.text_input(f["label"], key=key, help=f["help"] or None)


def _form(sess, group: str, note: str = "") -> None:
    fields = sess.settings_fields(group)
    with st.form(f"settings_{group}", border=True):
        st.markdown(f"**{TITLES[group]}**")
        if note:
            st.caption(note)
        cols = st.columns(2)
        for i, f in enumerate(fields):
            with cols[i % 2] if len(fields) > 2 else cols[0]:
                _field(f)
        st.form_submit_button("적용", key=f"btn_settings_{group}", on_click=_submit,
                              args=(sess, [f["key"] for f in fields]))


def _submit(sess, keys: list[str]) -> None:
    values = {k: st.session_state.get(f"s_{k}") for k in keys}
    state.act(sess.set_settings, values, ok="일반 설정 {r}칸을 바꿨다 — [사이징 실행]")


def render(sess) -> None:
    if not sess.has_project:
        st.info("사이드바에서 새 프로젝트를 만들거나 열거나, **2 밸브 입력** 탭에서 엑셀을 가져온다.")
        return
    for line in sess.settings_summary():
        (st.warning if line.startswith("[") else st.caption)(line)
    _seed(sess)
    _form(sess, "defaults")
    c1, c2 = st.columns(2)
    with c1:
        _form(sess, "pt", "고른 계열만 후보가 된다. SF·마진을 모두 비우면 '미지정'(SF를 더하지 않는다, 전동 가이드 p.55).")
    with c2:
        _form(sess, "mt", "계열: MA 직결 (MS·베벨기어는 모델 표가 생기면 고른다). " + MOV_NOTE)
    with st.expander("견적 머리말 (견적서·데이터시트에 쓴다)"):
        _form(sess, "header")
    with st.expander("고급"):
        _form(sess, "advanced")
