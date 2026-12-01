"""탭 3 사이징 결과 — 판정 개수, 태그 표, 태그 상세(점검 행·계산 근거·독립 검증·탈락 이유), 대안 고르기.

대안을 고르면 세션이 그 태그만 다시 고르고 독립 검증을 다시 돌린다. 불가 후보도 고를 수 있다(판정 ❌, 검증 불충족).
고른 모델은 프로젝트 파일에 남는다. 태그 표의 행을 누르거나 태그 selectbox로 상세를 연다(selectbox는 자동 조작·
키보드용 길이다).
"""
from __future__ import annotations

import pandas as pd
import streamlit as st

from app import state

SHOW = ["Tag No", "판정", "Model", "Gear Box", "Motor Power (kW)", "RPM", "Operating Time (sec)", "Torque (kg.m)",
        "OUTPUT SETTING TORQUE (%)", "설정 시 밸브 쪽 출력 (N·m)", "실제 SF", "필요 옵션", "ICO 원가 (KRW)", "독립 검증",
        "사용자 선택", "대안 수", "문제·확인 사항"]


def render(sess) -> None:
    if not sess.has_project:
        st.info("**2 밸브 입력** 탭에서 엑셀을 가져오거나 사이드바에서 프로젝트를 연다.")
        return
    for line in sess.settings_summary():
        (st.warning if line.startswith("[") else st.caption)(line)
    if sess.stale:
        st.warning("결과가 없거나 입력·설정이 바뀌었다 — 사이드바 [사이징 실행]을 누른다. 그 전에는 고르기를 할 수 없다.")
    if not sess.selections:
        return
    st.markdown("**판정** " + " · ".join(f"{s} {n}" for s, n in sess.status_counts()))
    rows = sess.result_rows()
    ids = [r["tag_id"] for r in rows]
    # 라벨은 바뀌지 않는 글자로 둔다. 판정·모델을 넣으면 고를 때마다 글자가 바뀌고, 1.67 selectbox는 보이는 글자로
    # 값을 맞추므로 상세가 첫 태그로 돌아간다(2026-11-30 브라우저에서 확인)
    label = {r["tag_id"]: f"{r['Tag No']} ({r['시트']} {r['행']}행)" for r in rows}
    df = pd.DataFrame(rows)[SHOW]
    ev = st.dataframe(df, key="res_table", on_select="rerun", selection_mode="single-row", hide_index=True,
                      width="stretch", placeholder="",
                      column_config={"ICO 원가 (KRW)": st.column_config.NumberColumn(format="localized"),
                                     "문제·확인 사항": st.column_config.TextColumn(width="large")})
    picked = list(ev.selection.rows) if ev is not None and ev.selection else []
    if picked and st.session_state.get("_res_seen") != picked:     # 표에서 누른 행 → 상세 태그 (위젯을 만들기 전)
        st.session_state["_res_seen"] = picked
        st.session_state["detail_tag"] = ids[picked[0]]
    if st.session_state.get("detail_tag") not in ids:
        st.session_state["detail_tag"] = ids[0]
    tid = st.selectbox("상세를 볼 태그", ids, key="detail_tag", format_func=label.get)
    _detail(sess, tid)


def _detail(sess, tid: str) -> None:
    d = sess.detail(tid)
    who = " (사용자 선택)" if d.chosen_by_user else ""
    st.markdown(f"#### {d.tag} · {d.sheet} {d.line}행  \n{d.status} **{d.model or '선정 없음'}**{who} · "
                f"독립 검증: **{d.verify_text or '—'}**")
    if d.problems:
        st.markdown("\n".join(f"- {p}" for p in d.problems))
    labels = [c for c, _s in d.choices]
    status_of = dict(d.choices)
    if labels:
        c1, c2, c3 = st.columns([4, 1, 1], vertical_alignment="bottom")
        c1.selectbox("후보 (최적안 → 대안 → 불가 → 평가 불가)", labels, key=f"pick_{tid}",
                     index=labels.index(d.model) if d.model in labels else 0,
                     format_func=lambda l: f"{l} — {status_of[l]}")
        c2.button("이 모델로", key=f"btn_choose_{tid}", disabled=sess.stale, width="stretch",
                  on_click=_choose, args=(sess, tid))
        c3.button("1순위로", key=f"btn_auto_{tid}", disabled=sess.stale or not d.chosen_by_user,
                  width="stretch", on_click=state.act, args=(sess.choose, tid, None),
                  kwargs={"ok": "1순위로 되돌렸다 — 독립 검증을 다시 돌렸다"})
        c1, c2 = st.columns([4, 1], vertical_alignment="bottom")
        c1.text_input("목록에 없는 후보를 이름으로 (예: MA01 0.75kW 19rpm + SBWG-35-1SM — 견적에 적힌 조합 확인)",
                      key=f"pick_text_{tid}")
        c2.button("이름으로 고르기", key=f"btn_choose_text_{tid}", disabled=sess.stale, width="stretch",
                  on_click=_choose_text, args=(sess, tid))
    if d.explanation:
        _explanation(d.explanation)
    if d.checks:
        with st.expander("점검표 행별 판정", expanded=False):
            st.table(pd.DataFrame(d.checks))
    if d.trace:
        with st.expander("계산 근거 원문 (점검이 적은 줄 그대로)"):
            st.table(pd.DataFrame(d.trace))
            if d.cost:
                st.caption(f"ICO 원가: {d.cost}")
    if d.verify:
        with st.expander(f"독립 검증 — {d.verify_text}"):
            st.table(pd.DataFrame(d.verify))
    if d.nearest:
        st.markdown("**가까운 탈락 후보**\n" + "\n".join(f"- {x}" for x in d.nearest))
    if d.not_evaluable:
        st.markdown("**평가 불가 (모델 표 빈 칸)**\n" + "\n".join(f"- {x}" for x in d.not_evaluable))


NUM = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


def _explanation(ex) -> None:
    """산출 근거: 변수(입력·설정·모델 값, 역할) → 계산 단계 → 본품 + 구성 → 왜 이 모델인가. 글은 세션이 만든다."""
    st.markdown("##### 산출 근거")
    cfg = {"역할": st.column_config.TextColumn("역할", width="large"),
           "어디서": st.column_config.TextColumn("어디서", width="medium")}
    cols = st.columns(3)
    for col, group in zip(cols, ("입력", "설정", "모델 값")):
        rows = [{"이름": v.name, "값": v.value + (f" {v.flag}" if v.flag else ""), "어디서": v.where, "역할": v.role}
                for v in ex.group(group)]
        with col:
            st.markdown(f"**{group}**")
            if rows:
                st.dataframe(pd.DataFrame(rows), hide_index=True, width="stretch", column_config=cfg)
            else:
                st.caption("—")
    lines = []
    for s in ex.steps:
        mark = NUM[s.no - 1] if s.no <= len(NUM) else f"{s.no}."
        formula = f" = `{s.formula}`" if s.formula else ""
        result = f" → **{s.result}**" if s.result else ""
        role = f"  \n  <small>{s.role}</small>" if s.role else ""
        lines.append(f"{mark} **{s.title}**{formula} : {s.calc}{result} {s.verdict}{role}")
    st.markdown("**계산 단계**  \n" + "  \n".join(lines), unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    c1.markdown("**본품 + 구성**\n" + "\n".join(f"- {x}" for x in ex.config))
    c2.markdown("**왜 이 모델인가**\n" + "\n".join(f"- {x}" for x in ex.why))


def _choose_text(sess, tid: str) -> None:
    label = (st.session_state.get(f"pick_text_{tid}") or "").strip()
    state.act(sess.choose, tid, label, ok=f"{label}을(를) 골랐다 — 그 태그만 다시 고르고 독립 검증을 다시 돌렸다")


def _choose(sess, tid: str) -> None:
    label = st.session_state.get(f"pick_{tid}")
    state.act(sess.choose, tid, label, ok=f"{label}을(를) 골랐다 — 그 태그만 다시 고르고 독립 검증을 다시 돌렸다")
