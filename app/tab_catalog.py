"""탭 5 모델 테이블 — 빈 칸을 제공 부서 색으로 칠한 표(엑셀 요청 워크북과 같은 색), 부서 거르기, 요청 워크북 받기.

칸 상태와 색은 세션(sizing/output/catalog_status.py)이 정한다. 화면은 그리기만 한다.
계산 필수 빈 칸은 엑셀에서 굵은 테두리지만 화면 표는 테두리를 그리지 못해 ‼로 보인다.
"""
from __future__ import annotations

import html

import pandas as pd
import streamlit as st

CALC_MARK = "‼"


def render(sess) -> None:
    c1, c2 = st.columns([1, 2])
    table = c1.selectbox("표", sess.catalog_tables(), key="cat_table")
    depts = c2.multiselect("제공 부서 — 그 부서가 채울 빈 칸이 있는 행만", list(sess.DEPARTMENTS), key="cat_depts")
    v = sess.catalog_view(table, depts)
    st.caption(f"{table}: {len(v.values)}/{v.total_rows}행 · 원본 data/catalog·data/pricing CSV (빈 칸 = 미확인, N/A = 해당 없음)")
    values = [[CALC_MARK if calc else val for val, calc in zip(row, calcs)] for row, calcs in zip(v.values, v.calc_blank)]
    df = pd.DataFrame(values, columns=v.columns, dtype="string")
    css = pd.DataFrame([[_css(f, t, c) for f, t, c in zip(fr, fo, ca)] for fr, fo, ca in zip(v.fills, v.fonts, v.calc_blank)],
                       index=df.index, columns=df.columns)
    st.dataframe(df.style.apply(lambda _d: css, axis=None), hide_index=True, width="stretch", placeholder="",
                 column_config={c: st.column_config.TextColumn(c, help=d) for c, d in zip(v.columns, v.descriptions)})
    st.markdown(" ".join(
        f"<span style='background:#{color};color:#1a1a1a;border:1px solid #bbb;padding:1px 6px;margin-right:4px'>"
        f"{html.escape(name)}</span>" for name, color, _m in sess.catalog_legend()) +
        f"<br><small>‼ = 계산 필수 빈 칸(그 모델은 사이징할 수 없다) · 회색 글자 = N/A</small>", unsafe_allow_html=True)
    st.download_button("요청 워크북 받기 (부서별 요청 시트, gaps.py와 같다)", data=sess.request_workbook,
                       file_name="catalog_status.xlsx", key="dl_status", on_click="ignore",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _css(fill, font, calc) -> str:
    parts = []
    if fill:                                  # 밝은 칸 색 위에는 어두운 글자 (어두운 테마에서도 읽히게)
        parts.append(f"background-color: #{fill}; color: #1a1a1a")
    if font:
        parts.append(f"color: #{font}")
    if calc:
        parts.append("color: #C00000; font-weight: bold")
    return "; ".join(parts)
