"""NOAH 액추에이터 사이징 — 화면 (Streamlit 로컬 웹앱, docs/DESIGN.md ⑥).

SizingSession만 부르고 판단·가격 계산은 하지 않는다. 회사 PC 안에서만 돈다(.streamlit/config.toml: localhost).
실행: run_app.bat → http://localhost:8510
흐름은 AX(RQM) 전동 사이징 툴과 같다: 1 일반 설정 → 2 밸브 입력(엑셀 가져오기) → 3 사이징 결과 → 4 가격.
엑셀은 밸브 데이터를 들여오는 데만 쓰고, 프로젝트는 앱 프로젝트 파일(JSON)에 자동 저장한다.
"""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import streamlit as st  # noqa: E402

from app import (sidebar, state, tab_catalog, tab_input, tab_price, tab_result,  # noqa: E402
                 tab_settings)

st.set_page_config(page_title="NOAH 액추에이터 사이징", page_icon="⚙", layout="wide")
sess = state.session()
state.show_flash(st.container())       # 알림은 늘 같은 자리에 — 탭 위 요소 수가 바뀌면 탭이 1번으로 돌아간다
sidebar.render(sess)
# key가 있어야 다시 그려도 보던 탭이 그대로다. 모든 탭 내용은 매번 그린다(적용 전 편집을 잃지 않게)
t1, t2, t3, t4, t5 = st.tabs(["1 일반 설정", "2 밸브 입력", "3 사이징 결과", "4 가격", "5 모델 테이블"], key="main_tabs")
with t1:
    tab_settings.render(sess)
with t2:
    tab_input.render(sess)
with t3:
    tab_result.render(sess)
with t4:
    tab_price.render(sess)
with t5:
    tab_catalog.render(sess)
