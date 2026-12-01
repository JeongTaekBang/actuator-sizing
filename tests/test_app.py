"""화면 연기 시험 (streamlit.testing.v1.AppTest) — 시작, 엑셀 가져오기, 일반 설정, 실행, 대안 고르기, 단가, 입력 반영,
프로젝트 다시 열기.

화면은 SizingSession만 부른다. 세션은 tmp 앱 폴더로 미리 넣는다(실제 %LOCALAPPDATA%를 건드리지 않는다).
격자(data_editor)의 편집은 AppTest가 직접 넣지 못하므로 편집기 상태를 session_state에 심는다.
"""
import shutil

import pytest
from streamlit.testing.v1 import AppTest

from sizing.service import SizingSession
from tests.helpers import FIX, ROOT

APP = str(ROOT / "app" / "main.py")


def _app(home):
    a = AppTest.from_file(APP, default_timeout=120)
    a.session_state["sess"] = SizingSession.for_screen(home)
    a.run()
    return a


@pytest.fixture
def at(tmp_path):
    return _app(tmp_path / "home")


@pytest.fixture
def opened(at, tmp_path):
    """part-turn 정답 사례 엑셀을 가져오고, 일반 설정 폼에서 Part-turn SF 1.3을 넣는다."""
    src = tmp_path / "업무 폴더" / "part turn.xlsx"
    src.parent.mkdir()
    shutil.copy(FIX / "part_turn_project.xlsx", src)
    at.text_input(key="import_path").input(f'"{src}"')
    at.button(key="btn_import").click()
    at.run()
    assert not at.exception, at.exception
    at.text_input(key="s_pt_sf").input("1.3")
    at.button(key="btn_settings_pt").click()
    at.run()
    assert not at.exception, at.exception
    assert at.session_state["sess"].loaded.project.policy_part.sf == 1.3
    return at, src


def _texts(at) -> str:
    return "\n".join(str(e.value) for kind in ("markdown", "caption", "success", "error", "warning", "info")
                     for e in getattr(at, kind))


def test_start(at):
    assert not at.exception
    assert [t.label for t in at.tabs][:5] == ["1 일반 설정", "2 밸브 입력", "3 사이징 결과", "4 가격", "5 모델 테이블"]
    assert "NOAH ICO 2026" in _texts(at)                      # 사이드바 자료 상태
    assert at.selectbox(key="cat_table").value == "actuator_na"
    assert at.download_button(key="dl_template") and at.download_button(key="dl_status")


def test_import_settings_run_choose_and_price(opened):
    at, src = opened
    sess = at.session_state["sess"]
    assert sess.project_info()["counts"]["PT"] == 10 and len(at.data_editor) >= 2
    at.button(key="btn_run").click()
    at.run()
    assert not at.exception and not sess.stale and "판정" in _texts(at)
    tid = "pt-3"                                              # Flomatic 8in 460V → NA038
    at.selectbox(key="detail_tag").select(tid)
    at.run()
    at.selectbox(key=f"pick_{tid}").select("NA050")
    at.run()
    at.button(key=f"btn_choose_{tid}").click()
    at.run()
    assert not at.exception
    assert sess.selections[sess._index[tid]].best.label == "NA050" and "NA050을(를) 골랐다" in _texts(at)
    at.selectbox(key="price_tag").select(tid)
    at.number_input(key="price_in").set_value(500000)
    at.button(key="btn_price_one").click()
    at.run()
    assert not at.exception
    assert sess.proposals()[sess._index[tid]].final_unit == 500000 and "최종 단가 500,000원" in _texts(at)
    assert src.read_bytes() == (FIX / "part_turn_project.xlsx").read_bytes()   # 엑셀은 읽기만 한다


def test_result_row_click_opens_detail(opened):
    at, _src = opened
    at.button(key="btn_run").click()
    at.run()
    at.session_state["res_table"] = {"selection": {"rows": [3], "columns": [], "cells": []}}
    at.run()
    assert at.selectbox(key="detail_tag").value == "pt-5"     # 표 4번째 줄 → 상세 태그


def test_input_edit_marks_results_stale(opened):
    at, _src = opened
    sess = at.session_state["sess"]
    at.button(key="btn_run").click()
    at.run()
    rev = sess.lines_table("PT").revision
    at.session_state[f"ed_pt_{rev}"] = {"edited_rows": {0: {"Q'ty": "4"}}, "added_rows": [], "deleted_rows": []}
    at.run()
    at.button(key="btn_apply_pt").click()
    at.run()
    assert not at.exception and sess.stale and "1칸을 반영했다" in _texts(at)
    assert sess.loaded.project.tags[0].qty == 4
    assert at.button(key="btn_choose_pt-2").disabled                 # 낡은 결과에서는 고르기·단가 버튼이 꺼진다
    assert at.button(key="btn_price_one").disabled
    assert "입력·설정이 바뀌었다" in _texts(at)


def test_settings_form_changes_the_families(opened):
    at, _src = opened
    sess = at.session_state["sess"]
    at.multiselect(key="s_pt_families").set_value(["SA"])
    at.button(key="btn_settings_pt").click()
    at.run()
    assert not at.exception and sess.loaded.project.pt_families == {"SA"} and sess.stale
    assert "일반 설정" in _texts(at) and "Part-turn 계열: SA 직결" in _texts(at)


def test_reopen_project_from_the_sidebar(opened, tmp_path):
    at, _src = opened
    sess = at.session_state["sess"]
    at.button(key="btn_run").click()
    at.run()
    sess.choose("pt-3", "NA050")
    again = _app(tmp_path / "home")                                    # 새로고침 = 새 세션, 같은 앱 폴더
    again.button(key="btn_open_0").click()
    again.run()
    assert not again.exception
    s2 = again.session_state["sess"]
    assert not s2.stale and s2.selections[s2._index["pt-3"]].best.label == "NA050"
    assert s2.loaded.project.policy_part.sf == 1.3
