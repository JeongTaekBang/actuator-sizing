"""화면 연기 시험 (streamlit.testing.v1.AppTest) — 시작, 경로로 열기, 실행, 대안 고르기, 단가, 입력 반영, 저장 잠금.

화면은 SizingSession만 부른다. 세션은 tmp 자동 저장 폴더로 미리 넣는다(실제 %LOCALAPPDATA%를 건드리지 않는다).
격자(data_editor)의 편집은 AppTest가 직접 넣지 못하므로 편집기 상태를 session_state에 심는다.
"""
import shutil

import pytest
from streamlit.testing.v1 import AppTest

from sizing.service import SizingSession
from tests.helpers import FIX, ROOT

APP = str(ROOT / "app" / "main.py")


@pytest.fixture
def at(tmp_path):
    a = AppTest.from_file(APP, default_timeout=120)
    a.session_state["sess"] = SizingSession.for_screen(tmp_path / "autosave")
    a.run()
    return a


@pytest.fixture
def opened(at, tmp_path):
    src = tmp_path / "업무 폴더" / "part turn.xlsx"
    src.parent.mkdir()
    shutil.copy(FIX / "part_turn_project.xlsx", src)
    at.text_input(key="open_path").input(f'"{src}"')
    at.button(key="btn_open").click()
    at.run()
    assert not at.exception, at.exception
    return at, src


def _texts(at) -> str:
    return "\n".join(str(e.value) for kind in ("markdown", "caption", "success", "error", "warning", "info")
                     for e in getattr(at, kind))


def test_start(at):
    assert not at.exception
    assert [t.label for t in at.tabs][:4] == ["1 입력", "2 결과", "3 가격", "5 모델 테이블"]
    assert "NOAH ICO 2026" in _texts(at)                      # 사이드바 자료 상태
    assert at.selectbox(key="cat_table").value == "actuator_na"
    assert at.download_button(key="dl_template") and at.download_button(key="dl_status")


def test_open_run_choose_and_price(opened):
    at, src = opened
    sess = at.session_state["sess"]
    assert sess.source == src and len(at.data_editor) >= 2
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
    assert src.read_bytes() == (FIX / "part_turn_project.xlsx").read_bytes()   # 원본은 그대로 (사본에서 작업)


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
    rev = sess.input_table("Part-turn").revision
    at.session_state[f"ed_pt_{rev}"] = {"edited_rows": {0: {"Q'ty": "4"}}, "added_rows": [], "deleted_rows": []}
    at.run()
    at.button(key="btn_apply_pt").click()
    at.run()
    assert not at.exception and sess.stale and "1칸을 반영했다" in _texts(at)
    assert sess.loaded.project.tags[0].qty == 4
    assert at.button(key="btn_choose_pt-2").disabled                 # 낡은 결과에서는 고르기·단가 버튼이 꺼진다
    assert at.button(key="btn_price_one").disabled
    assert "입력이 바뀌었다" in _texts(at)


def test_locked_save_is_reported(opened, monkeypatch):
    at, src = opened
    at.button(key="btn_run").click()
    at.run()

    def locked(a, b):
        raise PermissionError(32, "다른 프로세스가 사용 중")
    monkeypatch.setattr("sizing.repository.os.replace", locked)
    monkeypatch.setattr("sizing.repository.time.sleep", lambda _s: None)
    at.button(key="btn_save_src").click()
    at.run()
    assert not at.exception and any("열려 있거나" in str(e.value) for e in at.error)
    assert src.read_bytes() == (FIX / "part_turn_project.xlsx").read_bytes()
