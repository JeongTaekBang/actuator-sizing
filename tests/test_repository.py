"""밸브 데이터 엑셀 가져오기·해석·프로젝트 파일.

- 엑셀은 읽기만 한다. 시트가 분류하고, Type이 시트와 어긋나면 [확인]만 남긴다(2026-12-01 사용자 결정).
- 해석하지 못한 칸은 추정하지 않고 `[오류] 시트 n행`으로 모은다.
- 옛 프로젝트 워크북(Project 시트·[결정] 열)은 일반 설정·결정의 처음 값으로 읽는다.
"""
import datetime as dt
import json

import openpyxl
import pytest

from sizing import workbook_schema as W
from sizing.domain.project import POLICY_NOAH_MOV, Motion
from sizing.project_parse import default_settings, load_project
from sizing.repository import (PROJECT_FORMAT, PROJECT_VERSION, InputError, ProjectFileError, ProjectStore,
                               ValveWorkbook)
from tests.helpers import ROOT
from tools.make_input_template import build, write_rows


def _read(tmp_path, pt_rows=(), mt_rows=(), columns=None, settings=None, name="valves.xlsx"):
    """빈 양식(build)에 줄을 채워 저장하고, 가져오기 → 해석까지 한다. 줄은 {내부 이름: 값}."""
    wb = build(columns)
    write_rows(wb, "PT", pt_rows)
    write_rows(wb, "MT", mt_rows)
    p = tmp_path / name
    wb.save(p)
    imp = ValveWorkbook.read(p)
    return imp, load_project({**default_settings(), **imp.settings, **(settings or {})}, imp.records, imp.decisions)


GOOD_PT = {"tag": "PT-1", "type": "BALL", "torque_nm": 100, "flange": "F10"}
GOOD_MT = {"tag": "MT-1", "type": "GATE", "torque_kgm": 10, "lift": 30, "pitch": 5, "start": 1}


# ---------------------------------------------------------------- 고정 입력
def test_ma72_legacy_workbook(ma72):
    p = ma72.project
    assert len(p.tags) == 72 and ma72.errors == []
    assert p.policy_multi.name == POLICY_NOAH_MOV.name and p.policy_multi.sf == 1.5
    assert p.policy_multi.shortfall_tol == 0.0          # 칸이 없던 옛 워크북은 0(엄격)으로 읽는다
    assert str(ma72.common_power) == "380V 3상 60Hz"
    assert all(t.valve.stem.rising is True for t in p.tags)     # 양식-2 'Y / N' = rising
    assert all(t.motion is Motion.MULTI_TURN for t in p.tags)


def test_part_turn_fixture(part_turn):
    p = part_turn.project
    assert len(p.tags) == 10 and part_turn.errors == []
    assert (p.policy_part.name, p.policy_part.sf) == ("직접 입력", 1.3)
    mrc = next(t for t in p.tags if t.tag.startswith("MRC UK"))
    assert str(part_turn.power_for(mrc)) == "230V 1상 50Hz"       # 줄의 구성 열(전원)이 일반 설정보다 먼저
    assert any("50Hz" in w and "60 Hz와 다르다" in w for w in part_turn.warnings)


# ---------------------------------------------------------------- 빈 양식
def test_template_has_only_valve_sheets():
    wb = build()
    assert wb.sheetnames == [W.SHEET_PT, W.SHEET_MT, "설명"]          # Project 시트 없음 (설정은 화면에서)
    for kind in ("PT", "MT"):
        header = [c.value for c in wb[W.SHEET_OF_KIND[kind]][1]]
        names = {k: h for h, k in W.COLUMNS[kind]}
        assert header == [names[k] for k in W.TEMPLATE[kind]]
    saved = openpyxl.load_workbook(ROOT / "templates" / "valve_input.xlsx")
    assert saved.sheetnames == wb.sheetnames
    assert [c.value for c in saved[W.SHEET_PT][1]] == [c.value for c in wb[W.SHEET_PT][1]]


def test_blank_template_imports_as_nothing(tmp_path):
    p = tmp_path / "blank.xlsx"
    build().save(p)
    imp = ValveWorkbook.read(p)
    assert imp.records == [] and any("밸브 줄이 없다" in e for e in imp.errors)


# ---------------------------------------------------------------- 일반 설정
def test_shortfall_tolerance_from_settings(tmp_path):
    _imp, lp = _read(tmp_path, [GOOD_PT], [GOOD_MT],
                     settings={"mt_preset": "NOAH MOV 관행", "mt_shortfall_tol": 1, "pt_shortfall_tol": 0.5})
    assert lp.errors == []
    assert lp.project.policy_multi.name == "NOAH MOV 관행" and lp.project.policy_multi.sf == 1.5
    assert lp.project.policy_multi.shortfall_tol == pytest.approx(0.01)
    assert lp.project.policy_part.shortfall_tol == pytest.approx(0.005)


def test_default_settings_are_strict_and_unspecified(tmp_path):
    _imp, lp = _read(tmp_path, [GOOD_PT])
    p = lp.project
    assert p.policy_part.shortfall_tol == 0.0 and p.policy_multi.shortfall_tol == 0.0
    assert p.policy_part.name == p.policy_multi.name == "미지정" and p.policy_part.sf is None
    assert p.hz == 60 and p.pt_families == {"NA", "SA"} and lp.common_power is None


@pytest.mark.parametrize("value", [10, -1])
def test_tolerance_out_of_range_is_error(tmp_path, value):
    _imp, lp = _read(tmp_path, [GOOD_PT], settings={"pt_shortfall_tol": value})
    assert any("Part-turn 부족 허용오차" in e and "밖" in e for e in lp.errors)
    assert lp.project.policy_part.shortfall_tol == 0.0


def test_unknown_preset_is_error(tmp_path):
    _imp, lp = _read(tmp_path, mt_rows=[GOOD_MT], settings={"mt_preset": "마음대로"})
    assert any("사이징 상수 '마음대로'" in e for e in lp.errors)


def test_direct_policy(tmp_path):
    _imp, lp = _read(tmp_path, mt_rows=[GOOD_MT], settings={"mt_preset": "직접 입력", "mt_sf": 1.25, "mt_margin": 10,
                                                            "mt_step": 5, "mt_time_margin": 10, "time_tol": 10})
    p = lp.project.policy_multi
    assert (p.sf, p.torque_margin, p.setting_step, p.op_time_margin, p.op_time_tol) == \
        (1.25, pytest.approx(0.10), pytest.approx(0.05), pytest.approx(0.10), pytest.approx(0.10))


def test_part_turn_constants_have_no_preset(tmp_path):
    # Part-turn은 칸으로 정한다: 하나라도 적으면 '직접 입력', 모두 비면 '미지정'
    _imp, lp = _read(tmp_path, [GOOD_PT], settings={"pt_sf": 1.0, "pt_margin": 10, "pt_step": 5})
    p = lp.project.policy_part
    assert (p.name, p.sf, p.torque_margin, p.setting_step) == ("직접 입력", 1.0, pytest.approx(0.1), pytest.approx(0.05))


@pytest.mark.parametrize("value, want, err", [(None, {"NA", "SA"}, False), ("SA", {"SA"}, False),
                                              (["NA"], {"NA"}, False), ("NA, XX", {"NA"}, True)])
def test_part_turn_families(tmp_path, value, want, err):
    _imp, lp = _read(tmp_path, [GOOD_PT], settings={"pt_families": value})
    assert lp.project.pt_families == want
    assert any("Part-turn 계열" in e for e in lp.errors) == err


def test_power_hz_disagreement_is_a_warning(tmp_path):
    _imp, lp = _read(tmp_path, [GOOD_PT], settings={"power": "380V 3상 50Hz", "hz": 60})
    assert lp.errors == [] and any("주파수 칸 60 Hz와 다르다" in w for w in lp.warnings)


# ---------------------------------------------------------------- 밸브 줄: 오류는 모으고, 시트가 분류한다
def test_input_errors_and_warnings_are_collected_with_row_numbers(tmp_path):
    _imp, lp = _read(tmp_path, pt_rows=[
        {**GOOD_PT, "type": "WIDGET"},                                  # 2행: 모르는 Type — 시트대로
        {**GOOD_PT, "torque_kgm": 10},                                  # 3행: N.m·kg.m 둘 다
        {**GOOD_PT, "op_time": "빠르게"},                                # 4행
        {**GOOD_PT, "torque_nm": None},                                 # 5행: 토크 없음
        {**GOOD_PT, "type": "GATE"},                                    # 6행: multi-turn 밸브 글자
    ], columns={"PT": W.TEMPLATE["PT"] + ("torque_kgm",), "MT": W.TEMPLATE["MT"]})
    errs = "\n".join(lp.errors)
    assert "Part-turn 3행: Torque를 N.m와 kg.m 둘 다" in errs
    assert "Part-turn 4행: 작동시간 표기를 해석할 수 없다" in errs
    assert "Part-turn 5행: 요구 토크가 없다" in errs
    assert "WIDGET" not in errs and "GATE" not in errs
    assert lp.warnings == ["[확인] Part-turn 6행: GATE는 보통 multi-turn 밸브다 — Part-turn 시트대로 계산했다"]
    assert len(lp.project.tags) == 5 and all(t.motion is Motion.PART_TURN for t in lp.project.tags)
    assert lp.issues_for(W.SHEET_PT, 6) == lp.warnings


def test_rising_rotating_notation(tmp_path):
    # 양식-2는 Rising/Rotating을 한 칸에 'Y / N'으로 적는다. 'N / Y'는 rotating stem → non-thrust 베이스
    _imp, lp = _read(tmp_path, mt_rows=[{**GOOD_MT, "rising": "Y / N"}, {**GOOD_MT, "tag": "MT-2", "rising": "N / Y"},
                                        {**GOOD_MT, "tag": "MT-3", "rising": "Y / Y"}])
    rising = [t.valve.stem.rising for t in lp.project.tags]
    assert rising == [True, False, None]
    assert any("Multi-turn 4행: Rising/Rotating 'Y / Y'" in e for e in lp.errors)


def test_missing_required_header_skips_the_sheet(tmp_path):
    wb = build()
    wb[W.SHEET_PT].cell(1, 1, "Tag")                    # 'Tag No' 머리글을 바꿔 버린다
    write_rows(wb, "MT", [GOOD_MT])
    p = tmp_path / "bad_header.xlsx"
    wb.save(p)
    imp = ValveWorkbook.read(p)
    assert any("'Part-turn' 시트 머리글에 'Tag No'가 없다" in e for e in imp.errors)
    assert [r.kind for r in imp.records] == ["MT"]


def test_missing_torque_header_skips_the_sheet(tmp_path):
    imp, _lp = _read(tmp_path, columns={"PT": ("tag", "type"), "MT": W.TEMPLATE["MT"]},
                     pt_rows=[{"tag": "X", "type": "BALL"}], mt_rows=[GOOD_MT])
    assert any("토크 열(Torque (N.m) 또는 Torque (kg.m))이 없다" in e for e in imp.errors)
    assert [r.kind for r in imp.records] == ["MT"]


def test_optional_and_unknown_headers(tmp_path):
    wb = build({"PT": W.TEMPLATE["PT"] + ("class", "power"), "MT": W.TEMPLATE["MT"]})
    ws = wb[W.SHEET_PT]
    ws.cell(1, ws.max_column + 1, "Vendor")                              # 모르는 열
    write_rows(wb, "PT", [{**GOOD_PT, "class": "150#", "power": "24VDC"}])
    ws.cell(2, ws.max_column, "누군가")
    p = tmp_path / "extra.xlsx"
    wb.save(p)
    imp = ValveWorkbook.read(p)
    assert imp.ignored == ["Part-turn: Vendor"]
    lp = load_project(default_settings(), imp.records)
    t = lp.project.tags[0]
    assert t.valve.pressure_class == "150#" and str(lp.power_for(t)) == "24VDC"


def test_legacy_decision_columns_and_cell_values(tmp_path):
    wb = build()
    ws = wb[W.SHEET_PT]
    n = ws.max_column
    ws.cell(1, n + 1, "[결정] Selected Model")
    ws.cell(1, n + 2, "[결정] Final Unit Price (KRW)")
    write_rows(wb, "PT", [{**GOOD_PT, "remark": "  공백  "}])
    ws.cell(2, n + 1, "NA019")
    ws.cell(2, n + 2, 450000)
    ws.cell(2, 2, dt.datetime(2026, 12, 1))                              # Q'ty 칸에 날짜 (잘못 적은 칸도 JSON이 된다)
    p = tmp_path / "legacy_decisions.xlsx"
    wb.save(p)
    imp = ValveWorkbook.read(p)
    assert imp.decisions == {"pt-2": {"selected": "NA019", "final_price": 450000}}
    vals = imp.records[0].values
    assert vals["remark"] == "공백" and vals["qty"] == "2026-12-01"
    json.dumps([r.values for r in imp.records])                         # 프로젝트 파일에 그대로 쓸 수 있다


def test_not_an_excel_file(tmp_path):
    with pytest.raises(InputError, match="엑셀"):
        ValveWorkbook.read(b"not a zip", "x.xlsx")


# ---------------------------------------------------------------- 프로젝트 파일
def test_project_store_roundtrip(tmp_path):
    store = ProjectStore(tmp_path / "projects")
    state = {"format": PROJECT_FORMAT, "version": PROJECT_VERSION, "name": "에스제이브이 수원/EPC",
             "settings": {"customer": "에스제이브이"}, "lines": [{"kind": "PT", "row": 2, "values": {"tag": "A"}}],
             "decisions": {"pt-2": {"selected": "NA028"}}}
    p = store.new_path(state["name"])
    assert p.parent == tmp_path / "projects" and "/" not in p.name.replace("\\", "")
    store.save(state, p)
    assert store.load(p) == state
    recent = store.recent()
    assert recent[0]["path"] == p and recent[0]["customer"] == "에스제이브이" and recent[0]["lines"] == 1
    assert [x.name for x in p.parent.iterdir()] == [p.name]                # 임시 파일이 남지 않는다


@pytest.mark.parametrize("data, why", [(b"{", "JSON"), (b'{"format": "x"}', "프로젝트 파일이 아니다"),
                                       (json.dumps({"format": PROJECT_FORMAT, "version": 99}).encode(), "버전")])
def test_project_store_rejects(data, why):
    with pytest.raises(ProjectFileError, match=why):
        ProjectStore.loads(data, "x.json")
