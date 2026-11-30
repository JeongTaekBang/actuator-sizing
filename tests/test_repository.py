"""프로젝트 워크북 읽기 — 해석하지 못한 칸은 추정하지 않고 `[오류] 시트 n행`으로 모은다."""
import pytest

from sizing import workbook_schema as W
from sizing.domain.project import POLICY_NOAH_MOV
from sizing.repository import ProjectWorkbook
from tools.make_input_template import build


def _workbook(tmp_path, project=None, mt_rows=(), pt_rows=()):
    """빈 양식(tools/make_input_template.build)에 줄을 채워 저장한다. 줄은 {내부 이름: 값}."""
    wb = build(project or {})
    for sheet, cols, rows in ((W.SHEET_MT, W.MT_COLUMNS, mt_rows), (W.SHEET_PT, W.PT_COLUMNS, pt_rows)):
        col = {key: i for i, (_h, key) in enumerate(cols, 1)}
        for r, row in enumerate(rows, start=2):
            for key, v in row.items():
                wb[sheet].cell(r, col[key], v)
    p = tmp_path / "project.xlsx"
    wb.save(p)
    return ProjectWorkbook(p).load()


GOOD_PT = {"tag": "PT-1", "type": "BALL", "torque_nm": 100, "flange": "F10"}
GOOD_MT = {"tag": "MT-1", "type": "GATE", "torque_kgm": 10, "lift": 30, "pitch": 5, "start": 1}


# ---------------------------------------------------------------- 고정 워크북
def test_ma72_workbook(ma72):
    p = ma72.project
    assert len(p.tags) == 72 and ma72.errors == []
    assert p.policy_multi.name == POLICY_NOAH_MOV.name and p.policy_multi.sf == 1.5
    assert p.policy_multi.shortfall_tol == 0.0          # 칸이 없던 옛 워크북은 0(엄격)으로 읽는다
    assert str(ma72.common_power) == "380V 3상 60Hz"
    assert all(t.valve.stem.rising is True for t in p.tags)     # 양식-2 'Y / N' = rising


def test_part_turn_workbook(part_turn):
    p = part_turn.project
    assert len(p.tags) == 10 and part_turn.errors == []
    assert (p.policy_part.name, p.policy_part.sf) == ("직접 입력", 1.3)
    mrc = next(t for t in p.tags if t.tag.startswith("MRC UK"))
    assert str(part_turn.power_for(mrc)) == "230V 1상 50Hz"       # 태그 전원이 공통값보다 먼저


# ---------------------------------------------------------------- 부족 허용오차 칸 (2026-11-30 결정)
def test_shortfall_tolerance_from_project_sheet(tmp_path):
    lp = _workbook(tmp_path, {"mt_preset": "NOAH MOV 관행", "mt_shortfall_tol": 1, "pt_shortfall_tol": 0.5},
                   mt_rows=[GOOD_MT], pt_rows=[GOOD_PT])
    assert lp.errors == []
    assert lp.project.policy_multi.name == "NOAH MOV 관행" and lp.project.policy_multi.sf == 1.5
    assert lp.project.policy_multi.shortfall_tol == pytest.approx(0.01)
    assert lp.project.policy_part.shortfall_tol == pytest.approx(0.005)


def test_default_tolerance_is_strict(tmp_path):
    lp = _workbook(tmp_path, pt_rows=[GOOD_PT])
    assert lp.project.policy_part.shortfall_tol == 0.0 and lp.project.policy_multi.shortfall_tol == 0.0


@pytest.mark.parametrize("value", [10, -1])
def test_tolerance_out_of_range_is_error(tmp_path, value):
    lp = _workbook(tmp_path, {"pt_shortfall_tol": value}, pt_rows=[GOOD_PT])
    assert any("Part-turn 부족 허용오차" in e and "밖" in e for e in lp.errors)
    assert lp.project.policy_part.shortfall_tol == 0.0


# ---------------------------------------------------------------- 입력 오류는 모은다
def test_input_errors_are_collected_with_row_numbers(tmp_path):
    lp = _workbook(tmp_path, pt_rows=[
        {**GOOD_PT, "type": "WIDGET"},                                  # 2행
        {**GOOD_PT, "torque_kgm": 10},                                  # 3행: N.m·kg.m 둘 다
        {**GOOD_PT, "op_time": "빠르게"},                                # 4행
        {**GOOD_PT, "torque_nm": None},                                 # 5행: 토크 없음
        {**GOOD_PT, "type": "GATE"},                                    # 6행: multi-turn 밸브
    ])
    errs = "\n".join(lp.errors)
    assert "Part-turn 2행: 밸브 Type 'WIDGET'" in errs
    assert "Part-turn 3행: Torque를 N.m와 kg.m 둘 다" in errs
    assert "Part-turn 4행: 작동시간 표기를 해석할 수 없다" in errs
    assert "Part-turn 5행: 요구 토크가 없다" in errs
    assert "Part-turn 6행: GATE는 multi-turn 밸브인데 'Part-turn' 시트에 있다" in errs
    assert len(lp.project.tags) == 4          # 해석할 수 없는 Type 줄만 빠지고 나머지는 결과에 오류와 함께 남는다


def test_rising_rotating_notation(tmp_path):
    # 양식-2는 Rising/Rotating을 한 칸에 'Y / N'으로 적는다. 'N / Y'는 rotating stem → non-thrust 베이스
    lp = _workbook(tmp_path, mt_rows=[{**GOOD_MT, "rising": "Y / N"}, {**GOOD_MT, "tag": "MT-2", "rising": "N / Y"},
                                      {**GOOD_MT, "tag": "MT-3", "rising": "Y / Y"}])
    rising = [t.valve.stem.rising for t in lp.project.tags]
    assert rising == [True, False, None]
    assert any("Multi-turn 4행: Rising/Rotating 'Y / Y'" in e for e in lp.errors)


def test_unknown_preset_is_error(tmp_path):
    lp = _workbook(tmp_path, {"mt_preset": "마음대로"}, mt_rows=[GOOD_MT])
    assert any("사이징 상수 '마음대로'" in e for e in lp.errors)


def test_missing_header_is_error(tmp_path):
    wb = build({})
    wb[W.SHEET_PT].cell(1, 2, "Tag")        # 'Tag No' 머리글을 바꿔 버린다
    p = tmp_path / "bad_header.xlsx"
    wb.save(p)
    lp = ProjectWorkbook(p).load()
    assert any("머리글에 없는 열" in e and "Tag No" in e for e in lp.errors)


def test_direct_policy(tmp_path):
    lp = _workbook(tmp_path, {"mt_preset": "직접 입력", "mt_sf": 1.25, "mt_margin": 10, "mt_step": 5,
                              "mt_time_margin": 10, "time_tol": 10}, mt_rows=[GOOD_MT])
    p = lp.project.policy_multi
    assert (p.sf, p.torque_margin, p.setting_step, p.op_time_margin, p.op_time_tol) == \
        (1.25, pytest.approx(0.10), pytest.approx(0.05), pytest.approx(0.10), pytest.approx(0.10))
