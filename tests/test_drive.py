"""구동 조합(DirectDrive) — 밸브 쪽에서 본 작동시간·플랜지·스템 한도·추력."""
from dataclasses import replace

import pytest

from sizing.domain.drive import DirectDrive
from sizing.domain.project import Motion, Stem, Valve
from tests.helpers import find


def _pt_valve(angle=90.0, drive=None, size=None, flange=None):
    return Valve("BALL", Motion.PART_TURN, flange=flange, stem=Stem(drive, size), angle_deg=angle)


def _mt_valve(lift=35.6, pitch=6, starts=1, rising=True, flange=None, stem=None):
    return Valve("GATE", Motion.MULTI_TURN, flange=flange, lift_mm=lift,
                 stem=Stem("THREAD", stem, None, pitch, starts, rising))


# ---------------------------------------------------------------- 작동시간
def test_part_turn_op_time_by_hz(catalog):
    # NA028: GECK-Ver.A p.18 제원 90° 작동시간 50 Hz 29초, 60 Hz 25초
    d = DirectDrive(find(catalog, "NA028"))
    assert d.operating_time(_pt_valve(), 60).seconds == 25
    assert d.operating_time(_pt_valve(), 50).seconds == 29
    assert d.operating_time(_pt_valve(), 60).confidence == "확인"


def test_part_turn_non_90_is_ext_and_unconfirmed(catalog):
    # 90°가 아니면 EXT 옵션. EXT 작동시간은 비례 가정이고 확인필요 (볼트 Noah NA.md 선정 포인트)
    op = DirectDrive(find(catalog, "NA028")).operating_time(_pt_valve(angle=180), 60)
    assert op.seconds == pytest.approx(25 * 180 / 90)
    assert op.confidence == "확인필요"


def test_part_turn_missing_op_time_reports_the_blank_cell(catalog):
    a = replace(find(catalog, "NA028"), op_time_60hz_s=None)
    op = DirectDrive(a).operating_time(_pt_valve(), 60)
    assert op.seconds is None
    assert [(m.table, m.key, m.column) for m in op.missing] == [("actuator_na", "NA028", "op_time_60hz_s")]


def test_multi_turn_op_time_form2_row14(catalog):
    # 양식-2 Y열 행 14: 5.9333 turns ÷ 19 rpm × 60 = 18.737초
    op = DirectDrive(find(catalog, "MA02 1.5kW 19rpm")).operating_time(_mt_valve(), 60)
    assert op.seconds == pytest.approx(35.6 / 6 / 19 * 60)
    assert round(op.seconds, 3) == 18.737


def test_multi_turn_without_turns_is_clarification_input(catalog):
    op = DirectDrive(find(catalog, "MA02 1.5kW 19rpm")).operating_time(_mt_valve(lift=None), 60)
    assert op.seconds is None and not op.missing


# ---------------------------------------------------------------- 플랜지
def test_output_flanges(catalog):
    assert DirectDrive(find(catalog, "NA028")).output_flanges(_pt_valve()) == ("F10", "F12")
    assert DirectDrive(find(catalog, "NA120")).output_flanges(_pt_valve()) is None      # 빈 칸 = 미확인
    ma04 = [a for a in catalog.multi_turn if a.model == "MA04"][0]
    assert DirectDrive(ma04).output_flanges(_mt_valve()) == ("F25", "F30")


# ---------------------------------------------------------------- 스템 한도
@pytest.mark.parametrize("drive, limit, basis", [("SQUARE", 26, "square 최대"), ("STAR", 26, "square 최대"),
                                                 ("KEY", 32, "key 최대")])
def test_part_turn_stem_limit(catalog, drive, limit, basis):
    # NA028: square 26, key 32 (볼트 Noah NA.md 플랜지·스템 최대치)
    lim = DirectDrive(find(catalog, "NA028")).stem_limit(_pt_valve(drive=drive, size=20))
    assert (lim.limit_mm, lim.basis) == (limit, basis)


def test_part_turn_stem_limit_unknowns(catalog):
    assert DirectDrive(find(catalog, "NA028")).stem_limit(_pt_valve(size=20)).basis == "스템 형태 미입력"
    lim = DirectDrive(find(catalog, "NA120")).stem_limit(_pt_valve(drive="SQUARE", size=20))
    assert lim.limit_mm is None and [m.column for m in lim.missing] == ["stem_square_max_mm"]


def test_multi_turn_stem_thrust_and_non_thrust_base(catalog):
    # MA01 F10: Thrust 베이스 screw 40, Non-thrust 베이스 key 30 (GECK-Ver.A p.7)
    d = DirectDrive(find(catalog, "MA01 0.2kW 19rpm"))
    assert d.stem_limit(_mt_valve(rising=True)).limit_mm == 40
    assert d.stem_limit(_mt_valve(rising=False)).limit_mm == 30
    assert d.stem_limit(_mt_valve(rising=None)).limit_mm == 40       # 모르면 lift가 있으니 thrust


def test_ma04_base_choice_by_torque(catalog):
    # MA04는 플랜지가 둘이다. 최대 토크 1750 N·m를 넘으면 F30 (actuator_ma_base.csv 비고, GECK-Ver.A p.7)
    rows = [a for a in catalog.multi_turn if a.model == "MA04"]
    seen = set()
    for a in rows:
        want = "F25" if a.max_torque_nm <= 1750 else "F30"
        assert a.base_for(None).flange == want, a.label
        seen.add(want)
    assert seen == {"F25", "F30"}
    assert rows[0].base_for("F30").flange == "F30"
    assert rows[0].base_for("F14") is None


def test_max_thrust(catalog):
    assert DirectDrive(find(catalog, "MA01 0.2kW 19rpm")).max_thrust(_mt_valve()).kn == 67
    assert DirectDrive(find(catalog, "MA02 1.5kW 19rpm")).max_thrust(_mt_valve(flange="F10")) is None
    assert DirectDrive(find(catalog, "NA028")).max_thrust(_pt_valve()) is None
