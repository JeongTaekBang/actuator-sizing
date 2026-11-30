"""① 입력 객체 — 칸 글자 해석과 사이징 상수(SizingPolicy)."""
import pytest

from sizing.domain.project import (POLICY_NOAH_MOV, POLICY_UNSPECIFIED, ExReq, Motion, OpTimeReq, PowerSupply,
                                   SizingPolicy, Stem, Valve, motion_for, parse_control, parse_fail_action,
                                   parse_mode)
from sizing.domain.quantity import Torque


# ---------------------------------------------------------------- 작동시간 표기 세 가지
@pytest.mark.parametrize("text", ["< 15", "<15", "<= 15", "≤ 15", "max 15", "MAX. 15", "< 15초"])
def test_op_time_max(text):
    r = OpTimeReq.parse(text)
    assert (r.kind, r.lo, r.hi) == ("max", None, 15.0)


@pytest.mark.parametrize("text", ["30", "30초", "30 sec", "30s", 30])
def test_op_time_target(text):
    r = OpTimeReq.parse(text)
    assert (r.kind, r.lo, r.hi) == ("target", 30.0, 30.0)


@pytest.mark.parametrize("text", ["20~40", "20-40", "20 – 40", "20 to 40"])
def test_op_time_range(text):
    r = OpTimeReq.parse(text)
    assert (r.kind, r.lo, r.hi) == ("range", 20.0, 40.0)


@pytest.mark.parametrize("text", [None, "", "  "])
def test_op_time_none(text):
    r = OpTimeReq.parse(text)
    assert r.kind == "none" and r.window(0.2) == (None, None)


def test_op_time_unreadable_is_error_not_guess():
    with pytest.raises(ValueError):
        OpTimeReq.parse("빠르게")


def test_op_time_windows():
    # 목표 표기는 ± 허용범위 (전동 가이드 p.60: 보통 ±10–20%)
    lo, hi = OpTimeReq.parse("30").window(0.2)
    assert lo == pytest.approx(24) and hi == pytest.approx(36)
    assert OpTimeReq.parse("< 15").window(0.2) == (None, 15.0)
    assert OpTimeReq.parse("20~40").window(0.2) == (20.0, 40.0)


# ---------------------------------------------------------------- turns = lift ÷ (pitch × start)
def test_turns_form2_row14():
    # 양식-2 X열 행 14: lift 35.6, pitch 6, start 1 → 5.9333 (전동 가이드 p.70–71)
    v = Valve("ANGLE GLOBE", Motion.MULTI_TURN, lift_mm=35.6, stem=Stem("THREAD", 36, "TR / LH", 6, 1, True))
    assert v.turns == pytest.approx(5.9333, abs=1e-4)


def test_turns_lead_is_pitch_times_start():
    v = Valve("GATE", Motion.MULTI_TURN, lift_mm=40, stem=Stem("THREAD", 30, None, 5, 2, True))
    assert v.turns == pytest.approx(40 / (5 * 2))


def test_turns_given_wins_and_missing_pitch_is_none():
    assert Valve("GATE", Motion.MULTI_TURN, lift_mm=40, turns_given=12.5,
                 stem=Stem("THREAD", 30, None, 5, 1, True)).turns == 12.5
    assert Valve("GATE", Motion.MULTI_TURN, lift_mm=40, stem=Stem("THREAD", 30)).turns is None


# ---------------------------------------------------------------- 전원·방폭·MODE·fail action
@pytest.mark.parametrize("text, want", [
    ("380V 3상 60Hz", (380, "3", 60)),
    ("220V 1상", (220, "1", None)),
    ("230V 1상 50Hz", (230, "1", 50)),
    ("460V 3PH 60HZ", (460, "3", 60)),
    ("24VDC", (24, "DC", None)),
    ("DC24V", (24, "DC", None)),
    ("110V 단상", (110, "1", None)),
])
def test_power_parse(text, want):
    p = PowerSupply.parse(text)
    assert (p.voltage, p.phase, p.hz) == want


def test_power_blank_and_errors():
    assert PowerSupply.parse("") is None
    with pytest.raises(ValueError):
        PowerSupply.parse("380V")        # 상이 없다 — 추정하지 않는다
    with pytest.raises(ValueError):
        PowerSupply.parse("삼상")         # 전압이 없다


def test_ex_parse():
    # 가스 구역과 분진 구역을 가른다 (볼트 방폭 인증.md)
    assert not ExReq.parse("").required and not ExReq.parse("비방폭").required and not ExReq.parse("-").required
    e = ExReq.parse("Ex d IIB T4")
    assert (e.area, e.group, e.tclass) == ("gas", "IIB", 4)
    assert ExReq.parse("Zone 21").area == "dust"
    assert ExReq.parse("Ex tb IIIC T135°C").area == "dust"


@pytest.mark.parametrize("text, want", [("", "ON-OFF"), ("ON/OFF", "ON-OFF"), ("INCHING", "INCHING"),
                                        ("Modulating", "MODULATING"), ("PCU", "MODULATING"), ("비례제어", "MODULATING")])
def test_mode(text, want):
    assert parse_mode(text) == want


def test_mode_unknown_is_error():
    with pytest.raises(ValueError):
        parse_mode("TWO-SPEED")


@pytest.mark.parametrize("text, want", [("", "NONE"), ("-", "NONE"), ("LAST", "LAST"), ("제자리", "LAST"),
                                        ("F/C", "CLOSE"), ("fail close", "CLOSE"), ("F/O", "OPEN")])
def test_fail_action(text, want):
    assert parse_fail_action(text) == want


def test_fail_action_unknown_is_error():
    with pytest.raises(ValueError):
        parse_fail_action("ESD")


def test_control_words_to_ico_codes():
    assert parse_control("PCU") == {"PCU+PIU"}
    assert parse_control("4-20mA feedback") == {"CPT+PIU"}
    assert parse_control("Modbus RTU") == {"Modbus, Profibus"}
    assert parse_control(None) == frozenset()


@pytest.mark.parametrize("text, want", [("GATE", Motion.MULTI_TURN), ("ANGLE GLOBE", Motion.MULTI_TURN),
                                        ("BUTTERFLY", Motion.PART_TURN), ("ball", Motion.PART_TURN),
                                        ("PLUG", Motion.PART_TURN), ("CHECK", None), (None, None)])
def test_motion_for(text, want):
    # 나사 스템 밸브는 multi-turn, ball·butterfly·plug는 part-turn (볼트 액추에이터.md, 전동 가이드 p.8–11)
    assert motion_for(text) is want


# ---------------------------------------------------------------- 사이징 상수
def test_unspecified_policy_adds_no_sf():
    # 전동 가이드 p.55: SF는 지정될 때만 더한다
    p = POLICY_UNSPECIFIED
    assert p.sf is None and p.sf_value == 1.0
    assert p.required_capacity(Torque(100)).nm == pytest.approx(100)
    assert p.setting_ratio(Torque(100), Torque(200)) is None


def test_noah_mov_selection_rule_form2_row14():
    # docs/DESIGN.md 검증 예: 23.9 × 1.5 = 35.85 kg·m, ÷ 0.9 = 39.83 kg·m
    raw = Torque.from_kgm(23.9)
    assert POLICY_NOAH_MOV.design(raw).kgm == pytest.approx(23.9 * 1.5)
    assert round(POLICY_NOAH_MOV.required_capacity(raw).kgm, 2) == 39.83


def test_noah_mov_setting_ceil_rule_row14():
    # 35.85 ÷ 55.10 = 65.06% → 5% 올림 70% (NOAH 실선정 65%는 예외, NOAH에 물을 것)
    r = POLICY_NOAH_MOV.setting_ratio(Torque.from_kgm(23.9), Torque(540))
    assert r == pytest.approx(0.70)


def test_setting_ratio_on_step_boundary_is_not_rounded_up():
    p = SizingPolicy(setting_step=0.05)
    assert p.setting_ratio(Torque(65), Torque(100)) == pytest.approx(0.65)


def test_min_design_torque_floor():
    # 양식-2: 토크 × 1.5가 2 kg·m보다 작은 14줄은 모두 2 kg·m로 덮어썼다
    raw = Torque.from_kgm(1.0)
    assert POLICY_NOAH_MOV.design(raw).kgm == pytest.approx(2.0)
    assert POLICY_NOAH_MOV.required_capacity(raw).kgm == pytest.approx(2.0 / 0.9)


def test_op_time_margin_only_for_max_notation():
    # '< N' 상한은 N × (1 − 여유)로 본다. 목표·범위 표기에는 여유를 두지 않는다
    p = POLICY_NOAH_MOV
    assert p.op_time_window(OpTimeReq.parse("< 30")) == (None, pytest.approx(27.0))
    lo, hi = p.op_time_window(OpTimeReq.parse("30"))
    assert (lo, hi) == (pytest.approx(24.0), pytest.approx(36.0))
    assert p.op_time_window(OpTimeReq.parse("20~40")) == (20.0, 40.0)


def test_noah_mov_is_marked_unconfirmed():
    assert POLICY_NOAH_MOV.confidence == "확인필요"
    assert POLICY_NOAH_MOV.shortfall_tol == 0.0
