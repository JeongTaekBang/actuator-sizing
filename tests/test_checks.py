"""④ 점검 8개 — 판정 상태마다 한 예씩. 예상값의 근거는 각 시험의 주석(볼트 노트·쪽수)에 적었다.

실제 모델 정보 테이블(data/catalog)을 쓴다. 표가 바뀌어 예가 맞지 않게 되면 시험이 알려 준다.
"""
from dataclasses import replace

import pytest

from sizing.domain.checks import (ControlCheck, EnclosureCheck, FailSafeCheck, MotionCheck, MountingCheck,
                                  OpTimeCheck, PowerCheck, TorqueThrustCheck)
from sizing.domain.project import POLICY_NOAH_MOV, POLICY_UNSPECIFIED, SizingPolicy
from sizing.domain.status import Status
from tests.helpers import context, find, mt_tag, pt_tag

SF13 = SizingPolicy(name="SF 1.3", sf=1.3)
SF13_TOL1 = replace(SF13, shortfall_tol=0.01)


def run(check, catalog, tag, label, policy=POLICY_UNSPECIFIED, hz=60):
    return check.evaluate(context(catalog, tag, find(catalog, label, hz), policy, hz))


# ---------------------------------------------------------------- 맞는 밸브 (볼트 액추에이터.md 선정 포인트)
def test_motion_mismatch_fails(catalog):
    assert run(MotionCheck(), catalog, pt_tag(100), "MA02 1.5kW 19rpm").status is Status.FAIL
    assert run(MotionCheck(), catalog, mt_tag(10, lift_mm=30, pitch_mm=5), "NA028").status is Status.FAIL


def test_motion_90_ok_and_ext_angle(catalog):
    assert run(MotionCheck(), catalog, pt_tag(100), "NA028").status is Status.OK
    # 90°가 아니면 EXT 옵션, EXT 작동시간은 확인필요 (볼트 Noah NA.md). NA350은 ICO에서 EXT N/A
    v = run(MotionCheck(), catalog, pt_tag(100, angle=180), "NA028")
    assert v.status is Status.UNVERIFIED and v.needs_options == ("EXT",)
    assert run(MotionCheck(), catalog, pt_tag(100, angle=180), "NA350").status is Status.FAIL


# ---------------------------------------------------------------- 토크 / 추력 (전동 가이드 p.55–57, 볼트 견적.md)
def test_torque_short_fails_strict(catalog):
    # Flomatic 8in: 217 N·m × SF 1.3 = 282.1 > NA028 280 (볼트 Flomatic 6·8·12인치 BFV 460VAC 견적.md)
    v = run(TorqueThrustCheck(), catalog, pt_tag(217), "NA028", SF13)
    assert v.status is Status.FAIL and v.message == "토크 부족 280.0 < 282.1 N·m (0.7% 부족)"


def test_torque_short_within_tolerance_is_unverified(catalog):
    # NOAH는 실제 SF 1.29를 1.3으로 받았다 → 허용오차 1%면 확인필요 (2026-11-30 결정: 기본 0%, 프로젝트 칸)
    v = run(TorqueThrustCheck(), catalog, pt_tag(217), "NA028", SF13_TOL1)
    assert v.status is Status.UNVERIFIED
    assert v.message.startswith("출력 280.0 < 282.1 N·m") and "허용오차 1% 안" in v.message


def test_torque_ok_and_actual_sf(catalog):
    v = run(TorqueThrustCheck(), catalog, pt_tag(217), "NA038", SF13)
    assert v.status is Status.OK
    assert v.data["actual_sf"] == pytest.approx(380 / 217)     # 실제 SF = 출력 ÷ 원래 요구 (볼트 견적.md)


def test_na_modulating_uses_half_torque_unconfirmed(catalog):
    # NA modulating은 최대 토크의 50% 기준 (볼트 Noah NA.md Duty) — NOAH 확인 중이라 확인필요
    v = run(TorqueThrustCheck(), catalog, pt_tag(217, mode="MODULATING"), "NA060", SF13)
    assert v.status is Status.UNVERIFIED
    assert v.data["capacity"].nm == pytest.approx(600 * 0.5)
    assert run(TorqueThrustCheck(), catalog, pt_tag(217, mode="MODULATING"), "NA028", SF13).status is Status.FAIL


def test_mast_exceeded_fails(catalog):
    # 설정 토크(없으면 최대 토크) ≤ 밸브 MAST (전동 가이드 p.56–57)
    v = run(TorqueThrustCheck(), catalog, pt_tag(150, mast_nm=250), "NA028")
    assert v.status is Status.FAIL and "MAST" in v.message
    assert run(TorqueThrustCheck(), catalog, pt_tag(150, mast_nm=300), "NA028").status is Status.OK


def test_missing_torque_is_not_evaluable(catalog):
    a = replace(find(catalog, "NA028"), torque_nm=None)
    v = TorqueThrustCheck().evaluate(context(catalog, pt_tag(100), a))
    assert v.status is Status.NOT_EVALUABLE
    assert [(m.key, m.column) for m in v.missing] == [("NA028", "torque_nm")]


def test_multi_turn_conflicted_torque_table_is_unverified(catalog, ma72_tags):
    # 행 14: MA02 1.5 kW 19 rpm은 통과하지만 Rev G·GECK p.6 토크표 충돌(conflicts.csv) → 확인필요
    v = run(TorqueThrustCheck(), catalog, ma72_tags["10LBA01-AA101"], "MA02 1.5kW 19rpm", POLICY_NOAH_MOV)
    assert v.status is Status.UNVERIFIED and "출처 충돌" in v.message
    assert v.data["setting_ratio"] == pytest.approx(0.70)


def test_multi_turn_thrust_over_fails_even_at_1pct(catalog, ma72_tags):
    # 행 57: 46,053.8 kgf × 1.5 = 677 kN > MA05 F35 670 kN (GECK-Ver.A p.7). 1.04% 초과라 1%로도 불가
    tag = ma72_tags["11LAB02-AA002"]
    for pol in (POLICY_NOAH_MOV, replace(POLICY_NOAH_MOV, shortfall_tol=0.01)):
        v = run(TorqueThrustCheck(), catalog, tag, "MA05 22kW 72.5rpm", pol)
        assert v.status is Status.FAIL and "추력 부족" in v.message


def test_multi_turn_thrust_within_tolerance(catalog):
    kgf = 670 * 1.005 * 1000 / 9.8 / 1.5          # 설계 추력이 670 kN보다 0.5% 많게
    tag = mt_tag(100, thrust_kgf=kgf, lift_mm=100, pitch_mm=10)
    assert run(TorqueThrustCheck(), catalog, tag, "MA05 22kW 72.5rpm", POLICY_NOAH_MOV).status is Status.FAIL
    v = run(TorqueThrustCheck(), catalog, tag, "MA05 22kW 72.5rpm", replace(POLICY_NOAH_MOV, shortfall_tol=0.01))
    assert v.status is Status.UNVERIFIED and "허용오차 1% 안" in v.message


def test_multi_turn_thrust_unknown_base_is_not_evaluable(catalog):
    tag = mt_tag(10, thrust_kgf=1000, lift_mm=100, pitch_mm=10, flange="F10")    # MA02는 F14뿐
    assert run(TorqueThrustCheck(), catalog, tag, "MA02 1.5kW 19rpm").status is Status.NOT_EVALUABLE


# ---------------------------------------------------------------- 작동시간 (전동 가이드 p.60–61)
@pytest.mark.parametrize("op, want", [(None, Status.OK), ("< 30", Status.OK), ("< 20", Status.FAIL),
                                      ("30", Status.OK), ("10~20", Status.FAIL)])
def test_part_turn_op_time(catalog, op, want):
    # NA028 60 Hz 25초
    assert run(OpTimeCheck(), catalog, pt_tag(100, op_time=op), "NA028").status is want


def test_part_turn_op_time_50hz(catalog):
    assert run(OpTimeCheck(), catalog, pt_tag(100, op_time="< 28"), "NA028", hz=50).status is Status.FAIL


def test_part_turn_ext_op_time_is_unverified(catalog):
    assert run(OpTimeCheck(), catalog, pt_tag(100, angle=180, op_time="< 60"), "NA028").status is Status.UNVERIFIED


def test_multi_turn_op_time_with_margin(catalog, ma72_tags):
    # 행 14: 18.7초, 요구 '< 30' → 여유 10%로 27초까지
    tag = ma72_tags["10LBA01-AA101"]
    assert run(OpTimeCheck(), catalog, tag, "MA02 1.5kW 19rpm", POLICY_NOAH_MOV).status is Status.OK
    tight = mt_tag(23.9, lift_mm=35.6, pitch_mm=6, op_time="< 20")       # 20 × 0.9 = 18초 < 18.7초
    assert run(OpTimeCheck(), catalog, tight, "MA02 1.5kW 19rpm", POLICY_NOAH_MOV).status is Status.FAIL


def test_op_time_inputs_missing(catalog):
    assert run(OpTimeCheck(), catalog, mt_tag(10), "MA02 1.5kW 19rpm").status is Status.CLARIFY
    a = replace(find(catalog, "NA028"), op_time_60hz_s=None)
    assert OpTimeCheck().evaluate(context(catalog, pt_tag(100), a)).status is Status.NOT_EVALUABLE


# ---------------------------------------------------------------- 마운팅·스템 (볼트 견적.md 점검표, Noah NA.md)
def test_mounting_no_valve_flange_is_clarification(catalog):
    v = run(MountingCheck(), catalog, pt_tag(100), "NA028")
    assert v.status is Status.CLARIFY and "F10/F12" in v.message


def test_flange_mismatch_fails(catalog):
    # 볼트 MRC Global (UK) 견적: NA019는 F07·F10뿐이라 F12 밸브에서 뺐다
    v = run(MountingCheck(), catalog, pt_tag(160, flange="F12"), "NA019")
    assert v.status is Status.FAIL and "플랜지 불일치" in v.message


def test_flange_unknown_or_conflicted_is_unverified(catalog):
    v = run(MountingCheck(), catalog, pt_tag(1000, flange="F16"), "NA120")      # V2 전용, 치수표에 없다
    assert v.status is Status.UNVERIFIED and [m.column for m in v.missing] == ["flange_std"]
    v = run(MountingCheck(), catalog, pt_tag(1000, flange="F14"), "NA150")      # 브로셔·카탈로그 충돌
    assert v.status is Status.UNVERIFIED and "출처 충돌" in v.message


def test_part_turn_stem_over_is_deviation_but_not_for_ranking(catalog):
    # MRC UK: 스템 27 > SQ26 → bracket은 고객 scope (볼트 견적.md). 스템으로 액추에이터를 키우지 않는다
    v = run(MountingCheck(), catalog, pt_tag(160, flange="F12", stem_type="SQUARE", stem_mm=27), "NA028")
    assert v.status is Status.DEVIATION
    assert v.ranking_status is Status.OK


def test_part_turn_stem_ok_needs_bushing(catalog):
    # NA의 스템 가공은 Bush-SQ(square·key) 또는 Bush-STAR 옵션 (볼트 Noah NA.md Bushing)
    v = run(MountingCheck(), catalog, pt_tag(217, flange="F12", stem_type="KEY", stem_mm=28.6), "NA028")
    assert v.status is Status.OK and v.needs_options == ("Bush-SQ",)
    v = run(MountingCheck(), catalog, pt_tag(217, flange="F12", stem_type="STAR", stem_mm=20), "NA028")
    assert v.needs_options == ("Bush-STAR",)


def test_sa_square_only_by_inserts(catalog):
    # SA는 square 14 기본, 11·9 인서트 (GECK-Ver.A p.13 특징)
    assert run(MountingCheck(), catalog, pt_tag(40, flange="F05", stem_type="SQUARE", stem_mm=11),
               "SA005 ON-OFF").status is Status.OK
    assert run(MountingCheck(), catalog, pt_tag(40, flange="F05", stem_type="SQUARE", stem_mm=12),
               "SA005 ON-OFF").status is Status.DEVIATION


def test_stem_type_missing_is_clarification(catalog):
    assert run(MountingCheck(), catalog, pt_tag(100, flange="F10", stem_mm=20), "NA028").status is Status.CLARIFY


def test_multi_turn_stem_over_bore_fails(catalog):
    # multi-turn 스템이 베이스 보어를 넘으면 한 크기 올린다 (볼트 기어박스.md 사이징 순서, 전동 가이드 p.84)
    tag = mt_tag(5, lift_mm=30, pitch_mm=5, stem_mm=45, flange="F10")
    v = run(MountingCheck(), catalog, tag, "MA01 0.2kW 19rpm")
    assert v.status is Status.FAIL and "45 > 40" in v.message


def test_trace_relation_follows_the_result(catalog, ma72_tags):
    # 계산 근거 줄의 부등호는 결과를 따른다 (2026-12-01: 불가인데 '≤'로 적히던 것을 고쳤다 — 화면 산출 근거에 그대로 나온다)
    def line(v, key):
        return next(tl for tl in v.trace if tl.key == key)
    mast = line(run(TorqueThrustCheck(), catalog, pt_tag(150, mast_nm=250), "NA028"), "mast")
    assert mast.ok is False and " > " in mast.expr and "≤" not in mast.expr
    v = run(TorqueThrustCheck(), catalog, ma72_tags["11LAB02-AA002"], "MA05 22kW 72.5rpm", POLICY_NOAH_MOV)
    assert line(v, "thrust").ok is False and "> 670 kN" in line(v, "thrust").expr
    v = run(MountingCheck(), catalog, mt_tag(5, lift_mm=30, pitch_mm=5, stem_mm=45, flange="F10"), "MA01 0.2kW 19rpm")
    assert "45 mm > 40 mm" in line(v, "stem").expr
    ok = line(run(TorqueThrustCheck(), catalog, pt_tag(150, mast_nm=300), "NA028"), "mast")
    assert ok.ok is True and " ≤ " in ok.expr


# ---------------------------------------------------------------- 전원 (electrical.csv, 볼트 Noah NA.md·SA.md)
def test_power_missing_is_clarification(catalog):
    assert run(PowerCheck(), catalog, pt_tag(100), "NA028").status is Status.CLARIFY


@pytest.mark.parametrize("label, power, want", [
    ("NA028", "220VDC", Status.FAIL),            # 220VDC는 NA·SA 모두 만들지 않는다
    ("NA028", "380V 3상 60Hz", Status.OK),
    ("NA028", "460V 3상 60Hz", Status.UNVERIFIED),   # 카탈로그에 없는 전압 → NOAH 확인
    ("NA028", "24V 1상", Status.UNVERIFIED),          # AC24V 가능 여부 빈 칸
    ("NA100", "24VDC", Status.FAIL),             # GECK p.18 '–'
    ("SA005 ON-OFF", "380V 3상", Status.FAIL),   # SA는 1상만
    ("SA005L SCP", "24V 1상", Status.FAIL),      # SCP 타입 AC24V '–'
])
def test_power(catalog, label, power, want):
    assert run(PowerCheck(), catalog, pt_tag(40, power=power), label).status is want


def test_na_dc24v_is_an_option(catalog):
    v = run(PowerCheck(), catalog, pt_tag(100, power="24VDC"), "NA028")
    assert v.status is Status.OK and v.needs_options == ("DC24V",)


def test_ma_frequency_must_match_row(catalog):
    tag = mt_tag(10, lift_mm=30, pitch_mm=5, power="380V 3상 50Hz")
    assert run(PowerCheck(), catalog, tag, "MA02 1.5kW 19rpm").status is Status.FAIL


# ---------------------------------------------------------------- 외함 (enclosure.csv, 볼트 방폭 인증.md, Noah SA.md)
def test_dust_zone_fails(catalog):
    assert run(EnclosureCheck(), catalog, pt_tag(100, ex="Zone 21"), "NA028").status is Status.FAIL


def test_sa003_has_no_ex_model(catalog):
    assert run(EnclosureCheck(), catalog, pt_tag(20, ex="Ex d IIB T4"), "SA003 ON-OFF").status is Status.FAIL


def test_ex_group_and_temperature_class(catalog):
    # SA-X는 Ex d IIB T6 (GECK p.15), NA는 EXP 옵션 Ex d IIC T4 (GECK p.18)
    assert run(EnclosureCheck(), catalog, pt_tag(40, ex="Ex d IIC T4"), "SA005X EXP").status is Status.FAIL
    assert run(EnclosureCheck(), catalog, pt_tag(40, ex="Ex d IIB T4"), "SA005X EXP").status is Status.OK
    assert run(EnclosureCheck(), catalog, pt_tag(100, ex="Ex d IIB T6"), "NA028").status is Status.FAIL
    v = run(EnclosureCheck(), catalog, pt_tag(100, ex="Ex d IIB T4"), "NA028")
    assert v.status is Status.OK and v.needs_options == ("EXP",)


def test_ip(catalog):
    assert run(EnclosureCheck(), catalog, pt_tag(100, ip="IP67"), "NA028").status is Status.OK
    assert run(EnclosureCheck(), catalog, pt_tag(100, ip="IP68"), "NA028").status is Status.UNVERIFIED   # 옵션, 가격 미확인
    assert run(EnclosureCheck(), catalog, pt_tag(40, ip="IP68"), "SA005 ON-OFF").status is Status.DEVIATION  # IP68 없음
    assert run(EnclosureCheck(), catalog, mt_tag(10, lift_mm=30, pitch_mm=5),
               "MA02 1.5kW 19rpm").status is Status.OK                                              # 요구 없음


def test_ambient(catalog):
    assert run(EnclosureCheck(), catalog, pt_tag(100, ambient=(None, 80)), "NA028").status is Status.FAIL
    v = run(EnclosureCheck(), catalog, pt_tag(100, ambient=(-30, None)), "NA028")    # 저온 -40 옵션
    assert v.status is Status.OK and v.needs_options == ("-40",)
    assert run(EnclosureCheck(), catalog, pt_tag(40, ambient=(-30, None)), "SA005 ON-OFF").status is Status.FAIL
    # SA-X 방폭은 KCs 인증서 범위 −20~+55 °C와 카탈로그 70 °C가 다르다 (conflicts.csv)
    v = run(EnclosureCheck(), catalog, pt_tag(40, ex="Ex d IIB T4", ambient=(None, 60)), "SA005X EXP")
    assert v.status is Status.UNVERIFIED


# ---------------------------------------------------------------- Duty·제어 (볼트 Noah SA.md 모델 표기)
def test_sa_modulating_needs_pcu_type(catalog):
    assert run(ControlCheck(), catalog, pt_tag(40, mode="MODULATING"), "SA005 ON-OFF").status is Status.FAIL
    v = run(ControlCheck(), catalog, pt_tag(40, mode="MODULATING"), "SA005L PCU")
    assert v.status is Status.OK and v.needs_options == ()


def test_na_modulating_is_pcu_option(catalog):
    v = run(ControlCheck(), catalog, pt_tag(100, mode="MODULATING"), "NA028")
    assert v.status is Status.OK and v.needs_options == ("PCU+PIU",)


def test_option_unknown_or_na(catalog):
    # MA 옵션은 ICO에 없다 → 확인필요. SA003 LCU는 ICO N/A → 불가
    tag = mt_tag(10, lift_mm=30, pitch_mm=5, control="Modbus")
    assert run(ControlCheck(), catalog, tag, "MA02 1.5kW 19rpm").status is Status.UNVERIFIED
    assert run(ControlCheck(), catalog, pt_tag(20, control="LCU"), "SA003 ON-OFF").status is Status.FAIL


# ---------------------------------------------------------------- Fail-safe (볼트 Noah NA.md·SA.md, 사양 검토.md)
@pytest.mark.parametrize("label, fail, ex, want", [
    ("NA028", "LAST", None, Status.OK),                   # 스프링이 없어 정전 시 제자리
    ("SA005 ON-OFF", "CLOSE", None, Status.FAIL),         # SA는 L 모델 SCP 타입이어야 한다
    ("SA005L SCP", "CLOSE", None, Status.OK),
    ("SA005L SCP", "CLOSE", "Ex d IIB T4", Status.UNVERIFIED),   # 방폭 SCP의 KCs 범위 확인필요
    ("NA028", "CLOSE", "Ex d IIB T4", Status.FAIL),       # NA의 SCP는 방폭 인증이 없다
    ("NA100", "CLOSE", None, Status.FAIL),                # SCP는 NA080까지 (ICO N/A)
])
def test_fail_safe_part_turn(catalog, label, fail, ex, want):
    assert run(FailSafeCheck(), catalog, pt_tag(40, fail=fail, ex=ex), label).status is want


def test_na_scp_option(catalog):
    v = run(FailSafeCheck(), catalog, pt_tag(100, fail="OPEN"), "NA028")
    assert v.status is Status.OK and v.needs_options == ("SCP",)


def test_ma_has_no_fail_safe(catalog):
    tag = mt_tag(10, lift_mm=30, pitch_mm=5, fail="CLOSE")
    assert run(FailSafeCheck(), catalog, tag, "MA02 1.5kW 19rpm").status is Status.FAIL
