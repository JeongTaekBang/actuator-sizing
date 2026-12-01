"""판단 단위 시험 — 작은 구성 모델로 규칙마다 본다."""

import pytest

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import Configurator
from sizing.domain.matching import Matcher
from sizing.domain.pricing import PriceBook, won
from sizing.domain.requirement import Requirement, SafetyFactor, Settings, ValveLine
from sizing.domain.status import Status
from sizing.domain.units import force_to_kn, nm_to, torque_to_nm
from sizing.domain.values import NA


def speed(size, kw, rpm, torque, hz="60"):
    return {"size": size, "phase": "3", "motor_kw": kw, "frequency_hz": hz, "rpm": rpm, "max_torque_nm": torque,
            "rated_torque_nm": None, "torque_source": "T"}


TABLES = {
    "ActuatorRanges": [{"range": "MA", "name_external": "Noah MA", "turn_type": "Multi-turn"}],
    "Actuators": [{"size": "MA01", "range": "MA", "flanges": ("F10",)}, {"size": "MA02", "range": "MA", "flanges": ("F14",)}],
    "ActuatorSpeeds": [speed("MA01", 0.2, 19, 75), speed("MA01", 0.4, 19, 150), speed("MA01", 0.4, 43, 101),
                       speed("MA02", 0.75, 19, 390)],
    "Couplings": [
        {"coupling": "MA01 F10 THRUST", "owner": "MA01", "flange": "F10", "coupling_type": "thrust", "max_dim_mm": 40,
         "max_torque_nm": None, "max_thrust_kn": 67, "source": "B"},
        {"coupling": "MA01 F10 NON-THRUST", "owner": "MA01", "flange": "F10", "coupling_type": "non-thrust",
         "max_dim_mm": 30, "max_torque_nm": 138, "max_thrust_kn": NA, "source": "B"},
        {"coupling": "MA02 F14 THRUST", "owner": "MA02", "flange": "F14", "coupling_type": "thrust", "max_dim_mm": 58,
         "max_torque_nm": None, "max_thrust_kn": 125, "source": "B"},
    ],
    "PowerSupplies": [{"range": "MA", "voltage_v": 380.0, "phase": "3", "frequency_hz": "60", "availability": "표준"}],
    "Options": [{"option": "PCU", "group": "control"}, {"option": "EXP", "group": "enclosure"},
                {"option": "SCP", "group": "control"}],
    "OptionAvailability": [{"size": "MA01", "option": "PCU", "available": "Y"}, {"size": "MA01", "option": "EXP", "available": "Y"},
                           {"size": "MA02", "option": "PCU", "available": "Y"}, {"size": "MA02", "option": "EXP", "available": "Y"}],
    "Exclusions": [{"rule": "X1", "when": "option=EXP", "then_not": "option=SCP", "reason": "SCP는 방폭 인증이 없다"}],
}
PRICES = {
    "ActuatorPrices": [{"size": "MA01", "motor_kw": 0.4, "price_krw": 1883000}, {"size": "MA02", "motor_kw": 0.75, "price_krw": 2175000}],
    "OptionPrices": [{"option": "PCU", "size": "*", "price_krw": 200000}],
    "Customers": [{"customer": "*", "multiplier": 1.25}],
}


@pytest.fixture
def catalog() -> Catalog:
    return Catalog(TABLES)


def req(**line) -> Requirement:
    base = dict(line_id="1", seating_torque_nm=100.0, number_of_turns=30.0, stroke_time_s=80.0)
    settings = Settings(safety={("Multi", "Isolating"): SafetyFactor(seating_pct=20)}, voltage_v=380.0)
    return Requirement(ValveLine(**{**base, **line}), settings)


def by_label(result, label):
    return next(m for m in result.matches + result.rejected if m.label == label)


def test_units_one_place() -> None:
    assert torque_to_nm(10, "kgf.m") == pytest.approx(98.0)
    assert force_to_kn(1000, "kgf") == pytest.approx(9.8)
    assert nm_to(98, "kgf.m") == pytest.approx(10)


def test_required_torque_and_time_window() -> None:
    r = req()
    assert r.required_seating_torque_nm == pytest.approx(120.0)
    assert r.stroke_time_window == (40.0, 120.0)


def test_torque_time_and_non_thrust_cap(catalog) -> None:
    res = Matcher(catalog).match(req())                                                 # 추력 없음 → non-thrust 베이스
    assert by_label(res, "MA01 0.2kW 19rpm").status is Status.FAIL                    # 75 < 120
    capped = by_label(res, "MA01 0.4kW 19rpm")
    assert capped.values["CbRatedTorque"] == 138                                        # min(모터 150, Non-Thrust 최대 138)
    assert capped.status is Status.OK
    assert capped.values["StrokeTimeResult"] == pytest.approx(30 / 19 * 60)
    assert by_label(res, "MA01 0.4kW 43rpm").status is Status.FAIL                     # min(101, 138) < 120
    assert by_label(res, "MA02 0.75kW 19rpm").status is Status.OK
    assert res.best.label == "MA01 0.4kW 19rpm", "가격이 없으면 정격 토크가 작은 쪽이 먼저다"


def test_thrust_base_torque_limit_unknown_is_check(catalog) -> None:
    m = by_label(Matcher(catalog).match(req(seating_thrust_kn=10.0)), "MA01 0.4kW 19rpm")
    assert m.values["CbRatedTorque"] == 150                                             # Thrust 베이스는 토크로 자르지 않는다
    assert any(c.status is Status.CHECK and "최대 토크 미확인" in c.message for c in m.checks)


def test_percent_of_seating_uses_valve_torque_before_sf(catalog) -> None:
    m = by_label(Matcher(catalog).match(req()), "MA02 0.75kW 19rpm")
    assert m.values["RatedTorqueSafetyFactorResult"] == pytest.approx(390.0)          # 390 ÷ 100 × 100 (SST)


def test_stroke_time_outside_window_fails(catalog) -> None:
    res = Matcher(catalog).match(req(stroke_time_s=40.0))                               # 20–60 s, 19 rpm = 94.7 s
    assert by_label(res, "MA02 0.75kW 19rpm").status is Status.FAIL


def test_missing_turns_is_clarify(catalog) -> None:
    res = Matcher(catalog).match(req(number_of_turns=None))
    assert by_label(res, "MA02 0.75kW 19rpm").status is Status.CLARIFY
    assert any("Turns" in i for i in res.input_issues)


def test_thrust_and_resultant_thrust(catalog) -> None:
    res = Matcher(catalog).match(req(seating_thrust_kn=100.0))
    m = by_label(res, "MA02 0.75kW 19rpm")
    low = [c for c in m.checks if c.name == "Low thrust"][0]
    assert low.status is Status.OK                                                      # 125 ≥ 120
    assert m.values["ResultantThrustResult"] == pytest.approx(100 * 390 / 100)          # ISG p.67–72, SST로 확인
    assert any(c.name == "Resultant thrust" and c.status is Status.CHECK for c in m.checks)


def test_modulating_uses_half_of_max(catalog) -> None:
    r = Requirement(req().line, req().settings.with_(duty="Modulating",
                                                     safety={("Multi", "Modulating"): SafetyFactor(seating_pct=20)}))
    m = by_label(Matcher(catalog).match(r), "MA02 0.75kW 19rpm")
    assert m.values["CbRatedModulatingTorque"] == pytest.approx(195)
    assert m.status is Status.OK                                                        # 195 ≥ 120


def test_unknown_supply_fails(catalog) -> None:
    r = Requirement(req().line, req().settings.with_(voltage_v=220.0))
    assert by_label(Matcher(catalog).match(r), "MA02 0.75kW 19rpm").status is Status.FAIL


def sf_req(seating: float, included: float | None, modulating: float | None = None, **line) -> Requirement:
    return Requirement(req(**line).line,
                       req().settings.with_(safety={("Multi", "Isolating"): SafetyFactor(seating, modulating, included)}))


@pytest.mark.parametrize("seating, included, need", [
    (25, 20, 125.0),    # 120 ÷ 1.2 × 1.25 — 밸브메이커 SF를 빼고 사용자 SF를 넣는다 (ISG p.55)
    (10, 20, 120.0),    # 사용자 SF가 더 작으면 밸브메이커가 준 값 아래로 내리지 않는다
    (25, None, 150.0),  # Included %가 없으면 전처럼 120 × 1.25
    (25, 0, 150.0),
])
def test_included_sf_is_not_stacked(seating, included, need) -> None:
    r = sf_req(seating, included, seating_torque_nm=120.0, seating_thrust_kn=60.0)
    assert r.required_seating_torque_nm == pytest.approx(need)
    assert r.required_seating_thrust_kn == pytest.approx(need / 2)                      # 추력도 같은 식


def test_included_sf_is_not_used_for_modulating_torque() -> None:
    r = sf_req(25, 20, modulating=25, modulating_torque_nm=50.0)
    assert r.required_modulating_torque_nm == pytest.approx(62.5)                       # 50 × 1.25, Included 없음


def test_included_sf_shows_in_trace_and_asks_about_thrust(catalog) -> None:
    """Included %는 더 이상 확인필요가 아니다 — 식이 계산 근거에 보인다. 추력이 있는 줄만 밸브메이커 확인을 묻는다(ISG p.55)."""
    res = Matcher(catalog).match(sf_req(25, 20, seating_torque_nm=120.0))
    m = by_label(res, "MA02 0.75kW 19rpm")
    assert m.status is Status.OK and not res.input_issues
    need = next(t for t in m.trace if t.label == "요구 토크")
    assert need.expr == "max(120, 120 ÷ (1 + 20%) × (1 + 25%))" and need.result == "125.0 N·m"
    assert m.values["RatedTorqueSafetyFactorResult"] == pytest.approx(325.0)          # % of Seating은 SST대로 밸브 값 기준 (390 ÷ 120)
    thrust = by_label(Matcher(catalog).match(sf_req(25, 20, seating_torque_nm=120.0, seating_thrust_kn=60.0)), "MA02 0.75kW 19rpm")
    asks = [c for c in thrust.checks if c.name == "Low thrust" and c.status is Status.CHECK]
    assert len(asks) == 1 and "밸브메이커" in asks[0].message and asks[0].source == "ISG-2026 p.55"


def test_rank_price_and_ties(catalog) -> None:
    prices = PriceBook(PRICES)
    matcher = Matcher(catalog, lambda m: prices.actuator(m.speed.size, m.speed.motor_kw).price_krw)
    res = matcher.match(req(stroke_time_s=None))
    ranks = {m.label: m.rank for m in res.matches}
    assert ranks == {"MA01 0.4kW 19rpm": "1", "MA02 0.75kW 19rpm": "2"}               # SST: 순위 가격 오름차순
    assert res.matches[0].rank_price == 1883000


def test_configuration_defaults_exclusions_and_price(catalog) -> None:
    prices = PriceBook(PRICES)
    m = by_label(Matcher(catalog).match(req()), "MA02 0.75kW 19rpm")
    conf = Configurator(catalog, prices)
    r = Requirement(req().line, req().settings.with_(duty="Modulating", enclosure_type="Explosionproof"))
    assert conf.defaults(r) == {"PCU", "EXP"}
    assert conf.blocked({"EXP"}) == {"SCP": "X1: option=EXP → option=SCP (SCP는 방폭 인증이 없다)"}
    final = conf.final(m, r, {"PCU"})
    assert final.name == "MA02/0.75kW/19RPM/MODULATING"
    assert final.cost.total == 2175000 + 200000
    assert won(final.cost.total * 1.25) == 2968750


def test_won_rounds_half_up() -> None:
    assert won(2.5) == 3 and won(3.5) == 4 and won(1.49) == 1


# ── Part-turn: MA + 삼보 웜기어 (ISG p.80–81) ──
WORM = {
    **TABLES,
    "ActuatorSpeeds": TABLES["ActuatorSpeeds"] + [speed("MA01", 0.4, 146, 101)],
    "Gearboxes": [
        {"gearbox": "SBWG-01-1SM", "maker": "삼보", "series": "SBWG", "gear_type": "worm", "ratio": 88, "mech_advantage": 27.8,
         "max_input_torque_nm": 71.8, "max_output_torque_nm": 2000, "turns_to_close": 22, "output_flanges": ("F14", "F16"),
         "bore_max_mm": 60, "weight_kg": 40},
        {"gearbox": "SBWG-0M", "maker": "삼보", "series": "SBWG", "gear_type": "worm", "ratio": 36, "mech_advantage": 13.4,
         "max_input_torque_nm": 58.1, "max_output_torque_nm": 780, "turns_to_close": 9, "output_flanges": ("F10",),
         "bore_max_mm": None},
    ],
    "Combinations": [{"actuator_size": "MA01", "gearbox": "SBWG-01-1SM", "allowed": "Y"},
                     {"actuator_size": "MA02", "gearbox": "SBWG-01-1SM", "allowed": "N"}],
}


def part(**line) -> Requirement:
    base = dict(line_id="P1", seating_torque_nm=1000.0, stroke_time_s=60.0, coupling_dimension_mm=40.0)
    settings = Settings(turn_type="Part", voltage_v=380.0)
    return Requirement(ValveLine(**{**base, **line}), settings)


def test_worm_combination_values() -> None:
    res = Matcher(Catalog(WORM)).match(part())
    m = by_label(res, "MA01 0.4kW 19rpm / SBWG-01-1SM")
    # 액추에이터 min(150, Non-Thrust 138) → 기어 입력 한도 71.8 → × MA 27.8 = 1996 (≤ 최대 출력 2000)
    assert m.values["CbRatedTorque"] == pytest.approx(71.8 * 27.8)
    assert m.values["StrokeTimeResult"] == pytest.approx(22 / 19 * 60)                 # Turns to close ÷ rpm × 60
    assert m.values["GearboxRatio"] == 88 and m.values["CbWeight"] is None             # MA 무게 미확인이면 합계도 미확인
    gear_checks = [c for c in m.checks if c.name == "Gearbox"]
    assert [c.status for c in gear_checks] == [Status.CHECK]                           # 138 > 71.8 → 토크 스위치 설정
    assert m.status is Status.CHECK


def test_worm_needs_input_within_limit() -> None:
    res = Matcher(Catalog(WORM)).match(part(seating_torque_nm=2100.0))
    assert not any(m.gearbox and m.gearbox.name == "SBWG-01-1SM" for m in res.matches)  # 2100 > 71.8 × 27.8 = 1996
    assert res.screened["토크 부족"] >= 1                                                 # 평가 전에 거르고 이유별로 센다


def test_worm_five_second_minimum_and_screening() -> None:
    res = Matcher(Catalog(WORM)).match(part(seating_torque_nm=100.0, stroke_time_s=None))
    assert not any(m.speed.rpm == 146 and m.gearbox.name == "SBWG-0M" for m in res.matches)   # 9 ÷ 146 × 60 = 3.7 s < 5 s
    assert res.screened.get("작동시간 5초 미만", 0) >= 1


def test_combinations_card_controls_pairs() -> None:
    res = Matcher(Catalog(WORM)).match(part(seating_torque_nm=500.0, stroke_time_s=40.0))   # 20–60 s
    labels = {m.label for m in res.matches + res.rejected}
    assert "MA02 0.75kW 19rpm / SBWG-01-1SM" not in labels                             # allowed N → 평가 전에 거른다
    unknown = next(m for m in res.matches + res.rejected if m.gearbox and m.gearbox.name == "SBWG-0M")
    assert any("미확인 (삼보)" in c.message for c in unknown.checks)                    # 조합 행이 없으면 확인필요


def test_worm_bore_and_flange() -> None:
    r = Requirement(part().line, part().settings.with_(output_flange="F10"))
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert any(c.name == "Adaption" and c.status is Status.FAIL for c in m.checks)     # F10 ∉ F14·F16
    big = by_label(Matcher(Catalog(WORM)).match(part(coupling_dimension_mm=70.0)), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert any(c.name == "Coupling dimension" and c.status is Status.FAIL for c in big.checks)


# ── Multi-turn: MA + 삼보 베벨기어 (ISG p.81, p.84–85) ──
BEVEL = {
    **TABLES,
    "Gearboxes": [
        {"gearbox": "SB-V1M", "maker": "삼보", "series": "SB-V", "gear_type": "bevel", "ratio": 3.5, "mech_advantage": 3.3,
         "max_input_torque_nm": 294.7, "max_output_torque_nm": 980, "max_thrust_kn": 141, "turns_to_close": NA,
         "output_flanges": ("F16", "F14"), "bore_max_mm": 45, "stem_max_mm": 55},
        {"gearbox": "SB-V2HM", "maker": "삼보", "series": "SB-VH", "gear_type": "bevel", "ratio": 4, "mech_advantage": 3.8,
         "max_input_torque_nm": 763.2, "max_output_torque_nm": 2900, "max_thrust_kn": 1080, "turns_to_close": NA,
         "output_flanges": ("F25", "F20"), "bore_max_mm": 55, "stem_max_mm": 65},
    ],
}


def multi(requires_gearbox: str = "Any", **line) -> Requirement:
    base = dict(line_id="M1", seating_torque_nm=300.0, seating_thrust_kn=100.0, number_of_turns=10.0, stroke_time_s=60.0,
                coupling_type="thrust", coupling_dimension_mm=50.0)
    return Requirement(ValveLine(**{**base, **line}), Settings(voltage_v=380.0, requires_gearbox=requires_gearbox))


def test_bevel_combination_values() -> None:
    m = by_label(Matcher(Catalog(BEVEL)).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
    # 액추에이터 min(모터 101, Non-Thrust 138) = 101 (≤ 기어 입력 294.7) → × MA 3.3 = 333.3 (≤ 최대 출력 980)
    assert m.values["CbRatedTorque"] == pytest.approx(101 * 3.3)
    assert m.values["StrokeTimeResult"] == pytest.approx(10 * 3.5 / 43 * 60)          # 밸브 turns × 비 ÷ rpm × 60
    assert m.values["CbOutputRPM"] == pytest.approx(43 / 3.5)
    assert m.values["CbRatedThrust"] == 141 and m.values["GearboxRatedThrust"] == 141  # 추력은 기어가 받는다
    assert m.values["ResultantThrustResult"] == pytest.approx(100 * 101 * 3.3 / 300)
    assert (m.values["CouplingType"], m.values["CouplingMaxDimension"]) == ("thrust", 55)   # rising stem → TW
    assert not any(c.name == "Stroke time" and "최소" in c.message for c in m.checks)   # 5초 규칙은 웜만
    assert m.status is Status.CHECK                                                    # 조합 행이 없다 → 확인필요


def test_bevel_thrust_and_stem() -> None:
    res = Matcher(Catalog(BEVEL)).match(multi(seating_thrust_kn=150.0))
    assert not any(m.gearbox and m.gearbox.name == "SB-V1M" for m in res.matches + res.rejected)   # 150 > 141 kN
    assert res.screened["추력 부족"] >= 1
    assert any(m.gearbox and m.gearbox.name == "SB-V2HM" for m in res.matches)
    tw = by_label(Matcher(Catalog(BEVEL)).match(multi(coupling_dimension_mm=60.0)), "MA01 0.4kW 43rpm / SB-V1M")
    assert any(c.name == "Coupling dimension" and c.status is Status.FAIL and "TW" in c.message for c in tw.checks)
    key = by_label(Matcher(Catalog(BEVEL)).match(multi(seating_thrust_kn=None, coupling_type="non-thrust",
                                                       coupling_dimension_mm=50.0)), "MA01 0.4kW 43rpm / SB-V1M")
    assert key.values["CouplingType"] == "non-thrust"
    assert any(c.name == "Coupling dimension" and c.status is Status.FAIL and "KEY" in c.message for c in key.checks)  # 50 > 45


def test_bevel_resultant_thrust_over_gear_is_check() -> None:
    m = by_label(Matcher(Catalog(BEVEL)).match(multi(seating_torque_nm=240.0, seating_thrust_kn=130.0)),
                 "MA01 0.4kW 43rpm / SB-V1M")
    # 130 kN × 333.3 ÷ 240 = 180.5 kN > 기어 최대 추력 141 kN → 설정 토크를 낮춘다 (직결 베이스와 같은 규칙)
    assert any(c.name == "Resultant thrust" and c.status is Status.CHECK and "SB-V1M" in c.message for c in m.checks)


def test_requires_gearbox_any_yes_no() -> None:
    def kinds(rg: str) -> set[bool]:
        res = Matcher(Catalog(BEVEL)).match(multi(requires_gearbox=rg))
        return {m.gearbox is not None for m in res.matches + res.rejected}

    assert kinds("No") == {False} and kinds("Yes") == {True} and kinds("Any") == {False, True}


def test_any_puts_direct_first_and_bevel_after() -> None:
    """Any: 직결이 통과하면 직결 묶음이 먼저다 — 베벨이 더 싸도 뒤에 대안으로 남는다 (ISG p.84, 사용자 결정 2026-12-02)."""
    cheap_bevel = Matcher(Catalog(BEVEL), lambda m: 100.0 if m.gearbox else 200.0)
    res = cheap_bevel.match(multi(seating_thrust_kn=None, coupling_dimension_mm=None))
    assert res.best.gearbox is None and res.best.rank in ("1", "=1")
    kinds = [m.gearbox is not None for m in res.matches]
    assert kinds == sorted(kinds) and True in kinds                                   # 직결 … 그다음 베벨
    yes = cheap_bevel.match(multi(requires_gearbox="Yes", seating_thrust_kn=None, coupling_dimension_mm=None))
    assert yes.best.gearbox is not None                                               # Yes면 베벨만


def test_any_uses_bevel_when_no_direct_passes() -> None:
    # 450 N·m, 5 turns, 30–90 s: 직결은 토크(MA02 390)·시간(15.8 s)이 안 된다 → 베벨이 1순위
    res = Matcher(Catalog(BEVEL), lambda m: 100.0).match(multi(seating_torque_nm=450.0, seating_thrust_kn=None,
                                                               coupling_dimension_mm=None, number_of_turns=5.0))
    assert res.best.gearbox is not None and res.best.rank in ("1", "=1")
    assert not any(m.gearbox is None for m in res.matches)


def test_requires_gearbox_line_value_overrides_settings() -> None:
    r = multi(requires_gearbox="Yes")
    line_no = Requirement(ValveLine(**{**r.line.__dict__, "requires_gearbox": "No"}), r.settings)
    assert line_no.requires_gearbox == "No"
    res = Matcher(Catalog(BEVEL)).match(line_no)
    assert {m.gearbox is None for m in res.matches + res.rejected} == {True}
    blank = Requirement(ValveLine(**{**r.line.__dict__, "requires_gearbox": None}), r.settings)
    assert blank.requires_gearbox == "Yes"                                            # 비면 1단계 값


def test_trace_shows_line_values_to_three_decimals() -> None:
    """kgf에서 바꾼 줄 값(99.6667 kg·m × 9.8 = 976.7333333333335 N·m)은 근거에 소수 셋째 자리까지만 보인다."""
    m = by_label(Matcher(Catalog(BEVEL)).match(multi(seating_torque_nm=976.7333333333335 / 3.3, number_of_turns=24.4375 / 2)),
                 "MA01 0.4kW 43rpm / SB-V1M")
    exprs = {t.label: t.expr for t in m.trace}
    assert exprs["요구 토크"].startswith("295.98 × ") and exprs["작동시간"].startswith("12.219 turns")


# ── 리뷰 반영 (2026-12-02) ──
def test_zero_thrust_means_no_thrust_requirement(catalog) -> None:
    """추력 0 kN은 실제 0(추력 요구 없음)이다 — 빈 칸처럼 non-thrust로 고르고 ❌로 막지 않는다."""
    blank, zero = (Matcher(catalog).match(req(seating_thrust_kn=k)) for k in (None, 0.0))
    assert zero.matches and [m.label for m in zero.matches] == [m.label for m in blank.matches]
    assert not any("non-thrust" in c.message for m in zero.rejected for c in m.checks)


def test_zero_modulating_torque_is_real_zero(catalog) -> None:
    """모듈레이팅 토크 0은 실제 0이다 — 비었을 때만 시팅 요구로 본다."""
    def mod(v):
        r = req(seating_torque_nm=300.0, modulating_torque_nm=v)
        r = Requirement(r.line, r.settings.with_(duty="Modulating", safety={("Multi", "Modulating"): SafetyFactor(seating_pct=20)}))
        return by_label(Matcher(catalog).match(r), "MA02 0.75kW 19rpm")
    assert mod(0.0).status is Status.OK                                                 # 195 ≥ 0
    assert mod(None).status is Status.FAIL                                              # 195 < 360 (시팅 요구)


def test_base_torque_cap_that_decides_is_check(catalog) -> None:
    """베이스 '최대토크'(MA01 Non-Thrust 138)는 뜻이 확인필요다(DESIGN 7) — 그 값 때문에만 모자라면 ❌가 아니라 ⚠."""
    m = by_label(Matcher(catalog).match(req(seating_torque_nm=120.0)), "MA01 0.4kW 19rpm")   # 요구 144: 138 < 144 ≤ 모터 150
    assert m.status is Status.CHECK
    assert any(c.name == "Low torque" and c.status is Status.CHECK and "베이스" in c.message for c in m.checks)
    assert by_label(Matcher(catalog).match(req(seating_torque_nm=130.0)), "MA01 0.4kW 19rpm").status is Status.FAIL  # 156 > 150


def test_mast_compares_stall_not_rated(catalog) -> None:
    """MAST는 stall(최대 토크의 1.5–2배, MA 배수 미확인)과 비교한다 (ISG p.56–57). 2배로도 안이면 ✅, 아니면 ⚠."""
    def mast(t, f=None, thrust=None):
        m = by_label(Matcher(catalog).match(req(mast_torque_nm=t, mast_thrust_kn=f, seating_thrust_kn=thrust)), "MA02 0.75kW 19rpm")
        return [c.status for c in m.checks if c.name == "MAST"]
    assert mast(800.0) == [Status.OK]                                                   # 390 × 2 = 780 ≤ 800
    assert mast(500.0) == [Status.CHECK]                                                # 정격 390 ≤ 500이어도 stall 585–780 > 500
    assert mast(800.0, 100.0, thrust=10.0) == [Status.OK, Status.OK]                    # 추력 10 kN × 780 ÷ 100 = 78 ≤ 100
    assert mast(800.0, 50.0, thrust=10.0) == [Status.OK, Status.CHECK]                  # 58.5–78 > 50 kN


def test_pcu_check_uses_engine_modulating_rating() -> None:
    """PCU 점검은 엔진의 모듈레이팅 정격(액추에이터 50%를 기어로 올린 값)을 쓴다 — 기어 조합 정격의 절반이 아니다."""
    r = part()                                                                          # 1000 N·m, Isolating
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert m.values["CbRatedModulatingTorque"] == pytest.approx(69 * 27.8)              # min(138 × 50%, 71.8) × MA
    final = Configurator(Catalog(WORM), PriceBook(PRICES)).final(m, r, {"PCU"})
    assert not any("PCU" in p for p in final.problems)                                  # 1918 ≥ 1000 (전에는 1996 × 50% = 998로 막았다)


def test_match_torque_only_turns_flange_and_bore_into_warnings() -> None:
    """Match torque only면 작동시간 · 출력 플랜지 · 커플링 치수는 경고만 한다 (RQM p.98)."""
    r = part(coupling_dimension_mm=70.0)
    r = Requirement(r.line, r.settings.with_(output_flange="F10", match_torque_only=True))
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    relaxed = [c for c in m.checks if c.name in ("Adaption", "Coupling dimension")]
    assert len(relaxed) == 2 and all(c.status is Status.CHECK for c in relaxed) and m.status.selectable


def test_open_source_conflict_on_used_value_is_check() -> None:
    """엔진이 쓴 값에 열린 출처 충돌이 있으면 ⚠. 행 키 패턴은 원본 점검(checks.py)과 같은 규칙으로 맞춘다."""
    tables = {**WORM, "Conflicts": [
        {"sheet": "Gearboxes", "row_key": "SBWG-01-*", "column": "ratio", "value_a": 88, "source_a": "A", "value_b": 86,
         "source_b": "B", "status": "open"},
        {"sheet": "Gearboxes", "row_key": "SBWG-01-1SM", "column": "weight_kg", "status": "open"},    # 계산에 안 쓰는 열
        {"sheet": "Gearboxes", "row_key": "SBWG-01-1SM", "column": "mech_advantage", "status": "decided"}]}
    m = by_label(Matcher(Catalog(tables)).match(part()), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    found = [c for c in m.checks if c.name == "Source conflict"]
    assert len(found) == 1 and "ratio" in found[0].message and found[0].status is Status.CHECK


def test_option_supply_needs_its_option_and_turns_it_on() -> None:
    """500–600 V는 HV600 옵션 전원이다 — 판정에 보이고, 구성 기본값 · 순위 가격(필요 옵션) · 최종 품명에 들어간다."""
    tables = {**TABLES,
              "Options": TABLES["Options"] + [{"option": "HV600", "group": "power"}],
              "OptionAvailability": TABLES["OptionAvailability"] + [{"size": "MA02", "option": "HV600", "available": "Y"}],
              "PowerSupplies": TABLES["PowerSupplies"] + [{"range": "MA", "voltage_v": 500.0, "phase": "3", "frequency_hz": "60",
                                                           "availability": "옵션", "option": "HV600"}]}
    cat = Catalog(tables)
    r = Requirement(req().line, req().settings.with_(voltage_v=500.0))
    res = Matcher(cat).match(r)
    m = by_label(res, "MA02 0.75kW 19rpm")
    power = [c for c in m.checks if c.name == "Power supply"]
    assert [c.status for c in power] == [Status.OK] and "HV600" in power[0].message
    assert m.values["RequiredOptions"] == ("HV600",)
    conf = Configurator(cat, PriceBook(PRICES))
    assert conf.defaults(r, m) == {"HV600"}
    assert conf.final(m, r, conf.defaults(r, m)).name == "MA02/0.75kW/19RPM/ON-OFF/HV600"
    small = by_label(res, "MA01 0.4kW 19rpm")                                          # MA01 HV600 가능 여부가 없다 → ⚠
    assert any(c.name == "Power supply" and c.status is Status.CHECK for c in small.checks)


def test_range_without_values_is_reported_not_guessed() -> None:
    """MS처럼 계열 행만 있고 크기 · 속도 값이 없는 계열을 고르면 후보 없이 이유를 알린다 (사용자 결정 2026-12-02)."""
    tables = {**TABLES, "ActuatorRanges": TABLES["ActuatorRanges"] + [
        {"range": "MS", "name_external": "Noah MS", "turn_type": "Multi-turn", "description": "NOAH 최신 MS 토크표 대기"}]}
    r = req()
    both = Requirement(r.line, r.settings.with_(actuator_ranges=("MA", "MS")))
    res = Matcher(Catalog(tables)).match(both)
    assert any(i.startswith("MS: ") and "NOAH 최신 MS 토크표 대기" in i for i in res.input_issues)
    assert {m.speed.size[:2] for m in res.matches + res.rejected} == {"MA"}
    assert not any(i.startswith("MA: ") for i in res.input_issues)
