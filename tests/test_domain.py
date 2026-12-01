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


def test_included_percent_is_flagged(catalog) -> None:
    r = Requirement(req().line, req().settings.with_(safety={("Multi", "Isolating"): SafetyFactor(20, None, 10)}))
    assert by_label(Matcher(catalog).match(r), "MA02 0.75kW 19rpm").status is Status.CHECK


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
