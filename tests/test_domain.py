"""판단 단위 시험 — 작은 사이징 원본(계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어) + Product options로 규칙마다 본다."""

from dataclasses import replace

import pytest

from sizing.domain.catalog import (
    MATE_NO, MATE_OK, MATE_UNKNOWN, BevelGearbox, Catalog, SupplyRange, WormGearbox,
)
from sizing.domain.combination import GearedDrive
from sizing.domain.configuration import Configurator, Option, OptionCatalog
from sizing.domain.matching import Matcher
from sizing.domain.pricing import CostBreakdown, PriceBook, PriceLine, Quote, won
from sizing.domain.requirement import Requirement, SafetyFactor, Settings, Units, ValveLine, valve_size_inches
from sizing.domain.status import Status
from sizing.domain.units import Quantity, from_unit, to_unit, unit_name
from sizing.domain.values import NA
from tests.builders import actuator_range, gearbox, gearbox_range, model, size, sizing, speed

# MA01: Thrust 베이스 최대 추력 67 kN · 스템 최대 40, Key 베이스 보어 20–30. MA02: 125 kN · 58, 보어 최대 46(최소는 빈 칸).
SIZING = sizing(
    [model("MA01", "F10", thrust_max_kn=67, thrust_stem_max_mm=40, key_bore_max_mm=30, key_bore_min_mm=20),
     model("MA02", "F14", thrust_max_kn=125, thrust_stem_max_mm=58, key_bore_max_mm=46)],
    [speed("MA01", 0.2, 19, 75), speed("MA01", 0.4, 19, 150), speed("MA01", 0.4, 43, 101), speed("MA02", 0.75, 19, 390)],
)
CONFIGURATION = {
    "Options": [{"option": "PCU", "group": "control", "available_for": ("MA",), "item_name_token": "MODULATING",
                 "modulating_rating": "Y", "added_when": "duty=Modulating"},
                {"option": "EXP", "group": "enclosure", "available_for": ("MA",), "added_when": "enclosure=Explosionproof"},
                {"option": "SCP", "group": "control", "added_when": NA}],               # 쓸 수 있는 크기 미확인
}
PRICES = {
    "ActuatorPrices": [{"size": "MA01", "motor_kw": 0.4, "price_krw": 1883000}, {"size": "MA02", "motor_kw": 0.75, "price_krw": 2175000}],
    "OptionPrices": [{"option": "PCU", "applies_to": "*", "price_krw": 200000}],
    "Customers": [{"customer": "*", "multiplier": 1.25}],
}


# 플랜지 한도 — 넉넉한 시험 값이다. 한도를 모르는 플랜지는 Flange rating이 ⚠라(2026-12-19), 다른 규칙을 보는 시험의 조합이
# 그 ⚠에 가리지 않게 둔다. 규격의 값으로 보는 시험은 FLANGE_LIMITS를 쓴다.
ROOMY = [{"standard": "ISO5210", "flange": f, "max_torque_nm": 10000, "max_thrust_kn": 1000} for f in ("F10", "F14", "F25", "F30")]


@pytest.fixture
def catalog() -> Catalog:
    return Catalog({**SIZING, "Flanges": ROOMY})


def configurator(conf: dict = CONFIGURATION) -> Configurator:
    return Configurator(OptionCatalog(conf), PriceBook(PRICES))


def req(**line) -> Requirement:
    base = dict(line_id="1", seating_torque_nm=100.0, number_of_turns=30.0, stroke_time_s=80.0)
    settings = Settings(safety={("Multi", "Isolating"): SafetyFactor(seating_pct=20)}, voltage_v=380.0)
    return Requirement(ValveLine(**{**base, **line}), settings)


def by_label(result, label):
    return next(m for m in result.matches + result.rejected if m.label == label)


def adaption(evaluation) -> list[tuple[Status, str]]:
    """그 조합의 Adaption 판정 — (판정, 사유)."""
    return [(c.status, c.message) for c in evaluation.checks if c.name == "Adaption"]


def test_units_one_place() -> None:
    assert from_unit("torque", 10, "kgf.m") == pytest.approx(98.0)
    assert from_unit("force", 1000, "kgf") == pytest.approx(9.8)
    assert to_unit("torque", 98, "kgf.m") == pytest.approx(10)
    assert to_unit("torque", 540, "Nm") == 540 and from_unit("length", 2, "in") == pytest.approx(50.8)
    assert (unit_name("Nm"), unit_name("kgf.m"), unit_name("kN"), unit_name("lbf.ft")) == ("N·m", "kgf·m", "kN", "lbf·ft")
    with pytest.raises(ValueError, match="알 수 없는 토크 단위"):
        from_unit("torque", 1, "furlong")


def test_a_quantity_writes_numbers_in_the_batch_unit() -> None:
    """안쪽 단위와 같으면 글이 그대로다. 단위가 크면(kgf·m = 9.8 N·m) 소수 자리를 늘리고, 작으면(kgf = kN ÷ 102) 줄인다."""
    nm, kgfm = Quantity("torque", "Nm"), Quantity("torque", "kgf.m")
    assert (nm.fixed(501.44, 1), nm.fixed(540, 0), nm.plain(540.0), nm.plain(58.1), nm.plain(976.7333333333335, 3)) == \
        ("501.4", "540", "540", "58.1", "976.733")
    assert (kgfm.fixed(501.44, 1), kgfm.fixed(540, 0), kgfm.plain(540.0), kgfm.plain(98.0), kgfm.name) == \
        ("51.17", "55.1", "55.102", "10", "kgf·m")
    kgf, inch = Quantity("force", "kgf"), Quantity("length", "in")
    assert (kgf.fixed(75.48, 1), kgf.plain(160.0), kgf.plain(120.0, 1), kgf.name) == ("7702", "16326.5", "12245", "kgf")
    assert (inch.plain(40.0), inch.fixed(40.0, 0)) == ("1.575", "1.57")
    assert [Quantity(k, u).places(1) for k, u in (("torque", "Nm"), ("torque", "kgf.m"), ("torque", "lbf.ft"), ("force", "kgf"),
                                                  ("force", "N"), ("length", "in"), ("mass", "lb"))] == [1, 2, 2, 0, 0, 3, 1]


def test_a_value_typed_in_another_unit_reads_without_a_float_tail() -> None:
    """99.67 kgf·m로 넣은 값은 안쪽에서 976.7660000000001 N·m다 — N·m로 볼 때도 셋째 자리까지만 적는다(catalog.shown과 같다)."""
    typed = from_unit("torque", 99.67, "kgf.m")
    assert str(typed) == "976.7660000000001"
    assert (Quantity("torque", "Nm").plain(typed), Quantity("torque", "kgf.m").plain(typed)) == ("976.766", "99.67")
    assert Quantity("length", "mm").plain(from_unit("length", 0.7, "in")) == "17.78"   # 0.7 in = 17.779999999999998 mm


def test_required_torque_and_time_window() -> None:
    r = req()
    assert r.required_seating_torque_nm == pytest.approx(120.0)
    assert r.stroke_time_window == (40.0, 120.0)


def test_torque_and_stroke_time(catalog) -> None:
    res = Matcher(catalog).match(req())                                                 # 추력 없음 → non-thrust 베이스
    assert by_label(res, "MA01 0.2kW 19rpm").status is Status.FAIL                    # 75 < 120
    direct = by_label(res, "MA01 0.4kW 19rpm")
    assert direct.values["CbRatedTorque"] == 150                                        # 직결의 정격 = 토크 테이블의 최대 토크
    assert direct.status is Status.OK
    assert direct.values["StrokeTimeResult"] == pytest.approx(30 / 19 * 60)
    assert by_label(res, "MA01 0.4kW 43rpm").status is Status.FAIL                     # 101 < 120
    assert by_label(res, "MA02 0.75kW 19rpm").status is Status.OK
    assert res.best.label == "MA01 0.4kW 19rpm", "가격이 없으면 정격 토크가 작은 쪽이 먼저다"


def test_the_base_does_not_limit_the_torque(catalog) -> None:
    """액추에이터 토크는 토크 테이블의 값이다 — thrust · non-thrust 베이스 어느 쪽도 토크를 제한하지 않고, 베이스 토크에 대한 줄도 없다.
    카탈로그 베이스 표의 최대토크(MA01 138 N·m)는 옛 정보라 원본에 없다(NOAH 확인 2026-12-15)."""
    for thrust in (None, 10.0):
        m = by_label(Matcher(catalog).match(req(seating_thrust_kn=thrust)), "MA01 0.4kW 19rpm")
        assert m.values["CbRatedTorque"] == 150
        assert [(c.status, c.message) for c in m.checks if c.name == "Low torque"] == [(Status.OK, "150 ≥ 120.0 N·m")]
        assert [(t.expr, t.result) for t in m.trace if t.label == "액추에이터 토크"] == [("모터 최대 150", "150 N·m")]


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


def test_turns_come_from_the_stem_when_the_turns_cell_is_blank(catalog) -> None:
    """Turns = Stroke length ÷ 리드, 리드 = Stem pitch × Stem starts (ISG p.70–71). 적은 Turns가 먼저다.
    Starts가 비면 1로 짐작하지 않는다 — Turns가 없는 줄이고, 빠진 칸을 짚어 알린다."""
    line = ValveLine("1", stroke_length_mm=405.0, stem_pitch_mm=7.0, stem_starts=1.0)
    assert (line.stem_lead_mm, line.number_of_turns, line.turns) == (7.0, None, pytest.approx(405 / 7))
    assert replace(line, stem_starts=2.0).turns == pytest.approx(405 / 14) and replace(line, number_of_turns=60.0).turns == 60.0
    assert all(replace(line, **{name: None}).turns is None for name in ("stroke_length_mm", "stem_pitch_mm", "stem_starts"))
    stem = dict(number_of_turns=None, stroke_length_mm=380.0, stem_pitch_mm=10.0, stem_starts=2.0)       # 19 turns
    res = Matcher(catalog).match(req(**stem))
    m = by_label(res, "MA02 0.75kW 19rpm")
    assert res.input_issues == [] and m.performance.stroke_time == pytest.approx(60.0)                   # 19 ÷ 19 rpm × 60
    trace = {t.label: (t.expr, t.result) for t in m.trace}
    assert trace["스템 리드"] == ("Pitch 10 × Starts 2", "20 mm") and trace["Turns"] == ("Stroke length 380 ÷ 리드 20", "19")
    assert trace["작동시간"] == ("19 turns ÷ 19 rpm × 60", "60.0 s")
    typed = by_label(Matcher(catalog).match(req(**{**stem, "number_of_turns": 30.0})), "MA02 0.75kW 19rpm")
    assert typed.performance.stroke_time == pytest.approx(30 / 19 * 60)                                   # 적은 Turns로 낸다
    assert {t.label: t.result for t in typed.trace}["Turns"] == "19 (사이징에 사용한 값은 입력한 Turns 30)"
    assert "Turns" not in {t.label for t in by_label(Matcher(catalog).match(req()), "MA02 0.75kW 19rpm").trace}
    blank = Matcher(catalog).match(req(**{**stem, "stem_starts": None}))
    assert by_label(blank, "MA02 0.75kW 19rpm").status is Status.CLARIFY
    assert blank.input_issues == ["Turns 없음 — Stem starts 값이 없어 Stroke length ÷ (Stem pitch × Stem starts)로 계산 불가"]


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
    (25, 20, 125.0),    # 120 × 1.25 ÷ 1.2 — 밸브메이커 SF를 빼고 사용자 SF를 넣는다 (SST 식, ISG p.55)
    (10, 20, 110.0),    # 하한은 없다 — Included가 더 크면 요구가 밸브 값(120)보다 작아진다 (사용자 결정 2026-12-05)
    (25, None, 150.0),  # Included %가 없으면 120 × 1.25
    (25, 0, 150.0),
])
def test_included_sf_follows_the_sst_formula(seating, included, need) -> None:
    """요구 = 값 × (1 + Required %) ÷ (1 + Included %) — SST 식 그대로(docs/sst.md 사용 안내서 7쪽). 토크 · 추력이 같다."""
    r = sf_req(seating, included, seating_torque_nm=120.0, seating_thrust_kn=60.0)
    assert r.required_seating_torque_nm == pytest.approx(need)
    assert r.required_seating_thrust_kn == pytest.approx(need / 2)                      # 추력도 같은 식


def test_included_sf_is_used_for_modulating_torque_and_thrust_too() -> None:
    """모듈레이팅 요구 = 값 × (1 + Modulating %) ÷ (1 + Included %) — 토크 · 추력 (SST 식)."""
    r = sf_req(25, 20, modulating=25, modulating_torque_nm=50.0, modulating_thrust_kn=30.0)
    assert r.required_modulating_torque_nm == pytest.approx(50 * 1.25 / 1.2)
    assert r.required_modulating_thrust_kn == pytest.approx(30 * 1.25 / 1.2)
    line_sf = sf_req(25, None, modulating=25, modulating_thrust_kn=30.0, sf_modulating_thrust_pct=10.0)
    assert line_sf.required_modulating_thrust_kn == pytest.approx(33.0)                 # 줄의 SF가 먼저다


def test_included_sf_shows_in_trace(catalog) -> None:
    """Included %의 식이 계산 근거에 보인다. 추력에도 같은 식을 쓰고, 그것을 따로 묻지 않는다(SST가 같은 식이다)."""
    res = Matcher(catalog).match(sf_req(25, 20, seating_torque_nm=120.0))
    m = by_label(res, "MA02 0.75kW 19rpm")
    assert m.status is Status.OK and not res.input_issues
    need = next(t for t in m.trace if t.label == "요구 토크")
    assert need.expr == "120 × (1 + 25%) ÷ (1 + 20%)" and need.result == "125.0 N·m"
    assert m.values["RatedTorqueSafetyFactorResult"] == pytest.approx(325.0)          # % of Seating은 SST대로 밸브 값 기준 (390 ÷ 120)
    thrust = by_label(Matcher(catalog).match(sf_req(25, 20, seating_torque_nm=120.0, seating_thrust_kn=60.0)), "MA02 0.75kW 19rpm")
    assert [c.status for c in thrust.checks if c.name == "Low thrust"] == [Status.OK]
    assert next(t.expr for t in thrust.trace if t.label == "요구 추력") == "60 × (1 + 25%) ÷ (1 + 20%)"


# ── 받은 값은 판정하거나 드러낸다 (2026-12-05) ──
def modulating(**line) -> Requirement:
    r = req(seating_torque_nm=100.0, **line)
    return Requirement(r.line, r.settings.with_(duty="Modulating"))


def test_modulating_thrust_is_judged_against_the_thrust_limit(catalog) -> None:
    """모듈레이팅 추력: 추력 한도(MA02 베이스 125 kN)를 넘으면 ❌, 넘지 않아도 원본에 모듈레이팅 추력 정격이 없어 ⚠다.
    Isolating 줄에서는 보지 않는다(SST에서 그 칸은 빗금이다)."""
    def low_thrust(r):
        return [(c.status, c.message) for c in by_label(Matcher(catalog).match(r), "MA02 0.75kW 19rpm").checks if c.name == "Low thrust"]
    assert low_thrust(modulating(seating_thrust_kn=50.0, modulating_thrust_kn=60.0)) == [
        (Status.OK, "베이스 125 ≥ 50.0 kN"), (Status.CHECK, "모듈레이팅 추력 60.0 ≤ 베이스 125 kN — 모듈레이팅 추력 정격 미확인")]
    over = low_thrust(modulating(seating_thrust_kn=50.0, modulating_thrust_kn=130.0))
    assert over[1] == (Status.FAIL, "모듈레이팅 추력 130.0 > 베이스 125 kN")
    alone = low_thrust(modulating(modulating_thrust_kn=60.0))                             # 시팅 추력이 없다 → non-thrust로 봤다
    assert len(alone) == 1 and alone[0][0] is Status.CHECK and "Valve required thrust 없음 — non-thrust 베이스로 처리" in alone[0][1]
    assert low_thrust(req(seating_thrust_kn=50.0, modulating_thrust_kn=130.0)) == [(Status.OK, "베이스 125 ≥ 60.0 kN")]


def test_gearbox_rpm_is_a_warning_when_the_limit_is_known() -> None:
    """Gearbox RPM (SST 경고): 액추에이터 속도가 기어의 최대 입력 RPM을 넘으면 ⚠ — 떨어뜨리지 않는다. 값이 비면 비교하지 않는다."""
    def rpm_checks(limit):
        gears = [{**g, "max_input_rpm": limit} for g in BEVEL["Gearboxes"]]
        m = by_label(Matcher(Catalog({**BEVEL, "Gearboxes": gears})).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
        return [(c.status, c.message) for c in m.checks if c.name == "Gearbox RPM"]
    assert rpm_checks(None) == [] and rpm_checks(43.0) == []
    assert rpm_checks(40.0) == [(Status.CHECK, "액추에이터 43 rpm > SB-V1M 최대 입력 40 rpm")]


def test_turns_over_the_range_limit_is_a_warning() -> None:
    """Limited turns (RQM Warning): 액추에이터 회전수가 계열의 최대 출력 회전수를 넘으면 ⚠ 확인필요. 값이 비면 비교하지 않는다."""
    def turns_checks(limit, **line):
        tables = {**SIZING, "ActuatorRanges": [actuator_range(max_turns=limit)]}
        m = by_label(Matcher(Catalog(tables)).match(req(**line)), "MA02 0.75kW 19rpm")
        return [(c.status, c.message) for c in m.checks if c.name == "Limited turns"]
    assert turns_checks(None) == [] and turns_checks(30.0) == []                         # 요구 30 turns
    assert turns_checks(20.0) == [(Status.CHECK, "액추에이터 회전수 30 > Noah MA 최대 20 turns (확인필요)")]


def test_a_mast_thrust_that_cannot_be_compared_is_told(catalog) -> None:
    """MAST 추력을 받았는데 밸브 추력이 없어 stall 추력을 낼 수 없으면 말없이 건너뛰지 않고 ⚠로 알린다."""
    m = by_label(Matcher(catalog).match(req(mast_torque_nm=800.0, mast_thrust_kn=100.0)), "MA02 0.75kW 19rpm")
    mast = [(c.status, c.message) for c in m.checks if c.name == "MAST"]
    assert mast[0][0] is Status.OK and mast[1] == (
        Status.CHECK, "MAST 추력 100 kN — Valve required thrust · torque가 없어 stall 추력과 비교 불가")


def test_a_max_rim_pull_that_cannot_be_compared_is_told(catalog) -> None:
    """Max rim pull을 받았는데 원본에 핸드휠 림풀을 낼 값이 없다 — 받기만 하지 않고 ⚠ 확인필요로 알린다. 비우면 보지 않는다."""
    def rim(limit):
        r = Requirement(req().line, req().settings.with_(max_rim_pull_n=limit))
        return [(c.status, c.message) for c in by_label(Matcher(catalog).match(r), "MA02 0.75kW 19rpm").checks if c.name == "Rim pull"]
    assert rim(None) == []
    assert rim(350.0) == [(Status.CHECK, "Max rim pull 350 N — MA02 핸드휠 림풀 값이 마스터 데이터에 없어 비교 불가 (확인필요)")]


@pytest.mark.parametrize("text, thrust, kind, unknown", [
    ("Thrust Base - Threaded", None, "thrust", False), ("thrust base -  THREADED", None, "thrust", False),
    ("Bore and Rectangular Key", 50.0, "non-thrust", False), ("non-thrust", 50.0, "non-thrust", False),
    (None, 50.0, "thrust", False), (None, None, "non-thrust", False),
    ("Thrust Base - Key", None, "non-thrust", True),      # 뜻을 확인하지 못한 이름 — 글자("thrust")로 추측하지 않는다
    ("Keyed nut", 50.0, "thrust", True),                  # 전에는 "key"가 들어 있어 non-thrust로 읽혔다
])
def test_coupling_type_is_a_known_name_or_decided_by_the_thrust_requirement(catalog, text, thrust, kind, unknown) -> None:
    """Coupling type은 고르는 목록이다(SST). 아는 이름만 그 뜻대로 쓰고, 모르는 글자는 추력 요구로 정한 뒤 ⚠ 확인필요로 알린다."""
    r = req(coupling_type=text, seating_thrust_kn=thrust)
    assert (r.coupling_type, r.coupling_unknown) == (kind, unknown)
    told = [c for m in Matcher(catalog).match(r).matches + Matcher(catalog).match(r).rejected for c in m.checks if c.name == "Coupling type"]
    assert bool(told) == unknown and all(c.status is Status.CHECK and f"'{text}': 알 수 없는 Coupling type" in c.message for c in told)


def test_rejected_combinations_come_nearest_first(catalog) -> None:
    """맞는 것이 없는 줄: 떨어진 조합을 가까운 차례(떨어진 항목 수 → 토크 모자람)로 낸다 — 원본 차례가 아니다."""
    res = Matcher(catalog).match(req(seating_torque_nm=400.0))                           # 요구 480 N·m — 가장 큰 MA02도 390
    assert not res.matches
    assert [m.label for m in res.rejected] == ["MA02 0.75kW 19rpm", "MA01 0.4kW 19rpm", "MA01 0.4kW 43rpm", "MA01 0.2kW 19rpm"]
    timed = Matcher(catalog).match(req(seating_torque_nm=400.0, stroke_time_s=40.0))     # 허용 20–60 s: 43 rpm(41.9 s)만 시간 안
    assert timed.rejected[0].label == "MA01 0.4kW 43rpm"                                 # 떨어진 항목이 하나뿐인 조합이 먼저


def test_rank_price_and_ties(catalog) -> None:
    prices = PriceBook(PRICES)
    matcher = Matcher(catalog, lambda m: prices.actuator(m.speed.size, m.speed.motor_kw).price_krw)
    res = matcher.match(req(stroke_time_s=None))
    ranks = {m.label: m.rank for m in res.matches}
    assert ranks == {"MA01 0.4kW 19rpm": "1", "MA02 0.75kW 19rpm": "2"}               # SST: 순위 가격 오름차순
    assert res.matches[0].rank_price == 1883000


def test_two_models_of_one_size_share_the_torque_table() -> None:
    """한 크기에 모델이 둘이어도(플랜지 F25 · F30) 토크 테이블은 하나다 — 정격이 같고 가격도 같아 넷 다 "=1"이다.
    순서는 요구 시간에 가까운 것 → 판정 수준이다(ranking.py). 베이스 표의 최대토크로 F25의 정격을 1,750으로 제한하던 것과
    "정격이 요구를 채운 조합이 먼저"라는 순서는 없앴다(2026-12-15)."""
    twins = sizing(
        [model("MA04", "F25", key_bore_max_mm=95, key_bore_min_mm=0),
         model("MA04", "F30", key_bore_max_mm=95)],                                       # 보어 최소가 빈 칸 → Coupling dimension ⚠
        [speed("MA04", 7.5, 34, 3000), speed("MA04", 7.5, 19, 3000)],
    )
    res = Matcher(Catalog({**twins, "Flanges": ROOMY}), lambda m: 7000000).match(
        req(seating_torque_nm=2000.0, coupling_dimension_mm=50.0))                         # 요구 2400 N·m
    assert [(m.label, m.rank, m.performance.rated_torque, m.status) for m in res.matches] == [
        ("MA04(F25) 7.5kW 19rpm", "=1", 3000, Status.OK), ("MA04(F30) 7.5kW 19rpm", "=1", 3000, Status.CHECK),   # 80 s 요구 — 19 rpm 94.7 s가 먼저
        ("MA04(F25) 7.5kW 34rpm", "=1", 3000, Status.OK), ("MA04(F30) 7.5kW 34rpm", "=1", 3000, Status.CHECK)]   # 34 rpm 52.9 s
    assert [m.name for m in res.matches[:2]] == ["MA04 F25 7.5kW 19rpm", "MA04 F30 7.5kW 19rpm"]   # 보이는 이름 — 괄호 없이, 키(label)는 그대로


def test_configuration_defaults_and_price(catalog) -> None:
    prices = PriceBook(PRICES)
    m = by_label(Matcher(catalog).match(req()), "MA02 0.75kW 19rpm")
    conf = Configurator(OptionCatalog(CONFIGURATION), prices)
    r = Requirement(req().line, req().settings.with_(duty="Modulating", enclosure_type="Explosionproof"))
    assert conf.defaults(r) == {"PCU", "EXP"}                                           # Options.added_when
    final = conf.final(m, r, {"PCU"})
    assert final.name == "MA02/F14/0.75kW/19RPM/MODULATING"
    assert final.cost.total == 2175000 + 200000
    assert won(final.cost.total * 1.25) == 2968750


def test_won_rounds_half_up() -> None:
    assert won(2.5) == 3 and won(3.5) == 4 and won(1.49) == 1


def test_a_price_is_rounded_from_the_exact_product() -> None:
    """1,310,730 × 1.15 = 1,507,339.5 → 1,507,340. float로 곱하면 1507339.4999999998이라 1원 내려간다 — 곱은 십진수로 한다."""
    assert 1310730 * 1.15 < 1507339.5 and 101160 * 1.15 < 116334                        # float 곱은 꼬리가 있다
    quote = Quote(CostBreakdown([PriceLine("MA01 0.4kW", 1310730.0), PriceLine("PCU", 1310730.0, option=True)]), 1.15, "default (*)", 1.0)
    assert (quote.base_price, quote.option_prices, quote.unit_price, quote.amount) == (1507340, {"PCU": 1507340}, 3014680, 3014680)
    book = PriceBook({"GearboxPrices": [{"gearbox": "SB-V1M", "cost_krw": 101160.0, "markup": 1.15}]})
    assert book.gearbox("SB-V1M").price_krw == 116334.0                                 # 기어 원가 × 배율


# ── Part-turn: MA + 삼보 웜기어 (ISG p.80–81) ──
WORM = {
    **SIZING,
    "ActuatorSpeeds": SIZING["ActuatorSpeeds"] + [speed("MA01", 0.4, 146, 101)],
    "GearboxRanges": [gearbox_range("SBWG", "worm")],
    "Gearboxes": [  # 시험 값: SBWG-01-1SM 입력 플랜지 F10만 · 축 최대 25 → MA01(F10, 보어 20–30)에 맞고 MA02(F14)에는 안 맞는다.
                    # SBWG-0M 입력은 미확인
        gearbox("SBWG-01-1SM", "SBWG", ratio=88, mech_advantage=27.8, max_input_torque_nm=71.8, max_output_torque_nm=2000,
                output_flanges=("F14", "F16"), bore_max_mm=60, bore_extended_max_mm=50, weight_kg=40, input_flanges=("F10",),
                input_shaft_max_mm=25),
        gearbox("SBWG-0M", "SBWG", ratio=36, mech_advantage=13.4, max_input_torque_nm=58.1, max_output_torque_nm=780,
                output_flanges=("F10",), bore_max_mm=None),
    ],
}


def part(**line) -> Requirement:
    base = dict(line_id="P1", seating_torque_nm=1000.0, stroke_time_s=60.0, coupling_dimension_mm=40.0)
    settings = Settings(turn_type="Part", voltage_v=380.0)
    return Requirement(ValveLine(**{**base, **line}), settings)


def test_only_a_multi_turn_range_gives_candidates() -> None:
    """계열의 회전 형식(원본 ActuatorRanges.turn_type)이 Multi-turn인 모델만 후보다 — 직결도 기어 조합도 multi-turn
    액추에이터로 계산한다(작동시간 = 회전수 ÷ rpm, 기어 입력축을 돌린다). 그 밖의 형식 · 빈 칸(미확인) · N/A인 계열은
    후보가 되지 않는다 — 원본 점검이 경고로 알린다(checks._turn_types)."""
    def labels(data: dict, r: Requirement) -> set[str]:
        res = Matcher(Catalog(data)).match(r)
        return {m.label.split()[0] for m in res.matches + res.rejected}

    assert labels(SIZING, req()) == {"MA01", "MA02"} and labels(WORM, part()) == {"MA01"}      # 웜 입력 플랜지는 F10뿐이다 (MA01)
    for kind in ("Part-turn", "Linear", None, NA):
        other = [actuator_range(turn_type=kind)]
        assert labels({**SIZING, "ActuatorRanges": other}, req()) == set(), kind                 # 직결
        assert labels({**WORM, "ActuatorRanges": other}, part()) == set(), kind                  # 기어 입력
    mixed = {**WORM, "ActuatorRanges": [actuator_range("MA"), actuator_range("QA", turn_type="Part-turn")],
             "ActuatorSizes": [size("MA01"), size("MA02", "QA")]}
    assert labels(mixed, req()) == {"MA01"} and labels(mixed, part()) == {"MA01"}               # MA02(QA)만 빠진다 — MA 계열은 그대로


def test_worm_combination_values() -> None:
    res = Matcher(Catalog(WORM)).match(part())
    m = by_label(res, "MA01 0.4kW 19rpm / SBWG-01-1SM")
    # 액추에이터 토크 150 → 기어 최대 입력 71.8까지만 쓴다 → × MA 27.8 = 1996 (≤ 최대 출력 2000)
    assert m.values["CbRatedTorque"] == pytest.approx(71.8 * 27.8)
    assert m.values["StrokeTimeResult"] == pytest.approx(22 / 19 * 60)                 # 비 88 ÷ 4 = 22 turns ÷ rpm × 60
    assert m.values["GearboxRatio"] == 88 and m.performance.weight is None             # MA 무게 미확인이면 합계도 미확인
    gear_checks = [c for c in m.checks if c.name == "Gearbox"]
    assert [c.status for c in gear_checks] == [Status.CHECK]                           # 150 > 71.8 → 토크 스위치 설정
    assert m.status is Status.CHECK


def test_torque_switch_setting_is_shown_not_judged(catalog: Catalog) -> None:
    """토크 스위치 설정 — 필요 = 요구 ÷ MA, 상한 = 밸브 쪽 정격 ÷ MA, % = ÷ 모터 최대 토크(토크표 값). 판정은 내지 않는다."""
    worm = by_label(Matcher(Catalog(WORM)).match(part()), "MA01 0.4kW 19rpm / SBWG-01-1SM")   # 요구 1000, MA 27.8, 모터 최대 150
    p = worm.performance
    assert (p.torque_setting, p.torque_setting_pct) == (pytest.approx(1000 / 27.8), pytest.approx(1000 / 27.8 / 150 * 100))
    assert (p.torque_setting_max, p.torque_setting_max_pct) == (pytest.approx(71.8), pytest.approx(71.8 / 150 * 100))   # 기어 최대 입력이 상한
    trace = {t.label: (t.expr, t.result) for t in worm.trace}
    assert trace["토크 스위치 설정 (필요)"] == ("1000.0 ÷ MA 27.8 ÷ 모터 최대 150", "36.0 N·m (24.0%)")
    assert trace["토크 스위치 설정 (상한)"] == ("정격 1996 ÷ MA 27.8 ÷ 모터 최대 150", "71.8 N·m (47.9%)")
    assert [c.name for c in worm.checks] == ["Low torque", "Gearbox", "Stroke time", "Adaption", "Coupling dimension", "Flange rating",
                                             "Power supply"]                           # 토크 스위치 설정이라는 판정은 없다
    direct = by_label(Matcher(catalog).match(req()), "MA01 0.4kW 19rpm")                 # 직결: 요구 120, 모터 최대 150 — 상한은 100 %다
    assert {t.label: (t.expr, t.result) for t in direct.trace if "설정" in t.label} == {
        "토크 스위치 설정 (필요)": ("120.0 ÷ 모터 최대 150", "120.0 N·m (80.0%)"),
        "토크 스위치 설정 (상한)": ("정격 150 ÷ 모터 최대 150", "150.0 N·m (100.0%)")}
    blank = by_label(Matcher(catalog).match(req(seating_torque_nm=None)), "MA01 0.4kW 19rpm").performance
    assert blank.torque_setting is None and blank.torque_setting_pct is None            # 요구가 없으면 상한만 낸다
    assert (blank.torque_setting_max, blank.torque_setting_max_pct) == (150, pytest.approx(100.0))


def tcb(evaluation) -> list[tuple[Status, str]]:
    """그 조합의 완충 베이스(Thrust compensation base) 판정 — (판정, 사유)."""
    return [(c.status, c.message) for c in evaluation.checks if c.name == "Thrust compensation base"]


def tcb_compared(evaluation) -> tuple[str, str] | None:
    """계산 근거의 완충 베이스 줄 — (비교한 값, 결과). 비교하지 않은 조합은 None."""
    return next(((t.expr, t.result) for t in evaluation.trace if t.label == "Thrust compensation base"), None)


def test_linear_speed_is_the_stroke_length_over_the_stroke_time(catalog: Catalog) -> None:
    """Linear speed(SST Batch 표 AR열) = Stroke length ÷ 작동시간, mm/sec. Stroke length가 없는 줄 · Part-turn 줄은 내지 않는다."""
    m = by_label(Matcher(catalog).match(req(stroke_length_mm=300.0)), "MA02 0.75kW 19rpm")     # 30 turns ÷ 19 rpm × 60 = 94.7 s
    assert m.performance.linear_speed == m.values["ActuatorLinearSpeed"] == pytest.approx(300 / (30 / 19 * 60))
    assert {t.label: (t.expr, t.result) for t in m.trace}["Linear speed"] == ("Stroke length 300 mm ÷ 94.7 s", "3.17 mm/sec (190 mm/min)")
    without = by_label(Matcher(catalog).match(req()), "MA02 0.75kW 19rpm")
    assert without.performance.linear_speed is None and "Linear speed" not in {t.label for t in without.trace}
    worm = by_label(Matcher(Catalog(WORM)).match(part(stroke_length_mm=300.0)), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert worm.performance.stroke_time is not None and worm.performance.linear_speed is None   # 직선 행정이 없다


def test_a_fast_stem_asks_to_check_the_thrust_compensation_base() -> None:
    """완충 베이스(TCB) — 스템 속도가 계열의 추천 속도(gate 600 · globe 300 mm/min) 이상이면 ⚠, 미만이면 판정 줄이 없다("충족"도 없다).
    직결 thrust 베이스 줄만 본다. Type이 Gate · Globe가 아니면 낮은 쪽과 비교한다. 추천 속도가 원본에 없으면 보지 않는다.
    비교한 값은 이상이든 미만이든 계산 근거에 남는다 — 판정 줄이 없는 것이 느려서인지 보지 않아서인지 알 수 있다."""
    def fast(ranges: list[dict] | None = None, **line):
        """MA01 0.4kW 43rpm · 30 turns → 41.9 s. Stroke length 500 mm = 717 mm/min, 400 mm = 573 mm/min, 200 mm = 287 mm/min."""
        data = {**SIZING, "ActuatorRanges": ranges or [actuator_range(tcb_gate_mm_min=600.0, tcb_globe_mm_min=300.0)]}
        r = req(**{"seating_torque_nm": 80.0, "seating_thrust_kn": 20.0, "stroke_time_s": 40.0, **line})
        return by_label(Matcher(Catalog(data)).match(r), "MA01 0.4kW 43rpm")

    gate = fast(valve_type="GATE", stroke_length_mm=500.0)
    assert tcb(gate) == [(Status.CHECK, "스템 속도 717 mm/min ≥ Gate 추천 600 mm/min — 완충 베이스(TCB) 적용 확인 필요")]
    assert gate.status is Status.CHECK and gate.performance.linear_speed * 60 == pytest.approx(500 / (30 / 43 * 60) * 60)
    assert tcb_compared(gate) == ("스템 속도 717 mm/min · Gate 추천 600 mm/min", "717 ≥ 600 mm/min")
    slow = fast(valve_type="Gate", stroke_length_mm=400.0)
    assert tcb(slow) == []                                                               # 573 < 600 — 판정 줄이 없다
    assert tcb_compared(slow) == ("스템 속도 573 mm/min · Gate 추천 600 mm/min", "573 < 600 mm/min")   # 비교한 값은 남는다
    near = fast(valve_type="Gate", stroke_length_mm=599.6 * (30 / 43))                   # 반올림하면 600 — 자리를 늘려 적는다
    assert tcb(near) == [] and tcb_compared(near)[1] == "599.6 < 600 mm/min"
    sluice = fast(valve_type="Sluice", stroke_length_mm=400.0)
    assert tcb_compared(sluice) == ("스템 속도 573 mm/min · 300 mm/min (Type이 Gate · Globe가 아니어서 낮은 쪽 추천 속도와 비교)",
                                    "573 ≥ 300 mm/min")
    assert tcb(fast(valve_type="Globe", stroke_length_mm=400.0)) == [
        (Status.CHECK, "스템 속도 573 mm/min ≥ Globe 추천 300 mm/min — 완충 베이스(TCB) 적용 확인 필요")]
    assert tcb(fast(valve_type="Sluice", stroke_length_mm=400.0)) == [
        (Status.CHECK, "스템 속도 573 mm/min ≥ 300 mm/min (Type이 Gate · Globe가 아니어서 낮은 쪽 추천 속도와 비교) — "
                       "완충 베이스(TCB) 적용 확인 필요")]
    assert tcb(fast(valve_type=None, stroke_length_mm=200.0)) == []                      # 287 < 300
    for unseen in (fast(valve_type="Gate", stroke_length_mm=None),                       # 스템 속도를 모른다
                   fast(valve_type="Gate", stroke_length_mm=500.0, seating_thrust_kn=None),   # non-thrust 베이스 — 추력을 받지 않는다
                   fast([actuator_range()], valve_type="Gate", stroke_length_mm=500.0)):      # 원본에 추천 속도가 없다
        assert tcb(unseen) == [] and tcb_compared(unseen) is None
    assert tcb(fast([actuator_range(tcb_gate_mm_min=NA, tcb_globe_mm_min=300.0)], valve_type="Gate", stroke_length_mm=500.0)) == []
    exact = fast(valve_type="Gate", stroke_length_mm=600 * (30 / 43))                    # 꼭 600 mm/min — 이상이다
    assert tcb(exact) == [(Status.CHECK, "스템 속도 600 mm/min ≥ Gate 추천 600 mm/min — 완충 베이스(TCB) 적용 확인 필요")]
    bevel = Matcher(Catalog(BEVEL)).match(req(seating_torque_nm=900.0, seating_thrust_kn=100.0, valve_type="Gate", stroke_length_mm=5000.0,
                                             stroke_time_s=None))
    geared = [m for m in bevel.matches + bevel.rejected if m.gearbox]
    assert bevel.matches and all(tcb(m) == [] and tcb_compared(m) is None for m in geared)   # 기어가 추력을 받는다


def test_valve_kind_reads_gate_and_globe_from_the_type_text() -> None:
    from sizing.domain.requirement import valve_kind
    assert [valve_kind(t) for t in ("GATE", "Gate valve", "Knife gate", "globe", "Globe (angle)")] == ["gate"] * 3 + ["globe"] * 2
    assert [valve_kind(t) for t in (None, "", "Butterfly", "Sluice", "Gate/Globe")] == [None] * 5


def test_worm_needs_input_within_limit() -> None:
    res = Matcher(Catalog(WORM)).match(part(seating_torque_nm=2100.0))
    assert not any(m.gearbox and m.gearbox.name == "SBWG-01-1SM" for m in res.matches)  # 2100 > 71.8 × 27.8 = 1996
    assert res.screened["토크 부족"] >= 1                                                 # 평가 전에 제외하고 이유별로 센다


def test_worm_five_second_minimum_and_screening() -> None:
    res = Matcher(Catalog(WORM)).match(part(seating_torque_nm=100.0, stroke_time_s=None))
    assert not any(m.speed.rpm == 146 and m.gearbox.name == "SBWG-0M" for m in res.matches)   # 9 ÷ 146 × 60 = 3.7 s < 5 s
    assert res.screened.get("작동시간 5초 미만", 0) >= 1


def test_gear_input_mates_the_key_base() -> None:
    """짝(조합 표 대신 계산): 모델 출력 플랜지가 기어 입력 플랜지(여럿) 안이고 입력축 최대 지름이 key 보어 안이면 붙는다
    (ActuatorModel.mates). 사유에는 비교한 값이 실린다 — 맞으면 OK 줄, 값이 비면 원본에 없는 값을 알리는 Check,
    입력축 최대가 보어 최대를 넘으면 더 가는 축이 되는지 묻는 Check(제외하지 않는다)."""
    res = Matcher(Catalog(WORM)).match(part(seating_torque_nm=500.0, stroke_time_s=40.0))   # 20–60 s
    labels = {m.label for m in res.matches + res.rejected}
    assert "MA02 0.75kW 19rpm / SBWG-01-1SM" not in labels and res.screened["장착 불가 조합"] >= 1   # F14 ∉ (F10) → 제외한다
    fits = by_label(Matcher(Catalog(WORM)).match(part()), "MA01 0.4kW 19rpm / SBWG-01-1SM")   # 69.5 s ∈ 30–90 s
    assert adaption(fits) == [(Status.OK, "SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 최대 25 mm, MA01 F10 NON-THRUST 허용 20–30 mm")]
    assert not [c for c in fits.warnings if c.name == "Adaption"]                       # 맞으면 경고로 세지 않는다
    thick = Catalog({**WORM, "Gearboxes": [{**WORM["Gearboxes"][0], "input_flanges": ("F10", "F14"), "input_shaft_max_mm": 35}]})
    asked = by_label(Matcher(thick).match(part()), "MA01 0.4kW 19rpm / SBWG-01-1SM")       # 최대 35 > 보어 최대 30 — 남는다
    assert adaption(asked) == [(Status.CHECK, "SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 최대 35 mm > MA01 F10 NON-THRUST"
                                              " 최대 30 mm — 축을 30 mm 이하로 제작할 수 있는지 확인 필요")]
    assert adaption(by_label(res, "MA01 0.4kW 19rpm / SBWG-0M")) == [                   # 기어 입력 값이 비면 확인필요
        (Status.CHECK, "SBWG-0M 입력 플랜지 미확인(MA01 쪽은 F10) · 입력축 미확인(MA01 F10 NON-THRUST 허용 20–30 mm)"
                       " — 마스터 데이터에 없는 값: 기어 입력 플랜지 · 입력축")]
    assert adaption(by_label(res, "MA02 0.75kW 19rpm / SBWG-0M")) == [                  # 베이스 보어 최소도 비었다
        (Status.CHECK, "SBWG-0M 입력 플랜지 미확인(MA02 쪽은 F14) · 입력축 미확인(MA02 F14 NON-THRUST 최대 46 mm)"
                       " — 마스터 데이터에 없는 값: 기어 입력 플랜지 · 입력축, 베이스 보어 최소")]


def test_adaption_reason_carries_the_compared_values() -> None:
    """붙지 않는 조합은 평가 전에 제외되지만(screen), 평가하면 사유가 어긋난 값을 짚는다. 일부만 빈 값도 그 값만 알린다."""
    cat = Catalog(WORM)
    matcher, ma01, gear = Matcher(cat), cat.models_of("MA01")[0], cat.gearboxes["SBWG-01-1SM"]
    speed_19 = next(s for s in cat.speeds_for("MA01", "3", "60") if s.rpm == 19 and s.motor_kw == 0.4)

    def reason(model, gearbox) -> list[tuple[Status, str]]:
        return adaption(matcher.evaluate(GearedDrive(model, speed_19, None, gearbox), part()))

    base = "MA01 F10 NON-THRUST"
    assert reason(ma01, replace(gear, input_flanges=("F14", "F16"))) == [
        (Status.FAIL, f"SBWG-01-1SM 입력 플랜지 F14, F16 ≠ MA01 F10 · 입력축 최대 25 mm, {base} 허용 20–30 mm — 장착 불가")]
    assert reason(ma01, replace(gear, input_shaft_max_mm=18)) == [
        (Status.FAIL, f"SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 최대 18 mm < {base} 최소 20 mm — 장착 불가")]
    no_min = Catalog({**WORM, "Actuators": [{**WORM["Actuators"][0], "key_bore_min_mm": None}]}).models_of("MA01")[0]
    assert reason(no_min, gear) == [
        (Status.CHECK, f"SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 최대 25 mm ≤ {base} 최대 30 mm — 마스터 데이터에 없는 값: 베이스 보어 최소")]
    assert reason(no_min, replace(gear, input_flanges=None, input_shaft_max_mm=32)) == [      # 빈 값과 굵은 축을 같이 알린다
        (Status.CHECK, f"SBWG-01-1SM 입력 플랜지 미확인(MA01 쪽은 F10) · 입력축 최대 32 mm > {base} 최대 30 mm"
                       " — 마스터 데이터에 없는 값: 기어 입력 플랜지, 베이스 보어 최소; 축을 30 mm 이하로 제작할 수 있는지 확인 필요")]
    inch = Requirement(part().line, Settings(turn_type="Part", voltage_v=380.0, units=Units(length="in")))
    shown = adaption(matcher.evaluate(GearedDrive(ma01, speed_19, None, gear), inch))
    assert shown == [(Status.OK, f"SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 최대 0.984 in, {base} 허용 0.787–1.181 in")]   # Batch 단위


def test_mating_rules() -> None:
    """기어 입력은 삼보 카탈로그 2026 p.36의 꼴이다 — 붙는 플랜지 여럿, 입력축 최대 지름(Max ΦD). 보어는 축에 맞춰 가공한다."""
    cat = Catalog(WORM)
    ma01 = cat.models_of("MA01")[0]
    gear = cat.gearboxes["SBWG-01-1SM"]
    assert ma01.mates(gear) == MATE_OK
    assert ma01.mates(replace(gear, input_flanges=("F14", "F10", "F16"))) == MATE_OK             # 여럿 가운데 하나면 붙는다
    assert ma01.mates(replace(gear, input_flanges=("F14",))) == MATE_NO                          # 모델 플랜지가 없다
    assert ma01.mates(replace(gear, input_flanges=())) == MATE_NO                                # N/A = 붙는 플랜지가 없다
    assert ma01.mates(replace(gear, input_shaft_max_mm=30)) == MATE_OK                           # 최대 30 = 보어 최대 30
    assert ma01.mates(replace(gear, input_shaft_max_mm=32)) == MATE_UNKNOWN                      # 최대 32 > 보어 30 — 더 가는 축은 확인필요
    assert ma01.mates(replace(gear, input_shaft_max_mm=18)) == MATE_NO                           # 가장 굵은 축 18 < 보어 최소 20
    assert ma01.mates(replace(gear, input_flanges=None)) == MATE_UNKNOWN                         # 플랜지가 비면 미확인
    no_min = Catalog({**WORM, "Actuators": [{**WORM["Actuators"][0], "key_bore_min_mm": None}]}).models_of("MA01")[0]
    assert no_min.mates(gear) == MATE_UNKNOWN                                                    # 보어 최소가 비면 미확인


def test_gearbox_kinds_own_their_rules() -> None:
    """웜 · 베벨의 차이는 기어박스 하위 클래스가 안다 — 입력 회전 · 추력 · 스템 · 최소 작동시간 · 밸브 쪽 rpm."""
    worm = Catalog(WORM).gearboxes["SBWG-01-1SM"]
    bevel = Catalog(BEVEL).gearboxes["SB-V1M"]
    assert isinstance(worm, WormGearbox) and isinstance(bevel, BevelGearbox)
    assert (worm.valve_turn_type, bevel.valve_turn_type) == ("Part", "Multi")
    assert worm.input_turns(10.0) == 22 and bevel.input_turns(10.0) == pytest.approx(35)    # 비 ÷ 4 · turns × 비
    assert (worm.takes_thrust, worm.thrust_capacity(), bevel.thrust_capacity()) == (False, None, 141)
    assert worm.stem_limit("thrust") == (60, "보어 최대", "non-thrust")
    assert (worm.extended_bush_limit(), bevel.extended_bush_limit()) == (50, NA)            # 연장형 부시는 웜에만 있다
    assert bevel.stem_limit("thrust") == (55, "나사 스템 최대(TW)", "thrust") and bevel.stem_limit("non-thrust")[2] == "non-thrust"
    assert (worm.min_stroke_s, bevel.min_stroke_s) == (5.0, None)
    assert (worm.output_rpm(19.0), bevel.output_rpm(35.0)) == (None, 10.0)


def test_worm_input_turns_come_from_the_ratio() -> None:
    """웜의 입력 회전(Turns to close)은 표에 적지 않고 비 ÷ 4로 계산한다 (ISG p.80 · 86) — 131.7 ÷ 4 = 32.925.
    비가 빈 웜은 평가하지 못한다(베벨과 같다)."""
    def with_ratio(ratio) -> Catalog:
        return Catalog({**WORM, "Gearboxes": [{**WORM["Gearboxes"][0], "ratio": ratio}]})

    cat = with_ratio(131.7)
    assert cat.gearboxes["SBWG-01-1SM"].input_turns(None) == pytest.approx(32.925)
    res = Matcher(cat).match(part(stroke_time_s=100.0))                                 # 50–150 s
    m = next(x for x in res.matches if x.label == "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert m.values["StrokeTimeResult"] == pytest.approx(131.7 / 4 / 19 * 60)           # 104.0 s
    assert [(t.expr, t.result) for t in m.trace if t.label == "작동시간"] == [("비 131.7 ÷ 4 ÷ 19 rpm × 60", "104.0 s")]
    blank = Matcher(with_ratio(None)).match(part(stroke_time_s=100.0))
    assert not blank.matches and blank.rejected
    assert all([(c.name, c.status, c.message) for c in x.checks] ==
               [("Low torque", Status.NOT_EVALUABLE, "SBWG-01-1SM 비 빈 칸")] for x in blank.rejected)


def test_model_supply_and_option_availability() -> None:
    """전원 목록 · 옵션 가능 여부는 계산한다 — 빈 목록은 미확인(None), N/A는 없다, 목록 밖은 N."""
    supply = SupplyRange(("3",), ("50", "60"), ("380",), ("500",))
    assert [supply.availability(v, "3", "60") for v in (380.0, 500.0, 220.0)] == ["표준", "옵션", "N"]
    assert supply.availability(380.0, "1", "60") == "N"
    assert SupplyRange(("3",), ("60",), ("380",), None).availability(500.0, "3", "60") is None
    opt = Option("EXP", "enclosure", None, None, available_for=("MA",), not_for=("MA06",))
    cat = Catalog(sizing([model("MA01", "F10"), model("MA06", "F10"), model("MS01", "F10")], [],
                         ranges=[actuator_range(), actuator_range("MS")],
                         sizes=[size("MA01"), size("MA06"), size("MS01", "MS")]))
    ma01, ma06, ms01 = (cat.models_of(s)[0] for s in ("MA01", "MA06", "MS01"))
    assert (opt.availability(ma01), opt.availability(ma06), opt.availability(ms01)) == ("Y", "N", None)


def test_worm_bore_and_flange() -> None:
    r = Requirement(part().line, part().settings.with_(output_flange="F10"))
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert any(c.name == "Adaption" and c.status is Status.FAIL for c in m.checks)     # F10 ∉ F14·F16
    big = by_label(Matcher(Catalog(WORM)).match(part(coupling_dimension_mm=70.0)), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert any(c.name == "Coupling dimension" and c.status is Status.FAIL for c in big.checks)


def test_worm_shaft_between_the_two_bush_limits_is_a_check() -> None:
    """부시를 BLANK로 발주하면 연장형 부시(최대 50)가 나온다(삼보 공지 2026-12-23). 축이 연장형 한도를 넘고 일반 부시의 한도(최대 60)
    안이면 그 기어로 되므로 떨어뜨리지 않고, 일반 부시로 발주해야 한다는 ⚠를 낸다. 연장형 한도가 빈 칸이면 ⚠ 미확인,
    N/A(연장형이 기본이 아닌 크기)면 일반 부시의 한도만 본다. 축 지름을 적지 않은 줄에는 판정이 없다."""
    gear, label = "SBWG-01-1SM", "MA01 0.4kW 19rpm / SBWG-01-1SM"

    def judged(dim, extended=50, torque_only=False, units=Units()):
        rows = [{**WORM["Gearboxes"][0], "bore_extended_max_mm": extended}]
        r = part(coupling_dimension_mm=dim)
        r = Requirement(r.line, r.settings.with_(match_torque_only=torque_only, units=units))
        res = Matcher(Catalog({**WORM, "Gearboxes": rows})).match(r)
        m = by_label(res, label)
        assert (m in res.matches) == (m.status is not Status.FAIL)                              # ⚠는 고를 수 있는 채로 남는다
        return [(c.status, c.message) for c in m.checks if c.name == "Coupling dimension"]

    normal = f"60 mm > {gear} 연장형 부시 보어 최대 50 mm — 일반 부시로 발주 필요 (보어 최대 60 mm)"
    assert judged(40.0) == [(Status.OK, f"40 mm ≤ {gear} 연장형 부시 보어 최대 50 mm")]
    assert judged(50.0)[0][0] is Status.OK                                                      # 같으면 된다
    assert judged(50.5) == [(Status.CHECK, normal.replace("60 mm >", "50.5 mm >"))] and judged(60.0) == [(Status.CHECK, normal)]
    assert judged(61.0) == [(Status.FAIL, f"61 mm > {gear} 보어 최대 60 mm")]                    # 일반 부시로도 안 된다
    assert judged(61.0, torque_only=True)[0][0] is Status.CHECK and judged(55.0, torque_only=True)[0][0] is Status.CHECK
    assert judged(40.0, extended=None) == [(Status.CHECK, f"40 mm ≤ {gear} 보어 최대 60 mm — 연장형 부시 보어 최대 미확인")]
    assert judged(61.0, extended=None)[0][0] is Status.FAIL
    assert judged(55.0, extended=NA) == [(Status.OK, f"55 mm ≤ {gear} 보어 최대 60 mm")]
    assert judged(None) == judged(None, extended=None) == []
    assert judged(55.0, units=Units(length="in")) == [
        (Status.CHECK, f"2.165 in > {gear} 연장형 부시 보어 최대 1.969 in — 일반 부시로 발주 필요 (보어 최대 2.362 in)")]   # Batch 단위
    m = by_label(Matcher(Catalog(WORM)).match(part(coupling_dimension_mm=55.0)), label)
    assert m.values["CouplingMaxDimension"] == 60                                               # 결과에 보이는 최대는 일반 부시의 것이다


# ── Multi-turn: MA + 삼보 베벨기어 (ISG p.81, p.84–85) ──
BEVEL = {
    **SIZING,
    "GearboxRanges": [gearbox_range("SB-V", "bevel"), gearbox_range("SB-VH", "bevel")],
    "Gearboxes": [
        gearbox("SB-V1M", "SB-V", ratio=3.5, mech_advantage=3.3, max_input_torque_nm=294.7, max_output_torque_nm=980,
                max_thrust_kn=141, output_flanges=("F16", "F14"), bore_max_mm=45, stem_max_mm=55),
        gearbox("SB-V2HM", "SB-VH", ratio=4, mech_advantage=3.8, max_input_torque_nm=763.2, max_output_torque_nm=2900,
                max_thrust_kn=1080, output_flanges=("F25", "F20"), bore_max_mm=55, stem_max_mm=65),
    ],
}


def multi(requires_gearbox: str = "Any", **line) -> Requirement:
    base = dict(line_id="M1", seating_torque_nm=300.0, seating_thrust_kn=100.0, number_of_turns=10.0, stroke_time_s=60.0,
                coupling_type="thrust", coupling_dimension_mm=50.0)
    return Requirement(ValveLine(**{**base, **line}), Settings(voltage_v=380.0, requires_gearbox=requires_gearbox))


def test_bevel_combination_values() -> None:
    m = by_label(Matcher(Catalog(BEVEL)).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
    # 액추에이터 토크 101 (≤ 기어 입력 294.7) → × MA 3.3 = 333.3 (≤ 최대 출력 980)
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
    # 130 kN × 333.3 ÷ 240 = 180.5 kN > 기어 최대 추력 141 kN → 설정 토크를 낮춰야 함 (직결 베이스와 같은 규칙)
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


def test_line_inputs_override_batch_settings() -> None:
    """입력도 상속이다: 줄은 Batch settings를 물려받고, 줄이 덮어쓴 값(LINE_INPUTS)만 다르다."""
    from sizing.domain.requirement import line_settings
    r = multi(requires_gearbox="Yes")
    line_no = Requirement(r.line, line_settings(r.settings, {"requires_gearbox": "No", "valve_tag": "무시"}))
    assert line_no.requires_gearbox == "No" and line_no.settings.voltage_v == r.settings.voltage_v
    res = Matcher(Catalog(BEVEL)).match(line_no)
    assert {m.gearbox is None for m in res.matches + res.rejected} == {True}
    assert line_settings(r.settings, {}) is r.settings                                 # 덮어쓴 값이 없으면 Batch settings 그대로
    assert line_settings(r.settings, {"gearbox_ranges": ["SB-V"]}).gearbox_ranges == ("SB-V",)
    assert Requirement(r.line, r.settings.with_(requires_gearbox="엉뚱")).requires_gearbox == "Any"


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


def test_a_torque_above_the_old_base_value_is_judged_by_the_torque_table(catalog) -> None:
    """카탈로그 베이스 표의 최대토크(MA01 138 N·m)는 옛 정보라 쓰지 않는다(NOAH 확인 2026-12-15, DESIGN 열린 질문 1) —
    요구가 그 값보다 커도 토크 테이블의 값(150) 안이면 ✅이고, 토크 테이블의 값을 넘으면 ❌다."""
    m = by_label(Matcher(catalog).match(req(seating_torque_nm=120.0)), "MA01 0.4kW 19rpm")   # 요구 144 ≤ 150
    assert m.status is Status.OK and m.performance.rated_torque == 150
    assert [(c.status, c.message) for c in m.checks if c.name == "Low torque"] == [(Status.OK, "150 ≥ 144.0 N·m")]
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

    def reason(t):
        m = by_label(Matcher(catalog).match(req(mast_torque_nm=t)), "MA02 0.75kW 19rpm")
        return next(c.message for c in m.checks if c.name == "MAST")
    assert reason(500.0).startswith("stall 585.0–780.0 N·m (1.5–2배, Noah MA 배수 미확인) > MAST 500 N·m —")      # 1.5배로도 넘는다
    assert reason(700.0).startswith("stall 585.0–780.0 N·m (1.5–2배, Noah MA 배수 미확인) · 2배이면 MAST 700 N·m 초과 —")


def test_pcu_check_uses_engine_modulating_rating() -> None:
    """PCU 점검은 엔진의 모듈레이팅 정격(액추에이터 50%를 기어로 올린 값)을 쓴다 — 기어 조합 정격의 절반이 아니다."""
    r = part()                                                                          # 1000 N·m, Isolating
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    assert m.values["CbRatedModulatingTorque"] == pytest.approx(71.8 * 27.8)            # min(150 × 50%, 기어 최대 입력 71.8) × MA
    final = configurator().final(m, r, {"PCU"})
    assert not any("PCU" in p for p in final.problems)                                  # 1996 ≥ 1000 (기어 조합 정격의 절반 998이 아니다)


def test_match_torque_only_turns_flange_and_bore_into_warnings() -> None:
    """Match torque only면 작동시간 · 출력 플랜지 · 커플링 치수는 경고만 한다 (RQM p.98)."""
    r = part(coupling_dimension_mm=70.0)
    r = Requirement(r.line, r.settings.with_(output_flange="F10", match_torque_only=True))
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
    relaxed = [c for c in m.warnings if c.name in ("Adaption", "Coupling dimension")]   # 짝이 맞는다는 OK 줄은 경고가 아니다
    assert len(relaxed) == 2 and all(c.status is Status.CHECK for c in relaxed) and m.status.selectable


def test_a_model_reads_the_values_of_its_size_and_range() -> None:
    """값은 그 값이 달린 행에 한 번 있다 — 모델은 무게 · 핸들을 크기 행에서, 전원 · 외함을 계열 행에서 읽는다."""
    tables = {**SIZING, "Flanges": ROOMY, "ActuatorRanges": [actuator_range(ip="IP68"), actuator_range("MB", volts_std=("400",))],
              "ActuatorSizes": [size("MA01", weight_kg=21.0, hw_side_ratio=14.3), size("MA02", "MB")]}
    cat = Catalog(tables)
    ma01, ma02 = cat.models_of("MA01")[0], cat.models_of("MA02")[0]
    assert (ma01.range, ma02.range) == ("MA", "MB")
    assert (ma01.weight_kg, ma02.weight_kg) == (21.0, None)                                   # 크기 값은 그 크기만
    assert (ma01.ip, ma02.ip) == ("IP68", None)                                               # 계열 값은 그 계열의 크기만
    assert ma01.supply.std_volts == {380.0} and ma02.supply.std_volts == {400.0}
    assert [(h.hw_type, h.standard, h.ratio) for h in ma01.handwheels] == [("side", True, 14.3)] and ma02.handwheels == ()
    orphan = Catalog({**tables, "ActuatorSizes": tables["ActuatorSizes"][:1]}).models_of("MA02")[0]
    assert (orphan.range, orphan.ip, orphan.weight_kg, orphan.handwheels) == (None, None, None, ())   # 크기 행이 없으면 미확인
    with pytest.raises(AttributeError):
        ma01.no_such_value
    r = Requirement(req().line, req().settings.with_(voltage_v=400.0))
    res = Matcher(cat).match(r)
    assert by_label(res, "MA02 0.75kW 19rpm").status is Status.OK
    assert by_label(res, "MA01 0.4kW 19rpm").status is Status.FAIL                            # MA 계열에는 400 V가 없다


def test_a_gearbox_is_worm_or_bevel_by_its_range() -> None:
    """기어 한 종의 종류는 계열(GearboxRanges.gear_type)이 정한다. 계열 행이 없거나 종류가 빈 기어는 후보가 되지 않는다."""
    tables = {**SIZING, "GearboxRanges": [gearbox_range("SBWG", "worm", ip="IP67"), gearbox_range("SB-V", "bevel"),
                                          gearbox_range("NEW", None)],
              "Gearboxes": [gearbox("W1", "SBWG"), gearbox("B1", "SB-V"), gearbox("N1", "NEW"), gearbox("X1", "NOPE")]}
    cat = Catalog(tables)
    assert {name: type(g) for name, g in cat.gearboxes.items()} == {"W1": WormGearbox, "B1": BevelGearbox}
    assert (cat.gearboxes["W1"].ip, cat.gearboxes["B1"].ip, cat.gearboxes["W1"].maker) == ("IP67", None, "삼보")
    assert [g.name for g in cat.gearboxes_for("Part")] == ["W1"] and [g.name for g in cat.gearboxes_for("Multi")] == ["B1"]


def test_option_voltage_is_the_models_and_its_option_comes_in_configuration() -> None:
    """500–600 V는 계열의 옵션 전압이다 — 엔진은 모델이 받는지만 본다(옵션을 모른다, 사용자 결정 2026-12-02).
    붙일 옵션(Options.added_when = supply=option → HV600)은 Product options 기본값과 Item name에 들어가고, 그 크기에 쓸 수 있는지는
    Product options가 알린다."""
    tables = {**SIZING, "ActuatorRanges": [actuator_range(volts_option=("500",))]}
    conf = {"Options": CONFIGURATION["Options"] + [{"option": "HV600", "group": "power", "available_for": ("MA02",),
                                                    "added_when": "supply=option"}]}
    r = Requirement(req().line, req().settings.with_(voltage_v=500.0))
    res = Matcher(Catalog(tables)).match(r)
    m = by_label(res, "MA02 0.75kW 19rpm")
    power = [c for c in m.checks if c.name == "Power supply"]
    assert [c.status for c in power] == [Status.OK] and "옵션 전압" in power[0].message and "HV600" not in power[0].message
    assert "RequiredOptions" not in m.values                                            # 옵션은 엔진 출력이 아니다
    cfg = configurator(conf)
    assert cfg.defaults(r, m) == {"HV600"}
    assert cfg.final(m, r, cfg.defaults(r, m)).name == "MA02/F14/0.75kW/19RPM/ON-OFF/HV600"
    small = by_label(res, "MA01 0.4kW 19rpm")
    assert [c.status for c in small.checks if c.name == "Power supply"] == [Status.OK]   # MA01도 500 V를 받는다
    assert "HV600: MA01 가능 여부 미확인" in cfg.final(small, r, {"HV600"}).problems  # 쓸 수 있는지는 Product options가


def test_range_without_values_is_reported_not_guessed() -> None:
    """MS처럼 계열 행만 있고 크기 · 속도 값이 없는 계열을 고르면 후보 없이 이유를 알린다 (사용자 결정 2026-12-02)."""
    tables = {**SIZING, "ActuatorRanges": SIZING["ActuatorRanges"] + [actuator_range("MS", description="NOAH 최신 MS 토크표 대기")]}
    r = req()
    both = Requirement(r.line, r.settings.with_(actuator_ranges=("MA", "MS")))
    res = Matcher(Catalog(tables)).match(both)
    assert any(i.startswith("MS: ") and "NOAH 최신 MS 토크표 대기" in i for i in res.input_issues)
    assert {m.speed.size[:2] for m in res.matches + res.rejected} == {"MA"}
    assert not any(i.startswith("MA: ") for i in res.input_issues)


# ── P5: 규칙 객체 · 평가 결과 · 성능 값 · 순위 ──
def test_performance_speaks_sst_names() -> None:
    """성능 값은 타입 있는 필드다. as_sst()가 SST 이름으로 내고, 빈 값(None)은 뺀다."""
    from dataclasses import fields

    from sizing.domain.evaluation import Performance
    assert {f.name for f in fields(Performance)} == set(Performance.SST)                 # 필드마다 SST 이름이 있다
    p = Performance(rated_torque=138.0, stroke_time=None, flange="F10")
    assert p.as_sst() == {"CbRatedTorque": 138.0, "Flange": "F10"}


def test_evaluation_is_immutable_and_ranking_makes_new_results(catalog) -> None:
    import dataclasses

    from sizing.domain.ranking import Ranking
    r = req(stroke_time_s=None)
    res = Matcher(catalog).match(r)
    best = res.best
    with pytest.raises(dataclasses.FrozenInstanceError):
        best.rank = "9"                                                                  # 평가 결과는 바뀌지 않는다
    again = Ranking(r).order([dataclasses.replace(e, rank="") for e in res.matches])
    assert [e.rank for e in again] == [e.rank for e in res.matches]                     # 순위는 새 결과로 붙는다
    assert best.performance.rated_torque == best.values["CbRatedTorque"]


def test_rules_are_objects_in_one_order() -> None:
    """판정은 규칙 객체가 낸다 — 규칙 이름은 RQM Warning 이름이고, 차례(STEPS)가 판정 · 계산 근거 줄의 차례다.
    규칙을 빼면 그 판정이 나오지 않는다(규칙을 바꿔 끼울 수 있다)."""
    from sizing.domain.evaluation import CheckName
    from sizing.domain.rules import STEPS, Mast, Rule
    names = {v for k, v in vars(CheckName).items() if k.isupper()}
    assert all(s.name in names for s in STEPS if isinstance(s, Rule))
    r = req(mast_torque_nm=500.0)
    with_mast = by_label(Matcher(Catalog(SIZING)).match(r), "MA02 0.75kW 19rpm")
    without = by_label(Matcher(Catalog(SIZING), steps=tuple(s for s in STEPS if not isinstance(s, Mast))).match(r),
                       "MA02 0.75kW 19rpm")
    assert any(c.name == "MAST" for c in with_mast.checks) and not any(c.name == "MAST" for c in without.checks)
    assert [t.label for t in with_mast.trace][-1] == "Stall (MAST 비교)"
    order = [type(s).__name__ for s in STEPS]                                            # 완충 베이스는 작동시간(스템 속도) 뒤, 베이스 치수 옆
    assert order.index("StrokeTime") < order.index("BaseDimension") < order.index("ThrustCompensationBase") < order.index("Mast")


# ── Product options · 가격 조립 ──
def test_what_adds_an_option_is_data() -> None:
    """옵션이 기본으로 붙는 요구는 Options.added_when(데이터)이다 — 코드에 없다. 그 칸이 N/A면 그 옵션은 기본값에서 빠진다."""
    r = Requirement(req().line, req().settings.with_(duty="Modulating", enclosure_type="Explosionproof"))
    assert configurator().defaults(r) == {"PCU", "EXP"}
    no_rules = {"Options": [{**o, "added_when": NA} for o in CONFIGURATION["Options"]]}
    assert configurator(no_rules).defaults(r) == set()
    cards = Requirement(r.line, r.settings.with_(option_cards=("SCP",)))
    assert configurator(no_rules).defaults(cards) == {"SCP"}                           # Control type 카드는 그대로 켠다


def test_item_name_carries_every_option_token_and_a_dropped_default_option_is_a_problem() -> None:
    """Item name 표기(Options.item_name_token)가 있는 옵션이 둘이면 둘 다 이름에 들어간다 — 하나만 남지 않는다.
    줄의 요구가 붙이는 옵션(Control type 카드 · added_when)을 뺀 구성은 Problems에 적힌다."""
    conf = {"Options": [*CONFIGURATION["Options"][:2],
                        {"option": "SCP", "group": "control", "available_for": ("MA",), "item_name_token": "SEMI-INTEGRAL", "added_when": NA}]}
    r = Requirement(req().line, req().settings.with_(duty="Modulating", enclosure_type="Explosionproof", option_cards=("SCP",)))
    m = by_label(Matcher(Catalog(SIZING)).match(r), "MA02 0.75kW 19rpm")
    cfg = configurator(conf)
    full = cfg.final(m, r, cfg.defaults(r, m))
    assert full.name == "MA02/F14/0.75kW/19RPM/MODULATING/SEMI-INTEGRAL/EXP" and full.problems == []
    bare = cfg.final(m, r, set())
    assert bare.name == "MA02/F14/0.75kW/19RPM/ON-OFF"
    assert bare.problems == ["EXP: 이 줄의 요구(Enclosure type Explosionproof)로 추가되는 옵션이 빠져 있음",
                             "PCU: 이 줄의 요구(Duty Modulating)로 추가되는 옵션이 빠져 있음",
                             "SCP: 이 줄의 요구(Control type)로 추가되는 옵션이 빠져 있음"]


def test_price_assembly_is_one_place() -> None:
    """원가 줄은 PriceBook.cost(Bom) 한 곳에서 조립한다: 액추에이터 → 옵션 → 기어. 하나라도 미확인이면 합계도 미확인."""
    from sizing.domain.pricing import Bom
    book = PriceBook({**PRICES, "GearboxPrices": [{"gearbox": "SB-V1M", "cost_krw": 1000000, "markup": 1.2}]})
    cost = book.cost(Bom("MA01", 0.4, "SB-V1M", ("PCU",)))
    assert [line.item for line in cost.lines] == ["MA01 0.4kW", "PCU", "SB-V1M"]
    assert cost.total == 1883000 + 200000 + 1200000
    assert book.cost(Bom("MA01", 0.4, None, ("EXP",))).total is None                   # EXP 가격 행 없음
    q = book.quote(cost, None, 2)
    assert (q.multiplier, q.unit_price, q.amount) == (1.25, won(cost.total * 1.25), won(cost.total * 1.25) * 2)
    # 견적서는 물건 값(액추에이터 + 기어)과 옵션 값을 따로 적는다 — 제안가는 그 합이다
    assert (q.base_price, q.option_prices) == (won((1883000 + 1200000) * 1.25), {"PCU": 250000})
    assert q.unit_price == q.base_price + 250000
    partly = book.quote(book.cost(Bom("MA01", 0.4, None, ("EXP", "PCU"))), None)       # 옵션 하나의 값을 몰라도 나머지는 안다
    assert (partly.base_price, partly.option_prices, partly.unit_price) == (won(1883000 * 1.25), {"EXP": None, "PCU": 250000}, None)


# ── 검토 반영 (2026-12-06) ──
def test_a_blank_gear_output_flange_is_unknown_not_a_mismatch() -> None:
    """기어 출력 플랜지: 빈 칸 = 미확인 → ⚠, N/A = 없다 → ❌ (CLAUDE.md 데이터 규칙 — 둘을 섞지 않는다)."""
    def adaption(flanges):
        cat = Catalog({**WORM, "Gearboxes": [{**WORM["Gearboxes"][0], "output_flanges": flanges}]})
        r = Requirement(part().line, part().settings.with_(output_flange="F10"))
        m = by_label(Matcher(cat).match(r), "MA01 0.4kW 19rpm / SBWG-01-1SM")
        flange = [(c.status, c.message) for c in m.checks if c.name == "Adaption" and "입력축" not in c.message]   # 짝(입력 쪽) 줄은 뺀다
        return flange, m.values.get("Flange")
    assert adaption(None) == ([(Status.CHECK, "SBWG-01-1SM 출력 플랜지 미확인")], None)
    assert adaption(NA) == ([(Status.FAIL, "F10 ≠ 없음")], None)
    assert adaption(("F14",)) == ([(Status.FAIL, "F10 ≠ F14")], "F14")
    assert adaption(("F10", "F14"))[0] == [(Status.OK, "F10 = SBWG-01-1SM 플랜지")]
    blank = Catalog({**WORM, "Gearboxes": [{**WORM["Gearboxes"][0], "output_flanges": None}]})
    assert Matcher(blank).match(part()).matches, "출력 플랜지 미확인은 후보에서 제외하지 않는다"


def test_a_requirement_exactly_met_is_met() -> None:
    """딱 맞는 값은 충족이다 — 계산 끝자리(170 × 1.1 = 187.00000000000003, 41 ÷ 20 × 60 = 122.99999999999999)로 떨어뜨리지 않는다.
    평가 전 제외(GearedDrive.screen)도 같은 잣대다."""
    from sizing.domain.values import at_least, at_most
    assert at_least(187.0, 170 * (1 + 10 / 100)) and at_most(123.0, 41 / 20 * 60)
    assert not at_least(186.999, 187.0) and not at_most(123.001, 123.0)
    sf = {(turn, "Isolating"): SafetyFactor(seating_pct=10) for turn in ("Multi", "Part")}
    cat = Catalog(sizing([model("MA01", "F10", key_bore_max_mm=30)], [speed("MA01", 0.4, 20, 187)]))
    r = Requirement(ValveLine(line_id="1", seating_torque_nm=170.0, number_of_turns=41.0, stroke_time_s=246.0),
                    Settings(safety=sf, voltage_v=380.0))
    assert r.required_seating_torque_nm > 187 and r.stroke_time_window[0] > 41 / 20 * 60     # 끝자리만 다른 값이다
    m = by_label(Matcher(cat).match(r), "MA01 0.4kW 20rpm")
    assert [(c.name, c.status) for c in m.checks if c.name in ("Low torque", "Stroke time")] == \
        [("Low torque", Status.OK), ("Stroke time", Status.OK)]
    geared = Catalog({**sizing([model("MA01", "F10", key_bore_max_mm=30, key_bore_min_mm=20)],
                               [speed("MA01", 0.4, 20, 300)]),
                      "GearboxRanges": [gearbox_range("SBWG", "worm")],
                      "Gearboxes": [gearbox("G1", "SBWG", ratio=40, mech_advantage=1.0, max_input_torque_nm=400,
                                            max_output_torque_nm=187, input_flanges=("F10",), input_shaft_max_mm=25,
                                            bore_max_mm=60)]})
    res = Matcher(geared).match(Requirement(ValveLine(line_id="P", seating_torque_nm=170.0, stroke_time_s=30.0),
                                            Settings(turn_type="Part", safety=sf, voltage_v=380.0)))
    assert not res.screened.get("토크 부족") and [m.label for m in res.matches] == ["MA01 0.4kW 20rpm / G1"]


def test_modulating_torque_is_half_the_torque_table_value(catalog) -> None:
    """모듈레이팅도 시팅과 같다: 정격은 토크 테이블의 값 × 계열 비율(150 × 50 % = 75)이고, 그 값으로 ✅ · ❌가 갈린다."""
    def mod(torque):
        r = req(seating_torque_nm=torque)
        r = Requirement(r.line, r.settings.with_(duty="Modulating", safety={("Multi", "Modulating"): SafetyFactor(seating_pct=20)}))
        m = by_label(Matcher(catalog).match(r), "MA01 0.4kW 19rpm")
        return [(c.status, c.message) for c in m.checks if "모듈레이팅" in c.message]
    assert mod(50.0) == [(Status.OK, "모듈레이팅 75.0 ≥ 60.0 N·m")]
    assert mod(60.0) == [(Status.OK, "모듈레이팅 75.0 ≥ 72.0 N·m")]                    # 옛 베이스 표 값으로는 138 × 50 % = 69 < 72였다
    assert [s for s, _ in mod(65.0)] == [Status.FAIL]                                   # 요구 78 > 75


def test_a_blank_base_minimum_is_unknown() -> None:
    """직결 베이스의 최소 치수가 빈 칸이면 ⚠(미확인) — 기어 짝 맞추기(mates)와 같다. 0은 실제 0(아래 한도 없음)이다."""
    def dimension(minimum, dim=25.0):
        cat = Catalog(sizing([model("MA01", "F10", key_bore_max_mm=30, key_bore_min_mm=minimum)],
                             [speed("MA01", 0.4, 19, 150)]))
        m = by_label(Matcher(cat).match(req(coupling_dimension_mm=dim)), "MA01 0.4kW 19rpm")
        return [(c.status, c.message) for c in m.checks if c.name == "Coupling dimension"]
    assert dimension(None) == [(Status.CHECK, "25 mm ≤ MA01 F10 NON-THRUST 최대 30 mm — 최소 치수 미확인")]
    assert dimension(20) == [(Status.OK, "25 mm, MA01 F10 NON-THRUST 허용 20–30 mm")]
    assert dimension(0) == [(Status.OK, "25 mm, MA01 F10 NON-THRUST 허용 0–30 mm")]
    assert [s for s, _ in dimension(None, dim=35.0)] == [Status.FAIL]                   # 최대를 넘으면 최소를 몰라도 ❌
    assert [s for s, _ in dimension(20, dim=15.0)] == [Status.FAIL]


def test_a_blank_maximum_does_not_cancel_the_minimum_bore() -> None:
    cat = Catalog(sizing([model("MA01", "F10", key_bore_min_mm=20, key_bore_max_mm=None)], [speed("MA01", 0.4, 19, 150)]))
    small = req(coupling_dimension_mm=10)
    result = Matcher(cat).match(small)
    assert not result.matches
    check = next(c for c in result.rejected[0].checks if c.name == "Coupling dimension")
    assert check.status is Status.FAIL and "최소 20 mm" in check.message
    for allowed in (req(coupling_dimension_mm=20), Requirement(small.line, small.settings.with_(match_torque_only=True))):
        best = Matcher(cat).match(allowed).best
        assert any(c.name == "Coupling dimension" and c.status is Status.CHECK for c in best.checks)


def test_a_thrust_coupling_without_thrust_or_stem_is_flagged_not_dropped(catalog) -> None:
    """Coupling type이 thrust인데 추력 값(빈 칸 · 0)이나 스템 지름이 없으면 비교하지 못했다는 ⚠ 한 줄씩 — 떨어뜨리지 않는다(2026-12-13).
    밸브메이커가 추력 · 스템을 주지 않은 나사 스템 밸브다: 결과는 내고, 보지 않았다는 것을 한도와 함께 남긴다.
    자동(추력이 없으면 non-thrust)인 줄과 값을 적은 줄에는 나오지 않는다."""
    def judged(r, label="MA02 0.75kW 19rpm", cat=None):
        m = by_label(Matcher(cat or catalog).match(r), label)
        return m.status, [(c.name, c.status, c.message) for c in m.checks if c.name in ("Low thrust", "Coupling dimension")]
    no_thrust = ("Low thrust", Status.CHECK, "Valve required thrust 없음 — 추력 비교하지 않음 (베이스 최대 125 kN)")
    no_stem = ("Coupling dimension", Status.CHECK, "Coupling dimension 없음 — 스템 지름 비교하지 않음 (MA02 F14 THRUST 최대 58 mm)")
    stem_ok = ("Coupling dimension", Status.CHECK, "40 mm ≤ MA02 F14 THRUST 최대 58 mm — 최소 치수 미확인")   # 고정본의 최소가 빈 칸이다

    assert judged(req(coupling_type="thrust")) == (Status.CHECK, [no_thrust, no_stem])                       # 둘 다 없다
    assert judged(req(coupling_type="thrust", seating_thrust_kn=0.0)) == (Status.CHECK, [no_thrust, no_stem])  # 0도 비교할 값이 없다
    assert judged(req(coupling_type="thrust", coupling_dimension_mm=40.0))[1] == [no_thrust, stem_ok]        # 스템은 적었다
    with_thrust = judged(req(seating_thrust_kn=50.0))                                                        # 추력은 적었다 (자동 → thrust)
    assert with_thrust == (Status.CHECK, [("Low thrust", Status.OK, "베이스 125 ≥ 60.0 kN"), no_stem])
    by_setting = req()                                                                                       # Batch settings로 thrust
    assert judged(Requirement(by_setting.line, by_setting.settings.with_(coupling_type="thrust"))) == (Status.CHECK, [no_thrust, no_stem])
    assert judged(req()) == (Status.OK, [])                                                                  # 자동 · 추력 없음 → non-thrust, 말이 없다
    assert judged(req(coupling_type="non-thrust")) == (Status.OK, [])

    # 추력 한도 · 스템 최대가 원본에 비었으면 그 말을 적는다
    blank = Catalog(sizing([model("MA02", "F14", key_bore_max_mm=46)], [speed("MA02", 0.75, 19, 390)]))
    assert [m for _n, _s, m in judged(req(coupling_type="thrust"), cat=blank)[1]] == [
        "Valve required thrust 없음 — 추력 비교하지 않음 (MA02 베이스 최대 추력 빈 칸)",
        "Coupling dimension 없음 — 스템 지름 비교하지 않음 (MA02 F14 THRUST 최대 치수 미확인)"]

    # 베벨기어 조합은 기어의 한도를 적는다. 추력 · 스템을 비워도 조합은 남는다
    bevel = Catalog(BEVEL)
    geared = judged(multi("Yes", seating_thrust_kn=None, coupling_dimension_mm=None), "MA01 0.4kW 43rpm / SB-V1M", bevel)
    assert geared[1] == [
        ("Low thrust", Status.CHECK, "Valve required thrust 없음 — 추력 비교하지 않음 (SB-V1M 최대 141 kN)"),
        ("Coupling dimension", Status.CHECK, "Coupling dimension 없음 — 스템 지름 비교하지 않음 (SB-V1M 나사 스템 최대(TW) 55 mm)")]
    assert geared[0].selectable
    key = judged(multi("Yes", seating_thrust_kn=None, coupling_type="non-thrust", coupling_dimension_mm=None), "MA01 0.4kW 43rpm / SB-V1M", bevel)
    assert key[1] == []                                                                                      # non-thrust라고 한 줄은 말이 없다


def test_a_part_turn_line_says_nothing_about_thrust_or_stem() -> None:
    """Part-turn(웜기어) 줄은 Batch settings의 Coupling type이 thrust여도 추력 · 스템 지름이 없다는 줄을 내지 않는다 — 웜기어는 추력을 받지 않는다."""
    r = part(seating_torque_nm=500.0, stroke_time_s=40.0, coupling_dimension_mm=None)
    for setting in (None, "thrust"):
        m = Matcher(Catalog(WORM)).match(Requirement(r.line, r.settings.with_(coupling_type=setting))).best
        assert not [c for c in m.checks if c.name in ("Low thrust", "Coupling dimension")]


def test_the_modulating_trace_shows_the_gear_input_limit_when_it_decides() -> None:
    """계산 근거의 식이 값과 맞는다 — 액추에이터 모듈레이팅 토크가 기어 최대 입력을 넘으면 식에 그 한도가 보인다."""
    r = part(seating_torque_nm=500.0, stroke_time_s=40.0)
    r = Requirement(r.line, r.settings.with_(duty="Modulating"))
    m = by_label(Matcher(Catalog(WORM)).match(r), "MA01 0.4kW 19rpm / SBWG-0M")          # 150 × 50% = 75 > 기어 최대 입력 58.1
    expr = {t.label: (t.expr, t.result) for t in m.trace}["모듈레이팅 정격"]
    assert expr == ("min(min(150 × 50%, 기어 최대 입력 58.1) × MA 13.4, 780)", "779 N·m")
    fits = by_label(Matcher(Catalog(WORM)).match(Requirement(part().line, part().settings.with_(duty="Modulating"))),
                    "MA01 0.2kW 19rpm / SBWG-01-1SM")                                   # 75 × 50% = 37.5 ≤ 71.8 — 한도가 걸리지 않는다
    assert {t.label: t.expr for t in fits.trace}["모듈레이팅 정격"] == "min(75 × 50% × MA 27.8, 2000)"


def test_a_message_never_reads_against_its_verdict() -> None:
    """반올림한 글자가 판정과 어긋나게 읽히지 않는다 — 19.08 < 19.09 kgf·m를 '19.1 < 19.09'로 적지 않는다."""
    from sizing.domain.requirement import Units
    cat = Catalog(sizing([model("MA01", "F10", key_bore_max_mm=30)], [speed("MA01", 0.4, 19, 187)]))
    r = Requirement(ValveLine(line_id="1", seating_torque_nm=187.1, number_of_turns=30.0, stroke_time_s=80.0),
                    Settings(voltage_v=380.0, units=Units(torque="kgf.m")))
    low = next(c for c in by_label(Matcher(cat).match(r), "MA01 0.4kW 19rpm").checks if c.name == "Low torque")
    assert low.status is Status.FAIL and low.message.startswith("19.08 < 19.092 kgf·m")
    late = Matcher(cat).match(Requirement(ValveLine(line_id="1", seating_torque_nm=100.0, number_of_turns=30.0, stroke_time_s=63.14),
                                          Settings(voltage_v=380.0)))                    # 94.737 s > 허용 최대 94.71 s
    time = next(c for c in by_label(late, "MA01 0.4kW 19rpm").checks if c.name == "Stroke time")
    assert time.status is Status.FAIL and time.message == "94.74 s, 허용 31.57–94.71 s"


def test_units_read_the_names_the_tool_writes() -> None:
    """도구가 화면 · 사유 글에 적는 이름(N·m · kgf·m)을 단위 칸에서도 읽는다."""
    assert from_unit("torque", 10, "N·m") == 10 and from_unit("torque", 10, "N.m") == 10 and unit_name("N.m") == "N·m"
    assert from_unit("torque", 10, "kgf·m") == pytest.approx(98.0)


def test_a_value_that_is_nowhere_is_a_plain_attribute_error(catalog) -> None:
    for owner in (catalog.models[0], Catalog(WORM).gearboxes["SBWG-0M"]):
        with pytest.raises(AttributeError, match="has no attribute 'nowhere'"):
            owner.nowhere


# ── Flange rating: 플랜지의 규격 한도와 조합의 출력 (ISG p.66–67 · p.88 · p.93) ──
FLANGE_LIMITS = [  # 규격의 값 그대로 — 같은 이름이라도 규격마다 한도가 다르다 (ISO 5210은 토크 · 추력, ISO 5211은 토크)
    {"standard": "ISO5210", "flange": "F10", "max_torque_nm": 100, "max_thrust_kn": 40},
    {"standard": "ISO5210", "flange": "F14", "max_torque_nm": 400, "max_thrust_kn": 100},
    {"standard": "ISO5210", "flange": "F16", "max_torque_nm": 700, "max_thrust_kn": 150},
    {"standard": "ISO5210", "flange": "F25", "max_torque_nm": 1200, "max_thrust_kn": 200},
    {"standard": "ISO5211", "flange": "F10", "max_torque_nm": 500, "max_thrust_kn": NA},
    {"standard": "ISO5211", "flange": "F14", "max_torque_nm": 2000, "max_thrust_kn": NA},
    {"standard": "ISO5211", "flange": "F16", "max_torque_nm": 4000, "max_thrust_kn": NA},
]
LOWER = "설정 토크를 낮추거나 밸브메이커에 정격 전달 필요"
ASK = "밸브메이커에 밸브 플랜지 확인 필요"
UNKNOWN = "플랜지 한도 확인 필요"


def flange_rating(evaluation) -> list[tuple[Status, str]]:
    """그 조합의 Flange rating 판정 — (판정, 사유)."""
    return [(c.status, c.message) for c in evaluation.checks if c.name == "Flange rating"]


def test_flange_rating_compares_the_rated_torque_with_the_limit_of_the_standard() -> None:
    """조합의 정격 토크 ≤ 밸브 쪽 플랜지의 규격 한도. 넘어도 떨어뜨리지 않는다 — 요구가 한도 안이면 설정 토크를 낮추면 되고,
    요구부터 넘으면 밸브의 플랜지를 밸브메이커에 묻는다."""
    cat = Catalog({**SIZING, "Flanges": FLANGE_LIMITS})
    low = Matcher(cat).match(req(seating_torque_nm=50.0))                                  # 요구 50 × 1.2 = 60
    assert flange_rating(by_label(low, "MA01 0.2kW 19rpm")) == [(Status.OK, "F10: 정격 75 ≤ 한도 100 N·m (ISO 5210)")]
    assert flange_rating(by_label(low, "MA01 0.4kW 43rpm")) == [
        (Status.CHECK, f"F10: 정격 101 > 한도 100 ≥ 요구 60.0 N·m (ISO 5210) — {LOWER}")]
    high = Matcher(cat).match(req())                                                       # 요구 100 × 1.2 = 120 > F10 한도 100
    assert flange_rating(by_label(high, "MA01 0.4kW 19rpm")) == [(Status.CHECK, f"F10: 요구 120.0 > 한도 100 N·m (ISO 5210) — {ASK}")]
    assert flange_rating(by_label(high, "MA02 0.75kW 19rpm")) == [(Status.OK, "F14: 정격 390 ≤ 한도 400 N·m (ISO 5210)")]
    for line, result in ((req(seating_torque_nm=50.0), low), (req(), high)):               # 이 판정은 OK 아니면 Check다
        assert {s for m in result.matches + result.rejected for s, _ in flange_rating(m)} <= {Status.OK, Status.CHECK}
        plain = Matcher(Catalog(SIZING)).match(line)
        assert [m.label for m in result.matches] == [m.label for m in plain.matches], "Matched에 드는 조합은 그대로다"


def test_flange_rating_warns_when_the_limit_is_not_known() -> None:
    """한도를 모르는 플랜지는 ⚠다 — 비교하지 못한 것을 통과로 보이지 않는다(2026-12-19). 그 규격에 그 이름의 행이 없을 때(F20)와
    비교할 값이 있는데 그 한도가 빈 칸일 때다. `N/A`는 해당 없음이라 묻지 않는다. 출력 이름이 비어도 ⚠다."""
    def lines(flanges: list[dict], line: Requirement | None = None) -> list:
        return flange_rating(by_label(Matcher(Catalog({**SIZING, "Flanges": flanges})).match(line or req()), "MA01 0.4kW 19rpm"))

    def check(compared: str) -> list:
        return [(Status.CHECK, f"F10: {compared} (ISO 5210) — {UNKNOWN}")]

    assert lines([]) == check("규격 한도 미확인")                                            # 그 이름의 행이 없다
    assert lines([{"standard": "ISO5210", "flange": "F14", "max_torque_nm": 400}]) == check("규격 한도 미확인")
    assert lines([{"standard": "ISO5211", "flange": "F10", "max_torque_nm": 500}]) == check("규격 한도 미확인"), \
        "multi-turn 줄은 part-turn 규격의 행을 읽지 않는다"
    blank = {"standard": "ISO5210", "flange": "F10", "max_torque_nm": None, "max_thrust_kn": None}
    thrust = req(seating_thrust_kn=20.0)                                                   # 정격 150 N·m · Resultant thrust 30 kN
    assert lines([blank]) == check("토크 한도 미확인"), "추력이 없는 줄은 추력 한도를 묻지 않는다"
    assert lines([blank], thrust) == check("토크 한도 미확인 · 추력 한도 미확인")
    assert lines([{**blank, "max_torque_nm": 500}], thrust) == check("정격 150 ≤ 한도 500 N·m · 추력 한도 미확인")
    assert lines([{**blank, "max_thrust_kn": 40}], thrust) == check("토크 한도 미확인 · Resultant thrust 30.0 ≤ 한도 40 kN")
    assert lines([{**blank, "max_torque_nm": 500, "max_thrust_kn": NA}], thrust) == [
        (Status.OK, "F10: 정격 150 ≤ 한도 500 N·m (ISO 5210)")], "N/A는 해당 없음이다 — 빈 칸(미확인)과 다르다"
    no_limits = by_label(Matcher(Catalog(BEVEL)).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")   # 내는 플랜지 둘 다 한도를 모른다
    assert flange_rating(no_limits) == [(Status.CHECK, f"F16 · F14: 규격 한도 미확인 (ISO 5210) — {UNKNOWN}")]


def test_missing_output_name_warns_but_not_applicable_does_not() -> None:
    def rating(output):
        tables = {**BEVEL, "Flanges": FLANGE_LIMITS, "Gearboxes": [{**g, "output_flanges": output} for g in BEVEL["Gearboxes"]]}
        match = by_label(Matcher(Catalog(tables)).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
        return flange_rating(match)

    assert rating(None) == [(Status.CHECK, "SB-V1M 출력 플랜지 미확인")]
    assert rating(NA) == []


def test_flange_rating_checks_both_sides_of_an_adapter_but_only_the_selected_output() -> None:
    """밸브와 출력 플랜지가 다르면 양쪽을 비교해도 판정은 한 줄이다(사용자 결정 2026-12-15:
    쓰지 않을 플랜지의 줄이 Warnings에 나오지 않는다). 추력이 있는 줄은 Resultant thrust(정격 토크를 다 쓸 때의 추력)도 같은 줄에서 비교한다."""
    cat = Catalog({**BEVEL, "Flanges": FLANGE_LIMITS})
    offered = by_label(Matcher(cat).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")           # 정격 333.3 N·m, 추력 100 × 333.3 ÷ 300 = 111.1 kN
    assert offered.combo.offered_flanges == ("F16", "F14")                                # F14는 추력이 한도를 넘는다 → 조합의 플랜지는 F16
    assert flange_rating(offered) == [
        (Status.OK, "F16: 정격 333 ≤ 한도 700 N·m · Resultant thrust 111.1 ≤ 한도 150 kN (ISO 5210)")]
    asked = Requirement(multi().line, multi().settings.with_(output_flange="F16"))
    assert flange_rating(by_label(Matcher(cat).match(asked), "MA01 0.4kW 43rpm / SB-V1M")) == [
        (Status.OK, "F16: 정격 333 ≤ 한도 700 N·m · Resultant thrust 111.1 ≤ 한도 150 kN (ISO 5210)")]
    other = Requirement(multi().line, multi().settings.with_(output_flange="F10", allow_adaption=True))   # 밸브가 F10이다 — 어댑터
    assert flange_rating(by_label(Matcher(cat).match(other), "MA01 0.4kW 43rpm / SB-V1M")) == [
        (Status.CHECK, f"밸브 F10: 요구 300.0 > 한도 100 N·m · 요구 추력 100.0 > 한도 40 kN (ISO 5210) — {ASK}"
                       " / 출력 F16: 정격 333 ≤ 한도 700 N·m · Resultant thrust 111.1 ≤ 한도 150 kN (ISO 5210)")]
    big = multi(requires_gearbox="Yes", seating_torque_nm=1000.0, stroke_time_s=120.0)
    partly = by_label(Matcher(cat).match(big), "MA02 0.75kW 19rpm / SB-V2HM")             # 출력 플랜지 F25 · F20
    assert [m.partition(":")[0] for _, m in flange_rating(partly)] == ["F25"], "한도를 모르는 F20은 기본으로 고르지 않는다"
    f20 = by_label(Matcher(cat).match(Requirement(big.line, big.settings.with_(output_flange="F20"))), "MA02 0.75kW 19rpm / SB-V2HM")
    assert (f20.name, f20.status) == ("MA02 F14 0.75kW 19rpm / SB-V2HM F20", Status.CHECK)  # 줄이 F20이다 — 비교하지 못했다는 ⚠
    assert flange_rating(f20) == [(Status.CHECK, f"F20: 규격 한도 미확인 (ISO 5210) — {UNKNOWN}")]


def test_the_flange_of_a_gear_combination_is_the_smallest_one_within_the_limits() -> None:
    """기어가 내는 플랜지가 둘 이상이면 조합의 플랜지를 하나로 정한다 — 출력 토크 · resultant thrust를 규격 표와 비교해 고른다(ISG p.66):
    한도 안의 가장 작은 것 → 없으면 요구가 한도 안인 가장 작은 것 → 그것도 없으면 가장 큰 것. 한도를 모르는 플랜지는 고르지 않는다.
    플랜지마다 비교한 것은 계산 근거(출력 플랜지)와 flange_options에 남는다 — 구성(Product options)의 Flange가 읽는다."""
    label = "MA01 0.4kW 43rpm / SB-V1M"                                                    # 출력 플랜지 F16 · F14, 정격 333.3 N·m

    def one(line: Requirement, limits: list[dict]):
        return by_label(Matcher(Catalog({**BEVEL, "Flanges": limits})).match(line), label)

    def limit(flange: str, torque: float, thrust: float = 500) -> dict:
        return {"standard": "ISO5210", "flange": flange, "max_torque_nm": torque, "max_thrust_kn": thrust}

    def options(m) -> list[tuple]:
        return [(o.name, o.fit, o.default) for o in m.flange_options]

    heavy = one(multi(), FLANGE_LIMITS)                                                    # 추력 111.1 kN — F14(100 kN)는 넘는다
    assert heavy.performance.flange == "F16" and options(heavy) == [("F16", 0, True), ("F14", 1, False)]
    assert [(t.expr, t.result) for t in heavy.trace if t.label == "출력 플랜지"] == [
        ("정격 333 ≤ 한도 700 N·m · Resultant thrust 111.1 ≤ 한도 150 kN (ISO 5210)", "F16: 규격 이내 — 기본"),
        ("정격 333 ≤ 한도 400 N·m · Resultant thrust 111.1 > 한도 100 ≥ 요구 추력 100.0 kN (ISO 5210)", "F14: 정격이 한도 초과")]
    light = one(multi(seating_thrust_kn=50.0), FLANGE_LIMITS)                               # 추력 55.5 kN — 둘 다 한도 안 → 작은 F14
    assert light.performance.flange == "F14" and options(light) == [("F16", 0, False), ("F14", 0, True)]
    assert flange_rating(light) == [(Status.OK, "F14: 정격 333 ≤ 한도 400 N·m · Resultant thrust 55.5 ≤ 한도 100 kN (ISO 5210)")]
    rated_over = one(multi(), [limit("F14", 310), limit("F16", 320)])                      # 정격 333은 둘 다 넘고 요구 300은 둘 다 안 → 작은 F14
    assert rated_over.performance.flange == "F14" and options(rated_over) == [("F16", 1, False), ("F14", 1, True)]
    assert flange_rating(rated_over) == [
        (Status.CHECK, f"F14: 정격 333 > 한도 310 ≥ 요구 300.0 N·m · Resultant thrust 111.1 ≤ 한도 500 kN (ISO 5210) — {LOWER}")]
    need_over = one(multi(), [limit("F14", 100), limit("F16", 200)])                       # 요구부터 둘 다 넘는다 → 큰 F16
    assert need_over.performance.flange == "F16" and options(need_over) == [("F16", 2, True), ("F14", 2, False)]
    assert flange_rating(need_over) == [
        (Status.CHECK, f"F16: 요구 300.0 > 한도 200 N·m · Resultant thrust 111.1 ≤ 한도 500 kN (ISO 5210) — {ASK}")]
    half_known = one(multi(), [limit("F14", 100)])                                         # F16의 한도를 모른다 — 모르는 것은 고르지 않는다
    assert half_known.performance.flange == "F14" and options(half_known) == [("F16", None, False), ("F14", 2, True)]
    assert [(t.expr, t.result) for t in half_known.trace if t.label == "출력 플랜지"] == [
        ("규격 한도 미확인 (ISO 5210)", "F16: 규격 한도 미확인"),
        ("요구 300.0 > 한도 100 N·m · Resultant thrust 111.1 ≤ 한도 500 kN (ISO 5210)", "F14: 요구가 한도 초과 — 기본")]
    unknown = one(multi(), [])                                                             # 비교할 한도가 하나도 없다 — 정하지 못한다
    assert unknown.performance.flange == "F16, F14" and unknown.output_flange is None
    assert flange_rating(unknown) == [(Status.CHECK, f"F16 · F14: 규격 한도 미확인 (ISO 5210) — {UNKNOWN}")]
    assert options(unknown) == [("F16", None, False), ("F14", None, False)] and unknown.name == "MA01 F10 0.4kW 43rpm / SB-V1M"
    direct = by_label(Matcher(Catalog({**SIZING, "Flanges": FLANGE_LIMITS})).match(req()), "MA02 0.75kW 19rpm")
    assert direct.flange_options == () and direct.performance.flange == "F14"              # 직결은 모델의 플랜지 하나다
    assert [t for t in direct.trace if t.label == "출력 플랜지"] == []


def test_a_flange_picked_in_the_configuration_replaces_the_default_and_the_flange_of_the_line_wins() -> None:
    """구성에서 고른 출력 플랜지(GearedDrive.output_flange)가 있으면 조합의 플랜지는 그것이다 — 이름 · Flange 값 · Flange rating이
    따라온다. 줄에 Flange를 적었으면 그 플랜지가 먼저다(구성에서 바꾸지 못한다). 기어가 내지 않는 플랜지는 고른 것으로 치지 않는다."""
    cat = Catalog({**BEVEL, "Flanges": FLANGE_LIMITS})
    matcher = Matcher(cat)
    m = by_label(matcher.match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
    assert (m.name, [o.name for o in m.flange_choices], m.flange_fixed) == ("MA01 F10 0.4kW 43rpm / SB-V1M F16", ["F16", "F14"], False)
    picked = matcher.evaluate(replace(m.combo, output_flange="F14"), multi())
    assert (picked.label, picked.name, picked.performance.flange) == (m.label, "MA01 F10 0.4kW 43rpm / SB-V1M F14", "F14")
    assert flange_rating(picked) == [
        (Status.CHECK, f"F14: 정격 333 ≤ 한도 400 N·m · Resultant thrust 111.1 > 한도 100 ≥ 요구 추력 100.0 kN (ISO 5210) — {LOWER}")]
    assert [(o.name, o.default) for o in picked.flange_options] == [("F16", True), ("F14", False)]   # 기본은 그대로 F16이다
    assert [t.result for t in picked.trace if t.label == "출력 플랜지"] == ["F16: 규격 이내", "F14: 정격이 한도 초과 — 선택한 플랜지"]
    asked = Requirement(multi().line, multi().settings.with_(output_flange="F16"))         # 줄의 Flange가 정한다
    fixed = matcher.evaluate(replace(m.combo, output_flange="F14"), asked)
    assert fixed.performance.flange == "F16" and fixed.flange_fixed and fixed.flange_choices == ()
    assert [t.result for t in fixed.trace if t.label == "출력 플랜지"] == ["F16: 규격 이내 — 줄의 Flange", "F14: 정격이 한도 초과"]
    adapted = Requirement(multi().line, multi().settings.with_(output_flange="F10", allow_adaption=True))   # 밸브는 F10 — 어댑터
    apart = matcher.evaluate(m.combo, adapted)
    assert apart.performance.flange == "F16" and not apart.flange_fixed
    [(status, message)] = flange_rating(apart)
    assert status is Status.CHECK and "밸브 F10" in message and "출력 F16" in message and "F14" not in message
    changed = matcher.evaluate(replace(m.combo, output_flange="F14"), adapted)
    [(status, message)] = flange_rating(changed)
    assert status is Status.CHECK and "밸브 F10" in message and "출력 F14" in message and "F16" not in message
    assert ASK in message and LOWER in message
    assert matcher.evaluate(replace(m.combo, output_flange="F99"), multi()).performance.flange == "F16"


def test_the_shown_name_carries_the_flanges_and_the_key_stays() -> None:
    """보이는 이름(Evaluation.name)에는 플랜지가 붙는다 — 액추에이터 뒤에 그 모델의 플랜지, 기어 뒤에 그 조합의 출력 플랜지(괄호 없이,
    사용자 결정 2026-12-15). 고른 대안을 저장하고 찾는 키(label)는 그대로다 — 저장된 배치의 고른 대안이 풀리지 않는다."""
    direct = by_label(Matcher(Catalog(SIZING)).match(req()), "MA02 0.75kW 19rpm")
    assert (direct.label, direct.name) == ("MA02 0.75kW 19rpm", "MA02 F14 0.75kW 19rpm")
    geared = by_label(Matcher(Catalog({**BEVEL, "Flanges": FLANGE_LIMITS})).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
    assert (geared.label, geared.name) == ("MA01 0.4kW 43rpm / SB-V1M", "MA01 F10 0.4kW 43rpm / SB-V1M F16")
    cfg = configurator()
    assert cfg.final(direct, req(), set()).name == "MA02/F14/0.75kW/19RPM/ON-OFF"
    assert cfg.final(geared, multi(), set()).name == "MA01/F10/0.4kW/43RPM/ON-OFF/SB-V1M/F16"
    blank = Catalog({**BEVEL, "Actuators": [{**a, "flange": None} for a in BEVEL["Actuators"]]})   # 모르는 플랜지는 적지 않는다
    bare = by_label(Matcher(blank).match(multi()), "MA01 0.4kW 43rpm / SB-V1M")
    assert bare.name == "MA01 0.4kW 43rpm / SB-V1M" and cfg.final(bare, multi(), set()).name == "MA01/0.4kW/43RPM/ON-OFF/SB-V1M"


def test_flange_rating_reads_the_part_turn_standard_for_a_part_turn_line() -> None:
    """Part-turn 줄(웜기어 출력)은 ISO 5211의 한도와 비교한다 — 같은 F10이라도 100 N·m가 아니라 500 N·m다."""
    cat = Catalog({**WORM, "Flanges": FLANGE_LIMITS})
    assert (cat.flanges[("ISO5210", "F10")].max_torque_nm, cat.flanges[("ISO5211", "F10")].max_torque_nm) == (100, 500)
    line = part(seating_torque_nm=400.0, stroke_time_s=30.0)                               # 비 36 ÷ 4 = 9 turns ÷ 19 rpm = 28.4 s
    assert flange_rating(by_label(Matcher(cat).match(line), "MA01 0.2kW 19rpm / SBWG-0M")) == [   # min(75, 58.1) × 13.4 = 778.5
        (Status.CHECK, f"F10: 정격 779 > 한도 500 ≥ 요구 400.0 N·m (ISO 5211) — {LOWER}")]
    assert flange_rating(by_label(Matcher(cat).match(part()), "MA01 0.4kW 19rpm / SBWG-01-1SM")) == [   # 71.8 × 27.8 = 1,996
        (Status.OK, "F14: 정격 1996 ≤ 한도 2000 N·m (ISO 5211)")]                             # F14 · F16 둘 다 한도 안 — 작은 것 하나
    kgf = Requirement(line.line, line.settings.with_(units=Units(torque="kgf.m")))         # 숫자는 그 줄의 Batch 단위로 적는다
    assert flange_rating(by_label(Matcher(cat).match(kgf), "MA01 0.2kW 19rpm / SBWG-0M")) == [    # 778.5 · 500 · 400 N·m ÷ 9.8
        (Status.CHECK, f"F10: 정격 79.4 > 한도 51.02 ≥ 요구 40.82 kgf·m (ISO 5211) — {LOWER}")]


# ── 직결의 추력 한도: thrust 베이스의 정격이다. 플랜지의 규격 추력(ISO 5210)은 Flange rating이 ⚠로 본다 (ISG p.84 · p.66–67 · p.88) ──
THRUST_MODELS = sizing(  # MA02 F14: 베이스 125 > ISO 100.  MA05 F35: 베이스 670 < ISO 700
    [model("MA02", "F14", thrust_max_kn=125, thrust_stem_max_mm=58, key_bore_max_mm=46),
     model("MA05", "F35", thrust_max_kn=670, thrust_stem_max_mm=120, key_bore_max_mm=120)],
    [speed("MA02", 0.75, 19, 390), speed("MA05", 11, 19, 7840)])
THRUST_FLANGES = FLANGE_LIMITS + [{"standard": "ISO5210", "flange": "F35", "max_torque_nm": 5000, "max_thrust_kn": 700}]
THRUST_NAMES = ("Low thrust", "Resultant thrust", "Flange rating")
SMALL, BIG = "MA02 0.75kW 19rpm", "MA05 11kW 19rpm"


def thrust_judged(r: Requirement, label: str = SMALL, tables: dict | None = None) -> list[tuple[str, Status, str]]:
    """그 조합이 추력에 대해 낸 줄 — (경고 이름, 판정, 사유). 원본을 주지 않으면 두 값이 다 있는 THRUST_MODELS다."""
    m = by_label(Matcher(Catalog(tables or {**THRUST_MODELS, "Flanges": THRUST_FLANGES})).match(r), label)
    return [(c.name, c.status, c.message) for c in m.checks if c.name in THRUST_NAMES]


def test_the_direct_thrust_limit_is_the_thrust_base_rating() -> None:
    """직결의 추력 한도는 thrust 베이스의 정격(베이스 최대 추력)이다 — 요구 추력이 넘으면 ❌, 안이면 ✅ (ISG p.84:
    "find the actuator size that has a thrust base rating meeting/exceeding it"). Rated thrust(CbRatedThrust)도 그 값이다.
    그 플랜지의 ISO 5210 추력이 더 작아도 한도로 쓰지 않는다 — 넘으면 Flange rating이 ⚠로 알리고 조합은 남는다."""
    cat = Catalog({**THRUST_MODELS, "Flanges": THRUST_FLANGES})
    # 요구 60 kN(값 × 1.2): 베이스 125 · 규격 100 안
    assert thrust_judged(req(seating_torque_nm=300.0, seating_thrust_kn=50.0)) == [
        ("Low thrust", Status.OK, "베이스 125 ≥ 60.0 kN"),
        ("Flange rating", Status.OK, "F14: 정격 390 ≤ 한도 400 N·m · Resultant thrust 65.0 ≤ 한도 100 kN (ISO 5210)")]
    # 요구 108 kN: 베이스 125 안, 규격 100 밖 → 떨어지지 않는다. Flange rating이 밸브메이커 확인을 남긴다
    over = by_label(Matcher(cat).match(req(seating_torque_nm=300.0, seating_thrust_kn=90.0)), SMALL)
    assert over.status is Status.CHECK and over.values["CbRatedThrust"] == 125
    assert [(c.name, c.status, c.message) for c in over.checks if c.name in THRUST_NAMES] == [
        ("Low thrust", Status.OK, "베이스 125 ≥ 108.0 kN"),
        ("Flange rating", Status.CHECK, f"F14: 정격 390 ≤ 한도 400 N·m · 요구 추력 108.0 > 한도 100 kN (ISO 5210) — {ASK}")]
    assert not [t for t in over.trace if t.label == "추력 한도"]                              # 두 값을 비교해 한도를 정하지 않는다
    # 요구 132 kN: 베이스 정격을 넘는다 → ❌
    assert thrust_judged(req(seating_torque_nm=300.0, seating_thrust_kn=110.0))[0] == ("Low thrust", Status.FAIL, "베이스 125 < 132.0 kN")
    # 베이스 값이 규격 값보다 작은 플랜지 (F35: 670 · 700)도 베이스 값이 한도다
    big = dict(seating_torque_nm=5000.0, stroke_time_s=95.0)                                 # 요구 토크 6000 ≤ 7840
    assert thrust_judged(req(seating_thrust_kn=500.0, **big), BIG)[0] == ("Low thrust", Status.OK, "베이스 670 ≥ 600.0 kN")
    assert thrust_judged(req(seating_thrust_kn=570.0, **big), BIG)[0] == ("Low thrust", Status.FAIL, "베이스 670 < 684.0 kN")
    assert by_label(Matcher(cat).match(req(seating_thrust_kn=500.0, **big)), BIG).values["CbRatedThrust"] == 670


def test_a_blank_thrust_base_rating_is_not_replaced_by_the_flange_standard() -> None:
    """베이스 최대 추력이 빈 칸이면 평가하지 못한다 — 플랜지의 규격 추력을 대신 쓰지 않는다(빈 칸을 추정값으로 바꾸지 않는다).
    플랜지 표가 없거나 규격 추력이 빈 칸이어도 추력 판정은 베이스 값으로 그대로 난다(Flange rating이 한도 미확인 ⚠를 낸다)."""
    line = req(seating_torque_nm=300.0, seating_thrust_kn=50.0)
    no_base = sizing([model("MA02", "F14", thrust_stem_max_mm=58, key_bore_max_mm=46)], [speed("MA02", 0.75, 19, 390)])
    blank = by_label(Matcher(Catalog({**no_base, "Flanges": FLANGE_LIMITS})).match(line), SMALL)
    assert blank.status is Status.NOT_EVALUABLE and blank.values.get("CbRatedThrust") is None
    assert thrust_judged(line, tables={**no_base, "Flanges": FLANGE_LIMITS})[0] == (
        "Low thrust", Status.NOT_EVALUABLE, "MA02 베이스 최대 추력 빈 칸")
    assert thrust_judged(line, tables=THRUST_MODELS) == [                                                       # 플랜지 표가 없다
        ("Low thrust", Status.OK, "베이스 125 ≥ 60.0 kN"), ("Flange rating", Status.CHECK, f"F14: 규격 한도 미확인 (ISO 5210) — {UNKNOWN}")]
    blank_row = [{"standard": "ISO5210", "flange": "F14", "max_torque_nm": 400, "max_thrust_kn": None}]           # 규격 추력이 빈 칸
    assert thrust_judged(line, tables={**THRUST_MODELS, "Flanges": blank_row}) == [
        ("Low thrust", Status.OK, "베이스 125 ≥ 60.0 kN"),
        ("Flange rating", Status.CHECK, f"F14: 정격 390 ≤ 한도 400 N·m · 추력 한도 미확인 (ISO 5210) — {UNKNOWN}")]


def test_a_zero_valve_torque_still_checks_the_required_thrust_against_the_flange() -> None:
    """토크가 0이면 Resultant thrust는 없다. 안전율을 더한 요구 108 kN은 베이스 125 안이고 플랜지 100을 넘는다."""
    assert thrust_judged(req(seating_torque_nm=0, seating_thrust_kn=90)) == [
        ("Low thrust", Status.OK, "베이스 125 ≥ 108.0 kN"),
        ("Flange rating", Status.CHECK, f"F14: 정격 390 ≤ 한도 400 N·m · 요구 추력 108.0 > 한도 100 kN (ISO 5210) — {ASK}")]


def test_flange_rating_compares_the_thrust_of_a_direct_models_own_flange() -> None:
    """직결 모델의 제 플랜지도 규격 추력을 Flange rating이 본다 — Resultant thrust가 넘으면 설정을 낮추라는 ⚠, 요구 추력부터 넘으면
    밸브메이커 확인 ⚠다(ISG p.14 · p.66–67). 떨어뜨리지 않는다. 어댑터로 더 큰 밸브 플랜지에 맞춰도 액추에이터 쪽 초과를 알린다."""
    line = req(seating_torque_nm=300.0, seating_thrust_kn=70.0)                              # 요구 84 kN · Resultant thrust 70 × 390 ÷ 300 = 91 kN
    assert thrust_judged(line)[-1] == (
        "Flange rating", Status.OK, "F14: 정격 390 ≤ 한도 400 N·m · Resultant thrust 91.0 ≤ 한도 100 kN (ISO 5210)")
    more = req(seating_torque_nm=300.0, seating_thrust_kn=80.0)                              # 요구 96 kN ≤ 100 < Resultant thrust 104 kN ≤ 베이스 125
    assert thrust_judged(more) == [
        ("Low thrust", Status.OK, "베이스 125 ≥ 96.0 kN"),
        ("Flange rating", Status.CHECK,
         f"F14: 정격 390 ≤ 한도 400 N·m · Resultant thrust 104.0 > 한도 100 ≥ 요구 추력 96.0 kN (ISO 5210) — {LOWER}")]
    other = Requirement(more.line, more.settings.with_(output_flange="F16", allow_adaption=True))
    assert thrust_judged(other)[-1] == (
        "Flange rating", Status.CHECK, "밸브 F16: 정격 390 ≤ 한도 700 N·m · Resultant thrust 104.0 ≤ 한도 150 kN (ISO 5210)"
        f" / 출력 F14: 정격 390 ≤ 한도 400 N·m · Resultant thrust 104.0 > 한도 100 ≥ 요구 추력 96.0 kN (ISO 5210) — {LOWER}")


def test_a_valve_size_is_read_only_when_it_carries_its_unit() -> None:
    """Size 글 → 호칭 크기(인치). 단위가 적힌 글만 읽는다(사용자 결정 2026-12-15) — DN · A · mm는 ÷ 25(호칭 크기: DN300 = 12"),
    인치는 그대로. 숫자만 적힌 글은 DN인지 인치인지 알 수 없어 읽지 않는다. 두 크기가 든 글 · 0 · 그 밖의 글도 읽지 않는다."""
    for text in ("DN100", "dn 100", "100A", "100 a", "100 mm", "100MM", '4"', "4 in", "4in", "4 inch", "4 inches", "4B", "NPS 4", "4″", "4인치"):
        assert valve_size_inches(text) == 4.0, text
    assert [valve_size_inches(t) for t in ("DN300", "DN65", '1-1/2"', "1 1/2 in", '3/4"', '1.5"', 'NPS 1-1/2"')] == [12.0, 2.6, 1.5, 1.5, 0.75, 1.5, 1.5]
    for text in ("100", "4", 100, "DN100xDN80", '4"x3"', 'DN100 (4")', "", None, "0A", '1/0"', "big", "DN", "A"):
        assert valve_size_inches(text) is None, text


def test_a_blank_stroke_time_is_five_seconds_per_inch_of_valve_size(catalog) -> None:
    """Stroke time을 적지 않은 줄의 요구 시간 = 밸브 크기 1인치(25 mm)당 5초 (ISG p.60 · 게이트 p.71 · 파트턴 p.77, 사용자 결정 2026-12-15).
    적은 시간과 똑같이 판정한다 — 허용 구간 밖의 속도는 떨어진다. 사유 글과 계산 근거에 크기로 낸 시간이라는 것을 적는다.
    적은 Stroke time이 있으면 그 값이 먼저다."""
    def stroke(r, label):
        m = by_label(Matcher(catalog).match(r), label)
        check = next(c for c in m.checks if c.name == "Stroke time")
        return check.status, check.message, [(t.expr, t.result) for t in m.trace if t.label == "기본 Stroke time"]
    by_size = " (Stroke time이 비어 있어 기본 60 s 적용 — Size DN300, 1 in당 5 s)"
    r = req(stroke_time_s=None, valve_type="Gate", valve_size="DN300")                     # 12 in × 5 s = 60 s → 허용 30–90 s
    assert (r.line.default_stroke_time_s, r.line.required_stroke_time_s, r.stroke_time_window) == (60.0, 60.0, (30.0, 90.0))
    assert r.line.computed == {"stroke_time_s": 60.0}
    assert stroke(r, "MA01 0.4kW 43rpm") == (Status.OK, "41.9 s, 허용 30.0–90.0 s" + by_size, [("Size DN300 = 12 in × 5 s", "60 s")])
    assert stroke(r, "MA01 0.4kW 19rpm")[:2] == (Status.FAIL, "94.7 s, 허용 30.0–90.0 s" + by_size)   # 30 ÷ 19 × 60 = 94.7 s
    assert Matcher(catalog).match(r).matches == []                                         # 구간 안인 43 rpm은 토크가 모자란다

    typed = req(valve_type="Gate", valve_size="DN300")                                     # 80 s를 적은 줄 — 크기는 쓰지 않는다
    assert (typed.line.required_stroke_time_s, typed.stroke_time_window, typed.line.computed) == (80.0, (40.0, 120.0), {})
    assert stroke(typed, "MA01 0.4kW 19rpm") == (Status.OK, "94.7 s, 허용 40.0–120.0 s", [])
    assert ValveLine("1", valve_type="Butterfly", valve_size='12"').default_stroke_time_s == 60.0   # 파트턴 밸브도 같다
    assert ValveLine("1", valve_size="DN65").default_stroke_time_s == 13.0                 # Type이 비어도 낸다


def test_without_a_stroke_time_or_a_readable_size_the_time_is_not_compared(catalog) -> None:
    """기본 시간이 없는 줄 — 글로브 · 초크(ISG p.72: 시간이 없으면 느린 속도로), Size 빈 칸, 단위 없이 숫자만 적은 Size.
    작동시간을 비교하지 않고 Input missing으로 알리며, 까닭을 사유 글에 적는다. 떨어지는 조합은 없다."""
    def judged(**line):
        r = req(stroke_time_s=None, **line)
        m = by_label(Matcher(catalog).match(r), "MA01 0.4kW 19rpm")
        check = next(c for c in m.checks if c.name == "Stroke time")
        return r.stroke_time_window, m.status, check.status, check.message
    globe = "Stroke time 요구 없음 — 작동시간 비교하지 않음 (Globe · Choke는 Size로 기본 시간을 정하지 않음)"
    assert judged(valve_type="Globe", valve_size="DN300") == (None, Status.CLARIFY, Status.CLARIFY, globe)
    assert judged(valve_type="CHOKE valve", valve_size='4"')[3] == globe
    assert judged(valve_type="Gate")[3] == "Stroke time 요구 없음, Size도 빈 칸 — 작동시간 비교하지 않음"
    assert judged(valve_type="Gate", valve_size="300")[3] == (
        "Stroke time 요구 없음, Size도 크기로 읽을 수 없음: '300' (DN100 · 4\"처럼 단위와 함께 입력) — 작동시간 비교하지 않음")
    assert req(stroke_time_s=None, valve_type="Globe", valve_size="DN300").line.computed == {}


def test_the_computed_cells_carry_the_safety_factors_taken_from_batch_settings() -> None:
    """줄에 적지 않은 안전율은 Batch settings 안전율 표의 값으로 사이징한다 — 그 값이 줄 칸(S–V열)의 계산한 값이다(격자 · 데이터시트).
    쓰지 않은 값은 없다: Isolating 줄의 Modulating 안전율, 표에도 없는 값. 줄에 적은 값(0도)은 계산한 값이 아니다."""
    table = {("Multi", "Isolating"): SafetyFactor(20, 40, 10), ("Multi", "Modulating"): SafetyFactor(None, 40)}
    line = ValveLine(line_id="1", seating_torque_nm=100.0, number_of_turns=30.0, stroke_time_s=80.0)
    assert Requirement(line, Settings(safety=table)).computed == {"sf_torque_pct": 20, "sf_thrust_pct": 20}
    modulating = Requirement(line, Settings(safety=table, duty="Modulating"))
    assert modulating.computed == {"sf_modulating_torque_pct": 40, "sf_modulating_thrust_pct": 40}
    typed = Requirement(replace(line, sf_torque_pct=0.0), Settings(safety=table))
    assert typed.computed == {"sf_thrust_pct": 20} and typed.required_seating_torque_nm == pytest.approx(100 / 1.1)
    stem = replace(line, number_of_turns=None, stroke_length_mm=420.0, stem_pitch_mm=7.0, stem_starts=2)
    assert Requirement(stem, Settings()).computed == stem.computed == {"number_of_turns": 30.0}


def test_the_default_stroke_time_is_the_time_the_equal_ranks_are_ordered_by() -> None:
    """같은 가격(동순위) 안에서는 요구 시간에 가까운 속도가 먼저다 — 요구 시간이 크기로 낸 기본 시간이어도 같다.
    기본 시간도 없으면 가까움이 모두 같아 느린 속도가 먼저다(지금까지와 같다)."""
    cat = Catalog(sizing([model("MA01", "F10", thrust_max_kn=67, thrust_stem_max_mm=40, key_bore_max_mm=30)],
                         [speed("MA01", 0.4, 19, 150), speed("MA01", 0.4, 43, 130)]))
    matcher = Matcher(cat, lambda m: 1883000)                                               # 두 속도의 가격이 같다 — 동순위
    def order(**line):
        return [(m.rank, m.label) for m in matcher.match(req(number_of_turns=40.0, stroke_time_s=None, valve_type="Gate", **line)).matches]
    # 18 in × 5 s = 90 s → 허용 45–135 s. 43 rpm = 55.8 s(34.2 s 차이), 19 rpm = 126.3 s(36.3 s 차이)
    assert order(valve_size='18"') == [("=1", "MA01 0.4kW 43rpm"), ("=1", "MA01 0.4kW 19rpm")]
    assert order() == [("=1", "MA01 0.4kW 19rpm"), ("=1", "MA01 0.4kW 43rpm")]


def test_na_in_a_limit_column_means_the_thing_does_not_exist() -> None:
    """원본의 N/A(그런 것이 없다)는 빈 칸(미확인)과 다르다 — 그 베이스 · 기어 출력 · 모듈레이팅 정격이 필요한 줄에서 ❌다.
    빈 칸은 ⚠ 미확인 그대로다(사용자 결정 2026-12-18). 치수 판정이라 Match torque only면 ⚠로 내린다(치수를 넘은 것과 같다)."""
    def judged(cat, r, label, name="Coupling dimension"):
        m = by_label(Matcher(cat).match(r), label)
        return [(c.status, c.message) for c in m.checks if c.name == name]

    speeds, direct = [speed("MA02", 0.75, 19, 390)], "MA02 0.75kW 19rpm"
    # 직결 — thrust 베이스가 없는 크기: thrust 줄만 떨어진다. 스템 지름을 적지 않아도 같다
    no_thrust_base = Catalog(sizing([model("MA02", "F14", thrust_stem_max_mm=NA, key_bore_max_mm=46)], speeds))
    absent = [(Status.FAIL, "MA02 F14 THRUST 베이스 없음")]
    assert judged(no_thrust_base, req(coupling_type="thrust"), direct) == absent
    assert judged(no_thrust_base, req(coupling_type="thrust", coupling_dimension_mm=40.0), direct) == absent
    assert judged(no_thrust_base, req(), direct) == []
    torque_only = Requirement(req(coupling_type="thrust").line, req().settings.with_(match_torque_only=True))
    assert judged(no_thrust_base, torque_only, direct) == [(Status.CHECK, "MA02 F14 THRUST 베이스 없음")]
    # 직결 — key 베이스가 없는 크기: non-thrust 줄이 떨어진다
    no_key_base = Catalog(sizing([model("MA02", "F14", thrust_stem_max_mm=58, key_bore_max_mm=NA)], speeds))
    assert judged(no_key_base, req(), direct) == [(Status.FAIL, "MA02 F14 NON-THRUST 베이스 없음")]
    assert judged(no_key_base, req(coupling_type="thrust", coupling_dimension_mm=40.0), direct)[0][0] is Status.CHECK   # thrust 베이스는 있다

    # 기어 조합 — 기어 입력은 key 베이스에 붙는다: 그 베이스가 없으면 붙지 않는다(평가 전에 제외)
    keyless = Catalog({**WORM, "Actuators": [{**WORM["Actuators"][0], "key_bore_max_mm": NA}]})
    assert keyless.models_of("MA01")[0].mates(keyless.gearboxes["SBWG-01-1SM"]) == MATE_NO

    # 기어의 출력 — 나사 스템 출력이 없는 베벨기어는 thrust 줄에서, 키 보어가 없는 기어는 non-thrust 줄에서 떨어진다
    geared = "MA01 0.4kW 43rpm / SB-V1M"
    no_output = Catalog({**BEVEL, "Gearboxes": [{**BEVEL["Gearboxes"][0], "stem_max_mm": NA, "bore_max_mm": NA}]})
    assert judged(no_output, multi("Yes"), geared) == [(Status.FAIL, "SB-V1M 나사 스템 출력 없음")]
    assert judged(no_output, multi("Yes", coupling_dimension_mm=None), geared) == [(Status.FAIL, "SB-V1M 나사 스템 출력 없음")]
    assert judged(no_output, multi("Yes", coupling_type="non-thrust", seating_thrust_kn=None), geared) == [(Status.FAIL, "SB-V1M 키 보어 없음")]
    blank = Catalog({**BEVEL, "Gearboxes": [{**BEVEL["Gearboxes"][0], "stem_max_mm": None}]})                 # 빈 칸은 미확인 그대로
    assert judged(blank, multi("Yes"), geared) == [(Status.CHECK, "SB-V1M 나사 스템 최대(TW) 미확인")]

    # 모듈레이팅 정격이 없는 계열 — Duty Modulating 줄에서 떨어진다. 빈 칸은 ⚠
    def ranged(pct):
        return Catalog(sizing(SIZING["Actuators"], SIZING["ActuatorSpeeds"], ranges=[actuator_range(modulating_torque_pct=pct)]))
    assert (Status.FAIL, "Noah MA 모듈레이팅 정격 없음") in judged(ranged(NA), modulating(), direct, "Low torque")
    assert (Status.CHECK, "Noah MA 모듈레이팅 정격 비율 미확인") in judged(ranged(None), modulating(), direct, "Low torque")
    assert judged(ranged(NA), req(), direct, "Low torque") == judged(ranged(50.0), req(), direct, "Low torque")   # Isolating 줄은 그대로
    picked = by_label(Matcher(ranged(NA)).match(req()), direct)                                             # Isolating 줄에 PCU를 골랐다
    assert "PCU: Noah MA 모듈레이팅 정격 없음" in configurator().final(picked, req(), {"PCU"}).problems


def test_an_exact_fit_reads_as_equal_in_any_unit(catalog) -> None:
    """딱 맞는 값은 양쪽을 같은 수로 읽히게 적는다 — 반올림 자리가 달라 다른 단위에서 '15.3 ≥ 15.31' · '6836.7 ≥ 6837'처럼 틀린
    부등식으로 읽히지 않게(판정은 같다). 안쪽 단위의 글과 딱 맞지 않는 값의 글은 그대로다."""
    def said(name, units=Units(), duty="Isolating", **line):
        r = req(**line)
        r = Requirement(r.line, r.settings.with_(units=units, duty=duty, safety={("Multi", duty): SafetyFactor(seating_pct=20)}))
        m = by_label(Matcher(catalog).match(r), "MA01 0.4kW 19rpm")
        return [(c.status, c.message) for c in m.checks if c.name == name]

    kgf = Units(torque="kgf.m", force="kgf")
    fit = dict(seating_torque_nm=125.0)                                                   # 125 × 1.2 = 150 = MA01 0.4 kW 19 rpm
    assert said("Low torque", **fit) == [(Status.OK, "150 ≥ 150.0 N·m")]
    assert said("Low torque", kgf, **fit) == [(Status.OK, "15.31 ≥ 15.31 kgf·m")]
    assert said("Low torque", kgf, seating_torque_nm=100.0) == [(Status.OK, "15.3 ≥ 12.24 kgf·m")]
    half = dict(seating_torque_nm=62.5)                                                   # 모듈레이팅 정격 75 = 62.5 × 1.2
    assert said("Low torque", kgf, "Modulating", **half)[-1] == (Status.OK, "모듈레이팅 7.65 ≥ 7.65 kgf·m")
    thrust = dict(seating_thrust_kn=67 / 1.2)                                             # × 1.2 = 67 = MA01 thrust 베이스
    assert said("Low thrust", **thrust) == [(Status.OK, "베이스 67 ≥ 67.0 kN")]
    assert said("Low thrust", kgf, **thrust) == [(Status.OK, "베이스 6836.7 ≥ 6836.7 kgf")]
