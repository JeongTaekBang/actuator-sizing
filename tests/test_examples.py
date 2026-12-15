"""예제 — 시험이 검증하는 실주문 세 줄(E1–E3)과 Product options 한 줄(E4). 예제는 시험에서만 쓴다.

원본은 tests/fixtures/master(예제 원본: 이 줄들에 필요한 제품 행과 가까운 경쟁 행만)이다.
줄마다 NOAH가 실제로 고른 조합과 엔진의 1순위를 비교하고, 값이 식대로인지 본다. 조건(안전율 · 작동시간 구간 ·
Requires gearbox)은 그 줄의 NOAH 조건 그대로다 — 앱 기본값이 아니다.
- E1 직결 multi-turn: NOAH 견적서 양식-2 50번 (P-GATE 900# DN150) → NOAH 선정 MA02 2.2 kW 56 rpm.
  엔진의 1순위는 한 크기 위(MA03 2.2 kW 56 rpm)다 — 요구 추력 113.2 kN이 MA02(F14)의 추력 한도 100 kN을 넘는다
  (한도 = 베이스 최대 추력 125와 ISO 5210 F14 100 가운데 작은 값, 2026-12-15). 규칙은 이 줄에 맞추지 않는다.
- E2 웜 part-turn: SJV 수원 EPC HV-10808 (버터플라이 540 N·m) → MA01 0.2 kW 19 rpm + SBWG-0M
- E3 베벨 multi-turn: SABIYA2 MOV 19번 (12" 2500# P-GATE) → MA03 3.7 kW 60 rpm + SB-V2HM
- E4 Product options: E1 + PCU → Item name · 원가 · 고객 배수, PCU 50 % 점검

판정이 ✅가 아니라 ⚠인 이유는 원본의 빈 칸이다(기어 입력 플랜지 · 축). 사람이 그 칸을 채우면 풀린다.
"""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from sizing.domain.units import KGF_N
from sizing.service import SizingSession
from tests.conftest import batch_bytes

TIME_10_120 = (120 - 10) / 120 * 100   # "10 ~ 120 s" → 요구 120 s, Time −% = 91.67, Time +% = 0


def sized(settings: dict, cells: dict, inputs: dict | None = None) -> SizingSession:
    """예제 한 줄을 배치로 사이징한다. settings = Batch settings, inputs = 그 줄이 덮어쓴 칸."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(**settings))
    assert s.import_batch(batch_bytes([cells]), "example.xlsx") == []
    for name, value in (inputs or {}).items():
        s.set_input("1", name, value)
    assert s.match()
    return s


def checks(e) -> list[tuple[str, str]]:
    return [(c.name, c.status.name) for c in e.checks]


# ── E1: 양식-2 50번 — 30.7 kgf·m, 7,701.9 kgf, lift 161 ÷ pitch 7 = 23 turns, "< 30 s" ──
E1_TORQUE, E1_THRUST = 30.7 * KGF_N, 7701.9 * KGF_N / 1000
E1_SETTINGS = dict(voltage_v=380.0, phase="3", frequency_hz="60",
                   stroke_time_tolerance_min_pct=100.0, stroke_time_tolerance_max_pct=-10.0)   # NOAH: 상한의 90 % 안 → 0–27 s
E1_LINE = {"A": 1, "B": "11LAB02-AA004", "C": 1, "D": "P-GATE", "E": "DN150", "F": "900", "I": E1_TORQUE, "K": E1_THRUST,
           "M": "Thrust Base - Threaded", "N": 40, "O": 161 / 7, "Q": 30,
           "S": (1.5 / 0.9 - 1) * 100, "U": 50}                                               # NOAH: 토크 × 1.5 ÷ 0.9, 추력 × 1.5


@pytest.fixture
def e1() -> SizingSession:
    return sized(E1_SETTINGS, E1_LINE)


def test_e1_direct_multi_turn(e1: SizingSession) -> None:
    """E1은 엔진의 1순위가 NOAH 선정과 다른 줄이다. NOAH 선정 MA02 2.2 kW 56 rpm(F14)은 토크 · 작동시간은 맞지만
    요구 추력 113.2 kN(밸브 75.5 kN × 1.5)이 추력 한도 100 kN을 넘어 떨어진다 — 엔진은 한 크기 위를 낸다."""
    best = e1.chosen("1")
    assert (best.label, best.rank, best.rank_price) == ("MA03 2.2kW 56rpm", "1", 3147000)
    v = best.values
    assert v["CbRatedTorque"] == 561                                                          # 토크 테이블의 최대 토크
    assert v["CbRatedThrust"] == 150                                                          # min(베이스 160, ISO 5210 F16 150)
    assert v["StrokeTimeResult"] == pytest.approx(23 / 56 * 60)                               # turns ÷ rpm × 60 = 24.6 s ≤ 27 s
    assert v["RatedTorqueSafetyFactorResult"] == pytest.approx(561 / E1_TORQUE * 100)        # % of Seating = 정격 ÷ 밸브 토크
    assert v["ResultantThrustResult"] == pytest.approx(E1_THRUST * 561 / E1_TORQUE)           # 요구 추력 × 정격 ÷ 요구 토크 = 140.7 kN
    assert e1.requirement("1").stroke_time_window == (0.0, 27.0)
    assert checks(best) == [("Low torque", "OK"), ("Low thrust", "OK"), ("Stroke time", "OK"), ("Coupling dimension", "CHECK"),
                            ("Flange rating", "OK"), ("Power supply", "OK")]
    assert [c.message for c in best.checks if c.name in ("Low thrust", "Flange rating")] == [  # 추력은 한도와, 플랜지는 토크만
        "ISO 5210 F16 150 ≥ 113.2 kN", "F16: 정격 561 ≤ 한도 700 N·m (ISO 5210)"]
    assert any("최소 치수 미확인" in c.message for c in best.checks)                            # 스템 최소가 빈 칸 → ⚠ (채우면 풀린다)
    nxt = e1.results["1"].matches[1]
    assert (nxt.label, nxt.rank_price) == ("MA03 3.7kW 56rpm", 3397000)                       # 다음 대안은 같은 크기의 큰 모터
    rejected = {m.label: [(c.name, c.message) for c in m.checks if c.status.name == "FAIL"] for m in e1.results["1"].rejected}
    assert rejected["MA02 2.2kW 56rpm"] == [("Low thrust", "ISO 5210 F14 100 < 113.2 kN")]   # NOAH 선정 — 추력만 걸린다
    assert [n for n, _ in rejected["MA02 2.2kW 43rpm"]] == ["Low thrust", "Stroke time"]      # 32.1 s > 27 s
    assert [n for n, _ in rejected["MA02 2.2kW 72.5rpm"]] == ["Low torque", "Low thrust"]     # 420 < 501.4 N·m
    assert [n for n, _ in rejected["MA02 1.5kW 56rpm"]] == ["Low torque", "Low thrust"]       # 376 < 501.4 N·m


def test_e4_product_options_on_e1(e1: SizingSession) -> None:
    """E1 + PCU: Item name에 MODULATING, 원가 = 액추에이터 + PCU, 제안가 = 원가 × 1.25. 격리 듀티로 고른 조합이라
    PCU의 모듈레이팅 정격(최대 토크의 50 %)이 모자란 것을 Product options가 알린다."""
    e1.set_options("1", {"PCU"})
    item = e1.final("1")
    assert item.name == "MA03/2.2kW/56RPM/MODULATING"
    assert [(line.item, line.price_krw) for line in item.cost.lines] == [("MA03 2.2kW", 3147000), ("PCU", 200000)]
    prop = e1.proposal("1")
    assert (prop["total"], prop["multiplier"], prop["proposal"]) == (3347000, 1.25, 4183750)
    assert any(p.startswith("PCU: 모듈레이팅 정격(최대 토크의 50%)으로 선정한다 — 280 < 501 N·m") for p in item.problems)


# ── E2: SJV HV-10808 — 버터플라이 540 N·m, "10 ~ 120 s", 440 V 60 Hz, 기어 계열 SBWG, Torque X1 ──
E2_SETTINGS = dict(turn_type="Part", voltage_v=440.0, phase="3", frequency_hz="60", gearbox_ranges=("SBWG",), safety={},
                   stroke_time_tolerance_min_pct=TIME_10_120, stroke_time_tolerance_max_pct=0.0)
E2_LINE = {"A": 1, "B": "HV-10808", "C": 1, "D": "BUTTERFLY", "E": "DN300", "F": "150#", "I": 540, "Q": 120, "S": 0}


def test_e2_worm_part_turn() -> None:
    s = sized(E2_SETTINGS, E2_LINE)
    best = s.chosen("1")
    assert (best.label, best.rank, best.rank_price) == ("MA01 0.2kW 19rpm / SBWG-0M", "=1", 1822000 + 101160 * 1.2)
    v = best.values
    assert v["CbRatedTorque"] == pytest.approx(58.1 * 13.4)        # min(모터 75, 기어 최대 입력 58.1) × MA 13.4 = 778.5 N·m
    assert v["StrokeTimeResult"] == pytest.approx(9 / 19 * 60)     # 비 36 ÷ 4 = 9 turns ÷ rpm × 60 = 28.4 s
    tied = [m.label for m in s.results["1"].matches if m.rank == "=1"]
    assert tied == ["MA01 0.2kW 19rpm / SBWG-0M", "MA01 0.2kW 24.5rpm / SBWG-0M", "MA01 0.2kW 34rpm / SBWG-0M",
                    "MA01 0.2kW 43rpm / SBWG-0M"]                   # 같은 순위 가격 안에서는 요구 시간(120 s)에 가까운 것이 먼저 (ISG p.70)
    assert checks(best) == [("Low torque", "OK"), ("Gearbox", "CHECK"), ("Stroke time", "OK"), ("Adaption", "CHECK"),
                            ("Flange rating", "CHECK"), ("Flange rating", "CHECK"), ("Power supply", "OK")]
    assert [c.message.split(" — ")[0] for c in best.checks if c.name == "Flange rating"] == [   # 기어가 내는 플랜지마다 한 줄, part-turn 규격
        "F10: 요구 540.0 > 한도 500 N·m (ISO 5211)", "F07: 요구 540.0 > 한도 250 N·m (ISO 5211)"]
    assert s.results["1"].screened.get("토크 부족", 0) >= 1         # SBWG-BFM(최대 출력 360 N·m)은 평가 전에 거른다
    assert s.final("1").name == "MA01/0.2kW/19RPM/ON-OFF/SBWG-0M"
    ws = load_workbook(BytesIO(s.datasheet()))["Table"]
    assert (ws["W7"].value, ws["X7"].value, ws["Y7"].value, ws["AA7"].value, ws["AB7"].value) == \
        ("MA01 0.2kW 19rpm / SBWG-0M", 19, 36, "Bore and Key (gearbox output)", 28)
    assert ws["AL7"].value == pytest.approx(778.54) and ws["AS7"].value == pytest.approx(9 / 19 * 60, abs=1e-3)


# ── E3: SABIYA 19번 — 137.13 kgf·m · 24,900.4 kgf × 1.5, lift 224 ÷ pitch 8 = 28 turns, "10 ~ 120 s", 415 V 50 Hz ──
E3_TORQUE, E3_THRUST = 137.13333333333333 * KGF_N, 24900.4 * KGF_N / 1000
E3_SETTINGS = dict(voltage_v=415.0, phase="3", frequency_hz="50",
                   stroke_time_tolerance_min_pct=TIME_10_120, stroke_time_tolerance_max_pct=0.0)
E3_LINE = {"A": 1, "B": "11LBA80AA132", "C": 1, "D": "P-GATE", "E": "12in", "F": "2500", "I": E3_TORQUE, "K": E3_THRUST,
           "M": "Thrust Base - Threaded", "N": 58, "O": 224 / 8, "Q": 120, "S": 50, "U": 50}


def test_e3_bevel_multi_turn() -> None:
    s = sized(E3_SETTINGS, E3_LINE, {"requires_gearbox": "Yes"})             # NOAH가 베벨을 쓴 줄 → 줄 입력 Yes
    best = s.chosen("1")
    assert (best.label, best.rank, best.rank_price) == ("MA03 3.7kW 60rpm / SB-V2HM", "=1", 3397000 + 714260 * 1.2)
    v = best.values
    assert v["CbRatedTorque"] == pytest.approx(750 * 3.8)             # 모터 750 N·m (≤ 기어 입력 763.2) × MA 3.8 = 2,850
    assert v["StrokeTimeResult"] == pytest.approx(28 * 4 / 60 * 60)   # 밸브 turns × 비 ÷ rpm × 60 = 112 s
    assert v["CbOutputRPM"] == pytest.approx(15) and v["CbRatedThrust"] == 1080   # 추력은 기어가 받는다
    assert v["ResultantThrustResult"] == pytest.approx(E3_THRUST * 2850 / E3_TORQUE)
    assert checks(best) == [("Low torque", "OK"), ("Low thrust", "OK"), ("Stroke time", "OK"), ("Adaption", "CHECK"),
                            ("Coupling dimension", "OK"), ("Flange rating", "CHECK"), ("Power supply", "OK")]
    assert [c.message.split(" — ")[0] for c in best.checks if c.name == "Flange rating"] == [   # F20은 한도를 몰라 말이 없다
        "F25: 요구 2015.9 > 한도 1200 N·m · 요구 추력 366.0 > 한도 200 kN (ISO 5210)"]
    final = s.final("1")
    assert final.name == "MA03/3.7kW/60RPM/ON-OFF/SB-V2HM" and final.cost.total == 3397000 + round(714260 * 1.2)
    ws = load_workbook(BytesIO(s.datasheet()))["Table"]
    assert (ws["W7"].value, ws["X7"].value, ws["Y7"].value) == ("MA03 3.7kW 60rpm / SB-V2HM", 60, 4)
    assert (ws["AA7"].value, ws["AB7"].value) == ("Thrust Base - Threaded (gearbox output)", 65)   # TW (나사 스템 최대)
    assert (ws["AL7"].value, ws["AN7"].value, ws["AQ7"].value, ws["AS7"].value) == (2850, 1080, 15, 112)
    assert ws["AP7"].value == pytest.approx(E3_THRUST * 2850 / E3_TORQUE, abs=1e-3)


# ── 한 배치: E1–E3을 한 Batch에 — Batch settings는 E1 조건, E2 · E3 줄은 다른 칸만 덮어쓴다 ──
def test_one_batch_holds_all_three_examples_with_line_inputs() -> None:
    """입력도 상속이다: 세 줄이 한 Batch settings(E1 조건)를 물려받고, E2 · E3 줄은 다른 칸만 줄 입력으로 덮어쓴다
    (SST a_* 줄 속성). 줄마다 따로 돌린 것과 같은 조합 · 순위 가격을 고른다."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(**E1_SETTINGS))
    assert s.import_batch(batch_bytes([E1_LINE, {**E2_LINE, "A": 2}, {**E3_LINE, "A": 3}]), "examples.xlsx") == []
    for line_id, conditions in (("2", E2_SETTINGS), ("3", {**E3_SETTINGS, "requires_gearbox": "Yes"})):
        for name, value in conditions.items():
            if name != "safety":                                                  # 안전율 표는 Batch settings에만 있다
                s.set_input(line_id, name, value)
    tol = {"stroke_time_tolerance_min_pct": TIME_10_120, "stroke_time_tolerance_max_pct": 0.0}
    assert s.line_inputs("1") == {}
    assert s.line_inputs("2") == {"turn_type": "Part", "voltage_v": 440.0, "gearbox_ranges": ["SBWG"], **tol}   # 3상 60 Hz는 물려받는다
    assert s.line_inputs("3") == {"voltage_v": 415.0, "frequency_hz": "50", **tol, "requires_gearbox": "Yes"}
    assert s.match()
    picked = {i: (s.chosen(i).label, s.chosen(i).rank, s.chosen(i).rank_price) for i in ("1", "2", "3")}
    assert picked == {"1": ("MA03 2.2kW 56rpm", "1", 3147000),
                      "2": ("MA01 0.2kW 19rpm / SBWG-0M", "=1", 1822000 + 101160 * 1.2),
                      "3": ("MA03 3.7kW 60rpm / SB-V2HM", "=1", 3397000 + 714260 * 1.2)}
    assert [s.final(i).name for i in ("2", "3")] == ["MA01/0.2kW/19RPM/ON-OFF/SBWG-0M", "MA03/3.7kW/60RPM/ON-OFF/SB-V2HM"]
    ws = load_workbook(BytesIO(s.datasheet()))["Table"]
    assert [ws[f"W{r}"].value for r in (7, 8, 9)] == [picked[i][0] for i in ("1", "2", "3")]
