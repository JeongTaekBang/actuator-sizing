"""원본 무결성 점검 (sizing/master/checks.py) — 시트 사이 참조 · 값 규칙 · 채울 곳별 빈 칸."""

import shutil
from pathlib import Path

import pytest

from sizing.domain.values import NA
from sizing.master import schema
from sizing.master.checks import ERROR, WARN, blanks, check
from sizing.master.reader import FIRST_DATA_ROW, LoadedWorkbook, Table, read_workbook
from sizing.service import SizingSession
from tools.master_rows import upsert

ROOT = Path(__file__).resolve().parents[1]


def loaded(book: schema.Workbook, data: dict[str, list[dict]]) -> LoadedWorkbook:
    """메모리 원본: 주지 않은 시트는 빈 표다. 행 번호는 엑셀처럼 3행부터."""
    tables = {}
    for sheet in book.sheets:
        rows = [{c: r.get(c) for c in sheet.keys} for r in data.get(sheet.name, [])]
        tables[sheet.name] = Table(sheet, rows, list(range(FIRST_DATA_ROW, FIRST_DATA_ROW + len(rows))))
    return LoadedWorkbook(book, Path(book.filename), "x", tables, [])


GOOD = {
    "ActuatorRanges": [{"range": "MA", "source": "MA-KR-2025 p.4"}],
    "Actuators": [{"size": "MA01", "range": "MA", "flanges": ("F10",), "mount_source": "MA-KR-2025 p.9", "spec_source": "MA-KR-2025 p.4"}],
    "ActuatorSpeeds": [
        {"size": "MA01", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 75.0, "rated_torque_nm": 46.0,
         "torque_source": "REVG-2024"},
        {"size": "MA01", "phase": "3", "motor_kw": 0.4, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 150.0, "rated_torque_nm": 92.0,
         "torque_source": "REVG-2024"}],
    "Gearboxes": [{"gearbox": "SBWG-0M", "gear_type": "worm", "ratio": 36.0, "mech_advantage": 13.4, "max_input_torque_nm": 58.2,
                   "max_output_torque_nm": 780.0, "turns_to_close": 9.0, "output_flanges": ("F10",), "max_thrust_kn": NA,
                   "perf_source": "SAMBO-2020 p.194", "mount_source": "SAMBO-2020 p.194"}],
    "Options": [{"option": "PCU", "source": "MA-KR-2025 p.6"}],
    "OptionAvailability": [{"size": "MA01", "option": "PCU", "available": "Y", "source": "MA-KR-2025 p.6"}],
    "Flanges": [{"standard": "ISO5210", "flange": "F10", "source": "ISG-2026 p.88"}],
    "Couplings": [{"coupling": "MA01 F10 THRUST", "owner": "MA01", "flange": "F10", "coupling_type": "thrust", "source": "MA-KR-2025 p.9"}],
    "PowerSupplies": [{"range": "MA", "voltage_v": 380.0, "phase": "3", "frequency_hz": "60", "availability": "표준", "source": "MA-KR-2025 p.4"}],
    "Sources": [{"source_id": i} for i in ("MA-KR-2025", "REVG-2024", "SAMBO-2020", "ISG-2026", "NOAH-BACK-2024")],
}
PRICES = {
    "ActuatorPrices": [{"size": "MA01", "motor_kw": 0.2, "price_krw": 1822000, "source": "NOAH-BACK-2024 가격 BACK DATA 5행"},
                       {"size": "MA01", "motor_kw": 0.4, "price_krw": 1883000, "source": "NOAH-BACK-2024 가격 BACK DATA 6행"}],
    "GearboxPrices": [{"gearbox": "SBWG-0M", "cost_krw": 100000, "markup": 1.2, "source": "NOAH-BACK-2024 가격 BACK DATA 30행"}],
    "Customers": [{"customer": "*", "multiplier": 1.25, "source": "사용자 결정 2026-11-24"}],
}


def issues(conf: dict, prices: dict | None = None) -> dict[str, list]:
    p = loaded(schema.PRICES, prices) if prices is not None else None
    return check(loaded(schema.CONFIGURATION, conf), p)


def test_clean_master_has_no_issues() -> None:
    assert issues(GOOD, PRICES) == {"configuration": [], "prices": []}


@pytest.mark.parametrize("sheet, change, where", [
    ("ActuatorSpeeds", {"size": "MA99"}, ("ActuatorSpeeds", "size")),
    ("Couplings", {"owner": "MA1"}, ("Couplings", "owner")),
    ("OptionAvailability", {"option": "PCV"}, ("OptionAvailability", "option")),
    ("Actuators", {"range": "MX"}, ("Actuators", "range")),
])
def test_broken_reference_inside_configuration_is_error(sheet, change, where) -> None:
    conf = {**GOOD, sheet: [{**GOOD[sheet][0], **change}] + GOOD[sheet][1:]}
    errs = [i for i in issues(conf, PRICES)["configuration"] if i.level == ERROR]
    assert [(i.sheet, i.column) for i in errs] == [where] and errs[0].row == FIRST_DATA_ROW


def test_combinations_and_exclusions_must_name_real_things() -> None:
    conf = {**GOOD, "Combinations": [{"actuator_size": "MA01", "gearbox": "SBWG-00M", "allowed": "Y"}],
            "Exclusions": [{"rule": "X1", "when": "option=EXP", "then_not": "option=PCU"}]}
    errs = {(i.sheet, i.column) for i in issues(conf, PRICES)["configuration"] if i.level == ERROR}
    assert errs == {("Combinations", "gearbox"), ("Exclusions", "when")}


def test_price_references_are_warnings_not_errors() -> None:
    """가격이 값보다 먼저 들어올 수 있다(MS) — 막지 않고 알린다. 가격 없는 기어 · 속도도 알린다."""
    prices = {**PRICES, "ActuatorPrices": PRICES["ActuatorPrices"][:1] + [
        {"size": "MS01", "motor_kw": 0.4, "price_krw": 1500000, "source": "NOAH-BACK-2024"}],
              "GearboxPrices": [{"gearbox": "SBWG-0M ", "cost_krw": 1, "markup": 1.2, "source": "NOAH-BACK-2024"}]}
    out = issues(GOOD, prices)["prices"]
    assert {i.level for i in out} == {WARN}
    text = " / ".join(i.message for i in out)
    assert "MS01: 가격 1행" in text and "'SBWG-0M '" in text
    assert "가격 행이 없는 액추에이터 1개: MA01 0.4 kW" in text and "가격 행이 없는 기어 1종: SBWG-0M" in text


def test_value_rules_are_warnings() -> None:
    bad_speed = {**GOOD["ActuatorSpeeds"][1], "max_torque_nm": 70.0, "rated_torque_nm": 80.0}       # 0.4 kW < 0.2 kW, 정격 > 최대
    bad_gear = {**GOOD["Gearboxes"][0], "turns_to_close": 12.0, "max_input_torque_nm": 70.0}         # 36 ÷ 4 = 9, 70 × 13.4 ≠ 780
    bevel = {"gearbox": "SB-V1M", "gear_type": "bevel", "ratio": 3.5, "mech_advantage": 3.6, "max_input_torque_nm": 272.2,
             "max_output_torque_nm": 980.0, "bore_max_mm": 45.0, "stem_max_mm": 40.0, "perf_source": "SAMBO-2020", "mount_source": "SAMBO-2020"}
    conf = {**GOOD, "ActuatorSpeeds": [GOOD["ActuatorSpeeds"][0], bad_speed], "Gearboxes": [bad_gear, bevel]}
    prices = {**PRICES, "ActuatorPrices": [PRICES["ActuatorPrices"][0], {**PRICES["ActuatorPrices"][1], "price_krw": 1500000}],
              "GearboxPrices": [{**PRICES["GearboxPrices"][0], "markup": 0.9}, {"gearbox": "SB-V1M", "cost_krw": 1, "markup": 1.2,
                                                                              "source": "NOAH-BACK-2024"}]}
    out = issues(conf, prices)
    assert all(i.level == WARN for i in out["configuration"] + out["prices"])
    cols = sorted((i.sheet, i.column) for i in out["configuration"] + out["prices"])
    assert cols == sorted([("ActuatorSpeeds", "rated_torque_nm"), ("ActuatorSpeeds", "max_torque_nm"),
                           ("Gearboxes", "turns_to_close"), ("Gearboxes", "max_input_torque_nm"), ("Gearboxes", "mech_advantage"),
                           ("Gearboxes", "stem_max_mm"), ("ActuatorPrices", "price_krw"), ("GearboxPrices", "markup")])


def test_sources_and_conflicts_must_point_somewhere() -> None:
    conf = {**GOOD, "Options": [{"option": "PCU", "source": "카탈로그 어딘가"}],
            "Conflicts": [{"sheet": "PowerSupplies", "row_key": "MA|380|3|*", "column": "availability"},   # 패턴이 맞는다
                          {"sheet": "Gearboxes", "row_key": "SBWG-99M", "column": "ratio"},
                          {"sheet": "Gearboxes", "row_key": "SBWG-0M", "column": "gear_ratio"}]}
    out = issues(conf, PRICES)["configuration"]
    assert sorted((i.sheet, i.column) for i in out) == [("Conflicts", "column"), ("Conflicts", "row_key"), ("Options", "source")]


def test_blanks_are_counted_by_provider() -> None:
    conf = loaded(schema.CONFIGURATION, {**GOOD, "ManualHandwheels": [{"size": "MA01", "hw_type": "side", "ratio": 1.0, "source": "x"}]})
    groups = {g.provider: g for g in blanks([conf])}
    tech = {(c.sheet, c.column): c.count for c in groups["NOAH 기술"].cells}
    assert tech[("ManualHandwheels", "diameter_mm")] == 1 and tech[("Actuators", "weight_kg")] == 1
    assert ("OptionAvailability", "condition") not in tech                       # 설명 열은 세지 않는다
    sambo = {(c.sheet, c.column) for c in groups["삼보"].cells}
    assert ("Gearboxes", "max_thrust_kn") not in sambo                           # N/A는 빈 칸이 아니다


def test_real_master_is_consistent() -> None:
    """지금 원본: 끊긴 참조 없음. 경고는 아는 것뿐이다 (F20 플랜지, MS 가격, 가격 없는 기어 14종)."""
    conf = read_workbook(ROOT / "master" / "configuration.xlsx", schema.CONFIGURATION)
    prices = read_workbook(ROOT / "master" / "prices.xlsx", schema.PRICES)
    out = check(conf, prices)
    assert not [i for v in out.values() for i in v if i.level == ERROR]
    text = " / ".join(i.message for v in out.values() for i in v)
    assert "'F20'" in text and "MS01: 가격" in text and "가격 행이 없는 기어 14종" in text
    providers = {g.provider for g in blanks([conf, prices])}
    assert providers == {"NOAH 기술", "NOAH 영업", "삼보"}


def test_price_read_error_keeps_configuration_checks_and_accept_is_all_or_nothing(tmp_path: Path) -> None:
    """가격 파일에 읽기 오류가 있어도 구성 모델 점검은 한다(끊긴 참조는 그대로 ✗). [불러오기]는 둘 다 아니면 하나도 적지 않는다."""
    from openpyxl import load_workbook
    master = tmp_path / "master"
    master.mkdir()
    for name in ("configuration.xlsx", "prices.xlsx"):
        shutil.copy(ROOT / "master" / name, master / name)
    upsert(schema.COUPLINGS, [{"coupling": "MA99 F10 THRUST", "owner": "MA99", "flange": "F10", "coupling_type": "thrust",
                               "source": "MA-KR-2025 p.9"}], master / "configuration.xlsx")
    wb = load_workbook(master / "prices.xlsx")
    ws = wb["GearboxPrices"]
    ws.cell(row=1, column=ws.max_column + 1, value="helper")       # 정의에 없는 열 → 가격 파일 읽기 오류
    wb.save(master / "prices.xlsx")
    s = SizingSession(master_dir=master)
    conf = next(w for w in s.master_status() if w["workbook"] == "configuration.xlsx")
    assert conf["state"] == "✗" and any("MA99" in e for e in conf["errors"])
    with pytest.raises(ValueError, match="오류"):
        s.accept_master()
    assert all(w["accepted_at"] is None for w in SizingSession(master_dir=master).master_status())


def test_broken_reference_blocks_accept(tmp_path: Path) -> None:
    """원본에 끊긴 참조가 생기면 0단계가 ✗가 되고 [불러오기]가 막힌다. 계산도 하지 않는다."""
    master = tmp_path / "master"
    master.mkdir()
    for name in ("configuration.xlsx", "prices.xlsx"):
        shutil.copy(ROOT / "master" / name, master / name)
    upsert(schema.COUPLINGS, [{"coupling": "MA99 F10 THRUST", "owner": "MA99", "flange": "F10", "coupling_type": "thrust",
                               "source": "MA-KR-2025 p.9"}], master / "configuration.xlsx")
    s = SizingSession(master_dir=master)
    conf = next(w for w in s.master_status() if w["workbook"] == "configuration.xlsx")
    assert conf["state"] == "✗" and any("MA99" in e for e in conf["errors"])
    assert s.catalog is None
    with pytest.raises(ValueError, match="오류"):
        s.accept_master()
