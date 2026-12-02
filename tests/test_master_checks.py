"""원본 무결성 점검 (sizing/master/checks.py) — 스키마 선언에서 끌어낸 참조 · 덮기 · 종류별 열 · 출처 · 값 규칙 · 빈 칸."""

import shutil
from pathlib import Path

import pytest

from sizing.domain.values import NA
from sizing.master import schema
from sizing.master.checks import ERROR, WARN, blanks, check
from sizing.master.reader import FIRST_DATA_ROW, Issue, LoadedWorkbook, Table, read_workbook
from sizing.master.writer import write_rows
from sizing.service import SizingSession

ROOT = Path(__file__).resolve().parents[1]


def loaded(book: schema.Workbook, data: dict[str, list[dict]]) -> LoadedWorkbook:
    """메모리 원본: 주지 않은 시트는 빈 표다. 행 번호는 엑셀처럼 3행부터."""
    tables = {}
    for sheet in book.sheets:
        rows = [{c: r.get(c) for c in sheet.keys} for r in data.get(sheet.name, [])]
        tables[sheet.name] = Table(sheet, rows, list(range(FIRST_DATA_ROW, FIRST_DATA_ROW + len(rows))))
    return LoadedWorkbook(book, Path(book.filename), "x", tables, [])


SIZING = {
    "ActuatorRanges": [{"range": "MA", "turn_type": "Multi-turn", "source": "MA-KR-2025 p.4"}],
    "Actuators": [{"size": "MA01", "flange": "F10", "range": "MA", "thrust_max_kn": 30.0, "base_source": "MA-KR-2025 p.9",
                   "phases": ("3",), "frequencies": ("60",), "volts_std": ("380",), "supply_source": "MA-KR-2025 p.4",
                   "weight_kg": 30.0, "spec_source": "MA-KR-2025 p.4"}],
    "ActuatorSpeeds": [
        {"size": "MA01", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 75.0, "rated_torque_nm": 46.0,
         "source": "REVG-2024"},
        {"size": "MA01", "phase": "3", "motor_kw": 0.4, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 150.0, "rated_torque_nm": 92.0,
         "source": "REVG-2024"}],
    "Gearboxes": [{"gearbox": "SBWG-0M", "gear_type": "worm", "ratio": 36.0, "mech_advantage": 13.4, "max_input_torque_nm": 58.2,
                   "max_output_torque_nm": 780.0, "turns_to_close": 9.0, "output_flanges": ("F10",), "max_thrust_kn": NA,
                   "stem_max_mm": NA, "perf_source": "SAMBO-2020 p.194", "mount_source": "SAMBO-2020 p.194"}],
    "Flanges": [{"standard": "ISO5210", "flange": "F10", "source": "ISG-2026 p.88"}],
    "Sources": [{"source_id": i} for i in ("MA-KR-2025", "REVG-2024", "SAMBO-2020", "ISG-2026", "NOAH-BACK-2024")],
}
CONFIGURATION = {
    "Options": [{"option": "PCU", "available_for": ("MA",), "source": "MA-KR-2025 p.6"},
                {"option": "EXP", "available_for": ("MA01",), "source": "MA-KR-2025 p.6"}],
    "OptionRules": [{"rule": "R1", "when": "duty=Modulating", "option": "PCU", "source": "MA-KR-2025 p.6"}],
    "Exclusions": [],
}
PRICES = {
    "ActuatorPrices": [{"size": "MA01", "motor_kw": 0.2, "price_krw": 1822000, "source": "NOAH-BACK-2024 가격 BACK DATA 5행"},
                       {"size": "MA01", "motor_kw": 0.4, "price_krw": 1883000, "source": "NOAH-BACK-2024 가격 BACK DATA 6행"}],
    "GearboxPrices": [{"gearbox": "SBWG-0M", "cost_krw": 100000, "markup": 1.2, "source": "NOAH-BACK-2024 가격 BACK DATA 30행"}],
    "Customers": [{"customer": "*", "multiplier": 1.25, "source": "사용자 결정 2026-11-24"}],
}


def master(sizing: dict | None = None, configuration: dict | None = None, prices: dict | None = None) -> dict[str, LoadedWorkbook]:
    return {"sizing": loaded(schema.SIZING, {**SIZING, **(sizing or {})}),
            "configuration": loaded(schema.CONFIGURATION, {**CONFIGURATION, **(configuration or {})}),
            "prices": loaded(schema.PRICES, {**PRICES, **(prices or {})})}


def issues(**changes: dict) -> dict[str, list]:
    return check(master(**changes))


def test_clean_master_has_no_issues() -> None:
    assert issues() == {"sizing": [], "configuration": [], "prices": []}


@pytest.mark.parametrize("book, sheet, change, where", [
    ("sizing", "ActuatorSpeeds", {"size": "MA99"}, ("ActuatorSpeeds", "size")),          # 부분 → 전체 (part)
    ("sizing", "Actuators", {"range": "MX"}, ("Actuators", "range")),
    ("configuration", "OptionRules", {"option": "PCV"}, ("OptionRules", "option")),       # 짝 (assoc)
])
def test_broken_reference_inside_a_workbook_is_error(book, sheet, change, where) -> None:
    base = {"sizing": SIZING, "configuration": CONFIGURATION}[book]
    out = issues(**{book: {sheet: [{**base[sheet][0], **change}] + base[sheet][1:]}})
    errs = [i for i in out[book] if i.level == ERROR]
    assert [(i.sheet, i.column) for i in errs] == [where] and errs[0].row == FIRST_DATA_ROW


def test_exclusions_must_name_real_options() -> None:
    out = issues(configuration={"Exclusions": [{"rule": "X1", "option": "EXP", "excludes": "PCV", "source": "MA-KR-2025 p.6"}]})
    assert [(i.level, i.sheet, i.column) for i in out["configuration"]] == [(ERROR, "Exclusions", "excludes")]


def test_references_to_another_workbook_are_warnings() -> None:
    """구성 · 가격이 사이징 원본을 가리키는 관계는 막지 않고 알린다 — 같은 값은 한 줄로 묶는다."""
    out = issues(configuration={"Options": [{**CONFIGURATION["Options"][0], "available_for": ("MX",)}]})
    assert [(i.level, i.sheet, i.column) for i in out["configuration"]] == [(WARN, "Options", "available_for")]
    assert "'MX'이 ActuatorRanges.range · Actuators.size에 없다" in out["configuration"][0].message


def test_price_references_are_warnings_not_errors() -> None:
    """가격이 값보다 먼저 들어올 수 있다(MS) — 막지 않고 알린다. 가격 없는 기어 · 속도도 알린다."""
    out = issues(prices={"ActuatorPrices": PRICES["ActuatorPrices"][:1] + [
        {"size": "MS01", "motor_kw": 0.4, "price_krw": 1500000, "source": "NOAH-BACK-2024"}],
        "GearboxPrices": [{"gearbox": "SBWG-0M ", "cost_krw": 1, "markup": 1.2, "source": "NOAH-BACK-2024"}]})["prices"]
    assert {i.level for i in out} == {WARN}
    text = " / ".join(i.message for i in out)
    assert "'MS01'이 Actuators.size에 없다 — 1행: MS01|0.4" in text and "'SBWG-0M '" in text
    assert "ActuatorPrices 행이 없는 액추에이터 1개: MA01 0.4 kW" in text and "GearboxPrices 행이 없는 기어 1개: SBWG-0M" in text


def test_price_row_must_match_a_speed_row() -> None:
    """크기는 있는데 그 kW의 속도 행이 없는 가격 — 행 참조(RowRef)로 알린다."""
    out = issues(prices={"ActuatorPrices": PRICES["ActuatorPrices"] + [
        {"size": "MA01", "motor_kw": 0.75, "price_krw": 1999000, "source": "NOAH-BACK-2024"}]})["prices"]
    assert [(i.level, i.column, i.message) for i in out] == [(WARN, "motor_kw", "MA01 0.75 행이 ActuatorSpeeds에 없다")]


def test_value_rules_are_warnings() -> None:
    bad_speed = {**SIZING["ActuatorSpeeds"][1], "max_torque_nm": 70.0, "rated_torque_nm": 80.0}       # 0.4 kW < 0.2 kW, 정격 > 최대
    bad_gear = {**SIZING["Gearboxes"][0], "turns_to_close": 12.0, "max_input_torque_nm": 70.0}         # 36 ÷ 4 = 9, 70 × 13.4 ≠ 780
    bevel = {"gearbox": "SB-V1M", "gear_type": "bevel", "ratio": 3.5, "mech_advantage": 3.6, "max_input_torque_nm": 272.2,
             "max_output_torque_nm": 980.0, "turns_to_close": NA, "bore_max_mm": 45.0, "stem_max_mm": 40.0,
             "perf_source": "SAMBO-2020", "mount_source": "SAMBO-2020"}
    out = issues(sizing={"ActuatorSpeeds": [SIZING["ActuatorSpeeds"][0], bad_speed], "Gearboxes": [bad_gear, bevel]},
                 prices={"ActuatorPrices": [PRICES["ActuatorPrices"][0], {**PRICES["ActuatorPrices"][1], "price_krw": 1500000}],
                         "GearboxPrices": [{**PRICES["GearboxPrices"][0], "markup": 0.9},
                                           {"gearbox": "SB-V1M", "cost_krw": 1, "markup": 1.2, "source": "NOAH-BACK-2024"}]})
    found = out["sizing"] + out["prices"]
    assert all(i.level == WARN for i in found) and not out["configuration"]
    assert sorted((i.sheet, i.column) for i in found) == sorted([
        ("ActuatorSpeeds", "rated_torque_nm"), ("ActuatorSpeeds", "max_torque_nm"),
        ("Gearboxes", "turns_to_close"), ("Gearboxes", "max_input_torque_nm"), ("Gearboxes", "mech_advantage"),
        ("Gearboxes", "stem_max_mm"), ("ActuatorPrices", "price_krw"), ("GearboxPrices", "markup")])


def test_kind_only_columns_warn_when_filled_on_the_other_kind() -> None:
    """웜에는 최대 추력 · TW 스템이 없다(베벨만) — 값이 있으면 알린다. N/A는 괜찮다."""
    out = issues(sizing={"Gearboxes": [{**SIZING["Gearboxes"][0], "max_thrust_kn": 50.0}]})["sizing"]
    assert [(i.level, i.sheet, i.column) for i in out] == [(WARN, "Gearboxes", "max_thrust_kn")]


def test_sources_and_conflicts_must_point_somewhere() -> None:
    """Conflicts는 세 원본의 시트 어디든 가리킬 수 있다. 행 키는 패턴(* ?)이어도 된다."""
    out = issues(configuration={"Options": [{**CONFIGURATION["Options"][0], "source": "카탈로그 어딘가"}]},
                 sizing={"Conflicts": [{"sheet": "Actuators", "row_key": "MA*|F10", "column": "volts_option"},   # 패턴이 맞는다
                                       {"sheet": "Options", "row_key": "PCU", "column": "available_for"},       # 다른 원본
                                       {"sheet": "Gearboxes", "row_key": "SBWG-99M", "column": "ratio"},
                                       {"sheet": "Gearboxes", "row_key": "SBWG-0M", "column": "gear_ratio"}]})
    assert [(i.sheet, i.column) for i in out["configuration"]] == [("Options", "source")]
    assert sorted((i.sheet, i.column) for i in out["sizing"]) == [("Conflicts", "column"), ("Conflicts", "row_key")]


def test_optional_volts_need_an_option_rule() -> None:
    """옵션 전압이 있는 모델이 있는데 붙일 옵션 규칙(supply=option)이 없으면 구성 기본값에서 빠진다 — 알린다."""
    model = {**SIZING["Actuators"][0], "volts_option": ("600",)}
    out = issues(sizing={"Actuators": [model]})
    assert [(i.level, i.sheet, i.column) for i in out["configuration"]] == [(WARN, "OptionRules", "when")]
    rules = CONFIGURATION["OptionRules"] + [{"rule": "R3", "when": "supply=option", "option": "EXP", "source": "MA-KR-2025 p.4"}]
    assert not issues(sizing={"Actuators": [model]}, configuration={"OptionRules": rules})["configuration"]


def test_broken_workbook_is_skipped_not_reported_as_broken_references() -> None:
    """읽기 오류가 있는 원본은 점검하지 않고, 그 원본을 가리키는 참조도 건너뛴다."""
    books = master()
    books["sizing"].issues.append(Issue(ERROR, "Actuators", 1, "mystery", "정의에 없는 열"))
    assert check(books) == {"configuration": [], "prices": []}          # 출처 id · 크기 · 기어 참조를 끊긴 것으로 보지 않는다
    books = master(sizing={"Conflicts": [{"sheet": "Options", "row_key": "PCU", "column": "available_for"},
                                         {"sheet": "PowerSupplies", "row_key": "MA|380|3|60", "column": "availability"}]})
    books["configuration"].issues.append(Issue(ERROR, "Options", 1, "mystery", "정의에 없는 열"))
    out = check(books)
    assert [(i.sheet, i.column, i.message) for i in out["sizing"]] == [("Conflicts", "sheet", "시트 'PowerSupplies'이 없다")]


def test_blanks_are_counted_by_provider() -> None:
    groups = {g.provider: g for g in blanks(master().values())}
    tech = {(c.sheet, c.column): c.count for c in groups["NOAH 기술"].cells}
    assert tech[("Actuators", "hw_side_diameter_mm")] == 1 and tech[("Actuators", "ambient_min_c")] == 1
    assert ("Actuators", "weight_kg") not in tech and ("Options", "condition") not in tech   # 찬 칸 · 설명 열은 세지 않는다
    sambo = {(c.sheet, c.column) for c in groups["삼보"].cells}
    assert ("Gearboxes", "max_input_rpm") in sambo
    assert ("Gearboxes", "max_thrust_kn") not in sambo and ("Gearboxes", "stem_max_mm") not in sambo   # N/A · 웜에 없는 열


def test_kind_only_blank_is_not_counted() -> None:
    """웜에 없는 열(applies_to bevel)은 N/A가 아니라 빈 칸이어도 세지 않는다."""
    worm = {**SIZING["Gearboxes"][0], "max_thrust_kn": None, "stem_max_mm": None}
    groups = {g.provider: g for g in blanks(master(sizing={"Gearboxes": [worm]}).values())}
    sambo = {(c.sheet, c.column) for c in groups["삼보"].cells}
    assert ("Gearboxes", "max_thrust_kn") not in sambo and ("Gearboxes", "stem_max_mm") not in sambo


def _copy_master(tmp_path: Path) -> Path:
    target = tmp_path / "master"
    target.mkdir()
    for book in schema.WORKBOOKS:
        shutil.copy(ROOT / "master" / book.filename, target / book.filename)
    return target


def _ma99(target: Path) -> None:
    """끊긴 참조 하나: 모델에 없는 크기의 토크 행."""
    path = target / "sizing.xlsx"
    rows = read_workbook(path, schema.SIZING).table(schema.ACTUATOR_SPEEDS.name).rows
    write_rows(path, schema.ACTUATOR_SPEEDS, rows + [{"size": "MA99", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60",
                                                      "rpm": 19.0, "source": "REVG-2024"}])


def test_real_master_is_consistent() -> None:
    """지금 원본: 끊긴 참조 없음. 경고는 아는 것뿐이다 (F20 플랜지, MS 가격, 가격 없는 기어 14종)."""
    books = {b.name: read_workbook(ROOT / "master" / b.filename, b) for b in schema.WORKBOOKS}
    assert not [e for lw in books.values() for e in lw.errors]
    out = check(books)
    assert not [i for v in out.values() for i in v if i.level == ERROR]
    text = " / ".join(i.message for v in out.values() for i in v)
    assert "'F20'" in text and "'MS01'이 Actuators.size에 없다" in text and "GearboxPrices 행이 없는 기어 14개" in text
    providers = {g.provider for g in blanks(books.values())}
    assert providers == {"NOAH 기술", "NOAH 영업", "삼보"}


def test_price_read_error_keeps_sizing_checks_and_accept_is_all_or_nothing(tmp_path: Path) -> None:
    """가격 파일에 읽기 오류가 있어도 사이징 원본 점검은 한다(끊긴 참조는 그대로 ✗). [불러오기]는 셋 다 아니면 하나도 적지 않는다."""
    from openpyxl import load_workbook
    target = _copy_master(tmp_path)
    _ma99(target)
    wb = load_workbook(target / "prices.xlsx")
    ws = wb["GearboxPrices"]
    ws.cell(row=1, column=ws.max_column + 1, value="helper")       # 정의에 없는 열 → 가격 파일 읽기 오류
    wb.save(target / "prices.xlsx")
    s = SizingSession(master_dir=target)
    siz = next(w for w in s.master_status() if w["workbook"] == "sizing.xlsx")
    assert siz["state"] == "✗" and any("MA99" in e for e in siz["errors"])
    with pytest.raises(ValueError, match="오류"):
        s.accept_master()
    assert all(w["accepted_at"] is None for w in SizingSession(master_dir=target).master_status())


def test_broken_reference_blocks_accept(tmp_path: Path) -> None:
    """원본에 끊긴 참조가 생기면 0단계가 ✗가 되고 [불러오기]가 막힌다. 계산도 하지 않는다."""
    target = _copy_master(tmp_path)
    _ma99(target)
    s = SizingSession(master_dir=target)
    siz = next(w for w in s.master_status() if w["workbook"] == "sizing.xlsx")
    assert siz["state"] == "✗" and any("MA99" in e for e in siz["errors"])
    assert s.catalog is None
    with pytest.raises(ValueError, match="오류"):
        s.accept_master()
