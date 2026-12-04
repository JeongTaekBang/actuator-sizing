"""원본 무결성 점검 (sizing/master/checks.py) — 스키마 선언에서 끌어낸 참조 · 덮기 · 상속(Overrides) · 출처 · 값 규칙 · 빈 칸."""

import shutil
from pathlib import Path

import pytest

from sizing.master import schema
from sizing.master.checks import ERROR, WARN, blanks, check
from sizing.master.reader import FIRST_DATA_ROW, Issue, LoadedWorkbook, Table, read_workbook
from sizing.master.writer import write_rows
from sizing.service import SizingSession
from tests.conftest import EXAMPLE_MASTER

ROOT = Path(__file__).resolve().parents[1]


def loaded(book: schema.Workbook, data: dict[str, list[dict]]) -> LoadedWorkbook:
    """메모리 원본: 주지 않은 시트는 빈 표다. 행 번호는 엑셀처럼 3행부터."""
    tables = {}
    for sheet in book.sheets:
        rows = [{c: r.get(c) for c in sheet.keys} for r in data.get(sheet.name, [])]
        tables[sheet.name] = Table(sheet, rows, list(range(FIRST_DATA_ROW, FIRST_DATA_ROW + len(rows))))
    return LoadedWorkbook(book, Path(book.filename), tables, [])


SIZING = {
    "ActuatorRanges": [{"range": "MA", "turn_type": "Multi-turn", "phases": ("3",), "frequencies": ("60",),
                        "volts_std": ("380",), "source": "MA 카탈로그 2025 p.4"}],
    "ActuatorSizes": [{"size": "MA01", "range": "MA", "weight_kg": 30.0, "source": "MA 카탈로그 2025 p.4"}],
    "Actuators": [{"size": "MA01", "flange": "F10", "thrust_max_kn": 30.0, "source": "MA 카탈로그 2025 p.9"}],
    "ActuatorSpeeds": [
        {"size": "MA01", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 75.0, "rated_torque_nm": 46.0,
         "source": "Rev G"},
        {"size": "MA01", "phase": "3", "motor_kw": 0.4, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 150.0, "rated_torque_nm": 92.0,
         "source": "Rev G"}],
    "GearboxRanges": [{"series": "SBWG", "maker": "삼보", "gear_type": "worm", "source": "삼보 카탈로그 2020 p.194"}],
    "WormGearboxes": [{"gearbox": "SBWG-0M", "series": "SBWG", "ratio": 36.0, "mech_advantage": 13.4, "max_input_torque_nm": 58.2,
                       "max_output_torque_nm": 780.0, "turns_to_close": 9.0, "output_flanges": ("F10",),
                       "source": "삼보 카탈로그 2020 p.194"}],
    "Flanges": [{"standard": "ISO5210", "flange": "F10", "source": "ISG p.88"}],
}
CONFIGURATION = {
    "Options": [{"option": "PCU", "available_for": ("MA",), "source": "MA 카탈로그 2025 p.6"},
                {"option": "EXP", "available_for": ("MA01",), "source": "MA 카탈로그 2025 p.6"}],
    "OptionRules": [{"rule": "R1", "when": "duty=Modulating", "option": "PCU", "source": "MA 카탈로그 2025 p.6"}],
    "Exclusions": [],
}
PRICES = {
    "ActuatorPrices": [{"size": "MA01", "motor_kw": 0.2, "price_krw": 1822000, "source": "가격표"},
                       {"size": "MA01", "motor_kw": 0.4, "price_krw": 1883000, "source": "가격표"}],
    "GearboxPrices": [{"gearbox": "SBWG-0M", "cost_krw": 100000, "markup": 1.2, "source": "가격표"}],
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
    ("sizing", "ActuatorSpeeds", {"size": "MA99"}, ("ActuatorSpeeds", "size")),        # 자식 → 부모 (part)
    ("sizing", "ActuatorSizes", {"range": "MX"}, ("ActuatorSizes", "range")),
    ("sizing", "Actuators", {"size": "MA99"}, ("Actuators", "size")),
    ("sizing", "WormGearboxes", {"series": "SBXX"}, ("WormGearboxes", "series")),
    ("configuration", "OptionRules", {"option": "PCV"}, ("OptionRules", "option")),     # 짝 (assoc)
])
def test_broken_reference_inside_a_workbook_is_error(book, sheet, change, where) -> None:
    base = {"sizing": SIZING, "configuration": CONFIGURATION}[book]
    out = issues(**{book: {sheet: [{**base[sheet][0], **change}] + base[sheet][1:]}})
    errs = [i for i in out[book] if i.level == ERROR]
    assert [(i.sheet, i.column) for i in errs] == [where] and errs[0].row == FIRST_DATA_ROW


def test_exclusions_must_name_real_options() -> None:
    out = issues(configuration={"Exclusions": [{"rule": "X1", "option": "EXP", "excludes": "PCV", "source": "카탈로그"}]})
    assert [(i.level, i.sheet, i.column) for i in out["configuration"]] == [(ERROR, "Exclusions", "excludes")]


def test_references_to_another_workbook_are_warnings() -> None:
    """Product options · 가격이 사이징 원본을 가리키는 관계는 막지 않고 알린다 — 같은 값은 한 줄로 묶는다."""
    out = issues(configuration={"Options": [{**CONFIGURATION["Options"][0], "available_for": ("MX",)}]})
    assert [(i.level, i.sheet, i.column) for i in out["configuration"]] == [(WARN, "Options", "available_for")]
    assert "'MX'이 ActuatorRanges.range · ActuatorSizes.size에 없다" in out["configuration"][0].message


def test_price_references_are_warnings_not_errors() -> None:
    """가격이 값보다 먼저 들어올 수 있다 — 막지 않고 알린다. 가격 없는 기어 · 속도도 알린다."""
    out = issues(prices={"ActuatorPrices": PRICES["ActuatorPrices"][:1] + [
        {"size": "MS01", "motor_kw": 0.4, "price_krw": 1500000, "source": "가격표"}],
        "GearboxPrices": [{"gearbox": "SBWG-0M ", "cost_krw": 1, "markup": 1.2, "source": "가격표"}]})["prices"]
    assert {i.level for i in out} == {WARN}
    text = " / ".join(i.message for i in out)
    assert "'MS01'이 ActuatorSizes.size에 없다 — 1행: MS01|0.4" in text and "'SBWG-0M '" in text
    assert "ActuatorPrices 행이 없는 액추에이터 1개: MA01 0.4 kW" in text and "GearboxPrices 행이 없는 웜기어 1개: SBWG-0M" in text


def test_price_row_must_match_a_speed_row() -> None:
    """크기는 있는데 그 kW의 속도 행이 없는 가격 — 행 참조(RowRef)로 알린다."""
    out = issues(prices={"ActuatorPrices": PRICES["ActuatorPrices"] + [
        {"size": "MA01", "motor_kw": 0.75, "price_krw": 1999000, "source": "가격표"}]})["prices"]
    assert [(i.level, i.column, i.message) for i in out] == [(WARN, "motor_kw", "MA01 0.75 행이 ActuatorSpeeds에 없다")]


def test_value_rules_are_warnings() -> None:
    bad_speed = {**SIZING["ActuatorSpeeds"][1], "max_torque_nm": 70.0, "rated_torque_nm": 80.0}       # 0.4 kW < 0.2 kW, 정격 > 최대
    bad_worm = {**SIZING["WormGearboxes"][0], "turns_to_close": 12.0, "max_input_torque_nm": 70.0}     # 36 ÷ 4 = 9, 70 × 13.4 ≠ 780
    bevel = {"gearbox": "SB-V1M", "series": "SB-V", "ratio": 3.5, "mech_advantage": 3.6, "max_input_torque_nm": 272.2,
             "max_output_torque_nm": 980.0, "bore_max_mm": 45.0, "stem_max_mm": 40.0, "source": "삼보 카탈로그 2020"}
    out = issues(sizing={"ActuatorSpeeds": [SIZING["ActuatorSpeeds"][0], bad_speed], "WormGearboxes": [bad_worm],
                         "GearboxRanges": SIZING["GearboxRanges"] + [{"series": "SB-V", "gear_type": "bevel", "source": "삼보"}],
                         "BevelGearboxes": [bevel]},
                 prices={"ActuatorPrices": [PRICES["ActuatorPrices"][0], {**PRICES["ActuatorPrices"][1], "price_krw": 1500000}],
                         "GearboxPrices": [{**PRICES["GearboxPrices"][0], "markup": 0.9},
                                           {"gearbox": "SB-V1M", "cost_krw": 1, "markup": 1.2, "source": "가격표"}]})
    found = out["sizing"] + out["prices"]
    assert all(i.level == WARN for i in found) and not out["configuration"]
    assert sorted((i.sheet, i.column) for i in found) == sorted([
        ("ActuatorSpeeds", "rated_torque_nm"), ("ActuatorSpeeds", "max_torque_nm"),
        ("WormGearboxes", "turns_to_close"), ("WormGearboxes", "max_input_torque_nm"),
        ("BevelGearboxes", "mech_advantage"), ("BevelGearboxes", "stem_max_mm"),
        ("ActuatorPrices", "price_krw"), ("GearboxPrices", "markup")])


def _override(**values) -> dict:
    return {"sheet": "ActuatorSizes", "row_key": "MA01", "column": "ip", "value": "IP67", "source": "회신", **values}


def test_overrides_are_checked() -> None:
    """Overrides는 자식 시트가 물려받는 열만, 있는 행만, 값을 적어 덮는다 — 어기면 오류. 부모와 같은 값이면 경고."""
    assert not issues(sizing={"Overrides": [_override()]})["sizing"]
    bad = [_override(sheet="ActuatorRanges", row_key="MA"),           # 부모가 없는 시트
           _override(sheet="Mystery"),                                  # 없는 시트
           _override(column="range"),                                   # 물려받는 열이 아니다 (자기 열)
           _override(row_key="MA09"),                                   # 없는 행
           _override(column="weight_kg", value=None),                   # 값이 비었다 … 그리고 크기 층의 자기 열
           _override(sheet="Actuators", row_key="MA01|F10", column="duty_rating", value=None)]   # 값이 비었다
    out = issues(sizing={"Overrides": bad})["sizing"]
    assert [(i.level, i.column) for i in out] == [(ERROR, "sheet"), (ERROR, "sheet"), (ERROR, "column"), (ERROR, "row_key"),
                                                    (ERROR, "column"), (ERROR, "value")]
    same = issues(sizing={"Overrides": [_override(column="phases", value=("3",))]})["sizing"]
    assert [(i.level, i.column) for i in same] == [(WARN, "value")] and "부모 값과 같다" in same[0].message


def test_override_of_an_override_compares_with_the_nearest_parent() -> None:
    """모델 행 Overrides는 크기 행 Overrides를 거친 값과 비교한다(부모와 같으면 경고)."""
    both = [_override(), _override(sheet="Actuators", row_key="MA01|F10", value="IP67")]
    out = issues(sizing={"Overrides": both})["sizing"]
    assert [(i.level, i.row) for i in out] == [(WARN, FIRST_DATA_ROW + 1)]


def test_rows_with_values_need_a_source() -> None:
    out = issues(sizing={"Actuators": [{**SIZING["Actuators"][0], "source": None}]})["sizing"]
    assert [(i.level, i.sheet, i.column) for i in out] == [(WARN, "Actuators", "source")]


def test_optional_volts_need_an_option_rule() -> None:
    """옵션 전압이 있는 계열이 있는데 붙일 옵션 규칙(supply=option)이 없으면 Product options 기본값에서 빠진다 — 알린다."""
    rng = {**SIZING["ActuatorRanges"][0], "volts_option": ("600",)}
    out = issues(sizing={"ActuatorRanges": [rng]})
    assert [(i.level, i.sheet, i.column) for i in out["configuration"]] == [(WARN, "OptionRules", "when")]
    rules = CONFIGURATION["OptionRules"] + [{"rule": "R3", "when": "supply=option", "option": "EXP", "source": "카탈로그"}]
    assert not issues(sizing={"ActuatorRanges": [rng]}, configuration={"OptionRules": rules})["configuration"]


def test_broken_workbook_is_skipped_not_reported_as_broken_references() -> None:
    """읽기 오류가 있는 원본은 점검하지 않고, 그 원본을 가리키는 참조도 건너뛴다."""
    books = master()
    books["sizing"].issues.append(Issue(ERROR, "Actuators", 1, "mystery", "정의에 없는 열"))
    assert check(books) == {"configuration": [], "prices": []}


def test_blanks_are_counted_by_provider_once_at_the_level_that_owns_them() -> None:
    groups = {g.provider: g for g in blanks(master().values())}
    tech = {(c.sheet, c.column): c.count for c in groups["NOAH 기술"].cells}
    assert tech[("ActuatorRanges", "ip")] == 1                       # 계열 값은 계열에서 한 번 — 크기마다 세지 않는다
    assert not [k for k in tech if k[0] == "ActuatorSizes" and k[1] in ("ip", "phases")]
    assert ("ActuatorSizes", "weight_kg") not in tech and ("Options", "condition") not in tech   # 찬 칸 · 설명 열은 세지 않는다
    sambo = {(c.sheet, c.column) for c in groups["삼보"].cells}
    assert ("WormGearboxes", "max_input_rpm") in sambo and ("GearboxRanges", "ip") in sambo


def _copy_master(tmp_path: Path) -> Path:
    target = tmp_path / "master"
    target.mkdir()
    for book in schema.WORKBOOKS:
        shutil.copy(EXAMPLE_MASTER / book.filename, target / book.filename)
    return target


def _ma99(target: Path) -> None:
    """끊긴 참조 하나: 크기 행이 없는 토크 행."""
    path = target / "sizing.xlsx"
    rows = read_workbook(path, schema.SIZING).table(schema.ACTUATOR_SPEEDS.name).rows
    write_rows(path, schema.ACTUATOR_SPEEDS, rows + [{"size": "MA99", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60",
                                                      "rpm": 19.0, "source": "Rev G"}])


def test_example_master_is_consistent() -> None:
    """시험 원본(검증한 예제): 끊긴 참조 없음. 경고는 아는 것 하나 — 플랜지 표에 없는 F20(삼보 출력 플랜지)."""
    books = {b.name: read_workbook(EXAMPLE_MASTER / b.filename, b) for b in schema.WORKBOOKS}
    assert not [e for lw in books.values() for e in lw.errors]
    out = [i for v in check(books).values() for i in v]
    assert [(i.level, i.sheet, i.column) for i in out] == [(WARN, "BevelGearboxes", "output_flanges")] and "'F20'" in out[0].message


def test_working_master_follows_the_schema() -> None:
    """사람이 채우는 master/도 정의대로 읽힌다(열 키 · 형 · 허용값). 값이 무엇인지는 보지 않는다."""
    for b in schema.WORKBOOKS:
        assert not read_workbook(ROOT / "master" / b.filename, b).errors, b.filename


def test_price_read_error_keeps_sizing_checks(tmp_path: Path) -> None:
    """가격 파일에 읽기 오류가 있어도 사이징 원본 점검은 한다(끊긴 참조는 그대로 ✗). 오류가 하나라도 있으면 [Match]가 막힌다."""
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
    assert [w["state"] for w in s.master_status()] == ["✗", "✓", "✗"] and not s.data_ready and s.data_state == "✗"


def test_broken_reference_blocks_match_until_fixed_and_reloaded(tmp_path: Path) -> None:
    """원본에 끊긴 참조가 생기면 ✗가 되고 [Match]가 막힌다. 고치고 다시 읽으면 풀린다."""
    target = _copy_master(tmp_path)
    _ma99(target)
    s = SizingSession(master_dir=target)
    siz = next(w for w in s.master_status() if w["workbook"] == "sizing.xlsx")
    assert siz["state"] == "✗" and any("MA99" in e for e in siz["errors"])
    assert s.catalog is None and "Data Admin" in s.match_blocked()
    shutil.copy(EXAMPLE_MASTER / "sizing.xlsx", target / "sizing.xlsx")
    s.reload_master()
    assert s.data_ready and s.match_blocked() is None


def test_a_file_that_cannot_be_opened_is_one_error_line(tmp_path: Path) -> None:
    """엑셀이 저장하는 중이거나 깨진 파일 — traceback이 아니라 그 원본의 오류 한 줄이 된다."""
    target = _copy_master(tmp_path)
    (target / "prices.xlsx").write_bytes(b"not a workbook")
    s = SizingSession(master_dir=target)
    prices = next(w for w in s.master_status() if w["workbook"] == "prices.xlsx")
    assert prices["state"] == "✗" and len(prices["errors"]) == 1 and "열 수 없다" in prices["errors"][0]
    assert s.catalog is not None and s.prices is None and not s.data_ready
