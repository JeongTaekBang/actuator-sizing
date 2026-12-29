"""원본 무결성 점검 (sizing/master/checks.py) — 스키마에 선언한 관계 · 가격 행 · 기어 종류 · 값 규칙 · 빈 칸."""

import shutil
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.domain.values import NA
from sizing.master import schema
from sizing.master.checks import ERROR, WARN, blanks, check
from sizing.master.reader import FIRST_DATA_ROW, Issue, LoadedWorkbook, Table, read_workbook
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
    "ActuatorRanges": [{"range": "MA", "turn_type": "Multi-turn", "phases": ("3",), "frequencies": ("60",), "volts_std": ("380",)}],
    "ActuatorSizes": [{"size": "MA01", "range": "MA", "weight_kg": 30.0}],
    "Actuators": [{"size": "MA01", "flange": "F10", "thrust_max_kn": 30.0}],
    "ActuatorSpeeds": [
        {"size": "MA01", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 75.0, "rated_torque_nm": 46.0},
        {"size": "MA01", "phase": "3", "motor_kw": 0.4, "frequency_hz": "60", "rpm": 19.0, "max_torque_nm": 150.0, "rated_torque_nm": 92.0}],
    "GearboxRanges": [{"series": "SBWG", "maker": "삼보", "gear_type": "worm"}],
    "Gearboxes": [{"gearbox": "SBWG-0M", "series": "SBWG", "ratio": 36.0, "mech_advantage": 13.4, "max_input_torque_nm": 58.2,
                   "max_output_torque_nm": 780.0, "max_thrust_kn": NA, "stem_max_mm": NA,
                   "output_flanges": ("F10",)}],
    "Flanges": [{"standard": "ISO5210", "flange": "F10"}],
    "Options": [{"option": "PCU", "available_for": ("MA",), "added_when": "duty=Modulating"},
                {"option": "EXP", "available_for": ("MA01",), "added_when": NA}],
}
PRICES = {
    "ActuatorPrices": [{"size": "MA01", "motor_kw": 0.2, "price_krw": 1822000},
                       {"size": "MA01", "motor_kw": 0.4, "price_krw": 1883000}],
    "OptionPrices": [{"option": "PCU", "applies_to": "*", "price_krw": 200000}, {"option": "EXP", "applies_to": "MA01", "price_krw": 1}],
    "GearboxPrices": [{"gearbox": "SBWG-0M", "cost_krw": 100000, "markup": 1.2}],
    "Customers": [{"customer": "*", "multiplier": 1.25}],
}


def master(sizing: dict | None = None, prices: dict | None = None) -> dict[str, LoadedWorkbook]:
    return {"sizing": loaded(schema.SIZING, {**SIZING, **(sizing or {})}),
            "prices": loaded(schema.PRICES, {**PRICES, **(prices or {})})}


def issues(**changes: dict) -> dict[str, list]:
    return check(master(**changes))


def test_clean_master_has_no_issues() -> None:
    assert issues() == {"sizing": [], "prices": []}


@pytest.mark.parametrize("sheet, change, where", [
    ("ActuatorSpeeds", {"size": "MA99"}, ("ActuatorSpeeds", "size")),
    ("ActuatorSizes", {"range": "MX"}, ("ActuatorSizes", "range")),
    ("Actuators", {"size": "MA99"}, ("Actuators", "size")),
    ("Gearboxes", {"series": "SBXX"}, ("Gearboxes", "series")),
])
def test_a_child_row_without_its_parent_row_is_an_error(sheet, change, where) -> None:
    """자식 → 부모(크기 → 계열, 모델 · 토크표 → 크기, 기어 → 기어 계열) 관계가 끊기면 오류다 — [Match]를 막는다."""
    out = issues(sizing={sheet: [{**SIZING[sheet][0], **change}] + SIZING[sheet][1:]})
    errs = [i for i in out["sizing"] if i.level == ERROR]
    assert [(i.sheet, i.column) for i in errs] == [where] and errs[0].row == FIRST_DATA_ROW


@pytest.mark.parametrize("sheet, column, blank", [("ActuatorSizes", "range", None), ("Gearboxes", "series", None),
                                                 ("Gearboxes", "series", NA)])
def test_a_child_row_whose_parent_cell_is_blank_is_an_error(sheet, column, blank) -> None:
    """부모를 가리키는 칸이 빈 자식 행(계열이 빈 크기 · 기어 계열이 빈 기어)은 말없이 후보에서 빠진다 — 오류로 막는다."""
    out = issues(sizing={sheet: [{**SIZING[sheet][0], column: blank}] + SIZING[sheet][1:]})
    errs = [i for i in out["sizing"] if i.level == ERROR]
    assert [(i.sheet, i.row, i.column) for i in errs] == [(sheet, FIRST_DATA_ROW, column)]
    assert "값이 빈 칸 — 이 행은 후보에서 제외" in errs[0].message


@pytest.mark.parametrize("sheet, column, value", [
    ("ActuatorSpeeds", "rpm", 0.0), ("ActuatorSpeeds", "max_torque_nm", -75.0), ("ActuatorSpeeds", "motor_kw", 0.0),
    ("Gearboxes", "ratio", 0.0), ("Gearboxes", "mech_advantage", -1.0), ("Gearboxes", "max_output_torque_nm", 0.0),
    ("ActuatorRanges", "stall_factor", 0.0), ("ActuatorRanges", "max_starts_per_hour", 0.0), ("ActuatorRanges", "max_turns", -1.0),
    ("ActuatorSizes", "weight_kg", 0.0), ("ActuatorSizes", "hw_side_ratio", 0.0),
    ("Actuators", "thrust_max_kn", 0.0), ("Actuators", "key_bore_max_mm", -5.0), ("Actuators", "thrust_stem_max_mm", 0.0),
    ("Gearboxes", "bore_max_mm", 0.0), ("Gearboxes", "bore_extended_max_mm", 0.0), ("Gearboxes", "max_thrust_kn", 0.0), ("Gearboxes", "weight_kg", -1.0),
    ("Flanges", "max_torque_nm", 0.0), ("Flanges", "pcd_mm", 0.0),
])
def test_a_value_that_must_be_positive_is_an_error_when_it_is_not(sheet, column, value) -> None:
    """rpm · kW · 토크 · 기어 비 · MA는 0보다 커야 한다 — 0이면 작동시간 나눗셈이 깨지거나 그 행이 틀린 판정을 낸다.
    한도 · 치수 · 무게도 그렇다: 0인 한도는 무엇이든 떨어뜨리고, 0인 무게는 결과물에 실제 값으로 실린다.
    어느 열이 그런지는 열 정의(schema의 above)에 있다. 없는 값은 N/A, 모르는 값은 빈 칸이다(둘은 오류가 아니다)."""
    out = issues(sizing={sheet: [{**SIZING[sheet][0], column: value}] + SIZING[sheet][1:]})
    errs = [i for i in out["sizing"] + out["prices"] if i.level == ERROR]
    assert [(i.sheet, i.row, i.column) for i in errs] == [(sheet, FIRST_DATA_ROW, column)] and "0보다 커야 함" in errs[0].message
    for fine in () if column in schema.SIZING.sheet(sheet).key else (None, NA):          # 키 열이 빈 것은 읽을 때 오류다
        quiet = issues(sizing={sheet: [{**SIZING[sheet][0], column: fine}] + SIZING[sheet][1:]})
        assert not [i for i in quiet["sizing"] if i.level == ERROR and i.column == column]


def test_every_measured_number_column_has_a_lower_limit() -> None:
    """원본의 숫자 열은 범위를 정의에 적는다 — 새 숫자 열을 더하면서 범위를 빠뜨리지 않는다.
    범위가 없는 것은 음수가 실제 값인 주위온도와, 0 이하 · 1 미만을 경고로만 알리는 가격 · 마진뿐이다(_values)."""
    free = {(s.name, c.key) for b in schema.WORKBOOKS for s in b.sheets for c in s.columns
            if c.dtype == "number" and c.above is None and c.at_least is None}
    assert free == {("ActuatorRanges", "ambient_min_c"), ("ActuatorRanges", "ambient_max_c"), ("ActuatorPrices", "price_krw"),
                    ("OptionPrices", "price_krw"), ("GearboxPrices", "cost_krw"), ("GearboxPrices", "markup")}


def _errors(sheet: str, **values) -> list[tuple[str, str]]:
    out = issues(sizing={sheet: [{**SIZING[sheet][0], **values}] + SIZING[sheet][1:]})["sizing"]
    return [(i.column, i.message) for i in out if i.level == ERROR]


def test_a_minimum_is_at_least_zero_and_not_above_its_maximum() -> None:
    """스템 · 보어 최소의 0은 실제 값이다(아래 한도 없음) — 0 미만만 오류. 한 행의 최소가 최대보다 크면 오류다:
    그 베이스에는 어떤 스템도 맞지 않는다. 한쪽이 빈 칸 · N/A면 비교하지 않는다. 주위온도는 음수가 실제 값이고 순서만 본다."""
    assert _errors("Actuators", thrust_stem_min_mm=0.0, thrust_stem_max_mm=40.0, key_bore_min_mm=0.0, key_bore_max_mm=30.0) == []
    assert _errors("Actuators", key_bore_min_mm=-1.0) == [("key_bore_min_mm", "MA01|F10: -1 — 0 이상이어야 함")]
    assert _errors("Actuators", key_bore_min_mm=35.0, key_bore_max_mm=30.0) == [
        ("key_bore_min_mm", "MA01|F10: key_bore_min_mm 35 > key_bore_max_mm 30 — 최소가 최대보다 큼")]
    assert [c for c, _ in _errors("Actuators", thrust_stem_min_mm=41.0, thrust_stem_max_mm=40.0)] == ["thrust_stem_min_mm"]
    assert _errors("Actuators", thrust_stem_min_mm=40.0, thrust_stem_max_mm=40.0) == []            # 같으면 된다
    assert _errors("Actuators", key_bore_min_mm=35.0, key_bore_max_mm=NA) == _errors("Actuators", key_bore_min_mm=35.0) == []
    assert _errors("ActuatorRanges", ambient_min_c=-20.0, ambient_max_c=60.0) == []
    assert _errors("ActuatorRanges", ambient_min_c=60.0, ambient_max_c=-20.0) == [
        ("ambient_min_c", "MA: ambient_min_c 60 > ambient_max_c -20 — 최소가 최대보다 큼")]


@pytest.mark.parametrize("kind, said", [("Part-turn", "회전 형식이 Part-turn"), ("Linear", "회전 형식이 Linear"),
                                        (None, "회전 형식 빈 칸"), (NA, "회전 형식이 N/A")])
def test_a_range_that_is_not_multi_turn_is_a_warning(kind, said) -> None:
    """엔진은 Multi-turn 계열만 후보로 쓴다(Matcher._models) — 그 밖의 형식 · 빈 칸인 계열이 말없이 빠지지 않게 경고한다."""
    out = issues(sizing={"ActuatorRanges": [{**SIZING["ActuatorRanges"][0], "turn_type": kind}]})["sizing"]
    assert [(i.level, i.sheet, i.row, i.column) for i in out] == [(WARN, "ActuatorRanges", FIRST_DATA_ROW, "turn_type")]
    assert out[0].message == f"MA: {said} — 이 계열의 액추에이터는 후보에서 제외 (Multi-turn만 지원)"


def test_supply_lists_hold_numbers_and_allowed_values() -> None:
    """전압을 쉼표로 나눠 적으면('380,440') 한 항목이 되어 숫자로 읽히지 않는다 — 오류. 상 · 주파수 항목도 허용값만."""
    rng = {**SIZING["ActuatorRanges"][0], "volts_std": ("380,440",), "volts_option": ("600", "고전압"), "phases": ("3상",),
           "frequencies": ("50", "60")}
    options = SIZING["Options"] + [{"option": "HV600", "available_for": ("MA",), "added_when": "supply=option"}]
    out = issues(sizing={"ActuatorRanges": [rng], "Options": options},
                 prices={"OptionPrices": PRICES["OptionPrices"] + [{"option": "HV600", "applies_to": "*", "price_krw": 1}]})["sizing"]
    assert [(i.level, i.column) for i in out] == [(ERROR, "phases"), (ERROR, "volts_std"), (ERROR, "volts_option")]
    assert "MA: 허용값 아님: 3상 (허용: 3, 1 — '|'로 구분)" in out[0].message
    assert "MA: 0보다 큰 숫자가 아닌 항목: 380,440 — '|'로 구분해 입력 (예: 380|440)" in out[1].message
    assert "고전압" in out[2].message and "600" not in out[2].message.split("—")[0]
    zero = issues(sizing={"ActuatorRanges": [{**SIZING["ActuatorRanges"][0], "volts_std": ("0", "380"), "phases": ("3", "DC")}]})["sizing"]
    assert [(i.column, i.message.split(" — ")[0]) for i in zero] == [                      # 0 V는 전압이 아니다 · DC는 요구할 수 없는 상이다
        ("phases", "MA: 허용값 아님: DC (허용: 3, 1"), ("volts_std", "MA: 0보다 큰 숫자가 아닌 항목: 0")]


def test_option_price_rows_and_customer_multipliers() -> None:
    """가격 행이 없는 옵션 · 기본 배수(*) 행이 없는 고객 표는 알린다(단가가 미확인이 된다). 0 이하의 배수는 오류다."""
    out = issues(prices={"OptionPrices": PRICES["OptionPrices"][:1], "Customers": [{"customer": "A사", "multiplier": 1.3}]})["prices"]
    assert [(i.level, i.sheet) for i in out] == [(WARN, "OptionPrices"), (WARN, "Customers")]
    assert "OptionPrices 행이 없는 옵션 1개: EXP" in out[0].message and "기본 배수(*) 행 없음" in out[1].message
    out = issues(prices={"Customers": [{"customer": "*", "multiplier": 0.0}]})["prices"]
    assert [(i.level, i.sheet, i.column) for i in out] == [(ERROR, "Customers", "multiplier")]


def test_lookups_are_warnings() -> None:
    """기준표(플랜지)와 옵션이 가리키는 계열 · 크기는 막지 않고 알린다 — 같은 값은 한 줄로 묶는다."""
    out = issues(sizing={"Options": [{**SIZING["Options"][0], "available_for": ("MX",)}, SIZING["Options"][1]],
                         "Actuators": [{**SIZING["Actuators"][0], "flange": "F99"}]})["sizing"]
    assert sorted((i.level, i.sheet, i.column) for i in out) == [(WARN, "Actuators", "flange"), (WARN, "Options", "available_for")]
    assert any("'MX': ActuatorRanges.range · ActuatorSizes.size에 없음" in i.message for i in out)


def test_a_size_without_a_model_row_is_reported() -> None:
    """크기 행 · 토크표는 있는데 모델 행(크기 + 출력 플랜지)이 없으면 그 크기는 조용히 후보에서 빠진다 — 알린다."""
    sizes = SIZING["ActuatorSizes"] + [{"size": "MA04", "range": "MA"}, {"size": "MA05", "range": "MA"}]
    out = issues(sizing={"ActuatorSizes": sizes})["sizing"]
    assert [(i.level, i.sheet, i.row) for i in out] == [(WARN, "Actuators", None)]
    assert "없는 크기 2개: MA04, MA05 — 후보에서 제외" in out[0].message


def test_price_references_are_warnings_not_errors() -> None:
    """가격이 값보다 먼저 들어올 수 있다 — 막지 않고 알린다. 가격 없는 기어 · 속도도 알린다."""
    out = issues(prices={"ActuatorPrices": PRICES["ActuatorPrices"][:1] + [{"size": "MS01", "motor_kw": 0.4, "price_krw": 1500000}],
                         "GearboxPrices": [{"gearbox": "SBWG-0M ", "cost_krw": 1, "markup": 1.2}]})["prices"]
    assert {i.level for i in out} == {WARN}
    text = " / ".join(i.message for i in out)
    assert "'MS01': ActuatorSizes.size에 없음 — 1행: MS01|0.4" in text and "'SBWG-0M '" in text
    assert "ActuatorPrices 행이 없는 액추에이터 1개: MA01 0.4 kW" in text and "GearboxPrices 행이 없는 기어박스 1개: SBWG-0M" in text


def test_price_row_must_match_a_speed_row() -> None:
    """크기는 있는데 그 kW의 속도 행이 없는 가격 행을 알린다."""
    out = issues(prices={"ActuatorPrices": PRICES["ActuatorPrices"] + [{"size": "MA01", "motor_kw": 0.75, "price_krw": 1999000}]})["prices"]
    assert [(i.level, i.column, i.message) for i in out] == [(WARN, "motor_kw", "MA01 0.75 행이 ActuatorSpeeds에 없음")]


def test_value_rules_are_warnings() -> None:
    bad_speed = {**SIZING["ActuatorSpeeds"][1], "max_torque_nm": 70.0, "rated_torque_nm": 80.0}       # 0.4 kW < 0.2 kW, 정격 > 최대
    bad_worm = {**SIZING["Gearboxes"][0], "max_input_torque_nm": 70.0,                                 # 70 × 13.4 ≠ 780
                "bore_max_mm": 28.0, "bore_extended_max_mm": 38.0}                                      # 연장형 부시 > 일반 부시
    bevel = {"gearbox": "SB-V1M", "series": "SB-V", "ratio": 3.5, "mech_advantage": 3.6, "max_input_torque_nm": 272.2,
             "max_output_torque_nm": 980.0, "bore_max_mm": 45.0, "bore_extended_max_mm": NA, "stem_max_mm": 40.0}
    out = issues(sizing={"ActuatorSpeeds": [SIZING["ActuatorSpeeds"][0], bad_speed], "Gearboxes": [bad_worm, bevel],
                         "GearboxRanges": SIZING["GearboxRanges"] + [{"series": "SB-V", "gear_type": "bevel"}]},
                 prices={"ActuatorPrices": [PRICES["ActuatorPrices"][0], {**PRICES["ActuatorPrices"][1], "price_krw": 1500000}],
                         "GearboxPrices": [{**PRICES["GearboxPrices"][0], "markup": 0.9},
                                           {"gearbox": "SB-V1M", "cost_krw": 1, "markup": 1.2}]})
    found = out["sizing"] + out["prices"]
    assert all(i.level == WARN for i in found)
    assert sorted((i.sheet, i.column) for i in found) == sorted([
        ("ActuatorSpeeds", "rated_torque_nm"), ("ActuatorSpeeds", "max_torque_nm"),
        ("Gearboxes", "max_input_torque_nm"), ("Gearboxes", "bore_extended_max_mm"), ("Gearboxes", "mech_advantage"),
        ("Gearboxes", "stem_max_mm"),
        ("ActuatorPrices", "price_krw"), ("GearboxPrices", "markup")])


def test_a_value_the_gear_type_does_not_have_is_written_na() -> None:
    """기어 종류는 계열이 정한다. 그 종류에 없는 값(웜의 추력 · 스템, 베벨의 연장형 부시 보어)을 빈 칸으로 두면 알린다.
    웜의 입력 회전(Turns to close)은 열이 아니라 비 ÷ 4로 계산한다. 종류가 빈 계열도 알린다 — 그 계열의 기어는 후보가 되지 않는다.
    웜의 연장형 부시 보어가 빈 칸인 것은 미확인이라 여기서 알리지 않는다(빈 칸으로 센다)."""
    worm = {**SIZING["Gearboxes"][0], "max_thrust_kn": None}
    bevel = {"gearbox": "SB-V1M", "series": "SB-V", "max_thrust_kn": 141.0, "stem_max_mm": 55.0}
    out = issues(sizing={"Gearboxes": [worm, bevel, {"gearbox": "NEW-1", "series": "NEW"}],
                         "GearboxRanges": SIZING["GearboxRanges"] + [{"series": "SB-V", "gear_type": "bevel"}, {"series": "NEW"}]},
                 prices={"GearboxPrices": [{"gearbox": g, "cost_krw": 1, "markup": 1.2} for g in ("SBWG-0M", "SB-V1M", "NEW-1")]})
    assert [(i.level, i.sheet, i.row, i.column) for i in out["sizing"]] == [
        (WARN, "GearboxRanges", FIRST_DATA_ROW + 2, "gear_type"),
        (WARN, "Gearboxes", FIRST_DATA_ROW, "max_thrust_kn"),
        (WARN, "Gearboxes", FIRST_DATA_ROW + 1, "bore_extended_max_mm")]
    assert all("N/A로 입력" in i.message for i in out["sizing"][1:])


def test_optional_volts_need_an_option_that_is_added_for_them() -> None:
    """옵션 전압이 있는 계열이 있는데 그 전압에 붙는 옵션(added_when = supply=option)이 없으면 Product options 기본값에서 빠진다 — 알린다."""
    rng = {**SIZING["ActuatorRanges"][0], "volts_option": ("600",)}
    out = issues(sizing={"ActuatorRanges": [rng]})
    assert [(i.level, i.sheet, i.column) for i in out["sizing"]] == [(WARN, "Options", "added_when")]
    options = SIZING["Options"] + [{"option": "HV600", "available_for": ("MA",), "added_when": "supply=option"}]
    assert not issues(sizing={"ActuatorRanges": [rng], "Options": options})["sizing"]


def test_broken_workbook_is_skipped_not_reported_as_broken_references() -> None:
    """읽기 오류가 있는 원본은 점검하지 않고, 그 원본을 가리키는 관계도 건너뛴다."""
    books = master()
    books["sizing"].issues.append(Issue(ERROR, "Actuators", 1, "mystery", "정의에 없는 열"))
    assert check(books) == {"prices": []}


def test_blanks_are_counted_by_sheet_and_column() -> None:
    """빈 칸 = 미확인 — 시트 · 열별로 센다. 키 열 · 설명 열 · N/A · 찬 칸은 세지 않는다.
    칸마다 그 열의 쓰임이 붙는다 — 판정에 쓰는 열 · 결과에 표시만 하는 열 · 현재 읽지 않는 열(열 정의의 use)."""
    cells = {(c.sheet, c.column): c for c in blanks(master().values())}
    assert cells[("ActuatorRanges", "ip")].count == 1 and cells[("ActuatorRanges", "ip")].keys == ["MA"]
    assert [cells[at].use for at in (("Gearboxes", "max_input_rpm"), ("Gearboxes", "weight_kg"), ("ActuatorRanges", "ip"))] == [
        schema.RULE, schema.DISPLAY, schema.UNREAD]
    assert ("Gearboxes", "max_input_rpm") in cells and ("GearboxRanges", "ip") in cells
    for not_counted in (("ActuatorSizes", "weight_kg"), ("ActuatorSizes", "size"), ("Options", "condition"),
                        ("GearboxRanges", "maker"), ("Gearboxes", "max_thrust_kn"), ("Options", "added_when")):
        assert not_counted not in cells, not_counted
    assert ("ActuatorRanges", "volts_option") in cells                                   # 옵션 전압이 없으면 N/A로 적는다


def _copy_master(tmp_path: Path) -> Path:
    target = tmp_path / "master"
    target.mkdir()
    for book in schema.WORKBOOKS:
        shutil.copy(EXAMPLE_MASTER / book.filename, target / book.filename)
    return target


def _ma99(target: Path) -> None:
    """끊긴 관계 하나: 크기 행이 없는 토크 행."""
    path = target / "sizing.xlsx"
    wb = load_workbook(path)
    wb[schema.ACTUATOR_SPEEDS.name].append(["MA99", "3", 0.2, "60", 19])
    wb.save(path)


def test_example_master_is_consistent() -> None:
    """시험 원본(검증한 예제): 끊긴 관계 없음. 경고는 아는 것 둘 — 플랜지 표에 없는 F20(기어 출력 플랜지), 가격 행이 없는 옵션."""
    books = {b.name: read_workbook(EXAMPLE_MASTER / b.filename, b) for b in schema.WORKBOOKS}
    assert not [e for lw in books.values() for e in lw.errors]
    out = [i for v in check(books).values() for i in v]
    assert [(i.level, i.sheet, i.column) for i in out] == [(WARN, "Gearboxes", "output_flanges"), (WARN, "OptionPrices", None)]
    assert "'F20'" in out[0].message and "OptionPrices 행이 없는 옵션 2개: EXP, HV600" in out[1].message


def test_working_master_follows_the_schema() -> None:
    """사람이 채우는 master/도 정의대로 읽힌다(열 키 · 형 · 허용값). 값이 무엇인지는 보지 않는다."""
    for b in schema.WORKBOOKS:
        assert not read_workbook(ROOT / "master" / b.filename, b).errors, b.filename


def test_price_read_error_keeps_sizing_checks(tmp_path: Path) -> None:
    """가격 파일에 읽기 오류가 있어도 사이징 원본 점검은 한다(끊긴 관계는 그대로 ✗). 오류가 하나라도 있으면 [Match]가 막힌다."""
    target = _copy_master(tmp_path)
    _ma99(target)
    wb = load_workbook(target / "prices.xlsx")
    ws = wb["GearboxPrices"]
    ws.cell(row=1, column=ws.max_column + 1, value="helper")       # 정의에 없는 열 → 가격 파일 읽기 오류
    wb.save(target / "prices.xlsx")
    s = SizingSession(master_dir=target)
    siz = next(w for w in s.master_status() if w["workbook"] == "sizing.xlsx")
    assert siz["state"] == "✗" and any("MA99" in e for e in siz["errors"])
    assert [w["state"] for w in s.master_status()] == ["✗", "✗"] and not s.data_ready and s.data_state == "✗"


def test_broken_reference_blocks_match_until_fixed_and_reloaded(tmp_path: Path) -> None:
    """원본에 끊긴 관계가 생기면 ✗가 되고 [Match]가 막힌다. 고치고 다시 읽으면 풀린다."""
    target = _copy_master(tmp_path)
    _ma99(target)
    s = SizingSession(master_dir=target)
    siz = next(w for w in s.master_status() if w["workbook"] == "sizing.xlsx")
    assert siz["state"] == "✗" and any("MA99" in e for e in siz["errors"])
    assert s.catalog is None and "Data Admin" in s.match_blocked()
    shutil.copy(EXAMPLE_MASTER / "sizing.xlsx", target / "sizing.xlsx")
    s.reload_master()
    assert s.data_ready and s.match_blocked() is None


def test_a_damaged_workbook_is_one_error_line_too(tmp_path: Path) -> None:
    """zip은 멀쩡한데 안의 XML이 깨진 엑셀(저장하다 끊긴 파일) — 프로그램이 멈추지 않고 그 원본의 오류 한 줄이 된다."""
    import zipfile
    target = _copy_master(tmp_path)
    source, damaged = target / "prices.xlsx", target / "damaged.xlsx"
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(damaged, "w") as zout:
        for item in zin.infolist():
            zout.writestr(item, b"<workbook" if item.filename == "xl/workbook.xml" else zin.read(item.filename))
    damaged.replace(source)
    s = SizingSession(master_dir=target)
    prices = next(w for w in s.master_status() if w["workbook"] == "prices.xlsx")
    assert prices["state"] == "✗" and len(prices["errors"]) == 1 and "prices.xlsx: 파일을 열 수 없음" in prices["errors"][0]
    assert s.catalog is not None and not s.data_ready


def test_a_file_that_cannot_be_opened_is_one_error_line(tmp_path: Path) -> None:
    """엑셀이 저장하는 중이거나 깨진 파일 — traceback이 아니라 그 원본의 오류 한 줄이 된다."""
    target = _copy_master(tmp_path)
    (target / "prices.xlsx").write_bytes(b"not a workbook")
    s = SizingSession(master_dir=target)
    prices = next(w for w in s.master_status() if w["workbook"] == "prices.xlsx")
    assert prices["state"] == "✗" and len(prices["errors"]) == 1 and "열 수 없음" in prices["errors"][0]
    assert s.catalog is not None and s.prices is None and not s.data_ready
