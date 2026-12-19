"""원본 엑셀 읽기 (sizing/master/reader) — 형 바꾸기 · 키 · 열 머리 · 파일 도장."""

import re
import zipfile
from pathlib import Path

from openpyxl import load_workbook

from sizing.domain.values import NA, known
from sizing.master.reader import convert, read_workbook
from sizing.master.schema import ACTUATOR_SPEEDS, FIRST_DATA_ROW, HEADER_ROW, LABEL_ROW, OPTIONS, PRICES, SIZING
from tools.make_master_templates import build

SPEED = {"size": "MA01", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60", "rpm": 19.0,
         "max_torque_nm": 75.0, "rated_torque_nm": None}


def book(tmp_path: Path, **tables: list[dict]) -> Path:
    """정의대로 만든 sizing.xlsx — 준 시트만 행이 있다."""
    path = tmp_path / SIZING.filename
    build(SIZING, path, tables)
    return path


def test_blank_na_zero_stay_apart() -> None:
    col = ACTUATOR_SPEEDS.column("max_torque_nm")
    assert convert(col, None) == (None, None)
    assert convert(col, "  ") == (None, None)
    assert convert(col, "N/A") == (NA, None)
    assert convert(col, 0) == (0.0, None)
    assert not known(None) and not known(NA) and known(0.0)


def test_a_number_cell_takes_finite_numbers_only() -> None:
    """글자로 적은 숫자는 받는다. 글자 `inf` · `nan`은 숫자가 아니다 — 한도가 무한대가 되어 모든 비교를 통과하지 않게."""
    col = ACTUATOR_SPEEDS.column("max_torque_nm")
    assert convert(col, " 75.5 ") == (75.5, None)
    for text in ("inf", "-Infinity", "nan", "1e999", "abc"):
        assert convert(col, text) == (None, f"숫자 아님: {text!r}")


def test_enum_accepts_numbers_typed_in_excel() -> None:
    assert convert(ACTUATOR_SPEEDS.column("phase"), 3) == ("3", None)
    assert convert(ACTUATOR_SPEEDS.column("frequency_hz"), 60.0) == ("60", None)
    value, err = convert(ACTUATOR_SPEEDS.column("frequency_hz"), 55)
    assert value is None and "허용값" in err


def test_code_like_na_is_text_not_blank() -> None:
    """옵션 코드 'NA' 같은 글자는 N/A가 아니다 (N/A만 해당 없음)."""
    assert convert(OPTIONS.column("option"), "NA") == ("NA", None)


def test_rows_are_read_as_the_schema_says(tmp_path: Path) -> None:
    path = book(tmp_path, ActuatorSpeeds=[SPEED, {**SPEED, "rpm": 24.5, "rated_torque_nm": NA}],
                ActuatorRanges=[{"range": "MA", "phases": ("3",), "volts_std": ("380", "440")}])
    assert load_workbook(path)["ActuatorSpeeds"].cell(row=FIRST_DATA_ROW, column=1).value == "MA01"
    loaded = read_workbook(path, SIZING)
    assert loaded.errors == []
    rows = loaded.table("ActuatorSpeeds").rows
    assert rows[0]["max_torque_nm"] == 75.0 and rows[0]["rated_torque_nm"] is None      # 빈 칸 = 미확인
    assert rows[1]["rated_torque_nm"] is NA and rows[1]["rpm"] == 24.5                  # N/A = 해당 없음
    rng = loaded.table("ActuatorRanges").rows[0]
    assert rng["volts_std"] == ("380", "440") and rng["volts_option"] is None           # 목록 칸은 |로 나눈다


def test_excel_errors_are_neither_customer_names_nor_values(tmp_path: Path) -> None:
    path = tmp_path / PRICES.filename
    build(PRICES, path, {})
    wb = load_workbook(path)
    ws = wb["Customers"]
    ws["A3"], ws["B3"] = "#REF!", "#DIV/0!"
    wb.save(path)
    loaded = read_workbook(path, PRICES)
    assert [(e.sheet, e.row, e.column) for e in loaded.errors] == [("Customers", 3, "customer"), ("Customers", 3, "multiplier")]
    assert "#REF!" in loaded.errors[0].message and "#DIV/0!" in loaded.errors[1].message
    assert loaded.table("Customers").rows[0]["customer"] is None


def test_duplicate_and_blank_keys_are_errors(tmp_path: Path) -> None:
    path = book(tmp_path, ActuatorSpeeds=[SPEED, SPEED, {**SPEED, "size": None, "rpm": 30.0}])
    errors = [str(e) for e in read_workbook(path, SIZING).errors]
    assert any("중복" in e for e in errors)
    assert any("키가 빈 칸이거나" in e for e in errors)


def test_values_typed_in_the_label_row_are_an_error_not_a_lost_row(tmp_path: Path) -> None:
    """2행은 설명 · 단위 행이다. 그 행을 지우고 값을 2행부터 적으면 첫 행이 말없이 빠진다 — 오류로 알린다."""
    path = book(tmp_path, ActuatorSpeeds=[SPEED, {**SPEED, "rpm": 30.0}])
    assert read_workbook(path, SIZING).errors == []
    wb = load_workbook(path)
    wb["ActuatorSpeeds"].delete_rows(LABEL_ROW)                                          # 설명 행을 지웠다 → 값이 2행부터
    wb.save(path)
    loaded = read_workbook(path, SIZING)
    assert [(e.sheet, e.row) for e in loaded.errors] == [("ActuatorSpeeds", LABEL_ROW)]
    assert "2행은 설명 · 단위 행 — 값은 3행부터 입력 (2행에 값이 있는 열: phase, motor_kw, frequency_hz, rpm, max_torque_nm)"         in loaded.errors[0].message


def test_a_sheet_whose_header_is_not_the_schema_is_an_error(tmp_path: Path) -> None:
    """1행 열 키가 정의와 다르면(정의에 없는 열 · 빠진 열 · 없는 시트) 그 시트는 읽지 않고 오류로 알린다."""
    path = book(tmp_path, ActuatorSpeeds=[SPEED])
    wb = load_workbook(path)
    ws = wb["ActuatorSpeeds"]
    ws.cell(row=HEADER_ROW, column=len(ACTUATOR_SPEEDS.columns) + 1, value="source")     # 정의에 없는 열
    del wb["Flanges"]
    wb.save(path)
    loaded = read_workbook(path, SIZING)
    assert sorted((e.sheet, e.message.split(".")[0].split(" —")[0]) for e in loaded.errors) == [
        ("ActuatorSpeeds", "1행 열 키가 정의와 다름"), ("Flanges", "시트 없음")]
    assert loaded.table("ActuatorSpeeds").rows == []


def test_a_workbook_knows_when_its_file_changed_after_reading(tmp_path: Path) -> None:
    path = book(tmp_path, ActuatorSpeeds=[SPEED])
    loaded = read_workbook(path, SIZING)
    assert not loaded.stale
    book(tmp_path, ActuatorSpeeds=[{**SPEED, "max_torque_nm": 80.0}, {**SPEED, "rpm": 24.5}])
    assert loaded.stale and not read_workbook(path, SIZING).stale


def _with_cached(path: Path, cell: str, tail: str) -> None:
    """그 수식 칸을 엑셀이 계산해 저장한 꼴로 바꾼다 — tail = 형과 계산값(` t="str"`, `<v>75</v>` …). openpyxl이 쓴 수식 칸에는 계산값이 없다."""
    kind, _, value = tail.partition("|")
    parts = {}
    with zipfile.ZipFile(path) as src:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("xl/worksheets/"):
                data = re.sub(rf'<c r="{cell}"([^>]*)>(<f>.*?</f>)(?:<v ?/>|<v></v>)'.encode(), rf'<c r="{cell}"\1{kind}>\2{value}'.encode(), data)
            parts[item] = data
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for item, data in parts.items():
            dst.writestr(item, data)


def test_a_formula_without_a_computed_value_is_an_error_not_a_blank(tmp_path: Path) -> None:
    """엑셀이 아닌 도구가 써 넣은 수식은 계산값이 파일에 없어 빈 칸(미확인)으로 읽힌다 — 말없이 빈 칸이 되지 않게 오류로 알린다(열마다 한 줄).
    엑셀이 계산해 저장한 수식은 그 값이고, 빈 글자로 계산된 수식(`=IF(…,"",…)`)은 빈 칸이다."""
    path = book(tmp_path, ActuatorSpeeds=[SPEED, {**SPEED, "rpm": 24.5}, {**SPEED, "rpm": 30.0}])
    wb = load_workbook(path)
    ws = wb["ActuatorSpeeds"]
    column = ACTUATOR_SPEEDS.keys.index("max_torque_nm") + 1
    cells = [ws.cell(row=FIRST_DATA_ROW + i, column=column, value="=70+5").coordinate for i in range(3)]
    wb.save(path)
    loaded = read_workbook(path, SIZING)
    assert [(e.sheet, e.row, e.column, e.message) for e in loaded.errors] == [
        ("ActuatorSpeeds", FIRST_DATA_ROW, "max_torque_nm", "수식의 계산값이 파일에 없어 빈 칸으로 읽힘 (3칸) — 엑셀에서 열어 저장한 뒤 다시 읽기")]
    _with_cached(path, cells[0], "|<v>75</v>")
    _with_cached(path, cells[1], ' t="str"|<v></v>')
    _with_cached(path, cells[2], "|<v>80</v>")
    loaded = read_workbook(path, SIZING)
    assert loaded.errors == [] and [row["max_torque_nm"] for row in loaded.table("ActuatorSpeeds").rows] == [75.0, None, 80.0]


def test_a_yes_no_column_that_cannot_be_na_refuses_it() -> None:
    """방폭(`exp`)은 Y · N으로 다 적힌다 — N/A는 뜻이 없어 오류로 막는다(규칙이 미확인으로 읽지 않게). 허용값 안내에도 N/A를 적지 않는다.
    다른 고르는 칸은 N/A를 그대로 받는다."""
    exp, hw = SIZING.sheet("ActuatorRanges").column("exp"), SIZING.sheet("ActuatorRanges").column("hw_standard")
    assert convert(exp, "N/A") == (None, "N/A 불가 (허용: Y, N)")
    assert convert(exp, "maybe") == (None, "허용값 아님: 'maybe' (허용: Y, N)")
    assert convert(exp, "Y") == ("Y", None) and convert(exp, None) == (None, None)
    assert convert(hw, "N/A") == (NA, None)
    assert convert(hw, "front") == (None, "허용값 아님: 'front' (허용: top, side, N/A)")
    assert convert(SIZING.sheet("GearboxRanges").column("exp"), "n/a")[1] == "N/A 불가 (허용: Y, N)"
