"""입력 엑셀 가져오기 — 값이 말없이 '요구 없음' · 기본값이 되거나 한 줄이 다른 줄을 덮지 않는다 (리뷰 반영 2026-12-02).
줄 설정 열과 Settings 시트는 격자 칸과 같은 검증을 지나고, 틀린 칸은 그 칸 자리와 함께 알린다.
입력 양식은 시트 Valves(열 이름으로 읽는다 — 끝의 시험들)이고, SST Batch 표 꼴의 파일(열 자리 — `workbook`)도 그대로 읽는다."""

import re
import zipfile
from datetime import datetime
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import (
    FIRST_ROW, LINE_COLUMNS, NAMED_COLUMNS, SAFETY_HEAD, SETTINGS_HEAD, SETTINGS_ROWS, SETTINGS_SHEET, STEM_COLUMNS, TEMPLATE_COLUMNS,
    TEMPLATE_HEAD_ROW, VALVES_SHEET, new_table_sheet, read_batch, template_bytes,
)
from sizing.domain.requirement import InputError, number_of
from sizing.service import LINE_INPUTS, SafetyFactor, SizingSession, Units
from tests.conftest import GATE, batch_bytes, table_form, valves_bytes

ROOT = Path(__file__).resolve().parents[1]


def workbook(lines: list[dict], fmt: dict[str, str] | None = None, merge: str | None = None) -> bytes:
    """SST Batch 표 꼴. fmt: 칸 → 숫자 서식, merge: 병합할 칸 범위."""
    wb = load_workbook(BytesIO(table_form()))
    ws = wb["Table"]
    for i, cells in enumerate(lines):
        for letter, value in cells.items():
            ws[f"{letter}{FIRST_ROW + i}"] = value
    for cell, number_format in (fmt or {}).items():
        ws[cell].number_format = number_format
    if merge:
        ws.merge_cells(merge)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture
def session() -> SizingSession:
    s = SizingSession()
    s.apply_settings(s.settings.with_(voltage_v=380.0, frequency_hz="60"))
    return s


def valves_done(s: SizingSession) -> bool:
    """가져온 파일에 고칠 것이 없다 — [Match]가 막히지 않는다."""
    return s.match_blocked() is None


def test_clean_file_has_no_errors(session) -> None:
    assert session.import_batch(workbook([GATE]), "gate.xlsx") == [] and valves_done(session)


def test_percent_formatted_sf_is_read_as_percent() -> None:
    """엑셀에서 20%로 넣은 SF는 0.2로 저장된다 — 20%로 읽는다. '20%' 글자도 같다."""
    b = read_batch(workbook([{**GATE, "S": 0.2, "U": "20%"}], fmt={f"S{FIRST_ROW}": "0%"}))
    line = b.lines[0]
    assert (line.sf_torque_pct, line.sf_thrust_pct) == (20.0, 20.0) and b.errors == []


def test_unreadable_number_blocks_step_2(session) -> None:
    """'100 kN' 같은 글자를 요구 없음으로 계산하지 않는다 — 엑셀을 고쳐 다시 가져올 때까지 [Match]가 막힌다."""
    out = session.import_batch(workbook([{**GATE, "K": "100 kN"}]), "text.xlsx")
    assert any("K열" in e and "숫자 아님" in e for e in out)
    assert session.project.batch_errors and not valves_done(session)


def test_merged_cells_block_step_2(session) -> None:
    """병합된 칸은 첫 칸 말고는 빈 칸으로 읽힌다 — 오류로 알리고 막는다."""
    rows = [GATE, {**GATE, "A": 2, "B": "GV-102", "K": None}, {**GATE, "A": 3, "B": "GV-103", "K": None}]
    out = session.import_batch(workbook(rows, merge=f"K{FIRST_ROW}:K{FIRST_ROW + 2}"), "merged.xlsx")
    assert any("병합" in e and f"K{FIRST_ROW}" in e for e in out) and not valves_done(session)


def test_duplicate_line_ids_block_step_2(session) -> None:
    """결과는 줄 ID로 저장된다 — 겹치면 한 줄이 다른 줄을 덮으므로 막는다."""
    out = session.import_batch(workbook([GATE, {**GATE, "B": "GV-999", "I": 3000}]), "dup.xlsx")
    assert any("Line ID 1 중복" in e for e in out) and not valves_done(session)


def test_auto_numbered_id_is_only_a_notice(session) -> None:
    out = session.import_batch(workbook([{**GATE, "A": None}]), "noid.xlsx")
    assert out and session.project.batch_errors == [] and valves_done(session)


# ── 줄 설정 열 (Table BH–BW) · Settings 시트 ──
def test_line_settings_columns_override_only_that_line(session) -> None:
    """줄 설정 칸은 그 줄이 덮어쓴 칸이 된다. 빈 칸 · Batch settings와 같은 값은 물려받는다."""
    rows = [{**GATE, "BK": 380},
            {**GATE, "A": 2, "B": "GV-102", "BH": "Part", "BK": 440, "BL": 50, "BT": "SBWG", "BU": "yes", "BV": True, "BQ": 0.25}]
    assert session.import_batch(workbook(rows, fmt={f"BQ{FIRST_ROW + 1}": "0%"}), "lines.xlsx") == []
    assert session.line_inputs("1") == {}
    assert session.line_inputs("2") == {"turn_type": "Part", "voltage_v": 440.0, "frequency_hz": "50", "gearbox_ranges": ["SBWG"],
                                         "requires_gearbox": "Yes", "match_torque_only": True, "stroke_time_tolerance_min_pct": 25.0}
    assert session.settings_for("2").turn_type == "Part" and session.settings_for("1").turn_type == "Multi"
    assert tuple(c.key for c in LINE_COLUMNS) == LINE_INPUTS and (LINE_COLUMNS[0].letter, LINE_COLUMNS[-1].letter) == ("BH", "BW")


def test_a_wrong_line_setting_is_reported_with_its_cell_and_blocks_match(session) -> None:
    """고를 수 없는 값 · 숫자가 아닌 글자 · 원본에 없는 이름은 말없이 기본값이 되지 않는다 — 칸 자리와 이유를 알리고 막는다."""
    out = session.import_batch(workbook([{**GATE, "BK": "abc", "BI": "Sometimes", "BS": "ZZ", "BV": "maybe"}]), "bad.xlsx")
    assert any(e.startswith("7행 BK열 Voltage: 숫자 아님") for e in out)
    assert any(e.startswith("7행 BI열 Duty: 'Sometimes' 선택 불가") for e in out)
    assert any(e.startswith("7행 BS열 Actuator ranges: ZZ — 마스터 데이터에 없음") for e in out)
    assert any(e.startswith("7행 BV열 Match torque only:") for e in out)
    assert len(session.project.batch_errors) == 4 and not valves_done(session) and session.line_inputs("1") == {}


def test_settings_sheet_sets_batch_settings_and_blank_values_are_left_alone(session) -> None:
    """Settings 시트의 채운 Value만 Batch settings를 바꾼다 — 빈 칸은 지금 값을 그대로 둔다. 안전율 표도 채운 칸만."""
    session.apply_settings(session.settings.with_(duty="Modulating", enclosure_type="Explosionproof",
                                                  safety={("Multi", "Modulating"): SafetyFactor(20.0, 5.0, None)}))
    content = batch_bytes([GATE], settings={"Voltage [V]": 440, "Frequency [Hz]": 50, "Gearbox ranges": "SBWG | SB-V",
                                            "Match torque only": "Yes", "Time − [%]": "25%", "Coupling type": "Thrust",
                                            "Actuator ranges": "All"},
                          safety={("Multi", "Isolating"): (30, None, 10), ("Multi", "Modulating"): (35,)})
    assert session.import_batch(content, "settings.xlsx") == []
    s = session.settings
    assert (s.voltage_v, s.frequency_hz, s.gearbox_ranges, s.match_torque_only, s.stroke_time_tolerance_min_pct, s.coupling_type,
            s.actuator_ranges) == (440.0, "50", ("SBWG", "SB-V"), True, 25.0, "thrust", ())
    assert (s.duty, s.enclosure_type, s.stroke_time_tolerance_max_pct) == ("Modulating", "Explosionproof", 50.0)
    assert s.safety_for("Multi", "Isolating") == SafetyFactor(30.0, None, 10.0)
    assert s.safety_for("Multi", "Modulating") == SafetyFactor(35.0, 5.0, None)


def test_a_wrong_settings_value_or_name_is_an_error(session) -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], settings={"Phase": 2, "Flange": "F99"})))
    st = wb[SETTINGS_SHEET]
    st["A30"], st["B30"] = "Volt", 440                                    # 양식에 없는 설정 이름
    buf = BytesIO()
    wb.save(buf)
    out = session.import_batch(buf.getvalue(), "bad-settings.xlsx")
    assert any(e.startswith("Settings B15 Phase: '2' 선택 불가") for e in out)
    assert any("Flange: F99 — 마스터 데이터에 없음" in e for e in out)
    assert any(e.startswith("Settings A30: 알 수 없는 설정 이름 'Volt'") for e in out)
    assert session.settings.phase == "3" and not valves_done(session)


@pytest.mark.parametrize(("turn", "duty", "at"), [
    ("Multi", None, "B33"), (None, "Isolating", "B33"), (None, None, "A33:B33"),
    ("Multi", "Unknown", "B33"), ("Unknown", None, "A33"),
])
def test_a_safety_factor_without_its_turn_and_duty_blocks_match(session, turn, duty, at) -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], safety={("Multi", "Isolating"): (50,)})))
    st = wb[SETTINGS_SHEET]
    assert st["C33"].value == 50
    st["A33"], st["B33"] = turn, duty
    buf = BytesIO()
    wb.save(buf)
    errors = session.import_batch(buf.getvalue(), "missing.xlsx")
    assert not valves_done(session) and errors == session.project.batch_errors
    assert len(errors) == 1 and errors[0].startswith(f"Settings {at}:")


@pytest.mark.parametrize(("cells", "errors"), [
    ({"A16": "Voltage (V)", "B16": 440}, ["Settings A16: 알 수 없는 설정 이름 'Voltage (V)' — 양식의 이름을 그대로 입력"]),
    ({"A16": "Voltage (V)"}, []),                                           # 값이 없는 행은 버려지는 것이 없다
    ({"C30": "memo"}, []),                                                  # 두 표 사이 빈 행의 메모
])
def test_rows_outside_the_safety_table_are_not_read_as_safety_factors(cells, errors) -> None:
    """설정 표의 행은 C · D열에 허용값 · 기본값 글이 있다 — 이름을 고친 설정 행은 모르는 설정 이름이지 Turn type이 빠진 안전율이 아니다.
    안전율은 안전율 표의 머리 행 아래에서만 찾는다."""
    wb = load_workbook(BytesIO(batch_bytes([GATE])))
    st = wb[SETTINGS_SHEET]
    assert (st["A16"].value, st["D16"].value) == ("Voltage [V]", 380) and st["C16"].value and st["A30"].value is None
    for at, value in cells.items():
        st[at] = value
    buf = BytesIO()
    wb.save(buf)
    assert read_batch(buf.getvalue()).errors == errors


def test_the_safety_table_ends_where_the_settings_table_begins() -> None:
    """표의 순서를 바꿔도 같다 — 안전율 표 아래로 옮긴 설정 표의 행은 설정 행이다."""
    wb = load_workbook(BytesIO(batch_bytes([GATE])))
    st = wb[SETTINGS_SHEET]
    below = st.max_row + 2
    for j, text in enumerate(SETTINGS_HEAD, start=1):
        st.cell(row=below, column=j, value=text)
    for j, value in enumerate(("Voltage (V)", 440, "a voltage", 380), start=1):
        st.cell(row=below + 1, column=j, value=value)
    st.cell(row=below + 2, column=3, value=50)                              # 설정 표 안의 이름 없는 숫자 — 안전율이 아니다
    buf = BytesIO()
    wb.save(buf)
    assert read_batch(buf.getvalue()).errors == [
        f"Settings A{below + 1}: 알 수 없는 설정 이름 'Voltage (V)' — 양식의 이름을 그대로 입력"]


@pytest.mark.parametrize(("turn", "duty", "column", "value"), [
    ("Multi", "Isolating", "C", 50), ("Part", "Modulating", "D", "15%"), ("Linear", "Isolating", "E", 0),
])
def test_a_factor_outside_the_table_never_changes_the_batch(session, turn, duty, column, value) -> None:
    """Turn type과 Duty가 맞아도 안전율 표 밖에 적은 값은 적용하지 않고 그 칸을 알린다."""
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}])))
    st = wb[SETTINGS_SHEET]
    st["A30"], st["B30"], st[f"{column}30"] = turn, duty, value
    errors = session.import_batch(saved(wb), "outside.xlsx")
    assert not valves_done(session) and errors == session.project.batch_errors
    assert len(errors) == 1 and f"Settings {column}30" in errors[0] and "안전율 표" in errors[0]
    assert session.settings.safety_for(turn, duty) == SafetyFactor()
    assert session.requirement("1").required_seating_torque_nm == 250


def test_a_factor_after_the_settings_header_cannot_replace_a_valid_factor() -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], safety={("Multi", "Isolating"): (20,)})))
    st = wb[SETTINGS_SHEET]
    st.append(SETTINGS_HEAD)
    st.append([" multi ", "ISOLATING", 50])
    batch = read_batch(saved(wb))
    assert batch.safety == {("Multi", "Isolating"): {"seating_pct": 20}}
    assert len(batch.errors) == 1 and f"Settings C{st.max_row}" in batch.errors[0] and "안전율 표" in batch.errors[0]


@pytest.mark.parametrize("duty", [None, "Isolating"])
def test_a_factor_without_either_table_heading_blocks_match_even_if_duty_is_missing(session, duty) -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], safety={("Multi", "Isolating"): (50,)})))
    st = wb[SETTINGS_SHEET]
    st["B33"] = duty
    st.delete_rows(31, 2)  # 안전율 제목과 머리 행을 모두 지웠다. 값 없는 나머지 다섯 줄은 오류가 아니다.
    errors = session.import_batch(saved(wb), "missing-headings.xlsx")
    assert not valves_done(session) and errors == session.project.batch_errors
    assert len(errors) == 1 and "Settings C31" in errors[0] and "Turn type | Duty" in errors[0]
    assert ("B31 Duty" in errors[0]) == (duty is None)
    assert session.settings.safety_for("Multi", "Isolating") == SafetyFactor()


def test_the_safety_table_is_read_without_its_title(session) -> None:
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}],
                                           safety={("Multi", "Isolating"): ("50%",)})))
    wb[SETTINGS_SHEET].delete_rows(31)
    assert session.import_batch(saved(wb), "no-title.xlsx") == [] and valves_done(session)
    assert session.requirement("1").required_seating_torque_nm == 375


def test_the_safety_table_is_not_read_without_its_head_row(session) -> None:
    """제목만 남은 표는 열 이름을 확인할 수 없다 — 자리대로 읽지 않고 그 값을 알린다."""
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}],
                                           safety={("Multi", "Isolating"): (50,)})))
    wb[SETTINGS_SHEET].delete_rows(32)
    errors = session.import_batch(saved(wb), "no-head.xlsx")
    assert errors == session.project.batch_errors == ["Settings C32: 안전율 표 밖에 값 있음 — 'Turn type | Duty' 머리 행 아래에 입력"]
    assert not valves_done(session) and session.requirement("1").required_seating_torque_nm == 250


@pytest.mark.parametrize("names", [("Mult", None), (None, None)])
def test_a_settings_sheet_without_the_safety_head_row_says_no_factor_was_read(names) -> None:
    """머리 행이 없고 Turn type · Duty까지 지워진 값은 메모와 구별하지 못한다 — 그 값을 막지 못하는 대신 파일의 안전율을 읽지 않았다고 알린다."""
    wb = load_workbook(BytesIO(batch_bytes([GATE], safety={("Multi", "Isolating"): (50,)})))
    st = wb[SETTINGS_SHEET]
    st["A33"], st["B33"] = names
    st.delete_rows(31, 2)
    batch = read_batch(saved(wb))
    assert (batch.safety, batch.errors) == ({}, [])
    assert batch.issues == ["Settings: 안전율 표의 머리 행(Turn type | Duty | Seating | Modulating | Included) 없음 — 파일의 안전율을 읽지 않음"]
    assert read_batch(batch_bytes([GATE])).issues == []


@pytest.mark.parametrize("title", ["Settings (2)", "설정"])
def test_a_settings_sheet_under_another_name_blocks_match(session, title) -> None:
    """이름이 다른 Settings 시트는 읽지 않는다 — 말없이 두면 배치 공통 조건 · 안전율 없이 사이징한다."""
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}],
                                           settings={"Voltage [V]": 440}, safety={("Multi", "Isolating"): (50,)})))
    wb[SETTINGS_SHEET].title = title
    errors = session.import_batch(saved(wb), "renamed.xlsx")
    assert errors == session.project.batch_errors == [
        f"시트 '{title}': Settings 시트의 표가 있으나 시트 이름이 다름 — 읽지 않음. 시트 이름 변경 필요: 'Settings'"]
    assert not valves_done(session) and (session.settings.voltage_v, session.requirement("1").required_seating_torque_nm) == (380, 250)


def test_other_sheets_beside_the_valves_sheet_are_not_taken_for_settings(session) -> None:
    """Settings 시트가 없는 파일은 그대로 읽는다 — 다른 시트(메모 · 계산)는 설정 표의 머리 행이 없으면 보지 않는다."""
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}])))
    del wb[SETTINGS_SHEET]
    notes = wb.create_sheet("Notes")
    notes.append(["Turn type", "Multi"])
    notes.append(["Setting", "see the customer's specification"])
    assert session.import_batch(saved(wb), "no-settings.xlsx") == [] and valves_done(session)


def _swap(st, left: str, right: str) -> None:
    """안전율 표(머리 행 32 · 첫 줄 33)의 두 열을 바꾼다."""
    for r in (32, 33):
        st[f"{left}{r}"], st[f"{right}{r}"] = st[f"{right}{r}"].value, st[f"{left}{r}"].value


@pytest.mark.parametrize(("edit", "at", "name", "want"), [
    (lambda st: st.insert_cols(3), "C32", "없음", "Seating"),                  # C 앞에 열을 끼웠다 — Seating 50이 D열(Modulating 자리)에 있다
    (lambda st: st.delete_cols(4), "D32", "'Included'", "Modulating"),         # Modulating 열을 지웠다 — Included 10이 D열에 있다
    (lambda st: _swap(st, "C", "E"), "C32", "'Included'", "Seating"),          # Seating 열과 Included 열의 자리를 바꿨다
])
def test_safety_factors_under_other_column_names_never_change_the_batch(session, edit, at, name, want) -> None:
    """안전율은 C–E열의 자리로 읽는다 — 머리 행의 열 이름이 그 자리의 것이 아니면 다른 칸의 값이 되므로 읽지 않고 그 칸을 알린다."""
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}],
                                           safety={("Multi", "Isolating"): (50, None, 10)})))
    st = wb[SETTINGS_SHEET]
    assert [c.value for c in st[32][:5]] == list(SAFETY_HEAD) and [c.value for c in st[33][:5]] == ["Multi", "Isolating", 50, None, 10]
    edit(st)
    errors = session.import_batch(saved(wb), "columns.xlsx")
    assert not valves_done(session) and errors == session.project.batch_errors
    assert errors == [f"Settings {at}: 안전율 표의 열 이름 {name} — 이 열은 '{want}'. 표의 안전율을 읽지 않음 — "
                      "C–E열을 Seating · Modulating · Included 순서로 수정 필요"]
    assert session.settings.safety_for("Multi", "Isolating") == SafetyFactor()
    assert session.requirement("1").required_seating_torque_nm == 250


def test_safety_column_names_are_read_without_case_or_spaces(session) -> None:
    wb = load_workbook(BytesIO(valves_bytes([{"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}],
                                           safety={("Multi", "Isolating"): (50, None, 10)})))
    st = wb[SETTINGS_SHEET]
    st["C32"], st["D32"], st["E32"] = " seating ", "MODULATING", "included"
    assert session.import_batch(saved(wb), "names.xlsx") == [] and valves_done(session)
    assert session.settings.safety_for("Multi", "Isolating") == SafetyFactor(50, None, 10)


@pytest.mark.parametrize(("ref", "value"), [("G1", "ID"), ("G2", "unknown"), ("H2", "wrong"), ("I2", None), ("G3", "007")])
def test_invalid_line_references_for_included_block_match(session, ref, value) -> None:
    rows = [{**GATE, "A": "007", "BH": "Part"}, {**GATE, "A": "008", "BI": "Modulating"}]
    assert session.import_batch(batch_bytes(rows, safety={("Part", "Isolating"): (50, None, 10)}), "mixed.xlsx") == []
    wb = load_workbook(BytesIO(session.datasheet()))
    wb[SETTINGS_SHEET][ref] = value
    errors = session.import_batch(saved(wb), "edited.xlsx")
    assert not valves_done(session) and errors == session.project.batch_errors
    assert any(f"Settings {ref}" in e for e in errors)


def test_shifted_or_erased_line_headers_do_not_silently_change_included(session) -> None:
    rows = [GATE, {**GATE, "A": "007", "BH": "Part"}]
    safety = {("Multi", "Isolating"): (20, None, 0), ("Part", "Isolating"): (20, None, 25)}
    assert session.import_batch(batch_bytes(rows, safety=safety), "mixed.xlsx") == []
    assert session.requirement("007").required_seating_torque_nm == 480
    sheet = session.datasheet()
    for shifted in (True, False):
        wb = load_workbook(BytesIO(sheet))
        st = wb[SETTINGS_SHEET]
        if shifted:
            st.insert_cols(6)
        else:
            st["G1"] = st["H1"] = st["I1"] = None
        errors = session.import_batch(saved(wb), "edited.xlsx")
        assert not valves_done(session) and any("Settings G1:I1" in e for e in errors)


def test_a_second_customer_cannot_replace_the_first(session) -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], settings={"Customer": "Customer A"})))
    st = wb[SETTINGS_SHEET]
    st.append(["CUSTOMER:", None])
    buf = BytesIO()
    wb.save(buf)
    assert read_batch(buf.getvalue()).header["customer"] == "Customer A"
    st.append(["customer", "Customer B"])
    buf = BytesIO()
    wb.save(buf)
    errors = session.import_batch(buf.getvalue(), "duplicate.xlsx")
    assert session.project.customer == "Customer A" and not valves_done(session)
    assert errors == [f"Settings B{st.max_row}: Customer 중복 (B7) — 한 행만 남기기"]


def test_a_safety_factor_that_is_not_a_number_is_an_error() -> None:
    b = read_batch(batch_bytes([GATE], safety={("Part", "Isolating"): ("high", 10)}))
    assert any(e.startswith("Settings C") and "Safety factor Part · Isolating: 숫자 아님" in e for e in b.errors)
    assert b.safety == {("Part", "Isolating"): {"modulating_pct": 10.0}}


def test_line_settings_are_read_only_under_their_headers() -> None:
    """머리 글이 다르거나 없는 열의 값은 말없이 버려지지 않는다 — 오류다."""
    wb = load_workbook(BytesIO(workbook([{**GATE, "BK": 440, "BL": 50}])))
    ws = wb["Table"]
    ws["BK6"], ws["BL6"] = "Volt", None
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    assert any(e.startswith("BK6: 열 제목이 'Volt'") for e in b.errors) and any(e.startswith("BL열: 6행 열 제목 없이 값만 있음") for e in b.errors)
    assert b.inputs == {}


def test_line_settings_without_valve_values_are_an_error() -> None:
    b = read_batch(workbook([GATE, {"BK": 440}]))
    assert any(e.startswith("8행: 밸브 값 없이 줄 설정") for e in b.errors) and len(b.lines) == 1


def test_a_plain_sst_file_without_line_settings_or_settings_sheet_still_reads(session) -> None:
    """줄 설정 열 · Settings 시트가 없는 SST 엑셀도 그대로 읽힌다 — Batch settings는 그대로다."""
    wb, ws = new_table_sheet(Units())
    for letter, value in GATE.items():
        ws[f"{letter}{FIRST_ROW}"] = value
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    assert (b.errors, b.inputs, b.settings, b.safety, len(b.lines)) == ([], {}, {}, {}, 1)
    before = session.settings
    assert session.import_batch(buf.getvalue(), "sst.xlsx") == [] and session.settings == before


# ── 스템 열 (Table BX · BY) ──
def test_stem_columns_give_the_turns_when_the_turns_cell_is_blank(session) -> None:
    """BX Stem pitch · BY Stem starts는 밸브 값이다. Turns(O열)가 비면 Stroke length ÷ (pitch × starts), 적은 Turns가 먼저다."""
    rows = [{**GATE, "O": None, "P": 405, "BX": 7, "BY": 1}, {**GATE, "A": 2, "P": 405, "BX": 7, "BY": 2}, {**GATE, "A": 3}]
    assert session.import_batch(workbook(rows), "stem.xlsx") == []
    one, two, three = session.project.lines
    assert (one.stem_pitch_mm, one.stem_starts, one.number_of_turns, one.turns) == (7.0, 1.0, None, pytest.approx(405 / 7))
    assert (two.number_of_turns, two.computed_turns, two.turns) == (30.0, pytest.approx(405 / 14), 30.0)
    assert (three.stem_pitch_mm, three.stem_starts, three.turns) == (None, None, 30.0) and session.line_inputs("1") == {}
    assert tuple(c.letter for c in STEM_COLUMNS) == ("BX", "BY")


def test_stem_pitch_is_read_in_the_length_unit_of_the_file() -> None:
    """Stem pitch는 길이 단위 칸으로 읽는다(inch면 1 ÷ TPI). 머리의 단위만 다르면 알리고 읽는다."""
    wb = load_workbook(BytesIO(workbook([{**GATE, "O": None, "P": 16, "BX": 0.25, "BY": 2}])))
    wb["Table"]["S2"] = "in"
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    line = b.lines[0]
    assert b.errors == [] and line.stem_pitch_mm == pytest.approx(6.35) and line.turns == pytest.approx(32)
    assert any(i.startswith("BX6 열 제목은 'Stem pitch [mm]', 단위 칸 S2는 in") for i in b.issues)


def test_a_wrong_stem_value_is_reported_with_its_cell_and_blocks_match(session) -> None:
    """Pitch 0 · Starts 1.5는 나누는 수가 못 된다 — 칸 자리와 함께 알리고 막는다. 격자 칸도 같은 검사를 지난다."""
    out = session.import_batch(workbook([{**GATE, "BX": 0, "BY": 1.5}]), "bad.xlsx")
    assert any(e.startswith("7행 BX열 Stem pitch: 0보다 커야 함 (0)") for e in out)
    assert any(e.startswith("7행 BY열 Stem starts: 1 이상의 정수여야 함 (1.5)") for e in out)
    assert len(out) == 2 and not valves_done(session)
    session.import_batch(workbook([GATE]), "gate.xlsx")
    for field, value in (("stem_pitch_mm", 0), ("stem_pitch_mm", -2), ("stem_starts", 0), ("stem_starts", "1.5")):
        with pytest.raises(ValueError):
            session.edit_cell("1", field, value)
    assert (session.project.lines[0].stem_pitch_mm, session.project.lines[0].stem_starts) == (None, None)


def test_stem_columns_are_read_only_under_their_headers() -> None:
    """머리 없는 스템 열의 값은 말없이 버려지지 않는다. 스템 열이 없는 파일(SST 엑셀 · 옛 양식)은 그대로 읽힌다."""
    wb = load_workbook(BytesIO(workbook([{**GATE, "BX": 7, "BY": 1}])))
    wb["Table"]["BX6"], wb["Table"]["BY6"] = None, "Starts per turn"
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    assert any(e.startswith("BX열: 6행 열 제목 없이 값만 있음 — 스템 열이면") for e in b.errors)
    assert any(e.startswith("BY6: 열 제목이 'Starts per turn' — 스템 열은 'Stem starts'여야 함") for e in b.errors)
    plain, ws = new_table_sheet(Units())
    for letter, value in GATE.items():
        ws[f"{letter}{FIRST_ROW}"] = value
    buf = BytesIO()
    plain.save(buf)
    b = read_batch(buf.getvalue())
    assert b.errors == [] and (b.lines[0].stem_pitch_mm, b.lines[0].stem_starts, b.lines[0].turns) == (None, None, 30.0)


def test_header_unit_that_differs_from_the_unit_cell_is_a_notice() -> None:
    """값은 단위 칸으로 읽는다 — 6행 머리의 단위가 다르면 알린다(막지 않는다)."""
    wb = load_workbook(BytesIO(workbook([GATE])))
    wb["Table"]["W2"] = "kgf.m"
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    assert b.errors == [] and b.units.torque == "kgf.m" and any("I6" in i and "kgf.m" in i for i in b.issues)


def test_import_sets_the_customer_from_the_file_when_the_batch_has_none(session) -> None:
    wb = load_workbook(BytesIO(workbook([GATE])))
    wb["Table"]["I2"] = "Example customer"
    buf = BytesIO()
    wb.save(buf)
    session.import_batch(buf.getvalue(), "customer.xlsx")
    assert session.project.customer == "Example customer"
    wb["Table"]["I2"] = "Another"
    buf = BytesIO()
    wb.save(buf)
    session.import_batch(buf.getvalue(), "customer.xlsx")
    assert session.project.customer == "Example customer"                  # 배치에 이미 있는 값이 남는다


# ── 틀린 값은 말없이 다른 값이 되지 않는다 (검토 2026-12-05) ──
def test_a_comma_is_only_a_thousands_separator() -> None:
    """'1,5'를 15로, '1.234,5'를 1.2345로 읽지 않는다 — 천 단위 쉼표만 받는다. NaN · 무한대 · 참 거짓도 숫자 아님."""
    assert (number_of("1,234.5"), number_of(" 12 "), number_of("1e3"), number_of(""), number_of(None)) == (1234.5, 12.0, 1000.0, None, None)
    for bad in ("1,5", "1.234,5", "12,34", "nan", "inf", "1_000", "100 kN", True, float("nan")):
        with pytest.raises(ValueError):
            number_of(bad)
    b = read_batch(workbook([{**GATE, "I": "1,5", "K": "1,250"}]))
    assert any(e.startswith("7행 I열 Valve required torque: 숫자 아님") for e in b.errors)
    assert b.lines[0].seating_torque_nm is None and b.lines[0].seating_thrust_kn == 1250.0


def test_negative_values_and_a_fractional_quantity_block_match(session) -> None:
    """음수 토크 · 음수 안전율 · 수량 −2 · 1.5는 금액까지 그대로 가지 않는다 — 칸 자리와 함께 알리고 [Match]를 막는다."""
    rows = [{**GATE, "I": -500}, {**GATE, "A": 2, "C": -2}, {**GATE, "A": 3, "C": 1.5}, {**GATE, "A": 4, "S": -150}]
    out = session.import_batch(workbook(rows), "negative.xlsx")
    assert any(e.startswith("7행 I열 Valve required torque: 0 이상이어야 함 (-500)") for e in out)
    assert any(e.startswith("8행 C열 Quantity: 1 이상의 정수여야 함 (-2)") for e in out)
    assert any(e.startswith("9행 C열 Quantity: 1 이상의 정수여야 함 (1.5)") for e in out)
    assert any(e.startswith("10행 S열 Torque: 0 이상이어야 함 (-150)") for e in out)
    assert len(out) == 4 and not any("가 없다" in e or "비어 있다" in e for e in out)        # 틀린 칸을 "없다"로 한 번 더 알리지 않는다
    assert not valves_done(session)
    b = read_batch(batch_bytes([GATE], safety={("Multi", "Isolating"): (-20,)}))
    assert any("Safety factor Multi · Isolating: 0 이상이어야 함" in e for e in b.errors) and b.safety == {}


def test_the_grid_refuses_negative_values_too(session) -> None:
    """격자 칸 · 폼도 같은 검사를 지난다 — 틀린 값은 ValueError이고 줄은 그대로다."""
    session.import_batch(workbook([GATE]), "gate.xlsx")
    before = session.project.lines[0]
    for field, value in (("seating_torque_nm", -5), ("seating_torque_nm", "nan"), ("quantity", "1.5"), ("quantity", 0),
                         ("sf_torque_pct", -1), ("number_of_turns", "1,5")):
        with pytest.raises(ValueError):
            session.edit_cell("1", field, value)
    for name, value in (("voltage_v", -380), ("voltage_v", 0), ("min_starts_per_hour", -1)):
        with pytest.raises(InputError):
            session.set_input("1", name, value)
    assert session.project.lines[0] == before and session.line_inputs("1") == {}
    session.set_input("1", "stroke_time_tolerance_max_pct", -10)           # 위 끝이 요구 시간의 90 % — 쓰는 값이다
    assert session.line_inputs("1") == {"stroke_time_tolerance_max_pct": -10.0}


def test_a_percent_sign_that_is_only_text_in_the_format_does_not_scale() -> None:
    """서식 `0"%"`는 20을 '20%'로 보이기만 한다 — 2000 %로 읽지 않는다. 진짜 % 서식(0.2)만 100배 한다."""
    fmt = {f"S{FIRST_ROW}": '0"%"', f"U{FIRST_ROW}": "0.0%", f"BQ{FIRST_ROW}": '0" %"', f"BR{FIRST_ROW}": "0%"}
    b = read_batch(workbook([{**GATE, "S": 20, "U": 0.2, "BQ": 25, "BR": 0.4}], fmt=fmt))
    assert (b.lines[0].sf_torque_pct, b.lines[0].sf_thrust_pct) == (20.0, 20.0)
    assert (b.inputs["1"]["stroke_time_tolerance_min_pct"].value, b.inputs["1"]["stroke_time_tolerance_max_pct"].value) == (25, 40.0)


def test_text_in_a_percent_formatted_cell_is_not_scaled() -> None:
    """% 서식 칸에 글자로 적힌 "20"은 엑셀이 0.2로 저장한 값이 아니다 — 100배 하지 않는다(진짜 숫자만 곱한다)."""
    fmt = {f"S{FIRST_ROW}": "0%", f"U{FIRST_ROW}": "0%", f"BQ{FIRST_ROW}": "0%"}
    b = read_batch(workbook([{**GATE, "S": "20", "U": 0.2, "BQ": "25"}], fmt=fmt))
    assert (b.lines[0].sf_torque_pct, b.lines[0].sf_thrust_pct) == (20.0, 20.0) and b.errors == []
    assert b.inputs["1"]["stroke_time_tolerance_min_pct"].value == "25"


def test_a_formula_without_a_computed_value_is_an_error_not_a_blank(session) -> None:
    """계산값이 저장되지 않은 수식 칸(엑셀이 아닌 도구가 만든 파일)은 빈 칸으로 읽힌다 — 값이 말없이 '요구 없음' · 기본값이
    되지 않게 칸 자리와 함께 알리고 [Match]를 막는다. 읽지 않는 칸(출력 열)의 수식은 묻지 않는다."""
    out = session.import_batch(workbook([{**GATE, "K": "=10*5", "AA": "=1+1"}]), "formula.xlsx")
    assert [e for e in out if "수식" in e] == [f"{FIRST_ROW}행 K열: 수식의 계산값이 파일에 없어 빈 칸으로 읽힘 — "
                                              "엑셀에서 열어 저장한 뒤 다시 가져오기"]
    assert not valves_done(session)
    out = session.import_batch(batch_bytes([GATE], settings={"Voltage [V]": "=380+60"}), "formula-settings.xlsx")
    assert any(e.startswith(f"{SETTINGS_SHEET} B") and "수식의 계산값이 파일에 없어 빈 칸으로 읽힘" in e for e in out) and not valves_done(session)
    many = [{**GATE, "A": i + 1, "K": "=10*5", "L": "=1+1"} for i in range(8)]
    out = [e for e in session.import_batch(workbook(many), "many.xlsx") if "수식" in e]
    assert len(out) == 11 and out[-1] == "수식의 계산값이 없는 칸이 6칸 더 있음"


def computed_empty(content: bytes, cell: str) -> bytes:
    """그 수식 칸을 엑셀이 빈 글자("")로 계산해 저장한 꼴로 바꾼다 — 형이 글(`t="str"`)이고 계산값이 빈 `<v>`다.
    openpyxl이 쓴 수식 칸은 형이 없다(계산되지 않은 수식)."""
    out = BytesIO()
    with zipfile.ZipFile(BytesIO(content)) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename.startswith("xl/worksheets/"):
                data = re.sub(rf'<c r="{cell}"([^>]*)>(<f>.*?</f>)(?:<v ?/>|<v></v>)'.encode(),
                              rf'<c r="{cell}"\1 t="str">\2<v></v>'.encode(), data)
            dst.writestr(item, data)
    return out.getvalue()


def test_a_formula_computed_to_an_empty_text_is_a_blank_not_an_error(session) -> None:
    """`=IF(…,"",…)`처럼 엑셀이 빈 글자로 계산한 수식 칸은 빈 칸이다 — 계산값이 없는 수식이 아니다. 오류로 막으면
    안내대로 엑셀에서 다시 저장해도 풀리지 않는다. 같은 파일의 계산되지 않은 수식은 그대로 알린다."""
    blank = '=IF(1=1,"","x")'
    content = computed_empty(workbook([{**GATE, "K": blank, "F": blank, "L": "=1+1"}]), f"K{FIRST_ROW}")
    out = session.import_batch(computed_empty(content, f"F{FIRST_ROW}"), "blank-formula.xlsx")
    assert [e for e in out if "수식" in e] == [f"{FIRST_ROW}행 L열: 수식의 계산값이 파일에 없어 빈 칸으로 읽힘 — "
                                              "엑셀에서 열어 저장한 뒤 다시 가져오기"]
    line = session.project.lines[0]
    assert (line.seating_thrust_kn, line.valve_class) == (None, None)


def test_a_settings_value_that_would_be_dropped_is_an_error(session) -> None:
    """Settings 시트의 값이 말없이 빠지지 않는다 — 이름을 지운 행의 값, 세로로 병합한 이름 아래의 행, 두 번 적은 이름은
    칸 자리와 함께 알리고 [Match]를 막는다(그대로 두면 그 값 없이 기본값으로 사이징한다)."""
    wb = load_workbook(BytesIO(batch_bytes([GATE], settings={"Voltage [V]": 440, "Frequency [Hz]": 60},
                                           safety={("Multi", "Isolating"): (30,), ("Multi", "Modulating"): (35, 15)})))
    st = wb[SETTINGS_SHEET]
    at = {(st[f"A{r}"].value, st[f"B{r}"].value if st[f"A{r}"].value in ("Multi", "Part") else None): r
          for r in range(1, st.max_row + 1)}
    volt, freq, multi = at["Voltage [V]", None], at["Frequency [Hz]", None], at["Multi", "Isolating"]
    st[f"A{volt}"] = None                                                 # 이름을 지웠다 — 값 440만 남는다
    st.merge_cells(f"A{multi}:A{multi + 1}")                              # Multi를 Isolating · Modulating 두 행에 병합
    last = st.max_row + 2
    st[f"A{last}"], st[f"B{last}"] = "Frequency [Hz]", 50                 # 같은 이름을 한 번 더
    st[f"A{last + 1}"], st[f"B{last + 1}"], st[f"C{last + 1}"] = "Part", "Isolating", 40
    st[f"A{last + 2}"], st[f"B{last + 2}"], st[f"C{last + 2}"] = "Part", "Isolating", 45
    buf = BytesIO()
    wb.save(buf)
    out = session.import_batch(buf.getvalue(), "dropped-settings.xlsx")
    assert out == session.project.batch_errors == [
        f"Settings A{multi}:A{multi + 1}: 병합된 칸 — 첫 칸 외에는 빈 칸으로 읽힘. 병합을 해제하고 행마다 입력",
        f"Settings B{volt}: 이름 없는 행에 값 있음 — A열에 설정 이름 입력",
        f"Settings A{last}: 설정 이름 'Frequency [Hz]' 중복 (B{freq}) — 한 행만 남기기",
        f"Settings A{last + 2}: 안전율 줄 Part · Isolating 중복 ({last + 1}행) — 한 행만 남기기"]
    assert session.settings.frequency_hz == "60" and session.settings.safety_for("Part", "Isolating").seating_pct == 40.0  # 먼저 적은 값
    assert not valves_done(session)


def test_a_blank_unit_cell_is_not_read_as_the_default_unit(session) -> None:
    """토크 · 힘 · 길이 단위 칸이 비면 값을 읽을 단위를 알 수 없음 — 오류. 무게 · rim pull은 기본 단위로 보고 알린다."""
    wb = load_workbook(BytesIO(workbook([GATE])))
    wb["Table"]["W2"], wb["Table"]["S3"] = None, None
    buf = BytesIO()
    wb.save(buf)
    out = session.import_batch(buf.getvalue(), "units.xlsx")
    assert any(e.startswith("W2: Torque 단위 칸 비어 있음") for e in session.project.batch_errors) and not valves_done(session)
    assert any(e.startswith("S3: Mass 단위 칸이 비어 있어 기본 단위(kg)로 처리") for e in out) and len(session.project.batch_errors) == 1


def test_the_settings_sheet_is_found_whatever_its_capitals_and_blanks(session) -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], settings={"Voltage [V]": 440})))
    wb[SETTINGS_SHEET].title = "settings "
    buf = BytesIO()
    wb.save(buf)
    assert session.import_batch(buf.getvalue(), "sheet-name.xlsx") == [] and session.settings.voltage_v == 440.0


def test_a_number_in_a_list_cell_is_reported_and_does_not_stop_the_import(session) -> None:
    """Control type 칸에 5가 오면 멈추지 않는다 — 그 칸 자리로 알리고, 나머지는 다 들어온다(반쯤 바뀐 배치가 남지 않는다)."""
    out = session.import_batch(workbook([{**GATE, "BO": 5}, {**GATE, "A": 2, "BK": 440}]), "list.xlsx")
    assert any(e.startswith("7행 BO열 Control type: 5 — 마스터 데이터에 없음") for e in out)
    assert len(session.project.lines) == 2 and session.line_inputs("2") == {"voltage_v": 440.0} and not valves_done(session)


def test_an_import_that_stops_leaves_the_batch_as_it_was(session, monkeypatch) -> None:
    session.import_batch(workbook([GATE]), "first.xlsx")
    before = (session.settings, list(session.project.lines), dict(session.project.inputs), session.project.batch_file)

    def boom(name, value):
        raise RuntimeError("unexpected")
    monkeypatch.setattr(session, "_stored_input", boom)
    with pytest.raises(RuntimeError):
        session.import_batch(batch_bytes([{**GATE, "I": 900, "BK": 440}], settings={"Voltage [V]": 440}), "second.xlsx")
    assert (session.settings, session.project.lines, session.project.inputs, session.project.batch_file) == before


def test_a_blank_quantity_stays_blank_and_is_a_notice(session) -> None:
    """빈 칸 = 미확인 — 1로 바꾸지 않는다. 막지는 않는다(견적서를 낼 때 막는다)."""
    out = session.import_batch(workbook([{**GATE, "C": None}]), "quantity.xlsx")
    assert session.project.lines[0].quantity is None and valves_done(session)
    assert out == ["7행 (Line 1): Quantity 빈 칸 — 견적서를 만들려면 수량 입력 필요"]


def test_a_coupling_type_that_is_not_a_known_name_is_a_notice(session) -> None:
    """Coupling type 칸의 모르는 글자는 추측하지 않는다 — 가져올 때 칸 자리와 함께 알리고, 결과에는 Check로 남는다."""
    out = session.import_batch(workbook([{**GATE, "M": "Flanged"}, {**GATE, "A": 2, "M": "Bore and Square Key", "K": None}]), "m.xlsx")
    assert len(out) == 1 and out[0].startswith("7행 M열 Coupling type: 알 수 없는 이름 'Flanged'")
    assert valves_done(session) and session.requirement("1").coupling_type == "thrust"   # 추력 요구가 있다
    session.match()
    assert any(w.startswith("Coupling type") or "Coupling type" in w for w in session.result_lines()[0]["warnings"])
    assert not any("Coupling type" in w for w in session.result_lines()[1]["warnings"])


def test_a_header_that_differs_from_the_batch_is_a_notice(session) -> None:
    """다시 가져올 때 머리말은 배치 값이 남는다 — 파일과 다르면 알린다(고객이 다르면 고객 배수도 다르다)."""
    def with_header(quote: str, customer: str) -> bytes:
        wb = load_workbook(BytesIO(workbook([GATE])))
        wb["Table"]["D2"], wb["Table"]["I2"] = quote, customer
        buf = BytesIO()
        wb.save(buf)
        return buf.getvalue()
    assert session.import_batch(with_header("Q-001", "Customer A"), "a.xlsx") == []
    out = session.import_batch(with_header("Q-002", "Customer B"), "b.xlsx")
    assert len(out) == 1 and "Quote Number 'Q-001'(파일 'Q-002')" in out[0] and "Customer 'Customer A'(파일 'Customer B')" in out[0]
    assert session.project.header["quote_number"] == "Q-001" and session.project.customer == "Customer A"
    assert session.project.batch_issues == out and valves_done(session)


def test_an_input_header_that_differs_from_the_form_is_a_notice() -> None:
    """A–V 머리 글이 양식과 다르면 알린다 — 값은 열 자리로 읽으므로 열이 밀린 파일이면 다른 값이 들어온다."""
    wb = load_workbook(BytesIO(workbook([GATE])))
    wb["Table"]["K6"] = "Modulating torque [Nm]"
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    assert b.errors == [] and len(b.issues) == 1 and b.issues[0].startswith("K6 열 제목이 'Modulating torque [Nm]' — 양식은 'Valve required thrust'.")
    assert read_batch(workbook([GATE])).issues == []


def test_dropdowns_in_the_form_refuse_other_values() -> None:
    wb = load_workbook(BytesIO(template_bytes()))
    assert all(dv.showErrorMessage for ws in wb.worksheets for dv in ws.data_validations.dataValidation)


def _shape(wb) -> dict:
    """양식의 꼴 — 시트마다 칸 값 · 드롭다운 · 숨긴 열."""
    return {ws.title: {"cells": {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None},
                       "dropdowns": sorted((str(dv.sqref), dv.formula1) for dv in ws.data_validations.dataValidation),
                       "hidden": sorted(k for k, d in ws.column_dimensions.items() if d.hidden)} for ws in wb.worksheets}


def test_committed_templates_match_the_generators() -> None:
    """templates/의 두 파일은 지금 코드가 만드는 양식과 같다 — 양식을 고치면 tools/make_templates.py를 다시 돌린다."""
    from tools import make_templates
    for name, made in ((make_templates.BLANK, template_bytes()), (make_templates.EXAMPLE, make_templates.example_bytes())):
        assert _shape(load_workbook(ROOT / "templates" / name)) == _shape(load_workbook(BytesIO(made))), name
    shape = _shape(load_workbook(BytesIO(template_bytes())))
    assert list(shape) == [VALVES_SHEET, SETTINGS_SHEET] and shape[VALVES_SHEET]["hidden"] == []
    cells = shape[SETTINGS_SHEET]["cells"]
    first = next(int(ref[1:]) for ref, value in cells.items() if ref[0] == "A" and value == SETTINGS_HEAD[0]) + 1
    assert [cells[f"A{first + i}"].split(" [")[0] for i in range(len(SETTINGS_ROWS))] == [c.label for c, _ in SETTINGS_ROWS]
    filled = [ref for ref in cells if ref[0] == "B" and int(ref[1:]) < first + len(SETTINGS_ROWS) and int(ref[1:]) != first - 1]
    assert filled == [], "양식은 견적 머리말과 Value를 비워서 낸다"
    assert read_batch(template_bytes()).safety == {}


# ── 입력 양식 (시트 Valves) — 열은 자리가 아니라 머리 이름으로 읽는다 ──
VALVE = {"Valve tag": "GV-101", "Quantity": 2, "Type": "Gate", "Size": "8in", "Valve required torque": 500, "Valve required thrust": 100,
         "Coupling dimension": 40, "Turns": 30, "Stroke time": 60}


def saved(wb) -> bytes:
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_the_blank_form_has_sixteen_valve_columns_and_nothing_else() -> None:
    """빈 양식의 시트 Valves — 도움말 한 줄 + 머리 한 줄(밸브 값 16칸)이 전부다. 채우지 않은 양식은 줄도 오류도 없다.
    단위는 머리 글에 있고 머리 칸에서 고른다. MAST 두 칸은 밸브 요구 토크 · 추력 바로 뒤다."""
    ws = load_workbook(BytesIO(template_bytes()))[VALVES_SHEET]
    assert [str(c.value).partition(" [")[0] for c in ws[TEMPLATE_HEAD_ROW]] == [
        "Valve tag", "Quantity", "Type", "Size", "Class", "Turn type", "Valve required torque", "Valve required thrust",
        "MAST torque", "MAST thrust", "Coupling dimension", "Stroke length", "Stem pitch", "Stem starts", "Turns", "Stroke time"]
    assert len(TEMPLATE_COLUMNS) == 16 and (ws.max_row, ws.max_column, TEMPLATE_HEAD_ROW) == (2, 16, 2) and not ws.merged_cells.ranges
    picks = {str(dv.sqref): dv.formula1 for dv in ws.data_validations.dataValidation}
    assert picks["G2"] == '"Valve required torque [Nm],Valve required torque [kgf.m],Valve required torque [lbf.ft]"'
    assert picks["I2"] == '"MAST torque [Nm],MAST torque [kgf.m],MAST torque [lbf.ft]"'
    assert picks["F3:F502"] == '"Multi,Part,Linear"' and sorted(picks) == ["F3:F502", "G2", "H2", "I2", "J2", "K2", "L2", "M2"]
    b = read_batch(template_bytes())
    assert (b.lines, b.errors, b.issues, b.inputs, b.settings) == ([], [], [], {}, {})
    assert len({c.label for c in NAMED_COLUMNS}) == len(NAMED_COLUMNS), "열 이름은 겹치지 않는다"


def test_the_same_values_read_the_same_from_the_valves_form_and_the_sst_table() -> None:
    """같은 값을 입력 양식(머리 이름)과 SST 표(열 자리)에 적으면 읽은 것이 같다 — 줄 · 줄 설정 · 단위 · 머리말 · Settings."""
    named = {"Line ID": 1, "Valve tag": "GV-101", "Quantity": 2, "Type": "Gate", "Size": "8in", "Class": "150", "Turn type": "Multi",
             "Valve required torque": 500, "Valve required thrust": 100, "Coupling type": "Thrust Base - Threaded",
             "Coupling dimension": 40, "Stroke length": 300, "Stem pitch": 10, "Stem starts": 1, "Stroke time": 60,
             "Safety factor torque [%]": 20, "Safety factor thrust [%]": 20, "MAST torque [Nm]": 900, "Voltage [V]": 440,
             "Requires gearbox": "No", "Time − [%]": 25}
    lettered = {"A": 1, "B": "GV-101", "C": 2, "D": "Gate", "E": "8in", "F": "150", "BH": "Multi", "I": 500, "K": 100,
                "M": "Thrust Base - Threaded", "N": 40, "P": 300, "BX": 10, "BY": 1, "Q": 60, "S": 20, "U": 20, "G": 900, "BK": 440,
                "BU": "No", "BQ": 25}
    settings = {"Frequency [Hz]": 50}
    new, old = read_batch(valves_bytes([named], settings)), read_batch(batch_bytes([lettered], settings))
    assert new.errors == old.errors == [] and new.issues == old.issues == []
    assert new.lines == old.lines and new.units == old.units and new.header == old.header and new.safety == old.safety
    assert ({k: c.value for k, c in new.inputs["1"].items()} == {k: c.value for k, c in old.inputs["1"].items()}
            == {"turn_type": "Multi", "voltage_v": 440, "requires_gearbox": "No", "stroke_time_tolerance_min_pct": 25})
    assert {k: c.value for k, c in new.settings.items()} == {k: c.value for k, c in old.settings.items()} == {"frequency_hz": 50}


def test_columns_are_found_by_name_whatever_their_order(session) -> None:
    """열을 통째로 옮기고, 안 쓰는 열과 도움말 줄을 지워도 같은 줄이 읽힌다 — 시트에는 머리 줄과 값뿐이라 깨질 칸이 없다.
    Line ID 열이 없으면 줄 차례대로 번호가 붙는다(알리지 않는다). 줄 설정 칸은 그 파일에서의 칸 자리로 알린다."""
    wb = load_workbook(BytesIO(valves_bytes([VALVE, {**VALVE, "Valve tag": "GV-102", "Turn type": "Part", "Turns": 0.25}])))
    ws = wb[VALVES_SHEET]
    plain = read_batch(saved(wb))
    assert [ln.line_id for ln in plain.lines] == ["1", "2"] and (plain.errors, plain.issues) == ([], [])
    assert plain.inputs == {"2": plain.inputs["2"]} and plain.inputs["2"]["turn_type"].where == "4행 F열 Turn type"
    for r in range(1, TEMPLATE_HEAD_ROW + 3):                    # Valve tag(A)와 Valve required torque(G) 열을 맞바꾼다
        ws[f"A{r}"].value, ws[f"G{r}"].value = ws[f"G{r}"].value, ws[f"A{r}"].value
    ws.delete_cols(5)                                            # Class — 안 쓰는 열을 지운다
    ws.delete_rows(TEMPLATE_HEAD_ROW - 1)                        # 도움말 줄을 지운다
    moved = read_batch(saved(wb))
    assert moved.lines == plain.lines and (moved.errors, moved.issues) == ([], [])
    assert moved.inputs["2"]["turn_type"].where == "3행 E열 Turn type"
    assert session.import_batch(saved(wb), "moved.xlsx") == [] and session.settings_for("2").turn_type == "Part"
    assert session.settings_for("1").turn_type == "Multi" and session.line_inputs("1") == {}


def test_a_column_added_by_name_is_read_and_a_wrong_value_is_reported_with_its_cell(session) -> None:
    """양식에 없는 열도 이름을 적어 더하면 읽힌다 — 드문 밸브 값(Safety factor · Coupling type)과 그 줄만 다른 조건(Voltage …).
    틀린 값은 말없이 기본값이 되지 않는다: 칸 자리와 이유를 알리고 [Match]를 막는다."""
    rows = [{**VALVE, "Safety factor torque [%]": 20, "Coupling type": "thrust", "Voltage [V]": 440, "Requires gearbox": "yes"},
            {**VALVE, "Valve tag": "GV-102"}]
    assert session.import_batch(valves_bytes(rows), "added.xlsx") == []
    one, two = session.project.lines
    assert (one.sf_torque_pct, one.coupling_type, one.quantity, two.sf_torque_pct, two.coupling_type) == (20.0, "thrust", 2.0, None, None)
    assert session.line_inputs("1") == {"voltage_v": 440.0, "requires_gearbox": "Yes"} and session.line_inputs("2") == {}
    out = session.import_batch(valves_bytes([{**VALVE, "Valve required torque": "abc", "Quantity": 1.5, "Turn type": "Half",
                                              "Voltage [V]": "x"}]), "bad.xlsx")
    assert any(e.startswith("3행 G열 Valve required torque: 숫자 아님") for e in out)
    assert any(e.startswith("3행 B열 Quantity: 1 이상의 정수여야 함 (1.5)") for e in out)
    assert any(e.startswith("3행 F열 Turn type: 'Half' 선택 불가") for e in out)
    assert any(e.startswith("3행 Q열 Voltage: 숫자 아님") for e in out)
    assert len(out) == 4 and not valves_done(session)


def test_a_header_that_is_not_a_column_name_is_an_error_when_the_column_has_values() -> None:
    """오타 난 머리 · 머리 없는 열 · 같은 머리 둘 — 그 열의 값이 말없이 버려지지 않는다. 값이 없는 열의 모르는 머리는 넘어간다."""
    wb = load_workbook(BytesIO(valves_bytes([VALVE])))
    ws = wb[VALVES_SHEET]
    ws["H2"], ws["Q2"], ws["Q3"], ws["R3"], ws["S2"], ws["T2"], ws["T3"] = "Thrust [kN]", "Turns", 12, "note", "Remarks", "Size", "DN50"
    b = read_batch(saved(wb))
    assert b.errors == ["H2: 알 수 없는 열 이름 'Thrust [kN]' — 그 열의 값을 읽지 못함",
                        "Q2: 열 제목 'Turns' 중복 (O2에도 있음) — 한 열만 남기고 삭제 필요",
                        "R열: 2행 열 제목 없이 값만 있음 — 열 제목을 입력하거나 값을 삭제",
                        "T2: 열 제목 'Size' 중복 (D2에도 있음) — 한 열만 남기고 삭제 필요",
                        "입력할 수 있는 열 이름: " + " · ".join(c.label for c in NAMED_COLUMNS)]
    assert b.lines[0].seating_thrust_kn is None and b.lines[0].number_of_turns == 30.0 and b.lines[0].valve_size == "8in"
    ws = load_workbook(BytesIO(valves_bytes([VALVE])))
    ws[VALVES_SHEET]["G2"] = "Torque [Nm]"
    with pytest.raises(ValueError, match="입력 양식이 아님: 시트 'Valves'의 제목 행에 'Valve required torque' 열 필요"):
        read_batch(saved(ws))


def test_units_are_read_from_the_headers(session) -> None:
    """단위는 머리 글의 [ ] 안이다 — 열을 옮기면 같이 간다. 값이 든 열의 단위가 없거나, 모르는 단위거나, 같은 종류의 열끼리 다르면
    오류다. 값이 없는 열(비워 둔 MAST 칸 — 양식의 머리는 Nm · kN이다)의 단위는 따지지 않는다: 잘못 읽을 값이 없다.
    결과에만 쓰는 단위(무게 · rim pull)는 그 배치의 것이 남는다. 단위가 정해진 열에 다른 단위를 적으면 오류다."""
    session.apply_settings(session.settings.with_(units=Units(mass="lb", rim_pull="lbf")))
    row = {"Valve tag": "GV-1", "Quantity": 1, "Valve required torque [kgf.m]": 50, "Valve required thrust [kgf]": 1000,
           "Coupling dimension [in]": 2, "Stroke length [in]": 16, "Stem pitch [in]": 0.25, "Stem starts": 2, "Stroke time": 60}
    assert session.import_batch(valves_bytes([row]), "units.xlsx") == []
    line = session.project.lines[0]
    assert (line.seating_torque_nm, line.seating_thrust_kn) == (pytest.approx(490), pytest.approx(9.8))
    assert (line.coupling_dimension_mm, line.stem_pitch_mm, line.turns) == (pytest.approx(50.8), pytest.approx(6.35), pytest.approx(32))
    assert session.settings.units == Units(length="in", mass="lb", force="kgf", rim_pull="lbf", torque="kgf.m")
    mast = read_batch(valves_bytes([{**row, "MAST torque": 90, "MAST thrust [kgf]": 2000}]))    # 값을 적은 MAST 칸은 단위가 같아야 한다
    assert mast.errors == ["I2: 열 제목 'MAST torque [Nm]'의 단위가 G2(kgf.m)와 다름 — Torque 단위는 한 가지로 통일 필요"]
    assert mast.lines[0].mast_thrust_kn == pytest.approx(19.6)
    empty = load_workbook(BytesIO(valves_bytes([{"Valve tag": "BV-1", "Valve required torque [kgf.m]": 50, "Stroke time": 30}])))
    empty[VALVES_SHEET]["I2"] = "MAST torque"                    # 값이 없는 열 — 단위가 없어도, 다른 단위(H2 kN · J2 kN)여도 막지 않는다
    b = read_batch(saved(empty))
    assert b.errors == [] and (b.units.torque, b.units.force) == ("kgf.m", "kN")
    bad = {**row, "Valve required torque": 50, "Valve required thrust [ton]": 1, "Stroke length [mm]": 400, "Stroke time [min]": 1}
    wb = load_workbook(BytesIO(valves_bytes([bad])))
    wb[VALVES_SHEET]["G2"] = "Valve required torque"
    b = read_batch(saved(wb))
    assert b.errors == [
        "G2: 열 제목 'Valve required torque'에 단위 없음 — 값을 읽을 단위를 알 수 없음 "
        "('Valve required torque [Nm]'처럼 Nm · kgf.m · lbf.ft 중 하나 입력)",
        "H2: 열 제목 'Valve required thrust [ton]'의 단위 'ton' — 알 수 없는 단위 (kN · kgf · lbf 중 하나 입력)",
        "L2: 열 제목 'Stroke length [mm]'의 단위가 K2(in)와 다름 — Length 단위는 한 가지로 통일 필요",
        "P2: 열 제목 'Stroke time [min]' — Stroke time에 사용할 수 있는 단위: sec"]


def test_merged_cells_and_uncomputed_formulas_are_found_in_the_valves_form() -> None:
    """병합 칸 · 계산값 없는 수식 — SST 표에서와 같은 검사가 그 파일의 줄 자리 · 읽는 열에서 돈다."""
    rows = [VALVE, {**VALVE, "Valve tag": "GV-102", "Valve required thrust": None}]
    wb = load_workbook(BytesIO(valves_bytes(rows)))
    ws = wb[VALVES_SHEET]
    ws.merge_cells("H3:H4")
    ws["O3"] = "=10*3"
    b = read_batch(saved(wb))
    assert any(e.startswith("H3:H4: 병합된 칸") for e in b.errors)
    assert any(e.startswith("3행 O열: 수식의 계산값이 파일에 없어 빈 칸으로 읽힘") for e in b.errors) and len(b.errors) == 2


def test_the_quote_header_is_on_the_settings_sheet(session) -> None:
    """입력 양식의 견적 머리말(Quote Number · Customer …)은 Settings 시트에 적는다 — 배치에 값이 없으면 파일 값이 들어온다."""
    b = read_batch(valves_bytes([VALVE], {"Quote Number": "Q-1", "Customer": "Example customer", "Revision #": 2}))
    assert b.errors == [] and (b.header["quote_number"], b.header["customer"], b.header["revision"], b.header["created"]) == (
        "Q-1", "Example customer", "2", None)
    session.import_batch(valves_bytes([VALVE], {"Customer": "Example customer"}), "customer.xlsx")
    assert session.project.customer == "Example customer"


def test_an_error_value_or_a_date_in_a_text_cell_is_an_error_not_a_text(session) -> None:
    """글 칸(태그 · Size · Class …)의 수식 오류 값(#N/A)과 엑셀이 날짜로 바꾼 값('3/4' → 3월 4일)은 글자 그대로 들이지 않는다 —
    칸 자리와 함께 알리고 [Match]를 막는다. 머리말도 같다. Created만 날짜를 받고, 시각 없이 적는다."""
    line = {"Valve tag": datetime(2026, 1, 2), "Type": "Gate", "Size": datetime(2026, 3, 4), "Class": "#N/A",
            "Valve required torque [Nm]": 500, "Turns": 30, "Stroke time [sec]": 60}
    content = valves_bytes([line], settings={"Quote Number": datetime(2026, 12, 24), "Customer": "#REF!", "Created": datetime(2026, 12, 17)})
    b = read_batch(content)
    assert b.errors == [
        "3행 A열 Valve tag: 날짜로 저장된 값 (2026-01-02) — 셀 서식을 텍스트로 변경한 뒤 다시 입력",
        "3행 D열 Size: 날짜로 저장된 값 (2026-03-04) — 셀 서식을 텍스트로 변경한 뒤 다시 입력",
        "3행 E열 Class: 수식 오류 값 (#N/A) — 수정한 뒤 다시 가져오기",
        "Settings B5 Quote Number: 날짜로 저장된 값 (2026-12-24) — 셀 서식을 텍스트로 변경한 뒤 다시 입력",
        "Settings B7 Customer: 수식 오류 값 (#REF!) — 수정한 뒤 다시 가져오기"]
    assert (b.lines[0].valve_tag, b.lines[0].valve_size, b.lines[0].valve_class) == (None, None, None)
    assert (b.header["quote_number"], b.header["customer"], b.header["created"]) == (None, None, "2026-12-17")
    session.import_batch(content, "dates.xlsx")
    assert not valves_done(session)
    table = read_batch(workbook([{**GATE, "B": datetime(2026, 1, 2), "F": "#DIV/0!"}]))       # SST 표 꼴도 같다
    assert [e.split(" — ")[0] for e in table.errors] == ["7행 B열 Valve tag: 날짜로 저장된 값 (2026-01-02)", "7행 F열 Class: 수식 오류 값 (#DIV/0!)"]


def test_a_zero_stroke_time_turns_or_stroke_length_is_reported_with_its_cell(session) -> None:
    """Stroke time · Turns · Stroke length의 0은 밸브의 값이 될 수 없다(0초 · 0회전) — 그대로 두면 모든 조합이 말없이 No match가 되거나
    "값 없음"으로 읽힌다. 칸 자리와 함께 알리고 막는다. 격자 칸도 같은 검사를 지난다. 추력 0은 실제 0이다(그대로 받는다)."""
    out = session.import_batch(workbook([{**GATE, "O": 0, "P": 0, "Q": 0}]), "zero.xlsx")
    assert [e.split(" — ")[0] for e in out] == ["7행 O열 Turns: 0보다 커야 함 (0)", "7행 P열 Stroke length: 0보다 커야 함 (0)",
                                                "7행 Q열 Stroke time: 0보다 커야 함 (0)"]
    assert not valves_done(session)
    assert session.import_batch(workbook([{**GATE, "K": 0}]), "gate.xlsx") == [] and session.project.lines[0].seating_thrust_kn == 0.0
    for field in ("stroke_time_s", "number_of_turns", "stroke_length_mm"):
        with pytest.raises(ValueError, match="0보다 커야 함"):
            session.edit_cell("1", field, 0)
    assert (session.project.lines[0].stroke_time_s, session.project.lines[0].number_of_turns) == (60.0, 30.0)
