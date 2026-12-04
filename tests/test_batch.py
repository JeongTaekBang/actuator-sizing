"""입력 엑셀 가져오기 — 값이 말없이 '요구 없음' · 기본값이 되거나 한 줄이 다른 줄을 덮지 않는다 (리뷰 반영 2026-12-02).
줄 설정 열(BH–BW)과 Settings 시트는 격자 칸과 같은 검증을 지나고, 틀린 칸은 그 칸 자리와 함께 알린다."""

from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import FIRST_ROW, LINE_COLUMNS, SETTINGS_ROWS, SETTINGS_SHEET, new_table_sheet, read_batch, template_bytes
from sizing.service import LINE_INPUTS, SafetyFactor, SizingSession, Units
from tests.conftest import GATE, batch_bytes

ROOT = Path(__file__).resolve().parents[1]


def workbook(lines: list[dict], fmt: dict[str, str] | None = None, merge: str | None = None) -> bytes:
    """SST Batch 표 꼴. fmt: 칸 → 숫자 서식, merge: 병합할 칸 범위."""
    wb = load_workbook(BytesIO(template_bytes()))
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
    assert any("K열" in e and "숫자로 읽을 수 없다" in e for e in out)
    assert session.project.batch_errors and not valves_done(session)


def test_merged_cells_block_step_2(session) -> None:
    """병합된 칸은 첫 칸 말고는 빈 칸으로 읽힌다 — 오류로 알리고 막는다."""
    rows = [GATE, {**GATE, "A": 2, "B": "GV-102", "K": None}, {**GATE, "A": 3, "B": "GV-103", "K": None}]
    out = session.import_batch(workbook(rows, merge=f"K{FIRST_ROW}:K{FIRST_ROW + 2}"), "merged.xlsx")
    assert any("병합" in e and f"K{FIRST_ROW}" in e for e in out) and not valves_done(session)


def test_duplicate_line_ids_block_step_2(session) -> None:
    """결과는 줄 ID로 저장된다 — 겹치면 한 줄이 다른 줄을 덮으므로 막는다."""
    out = session.import_batch(workbook([GATE, {**GATE, "B": "GV-999", "I": 3000}]), "dup.xlsx")
    assert any("Line ID 1가 겹친다" in e for e in out) and not valves_done(session)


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
    assert any(e.startswith("7행 BK열 Voltage: 숫자로 읽을 수 없다") for e in out)
    assert any(e.startswith("7행 BI열 Duty: Sometimes은 고를 수 있는 값이 아니다") for e in out)
    assert any(e.startswith("7행 BS열 Actuator ranges: ZZ은 원본에 없다") for e in out)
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
    assert any(e.startswith("Settings B7 Phase: 2은 고를 수 있는 값이 아니다") for e in out)
    assert any("Flange: F99은 원본에 없다" in e for e in out)
    assert any(e.startswith("Settings A30: 'Volt'는 설정 이름이 아니다") for e in out)
    assert session.settings.phase == "3" and not valves_done(session)


def test_a_safety_factor_that_is_not_a_number_is_an_error() -> None:
    b = read_batch(batch_bytes([GATE], safety={("Part", "Isolating"): ("high", 10)}))
    assert any(e.startswith("Settings C") and "Safety factor Part · Isolating: 숫자로 읽을 수 없다" in e for e in b.errors)
    assert b.safety == {("Part", "Isolating"): {"modulating_pct": 10.0}}


def test_line_settings_are_read_only_under_their_headers() -> None:
    """머리 글이 다르거나 없는 열의 값은 말없이 버려지지 않는다 — 오류다."""
    wb = load_workbook(BytesIO(workbook([{**GATE, "BK": 440, "BL": 50}])))
    ws = wb["Table"]
    ws["BK6"], ws["BL6"] = "Volt", None
    buf = BytesIO()
    wb.save(buf)
    b = read_batch(buf.getvalue())
    assert any(e.startswith("BK6: 머리가 'Volt'다") for e in b.errors) and any(e.startswith("BL열: 6행 머리가 없는데 값이 있다") for e in b.errors)
    assert b.inputs == {}


def test_line_settings_without_valve_values_are_an_error() -> None:
    b = read_batch(workbook([GATE, {"BK": 440}]))
    assert any(e.startswith("8행: 밸브 값이 없는데 줄 설정") for e in b.errors) and len(b.lines) == 1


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
    assert list(shape) == ["Table", SETTINGS_SHEET] and "X" in shape["Table"]["hidden"] and "W" not in shape["Table"]["hidden"]
    cells = shape[SETTINGS_SHEET]["cells"]
    assert [cells[f"A{5 + i}"].split(" [")[0] for i in range(len(SETTINGS_ROWS))] == [c.label for c, _ in SETTINGS_ROWS]
    assert all(cells.get(f"B{5 + i}") is None for i in range(len(SETTINGS_ROWS))), "양식은 Value를 비워서 낸다"
    assert read_batch(template_bytes()).safety == {}
