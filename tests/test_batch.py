"""입력 엑셀 가져오기 — 값이 말없이 '요구 없음' · 기본값이 되거나 한 줄이 다른 줄을 덮지 않는다 (리뷰 반영 2026-12-02).
줄 설정 열(BH–BW)과 Settings 시트는 격자 칸과 같은 검증을 지나고, 틀린 칸은 그 칸 자리와 함께 알린다."""

from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import (
    FIRST_ROW, LINE_COLUMNS, SETTINGS_ROWS, SETTINGS_SHEET, STEM_COLUMNS, new_table_sheet, read_batch, template_bytes,
)
from sizing.domain.requirement import InputError, number_of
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
    assert any(i.startswith("BX6 머리는 'Stem pitch [mm]'인데 단위 칸 S2는 in다") for i in b.issues)


def test_a_wrong_stem_value_is_reported_with_its_cell_and_blocks_match(session) -> None:
    """Pitch 0 · Starts 1.5는 나누는 수가 못 된다 — 칸 자리와 함께 알리고 막는다. 격자 칸도 같은 검사를 지난다."""
    out = session.import_batch(workbook([{**GATE, "BX": 0, "BY": 1.5}]), "bad.xlsx")
    assert any(e.startswith("7행 BX열 Stem pitch: 0보다 커야 한다 (0)") for e in out)
    assert any(e.startswith("7행 BY열 Stem starts: 1 이상의 정수여야 한다 (1.5)") for e in out)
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
    assert any(e.startswith("BX열: 6행 머리가 없는데 값이 있다 — 스템 열이면") for e in b.errors)
    assert any(e.startswith("BY6: 머리가 'Starts per turn'다 — 스템 열은 'Stem starts'여야 한다") for e in b.errors)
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
    """'1,5'를 15로, '1.234,5'를 1.2345로 읽지 않는다 — 천 단위 쉼표만 받는다. NaN · 무한대 · 참 거짓도 숫자가 아니다."""
    assert (number_of("1,234.5"), number_of(" 12 "), number_of("1e3"), number_of(""), number_of(None)) == (1234.5, 12.0, 1000.0, None, None)
    for bad in ("1,5", "1.234,5", "12,34", "nan", "inf", "1_000", "100 kN", True, float("nan")):
        with pytest.raises(ValueError):
            number_of(bad)
    b = read_batch(workbook([{**GATE, "I": "1,5", "K": "1,250"}]))
    assert any(e.startswith("7행 I열 Valve required torque: 숫자로 읽을 수 없다") for e in b.errors)
    assert b.lines[0].seating_torque_nm is None and b.lines[0].seating_thrust_kn == 1250.0


def test_negative_values_and_a_fractional_quantity_block_match(session) -> None:
    """음수 토크 · 음수 안전율 · 수량 −2 · 1.5는 금액까지 그대로 가지 않는다 — 칸 자리와 함께 알리고 [Match]를 막는다."""
    rows = [{**GATE, "I": -500}, {**GATE, "A": 2, "C": -2}, {**GATE, "A": 3, "C": 1.5}, {**GATE, "A": 4, "S": -150}]
    out = session.import_batch(workbook(rows), "negative.xlsx")
    assert any(e.startswith("7행 I열 Valve required torque: 0 이상이어야 한다 (-500)") for e in out)
    assert any(e.startswith("8행 C열 Quantity: 1 이상의 정수여야 한다 (-2)") for e in out)
    assert any(e.startswith("9행 C열 Quantity: 1 이상의 정수여야 한다 (1.5)") for e in out)
    assert any(e.startswith("10행 S열 Torque: 0 이상이어야 한다 (-150)") for e in out)
    assert len(out) == 4 and not any("가 없다" in e or "비어 있다" in e for e in out)        # 틀린 칸을 "없다"로 한 번 더 알리지 않는다
    assert not valves_done(session)
    b = read_batch(batch_bytes([GATE], safety={("Multi", "Isolating"): (-20,)}))
    assert any("Safety factor Multi · Isolating: 0 이상이어야 한다" in e for e in b.errors) and b.safety == {}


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
    assert [e for e in out if "수식" in e] == [f"{FIRST_ROW}행 K열: 수식의 계산값이 파일에 없다 — 빈 칸으로 읽힌다. "
                                              "엑셀에서 열어 저장한 뒤 다시 가져온다"]
    assert not valves_done(session)
    out = session.import_batch(batch_bytes([GATE], settings={"Voltage [V]": "=380+60"}), "formula-settings.xlsx")
    assert any(e.startswith(f"{SETTINGS_SHEET} B") and "수식의 계산값이 파일에 없다" in e for e in out) and not valves_done(session)
    many = [{**GATE, "A": i + 1, "K": "=10*5", "L": "=1+1"} for i in range(8)]
    out = [e for e in session.import_batch(workbook(many), "many.xlsx") if "수식" in e]
    assert len(out) == 11 and out[-1] == "수식의 계산값이 없는 칸이 6칸 더 있다"


def test_a_blank_unit_cell_is_not_read_as_the_default_unit(session) -> None:
    """토크 · 힘 · 길이 단위 칸이 비면 값을 어떤 단위로 읽을지 모른다 — 오류. 무게 · rim pull은 기본 단위로 보고 알린다."""
    wb = load_workbook(BytesIO(workbook([GATE])))
    wb["Table"]["W2"], wb["Table"]["S3"] = None, None
    buf = BytesIO()
    wb.save(buf)
    out = session.import_batch(buf.getvalue(), "units.xlsx")
    assert any(e.startswith("W2: Torque 단위 칸이 비어 있다") for e in session.project.batch_errors) and not valves_done(session)
    assert any(e.startswith("S3: Mass 단위 칸이 비어 kg로 보았다") for e in out) and len(session.project.batch_errors) == 1


def test_the_settings_sheet_is_found_whatever_its_capitals_and_blanks(session) -> None:
    wb = load_workbook(BytesIO(batch_bytes([GATE], settings={"Voltage [V]": 440})))
    wb[SETTINGS_SHEET].title = "settings "
    buf = BytesIO()
    wb.save(buf)
    assert session.import_batch(buf.getvalue(), "sheet-name.xlsx") == [] and session.settings.voltage_v == 440.0


def test_a_number_in_a_list_cell_is_reported_and_does_not_stop_the_import(session) -> None:
    """Control type 칸에 5가 오면 멈추지 않는다 — 그 칸 자리로 알리고, 나머지는 다 들어온다(반쯤 바뀐 배치가 남지 않는다)."""
    out = session.import_batch(workbook([{**GATE, "BO": 5}, {**GATE, "A": 2, "BK": 440}]), "list.xlsx")
    assert any(e.startswith("7행 BO열 Control type: 5은 원본에 없다") for e in out)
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
    assert out == ["7행 (Line 1): Quantity가 비어 있다 — 견적서는 수량을 채워야 낸다"]


def test_a_coupling_type_that_is_not_a_known_name_is_a_notice(session) -> None:
    """Coupling type 칸의 모르는 글자는 추측하지 않는다 — 가져올 때 칸 자리와 함께 알리고, 결과에는 Check로 남는다."""
    out = session.import_batch(workbook([{**GATE, "M": "Flanged"}, {**GATE, "A": 2, "M": "Bore and Square Key", "K": None}]), "m.xlsx")
    assert len(out) == 1 and out[0].startswith("7행 M열 Coupling type: 'Flanged'은 아는 이름이 아니다")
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
    assert b.errors == [] and len(b.issues) == 1 and b.issues[0].startswith("K6 머리가 'Modulating torque [Nm]'다 — 양식은 'Valve required thrust'이다")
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
    assert list(shape) == ["Table", SETTINGS_SHEET] and "X" in shape["Table"]["hidden"] and "W" not in shape["Table"]["hidden"]
    cells = shape[SETTINGS_SHEET]["cells"]
    assert [cells[f"A{5 + i}"].split(" [")[0] for i in range(len(SETTINGS_ROWS))] == [c.label for c, _ in SETTINGS_ROWS]
    assert all(cells.get(f"B{5 + i}") is None for i in range(len(SETTINGS_ROWS))), "양식은 Value를 비워서 낸다"
    assert read_batch(template_bytes()).safety == {}
