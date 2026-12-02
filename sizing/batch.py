"""SST Batch 표 (시트 `Table`) — 밸브 입력(A–V)과 데이터시트 출력(W–BC)이 한 표에 있다 (docs/sst.md).

- 1–3행: 머리말(Quote Number · Revision # · Customer · Description · Assignee · Created)과 단위 칸
  (R2 Length=S2, T2 Force=U2, V2 Torque=W2, R3 Mass=S3, T3 RimPull=U3).
- 4–5행: 묶음 머리, 6행: 열 이름, 7행부터 줄.
- 입력 엑셀은 읽기만 한다. 값은 단위 칸을 읽어 안쪽 단위(N·m · kN · mm)로 바꾼다.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from sizing.domain.requirement import Units, ValveLine
from sizing.domain.units import force_to_kn, length_to_mm, torque_to_nm

SHEET = "Table"
HEADER_ROW = 6
FIRST_ROW = 7


@dataclass(frozen=True)
class Col:
    letter: str
    label: str
    unit: str = ""      # "torque" · "force" · "length" · "mass" · "rim" · 고정 단위 글자
    key: str = ""       # ValveLine 필드 또는 출력 값 이름


INPUT_COLUMNS: tuple[Col, ...] = (
    Col("A", "Line ID", key="line_id"), Col("B", "Valve tag", key="valve_tag"), Col("C", "Quantity", key="quantity"),
    Col("D", "Type", key="valve_type"), Col("E", "Size", key="valve_size"), Col("F", "Class", key="valve_class"),
    Col("G", "MAST torque", "torque", "mast_torque_nm"), Col("H", "MAST thrust", "force", "mast_thrust_kn"),
    Col("I", "Valve required torque", "torque", "seating_torque_nm"), Col("J", "Modulating torque", "torque", "modulating_torque_nm"),
    Col("K", "Valve required thrust", "force", "seating_thrust_kn"), Col("L", "Modulating thrust", "force", "modulating_thrust_kn"),
    Col("M", "Coupling type", key="coupling_type"), Col("N", "Coupling dimension", "length", "coupling_dimension_mm"),
    Col("O", "Turns ", key="number_of_turns"), Col("P", "Stroke length", "length", "stroke_length_mm"),
    Col("Q", "Stroke time", "sec", "stroke_time_s"), Col("R", ""),
    Col("S", "Torque", key="sf_torque_pct"), Col("T", "Modulating Torque", key="sf_modulating_torque_pct"),
    Col("U", "Thrust", key="sf_thrust_pct"), Col("V", "Modulating Thrust", key="sf_modulating_thrust_pct"),
)

OUTPUT_COLUMNS: tuple[Col, ...] = (
    Col("W", "Matching result", key="SizingResultExternal"), Col("X", "Actuator RPM", "rpm", "ActuatorSpeedRPM"),
    Col("Y", "Gearbox ratio", key="GearboxRatio"), Col("Z", ""),
    Col("AA", "Coupling type", key="CouplingType"), Col("AB", "Coupling max dimension", "length", "CouplingMaxDimension"),
    Col("AC", "Linear coupling diameter", "length", "LinearCouplingDiameter"),
    Col("AD", "Actuator weight", "mass", "ActuatorWeight"), Col("AE", "Gearbox weight", "mass", "GearboxWeight"),
    Col("AF", "Total weight", "mass", "CbWeight"), Col("AG", "Handwheel type", key="HandwheelType"),
    Col("AH", "Handwheel ratio", key="HandwheelRatio"), Col("AI", "Handwheel turns", key="ActuatorHandwheelTurnsResult"),
    Col("AJ", "Handwheel rim pull", "rim", "RimPullActuatorHandwheelResult"),
    Col("AK", "Rated stall torque", "torque", "CbRatedStallTorque"), Col("AL", "Rated torque", "torque", "CbRatedTorque"),
    Col("AM", "Rated modulating torque", "torque", "CbRatedModulatingTorque"), Col("AN", "Rated thrust", "force", "CbRatedThrust"),
    Col("AO", "Rated modulating thrust", "force", "CbRatedModulatingThrust"),
    Col("AP", "Resultant thrust", "force", "ResultantThrustResult"), Col("AQ", "Output RPM", "rpm", "CbOutputRPM"),
    Col("AR", "Linear speed", "mm/sec", "ActuatorLinearSpeed"), Col("AS", "Stroke time", "sec", "StrokeTimeResult"),
    Col("AT", "% of Seating", key="RatedTorqueSafetyFactorResult"), Col("AU", "% of Modulating", key="ModulatingTorqueSafetyFactorResult"),
    Col("AV", "% of Seating", key="RatedThrustSafetyFactorResult"), Col("AW", "% of Modulating", key="ModulatingThrustSafetyFactorResult"),
    Col("AX", "Voltage", "V", "Voltage"), Col("AY", "Phase", "Ø", "Phase"), Col("AZ", "Frequency", "Hz", "Frequency"),
    Col("BA", ""), Col("BB", "Actuator size name", key="ActuatorSizeNameInternal"), Col("BC", ""),
)

GROUPS = (  # (행, 시작, 끝, 글)
    (4, "A", "V", "Input"), (4, "W", "BC", "Output"),
    (5, "A", "C", "Item Information"), (5, "D", "R", "Valve Requirements"), (5, "S", "V", "Requested Safety Factors"),
    (5, "W", "AJ", "Equipment Offered"), (5, "AK", "AS", "Actuator Performance"), (5, "AT", "AW", "Calculated Safety Factors"),
    (5, "AX", "AZ", "Electrical Data"), (5, "BA", "BC", "Internal Data"),
)
UNIT_CELLS = {"length": "S2", "force": "U2", "torque": "W2", "mass": "S3", "rim_pull": "U3"}


TEXT_KEYS = ("line_id", "valve_tag", "valve_type", "valve_size", "valve_class", "coupling_type")
INPUT_KEYS = tuple(c.key for c in INPUT_COLUMNS if c.key)
LAST_INPUT_COL = column_index_from_string("V")


@dataclass
class BatchFile:
    """issues = 알리기만 한다(예: 빈 Line ID를 붙였다). errors = 엑셀을 고쳐 다시 가져와야 한다 — 그때까지 [Match]를 막는다.

    errors: Line ID 중복, 숫자로 못 읽는 값, 병합된 칸, Valve required torque 빈 칸. 그대로 두면 값이 '요구 없음'으로
    계산되거나 한 줄이 다른 줄을 덮어 견적이 말없이 틀린다(리뷰 반영 2026-12-02).
    """

    header: dict[str, Any]
    units: Units
    lines: list[ValveLine]
    issues: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def unit_label(col: Col, units: Units) -> str:
    unit = {"torque": units.torque, "force": units.force, "length": units.length, "mass": units.mass,
            "rim": units.rim_pull}.get(col.unit, col.unit)
    return f"{col.label} [{unit}]" if unit and col.label else col.label


def _number(v: Any) -> float | None:
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    return float(str(v).strip().replace(",", ""))


def _percent(cell: Any) -> float | None:
    """Requested SF 칸은 % 숫자다(20 = 20%). 엑셀 % 서식 칸(20%를 0.2로 저장)과 '20%' 글자도 같은 값으로 읽는다."""
    v = cell.value
    if isinstance(v, str) and v.strip().endswith("%"):
        return _number(v.strip()[:-1])
    n = _number(v)
    if n is not None and "%" in str(cell.number_format or ""):
        return round(n * 100, 9)
    return n


def valve_value(key: str, value: Any) -> Any:
    """격자 칸 하나 → ValveLine 값 (안쪽 단위 N·m · kN · mm). 글자 열은 글자, 나머지는 숫자다.
    숫자 칸에 숫자가 아닌 글자는 ValueError — 값이 말없이 '요구 없음'이 되지 않게."""
    if key not in INPUT_KEYS:
        raise ValueError(f"{key}: 밸브 입력 열이 아니다")
    if key in TEXT_KEYS:
        return _text(value)
    try:
        return _number(value)
    except ValueError:
        raise ValueError(f"{key}: 숫자로 읽을 수 없다 ({value!r})") from None


def _merged_inputs(ws: Any) -> list[str]:
    """줄 영역(7행부터, A–V열)에 걸친 병합 칸. 병합된 칸은 첫 칸 말고는 빈 칸으로 읽힌다."""
    return [str(rng) for rng in ws.merged_cells.ranges if rng.max_row >= FIRST_ROW and rng.min_col <= LAST_INPUT_COL]


def _text(v: Any) -> str | None:
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s or None


def read_batch(source: Path | bytes) -> BatchFile:
    wb = load_workbook(BytesIO(source) if isinstance(source, (bytes, bytearray)) else source, data_only=True)
    ws = wb[SHEET] if SHEET in wb.sheetnames else wb.worksheets[0]
    issues: list[str] = []
    if _text(ws["A6"].value) != "Line ID" or _text(ws["I6"].value) is None or "torque" not in _text(ws["I6"].value).lower():
        raise ValueError("SST Batch 표가 아니다: 6행 A열 'Line ID', I열 'Valve required torque'가 있어야 한다")
    units = Units(
        length=_text(ws[UNIT_CELLS["length"]].value) or "mm", mass=_text(ws[UNIT_CELLS["mass"]].value) or "kg",
        force=_text(ws[UNIT_CELLS["force"]].value) or "kN", rim_pull=_text(ws[UNIT_CELLS["rim_pull"]].value) or "N",
        torque=_text(ws[UNIT_CELLS["torque"]].value) or "Nm",
    )
    header = {"quote_number": _text(ws["D2"].value), "revision": _text(ws["D3"].value), "customer": _text(ws["I2"].value),
              "description": _text(ws["I3"].value), "assignee": _text(ws["N2"].value), "created": _text(ws["N3"].value)}
    convert = {"torque": lambda x: torque_to_nm(x, units.torque), "force": lambda x: force_to_kn(x, units.force),
               "length": lambda x: length_to_mm(x, units.length)}
    errors = [f"{rng}: 병합된 칸이다 — 첫 칸 말고는 빈 칸으로 읽힌다. 병합을 풀고 줄마다 값을 채운다" for rng in _merged_inputs(ws)]
    lines: list[ValveLine] = []
    for r in range(FIRST_ROW, ws.max_row + 1):
        cells = {c.key: ws[f"{c.letter}{r}"] for c in INPUT_COLUMNS if c.key}
        if all(_text(cell.value) is None for cell in cells.values()):
            continue
        values: dict[str, Any] = {}
        for c in INPUT_COLUMNS:
            if not c.key:
                continue
            cell = cells[c.key]
            if c.key in TEXT_KEYS:
                values[c.key] = _text(cell.value)
                continue
            try:
                n = _percent(cell) if c.key.startswith("sf_") else _number(cell.value)
            except ValueError:
                errors.append(f"{r}행 {c.letter}열 {c.label}: 숫자로 읽을 수 없다 ({cell.value!r}) — 고쳐서 다시 올린다")
                n = None
            values[c.key] = convert[c.unit](n) if (n is not None and c.unit in convert) else n
        if values["line_id"] is None:
            values["line_id"] = str(r - FIRST_ROW + 1)
            issues.append(f"{r}행: Line ID가 없어 {values['line_id']}로 붙였다")
        if values["seating_torque_nm"] is None:
            errors.append(f"{r}행 (Line {values['line_id']}): Valve required torque가 없다")
        if values["quantity"] is None:
            values["quantity"] = 1.0
        lines.append(ValveLine(**values))
    wb.close()
    ids = [ln.line_id for ln in lines]
    for dup in sorted({i for i in ids if ids.count(i) > 1}):
        errors.append(f"Line ID {dup}가 겹친다 — 결과는 줄 ID로 저장되어 한 줄이 다른 줄을 덮는다. 고유하게 고친다")
    return BatchFile(header, units, lines, issues, errors)


# ── 쓰기 (빈 양식 · 데이터시트) ──

HEAD_FILL = PatternFill("solid", fgColor="2D788C")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
WHITE = Font(bold=True, color="FFFFFF")


def new_table_sheet(units: Units, header: dict[str, Any] | None = None) -> tuple[Workbook, Any]:
    """SST Batch 표 머리(1–6행)를 그린다. 빈 양식과 데이터시트가 같이 쓴다."""
    header = header or {}
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    labels = {"C2": "Quote Number:", "C3": "Revision #:", "H2": "Customer:", "H3": "Description:", "M2": "Assignee:",
              "M3": "Created:", "R1": "Units", "R2": "Length", "T2": "Force", "V2": "Torque", "R3": "Mass", "T3": "RimPull"}
    for ref, text in labels.items():
        ws[ref] = text
        ws[ref].font = Font(bold=True)
    for ref, key in (("D2", "quote_number"), ("D3", "revision"), ("I2", "customer"), ("I3", "description"),
                     ("N2", "assignee"), ("N3", "created")):
        ws[ref] = header.get(key)
    for kind, ref in UNIT_CELLS.items():
        ws[ref] = getattr(units, kind)
    for rng in ("D2:F2", "D3:F3", "I2:K2", "I3:K3", "N2:P2", "N3:P3", "R1:W1"):
        ws.merge_cells(rng)
    for row, start, end, text in GROUPS:
        ws[f"{start}{row}"] = text
        ws[f"{start}{row}"].font = WHITE
        ws[f"{start}{row}"].fill = HEAD_FILL
        ws[f"{start}{row}"].alignment = Alignment(horizontal="center")
        if start != end:
            ws.merge_cells(f"{start}{row}:{end}{row}")
    for col in INPUT_COLUMNS + OUTPUT_COLUMNS:
        cell = ws[f"{col.letter}{HEADER_ROW}"]
        cell.value = unit_label(col, units) or None
        cell.font = Font(bold=True)
        cell.fill = SUB_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for i in range(1, column_index_from_string("BC") + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16.7
    ws.row_dimensions[HEADER_ROW].height = 32
    ws.freeze_panes = f"A{FIRST_ROW}"
    return wb, ws


def template_bytes(units: Units | None = None) -> bytes:
    """빈 입력 양식 — SST Batch 표와 같은 꼴(Input 열만 채워 올린다)."""
    wb, _ = new_table_sheet(units or Units())
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
