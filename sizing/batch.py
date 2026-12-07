"""입력 엑셀 한 파일 — SST Batch 표(시트 `Table`) + 이 도구의 줄 설정 열 · `Settings` 시트 (docs/sst.md).

시트 `Table` — 밸브 입력(A–V)과 데이터시트 출력(W–BC)이 한 표에 있다(SST 양식 그대로).
- 1–3행: 머리말(Quote Number · Revision # · Customer · Description · Assignee · Created)과 단위 칸
  (R2 Length=S2, T2 Force=U2, V2 Torque=W2, R3 Mass=S3, T3 RimPull=U3).
- 4–5행: 묶음 머리, 6행: 열 이름, 7행부터 줄.
- BH–BW: 줄 설정(`LINE_COLUMNS` = 요구의 `LINE_INPUTS`) — 그 줄만 다른 조건. 빈 칸 = Batch settings를 물려받는다.
  SST 파일은 BF까지만 쓰므로 겹치지 않는다. 6행 머리 글이 맞는 열만 읽는다.
- BX–BY: 밸브 스템(`STEM_COLUMNS` — Stem pitch · Stem starts). 밸브 값이다(물려받지 않는다). Turns(O열)가 비면
  Stroke length(P열) ÷ (pitch × starts)로 Turns를 낸다. SST 표에는 없는 칸이라 A–V에 넣지 않았다. 머리 글이 맞을 때만 읽는다.
시트 `Settings` — 배치 공통 조건(`Setting | Value`)과 안전율 표. Value가 빈 칸이면 건드리지 않는다.

입력 엑셀은 읽기만 한다. 밸브 값은 단위 칸을 읽어 안쪽 단위(N·m · kN · mm)로 바꾼다. 줄 설정 · Settings 칸은 여기서
꼴만 읽고(값 + 칸 자리), 고를 수 있는 값인지는 서비스가 격자 칸 · 폼과 같은 검증으로 본다. 줄 설정 열 · Settings 시트가 없는
SST 엑셀도 그대로 읽힌다.
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from sizing.domain.units import CHOICES as UNIT_CHOICES
from sizing.domain.requirement import DUTIES, INPUT_CHOICES, LINE_INPUTS, TURN_TYPES, Settings, Units, ValveLine, coupling_kind, number_of

SHEET = "Table"
SETTINGS_SHEET = "Settings"
HEADER_ROW = 6
FIRST_ROW = 7
TEMPLATE_ROWS = 500  # 빈 양식에서 드롭다운을 거는 줄 수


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

# 줄 설정 — SST 열 뒤. key = 요구의 줄 입력(LINE_INPUTS), 같은 순서다
LINE_COLUMNS: tuple[Col, ...] = (
    Col("BH", "Turn type", key="turn_type"), Col("BI", "Duty", key="duty"), Col("BJ", "Phase", key="phase"),
    Col("BK", "Voltage", "V", "voltage_v"), Col("BL", "Frequency", "Hz", "frequency_hz"),
    Col("BM", "Starts / hour", key="min_starts_per_hour"), Col("BN", "Enclosure type", key="enclosure_type"),
    Col("BO", "Control type", key="option_cards"), Col("BP", "Flange", key="output_flange"),
    Col("BQ", "Time −", "%", "stroke_time_tolerance_min_pct"), Col("BR", "Time +", "%", "stroke_time_tolerance_max_pct"),
    Col("BS", "Actuator ranges", key="actuator_ranges"), Col("BT", "Gearbox ranges", key="gearbox_ranges"),
    Col("BU", "Requires gearbox", key="requires_gearbox"), Col("BV", "Match torque only", key="match_torque_only"),
    Col("BW", "Adaption allowed", key="allow_adaption"),
)
assert tuple(c.key for c in LINE_COLUMNS) == LINE_INPUTS
LINE_GROUPS = ((4, "BH", "BW", "Line settings"), (5, "BH", "BW", "Only where this line differs — blank = Settings sheet"))
# 밸브 스템 — 줄 설정 열 뒤. key = ValveLine 필드(밸브 값이다 — Batch settings를 물려받지 않는다)
STEM_COLUMNS: tuple[Col, ...] = (Col("BX", "Stem pitch", "length", "stem_pitch_mm"), Col("BY", "Stem starts", key="stem_starts"))
STEM_GROUPS = ((4, "BX", "BY", "Valve stem"), (5, "BX", "BY", "Turns = length ÷ (pitch × starts)"))
PERCENT_KEYS = ("stroke_time_tolerance_min_pct", "stroke_time_tolerance_max_pct")
YES_NO = ("Yes", "No")

# Settings 시트 — (설정, 양식에 적는 "고를 수 있는 값"). 줄 설정과 같은 항목 + 배치 공통으로만 정하는 Coupling type
SETTINGS_ROWS: tuple[tuple[Col, str], ...] = tuple(zip(LINE_COLUMNS + (Col("", "Coupling type", key="coupling_type"),), (
    "Multi · Part · Linear", "Isolating · Modulating", "3 · 1", "a voltage the selected actuator ranges accept", "50 · 60",
    "number — blank = not checked", "Watertight · Explosionproof", "option codes, separated by commas",
    "output flange name (e.g. F14) — blank = any", "stroke time may be this much shorter", "stroke time may be this much longer",
    "range names, separated by commas — All = the default ranges", "gearbox range names, separated by commas — All = every range",
    "Any · Yes · No", "Yes · No", "Yes · No", "thrust · non-thrust — blank = thrust when a thrust is given"), strict=True))
SETTINGS_HEAD = ("Setting", "Value", "Allowed values", "Default")
SAFETY_TITLE = "Safety factors [%]"
SAFETY_HEAD = ("Turn type", "Duty", "Seating", "Modulating", "Included")
SAFETY_FIELDS = ("seating_pct", "modulating_pct", "included_pct")  # C · D · E열 = SafetyFactor 필드

GROUPS = (  # (행, 시작, 끝, 글)
    (4, "A", "V", "Input"), (4, "W", "BC", "Output"),
    (5, "A", "C", "Item Information"), (5, "D", "R", "Valve Requirements"), (5, "S", "V", "Requested Safety Factors"),
    (5, "W", "AJ", "Equipment Offered"), (5, "AK", "AS", "Actuator Performance"), (5, "AT", "AW", "Calculated Safety Factors"),
    (5, "AX", "AZ", "Electrical Data"), (5, "BA", "BC", "Internal Data"),
)
UNIT_CELLS = {"length": "S2", "force": "U2", "torque": "W2", "mass": "S3", "rim_pull": "U3"}
UNIT_LABELS = {"length": "Length", "force": "Force", "torque": "Torque", "mass": "Mass", "rim_pull": "RimPull"}
INPUT_UNITS = ("torque", "force", "length")  # 밸브 값을 바꾸는 단위 — 칸이 비면 값을 어떤 단위로 읽을지 모른다


TEXT_KEYS = ("line_id", "valve_tag", "valve_type", "valve_size", "valve_class", "coupling_type")
INPUT_KEYS = tuple(c.key for c in INPUT_COLUMNS if c.key)
VALVE_KEYS = INPUT_KEYS + tuple(c.key for c in STEM_COLUMNS)   # 밸브 값 칸 전부 — SST 열(A–V) + 스템 열
LAST_INPUT_COL = column_index_from_string("V")


@dataclass(frozen=True)
class InputCell:
    """줄 설정 · Settings 칸 하나 — 읽은 값과 칸 자리("7행 BK열 Voltage"). 틀린 값을 그 칸 이름으로 알린다."""

    value: Any
    where: str


@dataclass
class BatchFile:
    """issues = 알리기만 한다(예: 빈 Line ID를 붙였다). errors = 엑셀을 고쳐 다시 가져와야 한다 — 그때까지 [Match]를 막는다.

    errors: Line ID 중복, 숫자로 못 읽는 값 · 범위 밖의 값(음수 …), 병합된 칸, Valve required torque 빈 칸, 빈 단위 칸
    (토크 · 힘 · 길이). 그대로 두면 값이 '요구 없음'으로 계산되거나 한 줄이 다른 줄을 덮어 견적이 말없이 틀린다(리뷰 반영 2026-12-02).
    inputs · settings = 빈 칸이 아닌 줄 설정 · Settings 칸(빈 칸은 물려받는다 · 건드리지 않는다). safety = 안전율 표의 채운 칸.
    """

    header: dict[str, Any]
    units: Units
    lines: list[ValveLine]
    issues: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    inputs: dict[str, dict[str, InputCell]] = field(default_factory=dict)       # Line ID → {줄 입력: 칸}
    settings: dict[str, InputCell] = field(default_factory=dict)                # 설정 → 칸
    safety: dict[tuple[str, str], dict[str, float]] = field(default_factory=dict)  # (turn, duty) → {SafetyFactor 필드: %}


def unit_label(col: Col, units: Units) -> str:
    unit = {"torque": units.torque, "force": units.force, "length": units.length, "mass": units.mass,
            "rim": units.rim_pull}.get(col.unit, col.unit)
    return f"{col.label} [{unit}]" if unit and col.label else col.label


_number = number_of  # 숫자 한 칸 — 쉼표는 천 단위일 때만, NaN · 무한대는 숫자가 아니다 (requirement.number_of)
_FORMAT_LITERAL = re.compile(r'"[^"]*"|\\.')  # 숫자 서식 속의 따옴표 글자 · \로 적은 글자


def _percent_format(cell: Any) -> bool:
    """엑셀 % 서식 칸인가 — 20%를 0.2로 저장한 칸. 서식에 글자로만 적힌 %(`0"%"`)는 값을 100배 하지 않으므로 아니다."""
    return "%" in _FORMAT_LITERAL.sub("", str(cell.number_format or ""))


def _percent(cell: Any) -> float | None:
    """Requested SF 칸은 % 숫자다(20 = 20%). 엑셀 % 서식 칸(20%를 0.2로 저장)과 '20%' 글자도 같은 값으로 읽는다."""
    v = cell.value
    if isinstance(v, str) and v.strip().endswith("%"):
        return _number(v.strip()[:-1])
    n = _number(v)
    if n is not None and not isinstance(v, str) and _percent_format(cell):   # 글자로 적은 "20"은 엑셀이 0.2로 저장한 값이 아니다
        return round(n * 100, 9)
    return n


def _checked(key: str, n: float | None) -> float | None:
    """밸브 숫자 칸의 범위 — SST 숫자 칸은 0 이상이다(docs/sst.md: Required torque 0 – 1 000 000 Nm). Quantity · Stem starts는
    1 이상의 정수, Stem pitch는 0보다 크다(Turns = Stroke length ÷ (pitch × starts)의 나누는 수다).
    범위 밖이면 ValueError(이유) — 음수 토크 · 음수 수량이 견적 금액까지 그대로 가지 않게."""
    if n is None:
        return None
    if key in ("quantity", "stem_starts"):
        if n < 1 or not n.is_integer():
            raise ValueError("1 이상의 정수여야 한다")
    elif key == "stem_pitch_mm":
        if not n > 0:
            raise ValueError("0보다 커야 한다")
    elif n < 0:
        raise ValueError("0 이상이어야 한다")
    return n


def valve_value(key: str, value: Any) -> Any:
    """격자 칸 하나 → ValveLine 값 (안쪽 단위 N·m · kN · mm). 글자 열은 글자, 나머지는 숫자다.
    숫자 칸에 숫자가 아닌 글자 · 범위 밖의 값(_checked)은 ValueError — 값이 말없이 '요구 없음'이 되지 않게."""
    if key not in VALVE_KEYS:
        raise ValueError(f"{key}: 밸브 입력 열이 아니다")
    if key in TEXT_KEYS:
        return _text(value)
    try:
        return _checked(key, _number(value))
    except ValueError as err:
        raise ValueError(f"{key}: {err} ({value!r})") from None


def _merged_inputs(ws: Any, line_cols: list[Col]) -> list[str]:
    """줄 영역(7행부터, A–V열과 읽는 줄 설정 · 스템 열)에 걸친 병합 칸. 병합된 칸은 첫 칸 말고는 빈 칸으로 읽힌다."""
    read = set(range(1, LAST_INPUT_COL + 1)) | {column_index_from_string(c.letter) for c in line_cols}
    return [str(rng) for rng in ws.merged_cells.ranges
            if rng.max_row >= FIRST_ROW and read & set(range(rng.min_col, rng.max_col + 1))]


def _same(a: Any, b: str) -> bool:
    """머리 글이 같다 — 대소문자 · 빈칸은 가리지 않는다."""
    return "".join(str(a or "").split()).lower() == "".join(b.split()).lower()


def _raw(cell: Any, percent: bool = False) -> Any:
    """줄 설정 · Settings 칸의 값 — 꼴만 읽는다. % 칸은 엑셀 % 서식(50%를 0.5로 저장)과 '50%' 글자를 % 숫자로 읽는다."""
    v = cell.value
    if isinstance(v, str):
        v = v.strip()
        if percent and v.endswith("%"):
            v = v[:-1].strip()
        return v or None
    if percent and isinstance(v, (int, float)) and not isinstance(v, bool) and _percent_format(cell):
        return round(v * 100, 9)
    return v


def _headed_columns(ws: Any, units: Units, issues: list[str], errors: list[str], columns: tuple[Col, ...], what: str) -> list[Col]:
    """읽을 줄 설정 열 · 스템 열 — 6행 머리 글이 맞는 열. 머리가 다르거나, 머리 없는 열에 값이 있으면 오류(값이 말없이 버려지지 않게).
    그 열들이 아예 없는 파일(SST 엑셀 · 옛 양식)은 빈 목록이다. what = 오류 글에 적는 열의 이름.
    Batch 단위로 받는 열(Stem pitch)은 머리의 단위만 단위 칸과 달라도 읽고 알린다 — 값은 단위 칸으로 읽는다(A–V 열과 같다)."""
    found = []
    for col in columns:
        head, want = _text(ws[f"{col.letter}{HEADER_ROW}"].value), unit_label(col, units)
        if head is None:
            at = column_index_from_string(col.letter)
            if any(_text(v) is not None for (v,) in ws.iter_rows(min_row=FIRST_ROW, min_col=at, max_col=at, values_only=True)):
                errors.append(f"{col.letter}열: 6행 머리가 없는데 값이 있다 — {what}이면 머리를 '{want}'로 적는다")
        elif _same(head, want) or _same(head, col.label):
            found.append(col)
        elif col.unit in UNIT_CELLS and _same(head.partition("[")[0], col.label):
            found.append(col)
            issues.append(f"{col.letter}{HEADER_ROW} 머리는 '{head}'인데 단위 칸 {UNIT_CELLS[col.unit]}는 {getattr(units, col.unit)}다 — "
                          f"값은 단위 칸({getattr(units, col.unit)})으로 읽었다")
        else:
            errors.append(f"{col.letter}{HEADER_ROW}: 머리가 '{head}'다 — {what}은 '{want}'여야 한다 (양식을 다시 받는다)")
    return found


def _read_settings(ws: Any, units: Units) -> tuple[dict[str, InputCell], dict[tuple[str, str], dict[str, float]], list[str]]:
    """Settings 시트 — A열 이름으로 줄을 찾는다(순서는 상관없다): `Setting | Value` 줄과 안전율 표의 줄
    (Turn type · Duty | Seating · Modulating · Included). 빈 칸은 넣지 않는다. 모르는 이름의 줄에 값이 있으면 오류."""
    by_label = {"".join(unit_label(c, units).split()).lower(): c for c, _ in SETTINGS_ROWS}
    by_label |= {"".join(c.label.split()).lower(): c for c, _ in SETTINGS_ROWS}
    settings: dict[str, InputCell] = {}
    safety: dict[tuple[str, str], dict[str, float]] = {}
    errors: list[str] = []
    for r in range(1, ws.max_row + 1):
        a, b = _text(ws[f"A{r}"].value), ws[f"B{r}"]
        if a is None or _same(a, SAFETY_TITLE) or _same(a, SETTINGS_HEAD[0]) or (_same(a, SAFETY_HEAD[0]) and _same(b.value, SAFETY_HEAD[1])):
            continue
        pair = next(((t, d) for t in TURN_TYPES for d in DUTIES if _same(a, t) and _same(b.value, d)), None)
        if pair:
            for i, name in enumerate(SAFETY_FIELDS):
                cell = ws.cell(row=r, column=3 + i)
                try:
                    n = _checked(name, _percent(cell))
                except ValueError as err:
                    errors.append(f"{SETTINGS_SHEET} {cell.coordinate} Safety factor {pair[0]} · {pair[1]}: "
                                  f"{err} ({cell.value!r})")
                    continue
                if n is not None:
                    safety.setdefault(pair, {})[name] = n
            continue
        col = by_label.get("".join(a.split()).lower())
        value = _raw(b, percent=bool(col) and col.key in PERCENT_KEYS)
        if value is None:
            continue
        if col is None:
            errors.append(f"{SETTINGS_SHEET} A{r}: '{a}'는 설정 이름이 아니다 — 양식의 이름을 그대로 쓴다")
        else:
            settings[col.key] = InputCell(value, f"{SETTINGS_SHEET} B{r} {col.label}")
    return settings, safety, errors


def _text(v: Any) -> str | None:
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s or None


def _sheet(wb: Any, name: str) -> Any | None:
    """그 이름의 시트 — 대소문자 · 빈칸은 가리지 않는다(`settings` · `Settings `도 Settings 시트다. 이름 하나 때문에
    배치 공통 조건이 말없이 빠지지 않게)."""
    return next((wb[n] for n in wb.sheetnames if _same(n, name)), None)


_FORMULA = re.compile(rb"<f[\s>/]")  # 시트 XML의 수식 칸
HEADER_CELLS = {"quote_number": "D2", "revision": "D3", "customer": "I2", "description": "I3", "assignee": "N2", "created": "N3"}
UNCOMPUTED_SHOWN = 10


def _uncomputed(source: Path | bytes, ws: Any, settings_ws: Any | None, line_cols: list[Col]) -> list[str]:
    """계산값이 파일에 없는 수식 칸 — 읽는 칸(머리말 · 단위 · 밸브 입력 · 줄 설정 · Settings 시트)만 본다.
    그런 칸은 빈 칸으로 읽혀 값이 말없이 '요구 없음' · 기본값이 된다(엑셀이 아닌 도구가 수식을 써 넣은 파일). 엑셀에서 열어
    저장하면 계산값이 들어간다. 수식이 하나도 없는 파일(대부분)은 다시 읽지 않는다."""
    def opened() -> Any:
        return BytesIO(source) if isinstance(source, (bytes, bytearray)) else source

    with zipfile.ZipFile(opened()) as z:
        if not any(_FORMULA.search(z.read(n)) for n in z.namelist() if n.startswith("xl/worksheets/")):
            return []
    formulas = load_workbook(opened())  # 수식 그대로 (ws는 계산값으로 읽은 것이다)
    read_cols = set(range(1, LAST_INPUT_COL + 1)) | {column_index_from_string(c.letter) for c in line_cols}
    head_cells = set(UNIT_CELLS.values()) | set(HEADER_CELLS.values())
    found = []
    for sheet, table in ((ws, True), (settings_ws, False)):
        if sheet is None:
            continue
        for (row, col), cell in sorted(formulas[sheet.title]._cells.items()):
            if cell.data_type != "f" or getattr(sheet._cells.get((row, col)), "value", None) is not None:
                continue
            if not table:
                found.append(f"{SETTINGS_SHEET} {cell.coordinate}")
            elif row >= FIRST_ROW and col in read_cols:
                found.append(f"{row}행 {get_column_letter(col)}열")
            elif cell.coordinate in head_cells:
                found.append(cell.coordinate)
    formulas.close()
    out = [f"{where}: 수식의 계산값이 파일에 없다 — 빈 칸으로 읽힌다. 엑셀에서 열어 저장한 뒤 다시 가져온다"
           for where in found[:UNCOMPUTED_SHOWN]]
    if len(found) > UNCOMPUTED_SHOWN:
        out.append(f"수식의 계산값이 없는 칸이 {len(found) - UNCOMPUTED_SHOWN}칸 더 있다")
    return out


def _units(ws: Any, issues: list[str], errors: list[str]) -> Units:
    """단위 칸 → Batch 단위. 밸브 값을 바꾸는 단위(토크 · 힘 · 길이) 칸이 비면 오류다 — kgf·m로 적은 값을 N·m로 읽으면
    열 배 가까이 틀린다. 결과에만 쓰는 단위(무게 · rim pull)는 기본 단위로 보고 알린다. 모르는 단위는 ValueError."""
    defaults, found = Units(), {}
    for kind, ref in UNIT_CELLS.items():
        text = _text(ws[ref].value)
        if text is None:
            text = getattr(defaults, kind)
            if kind in INPUT_UNITS:
                errors.append(f"{ref}: {UNIT_LABELS[kind]} 단위 칸이 비어 있다 — 값을 어떤 단위로 읽을지 모른다 "
                              f"({' · '.join(UNIT_CHOICES[kind])} 중 하나를 적는다)")
            else:
                issues.append(f"{ref}: {UNIT_LABELS[kind]} 단위 칸이 비어 {text}로 보았다")
        found[kind] = text
    return Units(**found)  # 모르는 단위면 여기서 멈춘다 (ValueError — 단위 칸을 고친다)


def _input_heads(ws: Any, units: Units, issues: list[str]) -> None:
    """6행 머리 글이 양식과 다른 밸브 입력 열(A–V)을 알린다 — 값은 열 자리로 읽으므로 열이 밀린 파일이면 다른 값이 들어온다.
    머리의 단위가 단위 칸과 다른 것도 알린다(값은 단위 칸으로 읽는다)."""
    for col in INPUT_COLUMNS:
        if not col.label:
            continue
        head = _text(ws[f"{col.letter}{HEADER_ROW}"].value) or ""
        name, bracket, unit = head.partition("[")
        if not _same(name, col.label):
            issues.append(f"{col.letter}{HEADER_ROW} 머리가 '{head}'다 — 양식은 '{col.label.strip()}'이다. "
                          f"{col.letter}열 값은 {col.label.strip()}로 읽었다")
        elif col.unit in UNIT_CELLS and bracket and not _same(unit.rstrip("] "), getattr(units, col.unit)):
            issues.append(f"{col.letter}{HEADER_ROW} 머리는 '{head}'인데 단위 칸 {UNIT_CELLS[col.unit]}는 {getattr(units, col.unit)}다 — "
                          f"값은 단위 칸({getattr(units, col.unit)})으로 읽었다")


def _used_rows(ws: Any) -> list[int]:
    """값이 든 칸이 하나라도 있는 줄(7행부터). 서식만 칠해 둔 빈 줄이 수만 개여도 그 줄들은 훑지 않는다
    (openpyxl은 칸을 읽을 때마다 칸을 만든다 — 5만 줄이면 몇 초가 걸렸다)."""
    return sorted({row for (row, _), cell in ws._cells.items() if row >= FIRST_ROW and cell.value is not None})


def read_batch(source: Path | bytes) -> BatchFile:
    wb = load_workbook(BytesIO(source) if isinstance(source, (bytes, bytearray)) else source, data_only=True)
    ws = _sheet(wb, SHEET) or wb.worksheets[0]
    issues: list[str] = []
    errors: list[str] = []
    if _text(ws["A6"].value) != "Line ID" or _text(ws["I6"].value) is None or "torque" not in _text(ws["I6"].value).lower():
        raise ValueError("SST Batch 표가 아니다: 6행 A열 'Line ID', I열 'Valve required torque'가 있어야 한다")
    units = _units(ws, issues, errors)
    header = {key: _text(ws[ref].value) for key, ref in HEADER_CELLS.items()}
    line_cols = _headed_columns(ws, units, issues, errors, LINE_COLUMNS, "줄 설정 열")
    stem_cols = _headed_columns(ws, units, issues, errors, STEM_COLUMNS, "스템 열")
    settings_ws = _sheet(wb, SETTINGS_SHEET)
    errors += _uncomputed(source, ws, settings_ws, line_cols + stem_cols)
    errors += [f"{rng}: 병합된 칸이다 — 첫 칸 말고는 빈 칸으로 읽힌다. 병합을 풀고 줄마다 값을 채운다"
               for rng in _merged_inputs(ws, line_cols + stem_cols)]
    _input_heads(ws, units, issues)
    lines: list[ValveLine] = []
    inputs: dict[str, dict[str, InputCell]] = {}
    valve_at = [(c, column_index_from_string(c.letter) - 1) for c in (*INPUT_COLUMNS, *stem_cols) if c.key]
    line_at = [(c, column_index_from_string(c.letter) - 1) for c in line_cols]
    width = max(at + 1 for _, at in valve_at + line_at)
    for r in _used_rows(ws):
        row = next(ws.iter_rows(min_row=r, max_row=r, max_col=width))
        given = {c.key: InputCell(v, f"{r}행 {c.letter}열 {c.label}") for c, at in line_at
                 if (v := _raw(row[at], c.key in PERCENT_KEYS)) is not None}
        if all(_text(row[at].value) is None for _, at in valve_at):
            if given:
                errors.append(f"{r}행: 밸브 값이 없는데 줄 설정({', '.join(g.where.split(' ', 1)[1] for g in given.values())})이 있다")
            continue
        values: dict[str, Any] = {}
        refused: set[str] = set()  # 틀린 값이 적힌 칸 — 그 칸을 "없다 · 비어 있다"로 또 알리지 않는다
        for c, at in valve_at:
            cell = row[at]
            if c.key in TEXT_KEYS:
                values[c.key] = _text(cell.value)
                continue
            try:
                n = _checked(c.key, _percent(cell) if c.key.startswith("sf_") else _number(cell.value))
            except ValueError as err:
                errors.append(f"{r}행 {c.letter}열 {c.label.strip()}: {err} ({cell.value!r}) — 고쳐서 다시 올린다")
                refused.add(c.key)
                n = None
            values[c.key] = units.read(c.unit, n) if c.unit in INPUT_UNITS else n
        if values["line_id"] is None:
            values["line_id"] = str(r - FIRST_ROW + 1)
            issues.append(f"{r}행: Line ID가 없어 {values['line_id']}로 붙였다")
        if values["seating_torque_nm"] is None and "seating_torque_nm" not in refused:
            errors.append(f"{r}행 (Line {values['line_id']}): Valve required torque가 없다")
        if values["coupling_type"] and coupling_kind(values["coupling_type"]) is None:
            issues.append(f"{r}행 M열 Coupling type: '{values['coupling_type']}'은 아는 이름이 아니다 — 추력 요구로 thrust · "
                          "non-thrust를 정하고 Check로 알린다 (아는 이름: thrust · non-thrust · Thrust Base - Threaded · Bore and … Key)")
        if values["quantity"] is None and "quantity" not in refused:  # 빈 칸 = 미확인 — 1로 바꾸지 않는다(사용자 결정 2026-12-05). 견적서는 수량을 채워야 낸다
            issues.append(f"{r}행 (Line {values['line_id']}): Quantity가 비어 있다 — 견적서는 수량을 채워야 낸다")
        lines.append(ValveLine(**values))
        if given:
            inputs[values["line_id"]] = given
    settings, safety = {}, {}
    if settings_ws is not None:
        settings, safety, more = _read_settings(settings_ws, units)
        errors += more
    wb.close()
    ids = [ln.line_id for ln in lines]
    for dup in sorted({i for i in ids if ids.count(i) > 1}):
        errors.append(f"Line ID {dup}가 겹친다 — 결과는 줄 ID로 저장되어 한 줄이 다른 줄을 덮는다. 고유하게 고친다")
    return BatchFile(header, units, lines, issues, errors, inputs, settings, safety)


# ── 쓰기 (빈 양식 · 데이터시트) ──

HEAD_FILL = PatternFill("solid", fgColor="2D788C")
SUB_FILL = PatternFill("solid", fgColor="DDEBF7")
LINE_FILL = PatternFill("solid", fgColor="E2EFDA")
WHITE = Font(bold=True, color="FFFFFF")
NOTE = Font(italic=True, color="595959", size=9)


def write_cell(cell: Any, value: Any) -> None:
    """칸에 값을 쓴다 — 데이터시트 · 견적서 · 양식 머리말이 같이 쓴다. 글은 글로 쓴다: "="로 시작하는 태그 · 이름이 수식이 되면
    엑셀이 파일을 못 연다. 엑셀이 받지 못하는 제어 문자는 뺀다(그 글자 하나 때문에 파일을 못 쓰지 않게)."""
    if isinstance(value, str):
        cell.value = ILLEGAL_CHARACTERS_RE.sub("", value)
        cell.data_type = "s"
    else:
        cell.value = value


def new_table_sheet(units: Units, header: dict[str, Any] | None = None, line_settings: bool = False) -> tuple[Workbook, Any]:
    """SST Batch 표 머리(1–6행)를 그린다. 빈 양식과 데이터시트가 같이 쓴다. line_settings = 줄 설정 열(BH–BW) · 스템 열(BX–BY)
    머리도 그린다(입력 양식만 — 데이터시트는 SST 양식 A–BC 그대로다)."""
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
        write_cell(ws[ref], header.get(key))
    for kind, ref in UNIT_CELLS.items():
        ws[ref] = getattr(units, kind)
    for rng in ("D2:F2", "D3:F3", "I2:K2", "I3:K3", "N2:P2", "N3:P3", "R1:W1"):
        ws.merge_cells(rng)
    extra = LINE_COLUMNS + STEM_COLUMNS if line_settings else ()
    for row, start, end, text in GROUPS + (LINE_GROUPS + STEM_GROUPS if line_settings else ()):
        ws[f"{start}{row}"] = text
        ws[f"{start}{row}"].font = WHITE
        ws[f"{start}{row}"].fill = HEAD_FILL
        ws[f"{start}{row}"].alignment = Alignment(horizontal="center")
        if start != end:
            ws.merge_cells(f"{start}{row}:{end}{row}")
    for col in INPUT_COLUMNS + OUTPUT_COLUMNS + extra:
        cell = ws[f"{col.letter}{HEADER_ROW}"]
        cell.value = unit_label(col, units) or None
        cell.font = Font(bold=True)
        cell.fill = LINE_FILL if col in LINE_COLUMNS else SUB_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="top")
    for i in range(1, column_index_from_string((extra or OUTPUT_COLUMNS)[-1].letter) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16.7
    ws.row_dimensions[HEADER_ROW].height = 32
    ws.freeze_panes = f"A{FIRST_ROW}"
    return wb, ws


def _dropdown(ws: Any, cells: str, choices: tuple[str, ...]) -> None:
    dv = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=True, showErrorMessage=True)
    dv.error, dv.errorTitle = "Pick one of: " + " · ".join(choices), "Not an allowed value"
    ws.add_data_validation(dv)
    dv.add(cells)


def _choices(key: str) -> tuple[str, ...] | None:
    """드롭다운을 거는 고정 목록 — 원본에서 오는 목록(계열 · 전압 · 옵션 · 플랜지)에는 걸지 않는다."""
    if key in ("match_torque_only", "allow_adaption"):
        return YES_NO
    return INPUT_CHOICES.get(key)


def _shown_default(key: str) -> Any:
    """양식의 Default 칸 — Settings 기본값을 그대로 보인다(목록은 쉼표로, 참 · 거짓은 Yes · No, 없으면 빈 칸)."""
    v = getattr(Settings(), key)
    if isinstance(v, bool):
        return "Yes" if v else "No"
    if isinstance(v, tuple):
        return ", ".join(v) or ("All" if key.endswith("_ranges") else None)
    return v


def _settings_sheet(wb: Workbook, units: Units) -> None:
    ws = wb.create_sheet(SETTINGS_SHEET)
    ws["A1"] = "Batch settings"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("Applies to every line. A blank Value keeps the current Batch settings (the defaults, when run from the command line). "
                "Values that differ for one line go in the Line settings columns of the Table sheet (BH–BW).")
    ws["A2"].font = NOTE
    row = 4
    for j, text in enumerate(SETTINGS_HEAD, start=1):
        cell = ws.cell(row=row, column=j, value=text)
        cell.font, cell.fill = WHITE, HEAD_FILL
    for col, allowed in SETTINGS_ROWS:
        row += 1
        ws.cell(row=row, column=1, value=unit_label(col, units)).font = Font(bold=True)
        ws.cell(row=row, column=2).fill = LINE_FILL
        ws.cell(row=row, column=3, value=allowed).font = NOTE
        ws.cell(row=row, column=4, value=_shown_default(col.key)).font = NOTE
        if _choices(col.key):
            _dropdown(ws, f"B{row}", _choices(col.key))
    row += 2
    ws.cell(row=row, column=1, value=SAFETY_TITLE).font = Font(bold=True, size=13)
    ws.cell(row=row, column=3, value="Seating · Modulating = safety factor added to the valve value. "
                                     "Included = safety factor already inside the valve value.").font = NOTE
    row += 1
    for j, text in enumerate(SAFETY_HEAD, start=1):
        cell = ws.cell(row=row, column=j, value=text)
        cell.font, cell.fill = WHITE, HEAD_FILL
    for turn in TURN_TYPES:
        for duty in DUTIES:
            row += 1
            ws.cell(row=row, column=1, value=turn)
            ws.cell(row=row, column=2, value=duty)
            for j in range(3, 3 + len(SAFETY_FIELDS)):
                ws.cell(row=row, column=j).fill = LINE_FILL
    for letter, width in (("A", 24), ("B", 22), ("C", 58), ("D", 14), ("E", 14)):
        ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A5"


def template_bytes(units: Units | None = None) -> bytes:
    """빈 입력 양식 — 시트 `Table`(SST Batch 표 + 줄 설정 열 BH–BW + 스템 열 BX–BY) + 시트 `Settings`(배치 공통 · 안전율 표).
    결과 열(X–BF)은 접어 두어 줄 설정이 밸브 값 옆에 보인다. 고정 목록에만 드롭다운을 건다."""
    units = units or Units()
    wb, ws = new_table_sheet(units, line_settings=True)
    ws.column_dimensions.group("X", "BF", hidden=True)   # W(Matching result · 단위 칸 W2)는 보이게 둔다
    ws["V3"] = "values are read in these units"
    ws["V3"].font = NOTE
    last = FIRST_ROW + TEMPLATE_ROWS - 1
    for col in LINE_COLUMNS:
        if _choices(col.key):
            _dropdown(ws, f"{col.letter}{FIRST_ROW}:{col.letter}{last}", _choices(col.key))
    for kind, ref in UNIT_CELLS.items():
        _dropdown(ws, ref, UNIT_CHOICES[kind])
    _settings_sheet(wb, units)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
