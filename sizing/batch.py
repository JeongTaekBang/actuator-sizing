"""입력 엑셀 한 파일 — 밸브 값만 적는 양식(시트 `Valves`) + `Settings` 시트. SST Batch 표(시트 `Table`)는 데이터시트의 꼴이고,
그 꼴로 된 입력 파일(SST에서 내보낸 엑셀 · 옛 양식)도 그대로 읽는다 (docs/sst.md).

시트 `Valves` — 입력 양식. 열은 자리가 아니라 머리 이름으로 읽는다(순서를 바꾸거나 안 쓰는 열을 지워도 된다).
- 머리 줄 = 'Valve required torque' 머리가 있는 첫 행, 그 아래가 밸브 줄이다. 시트에는 머리 줄(과 그 위의 도움말 줄)과 값뿐이다 —
  열을 통째로 지우거나 옮겨도 다른 칸이 깨지지 않는다.
- 단위는 머리 글에 적는다("Valve required torque [kgf.m]"). 값이 든 토크 · 힘 · 길이 열의 머리에 단위가 없거나, 같은 종류의 열끼리
  단위가 다르면 오류다. 값이 없는 열의 머리 단위는 따지지 않는다(잘못 읽을 값이 없다 — 비워 둔 MAST 칸이 [Match]를 막지 않는다).
  결과에만 쓰는 단위(무게 · rim pull)와 머리에 없는 종류는 지금의 Batch 단위를 그대로 둔다.
- 견적 머리말(Quote Number · Customer …)은 `Settings` 시트에 적는다.
- 양식에는 밸브 값 16칸(`TEMPLATE_COLUMNS`)만 있다. 다른 열(`NAMED_COLUMNS` — 드문 밸브 값 · 그 줄만 다른 조건)은 머리 이름을 적어
  더한다. 모르는 머리 · 머리 없는 열에 값이 있으면 오류다(오타 난 열의 값이 말없이 버려지지 않게).
- Line ID 열이 없으면 줄 차례대로 번호를 붙인다. 줄 설정 열(Turn type …)의 빈 칸 = Batch settings를 물려받는다.

시트 `Table` — SST Batch 표. 밸브 입력(A–V)과 데이터시트 출력(W–BC)이 한 표에 있다(SST 양식 그대로). 값은 열 자리로 읽는다.
- 1–3행: 머리말(Quote Number · Revision # · Customer · Description · Assignee · Created)과 단위 칸
  (R2 Length=S2, T2 Force=U2, V2 Torque=W2, R3 Mass=S3, T3 RimPull=U3).
- 4–5행: 묶음 머리, 6행: 열 이름, 7행부터 줄.
- BH–BW: 줄 설정(`LINE_COLUMNS` = 요구의 `LINE_INPUTS`), BX–BY: 밸브 스템(`STEM_COLUMNS`) — 옛 입력 양식이 SST 표 뒤에 더한 열이다.
  SST 파일은 BF까지만 쓰므로 겹치지 않는다. 6행 머리 글이 맞는 열만 읽는다.

시트 `Settings` — 견적 머리말(Quote Number · Customer …), 배치 공통 조건(`Setting | Value`)과 안전율 표. Value가 빈 칸이면
건드리지 않는다. Included가 있는 데이터시트에서는 안전율 표의 어느 줄을 썼는지도 읽는다(G–I열, Line ID로 찾는다).

입력 엑셀은 읽기만 한다. 두 꼴은 "어느 열이 어디 있는가"(`_Layout`)만 다르고 줄은 같은 코드가 읽는다. 밸브 값은 그 파일의 단위(머리 글 ·
SST 표의 단위 칸)를 읽어 안쪽 단위(N·m · kN · mm)로 바꾼다. 줄 설정 · Settings 칸은 여기서 꼴만 읽고(값 + 칸 자리), 고를 수 있는 값인지는 서비스가
격자 칸 · 폼과 같은 검증으로 본다.
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field, replace
from datetime import date, datetime, time
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from sizing.domain.units import CHOICES as UNIT_CHOICES, factor
from sizing.domain.requirement import DUTIES, INPUT_CHOICES, LINE_INPUTS, TURN_TYPES, Settings, Units, ValveLine, coupling_kind, number_of

SHEET = "Table"            # SST Batch 표 — 데이터시트, 그리고 SST 모양 입력 파일
VALVES_SHEET = "Valves"    # 입력 양식 — 밸브 값만. 열은 이름으로 읽는다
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

# 줄 설정 — key = 요구의 줄 입력(LINE_INPUTS), 같은 순서다. 열 글자는 SST 모양 입력 파일(옛 양식)에서의 자리다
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
# 밸브 스템 — key = ValveLine 필드(밸브 값이다 — Batch settings를 물려받지 않는다). SST 표에는 없는 칸이다
STEM_COLUMNS: tuple[Col, ...] = (Col("BX", "Stem pitch", "length", "stem_pitch_mm"), Col("BY", "Stem starts", key="stem_starts"))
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
SAFETY_LINE_HEAD = ("Line ID", *SAFETY_HEAD[:2])  # 데이터시트 Settings G–I열 — 배치와 다른 Turn type · Duty
SETTINGS_SCAN_ROWS = 200  # 이름이 다른 Settings 시트를 찾을 때 보는 행 수 — 양식의 그 시트는 40행이 안 된다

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

# ── 입력 양식(시트 Valves)의 열 — 이름으로 읽는다. 이름은 SST 열의 label 그대로다. 안전율 네 칸만 SST 표에서는 묶음 머리
#    "Requested Safety Factors" 아래의 "Torque" · "Thrust"라, 혼자 서는 이름을 붙인다.
SAFETY_LABELS = {"sf_torque_pct": "Safety factor torque", "sf_modulating_torque_pct": "Safety factor modulating torque",
                 "sf_thrust_pct": "Safety factor thrust", "sf_modulating_thrust_pct": "Safety factor modulating thrust"}


def _named(col: Col) -> Col:
    if col.key in SAFETY_LABELS:
        return replace(col, label=SAFETY_LABELS[col.key], unit="%")
    return replace(col, label=col.label.strip())


VALVE_NAMED = tuple(_named(c) for c in INPUT_COLUMNS + STEM_COLUMNS if c.key)      # 밸브 값
NAMED_COLUMNS = VALVE_NAMED + tuple(_named(c) for c in LINE_COLUMNS)               # 양식에 적을 수 있는 열 전부(밸브 값 + 줄 설정)
TEMPLATE_KEYS = ("valve_tag", "quantity", "valve_type", "valve_size", "valve_class", "turn_type", "seating_torque_nm",
                 "seating_thrust_kn", "mast_torque_nm", "mast_thrust_kn", "coupling_dimension_mm", "stroke_length_mm",
                 "stem_pitch_mm", "stem_starts", "number_of_turns", "stroke_time_s")
TEMPLATE_COLUMNS = tuple(next(c for c in NAMED_COLUMNS if c.key == key) for key in TEMPLATE_KEYS)   # 빈 양식의 16칸
TEMPLATE_HINTS = {"valve_type": "Gate · Globe · Butterfly …", "valve_size": 'with its unit: DN100 · 4"',
                  "stroke_time_s": "blank = 5 s per inch of Size (not for Globe · Choke)", "turn_type": "Multi · Part — blank = Settings",
                  "seating_torque_nm": "unit: pick in the header", "seating_thrust_kn": "unit: pick in the header",
                  "mast_torque_nm": "stem limit — blank = not checked", "mast_thrust_kn": "stem limit — blank = not checked",
                  "coupling_dimension_mm": "stem diameter", "stroke_length_mm": "lift", "stem_pitch_mm": "same length unit as lift",
                  "stem_starts": "1 = single start", "number_of_turns": "blank = length ÷ (pitch × starts)"}
TEMPLATE_HEAD_ROW = 2                      # 빈 양식의 머리 줄(1행은 도움말) — 읽을 때는 이 숫자를 쓰지 않고 머리 글로 찾는다
HEAD_SEARCH_ROWS = 30                      # 머리 줄을 찾는 범위
REQUIRED_HEAD = "Valve required torque"    # 이 머리가 있는 첫 행이 머리 줄이다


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


POSITIVE_KEYS = ("stem_pitch_mm", "stroke_time_s", "number_of_turns", "stroke_length_mm")  # 0이 값이 될 수 없는 밸브 숫자 칸


def _checked(key: str, n: float | None) -> float | None:
    """밸브 숫자 칸의 범위 — SST 숫자 칸은 0 이상이다(docs/sst.md: Required torque 0 – 1 000 000 Nm). Quantity · Stem starts는
    1 이상의 정수, Stem pitch는 0보다 크다(Turns = Stroke length ÷ (pitch × starts)의 나누는 수다).
    Stroke time · Turns · Stroke length도 0보다 크다 — 0초 · 0회전은 밸브의 값이 아니다(그대로 두면 모든 조합이 말없이 No match가 되거나
    "값 없음"으로 읽힌다). 추력 · 토크의 0은 실제 0이라 받는다.
    범위 밖이면 ValueError(이유) — 음수 토크 · 음수 수량이 견적 금액까지 그대로 가지 않게."""
    if n is None:
        return None
    if key in ("quantity", "stem_starts"):
        if n < 1 or not n.is_integer():
            raise ValueError("1 이상의 정수여야 함")
    elif key in POSITIVE_KEYS:
        if not n > 0:
            raise ValueError("0보다 커야 함")
    elif n < 0:
        raise ValueError("0 이상이어야 함")
    return n


def valve_value(key: str, value: Any) -> Any:
    """격자 칸 하나 → ValveLine 값 (안쪽 단위 N·m · kN · mm). 글자 열은 글자, 나머지는 숫자다.
    숫자 칸에 숫자가 아닌 글자 · 범위 밖의 값(_checked)은 ValueError — 값이 말없이 '요구 없음'이 되지 않게."""
    if key not in VALVE_KEYS:
        raise ValueError(f"{key}: 밸브 입력 열이 아님")
    if key in TEXT_KEYS:
        return _text(value)
    try:
        return _checked(key, _number(value))
    except ValueError as err:
        raise ValueError(f"{key}: {err} ({value!r})") from None


def _merged_inputs(layout: _Layout) -> list[str]:
    """줄 영역(첫 밸브 줄부터, 읽는 열)에 걸친 병합 칸. 병합된 칸은 첫 칸 말고는 빈 칸으로 읽힌다."""
    return [str(rng) for rng in layout.ws.merged_cells.ranges
            if rng.max_row >= layout.first_row and layout.read_cols & set(range(rng.min_col, rng.max_col + 1))]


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
                errors.append(f"{col.letter}열: 6행 열 제목 없이 값만 있음 — {what}이면 열 제목을 '{want}'로 입력")
        elif _same(head, want) or _same(head, col.label):
            found.append(col)
        elif col.unit in UNIT_CELLS and _same(head.partition("[")[0], col.label):
            found.append(col)
            issues.append(f"{col.letter}{HEADER_ROW} 열 제목은 '{head}', 단위 칸 {UNIT_CELLS[col.unit]}는 {getattr(units, col.unit)} — "
                          f"값은 단위 칸({getattr(units, col.unit)})으로 읽음")
        else:
            errors.append(f"{col.letter}{HEADER_ROW}: 열 제목이 '{head}' — {what}은 '{want}'여야 함 (양식을 다시 내려받기)")
    return found


def _read_settings(ws: Any, units: Units, issues: list[str]) -> tuple[
        dict[str, InputCell], dict[tuple[str, str], dict[str, float]], dict[str, Any], list[str]]:
    """Settings 시트 — A열 이름으로 줄을 찾는다(순서는 상관없다): 견적 머리말(Quote Number · Customer …), `Setting | Value` 줄,
    안전율 표의 줄(Turn type · Duty | Seating · Modulating · Included). 빈 칸은 넣지 않는다. 모르는 이름의 줄에 값이 있으면 오류.
    값이 말없이 빠지는 꼴도 오류다(그대로 두면 그 값 없이 기본값으로 사이징한다): 세로로 병합한 칸(첫 행 말고는 빈 칸으로 읽힌다),
    이름(A열) 없이 값만 있는 행, 안전율 표 안에서 Turn type · Duty 없이 적은 안전율, 두 번 적은 설정 이름 · 안전율 줄 · 머리말.
    안전율 표 = 그 표의 머리 행(Turn type | Duty | …) 아래의 행이다(설정 표의 머리 행을 만나면 끝난다). 제목만 있고 머리 행이
    없으면 표가 아니다 — 열 이름을 확인할 수 없다.
    표 밖에서도 A열이 회전 형식(Multi 등)이면 C–E열의 값을 알리고 막는다 — 머리 행을 지운 경우도 같다.
    머리 행이 아예 없고 그렇게 막은 값도 없으면 파일의 안전율을 읽지 않았다고 알린다(issues — 이름까지 지워진 값은 메모와 구별하지 못한다).
    안전율은 C–E열의 자리로 읽는다 — 머리 행의 그 열 이름이 Seating · Modulating · Included가 아니면(열을 끼우거나 지우거나
    순서를 바꾼 표) 그 표의 안전율을 읽지 않고 알린다. 자리대로 읽으면 Seating 값이 Modulating이 되는 식으로 다른 칸의 값이 된다.
    돌려주는 것 = 설정 칸, 안전율, 머리말, 오류. 알림은 issues에 더한다."""
    by_label = {"".join(unit_label(c, units).split()).lower(): c for c, _ in SETTINGS_ROWS}
    by_label |= {"".join(c.label.split()).lower(): c for c, _ in SETTINGS_ROWS}
    head_keys = {_name(label): key for key, label in HEADER_LABELS.items()}
    settings: dict[str, InputCell] = {}
    safety: dict[tuple[str, str], dict[str, float]] = {}
    header: dict[str, Any] = {}
    merged = sorted((rng for rng in ws.merged_cells.ranges if rng.min_row != rng.max_row and rng.min_col <= len(SAFETY_HEAD)),
                    key=lambda rng: rng.bounds)
    errors = [f"{SETTINGS_SHEET} {rng}: 병합된 칸 — 첫 칸 외에는 빈 칸으로 읽힘. 병합을 해제하고 행마다 입력" for rng in merged]
    covered = {r for rng in merged for r in range(rng.min_row + 1, rng.max_row + 1)}  # 병합에 가려진 행 — 위에서 알렸다
    found: dict[Any, int] = {}  # 설정 · 안전율 줄 · 머리말 → 값을 읽은 행 (두 번 적은 것을 찾는다)
    in_safety = False  # 지금 행이 안전율 표 안인가
    tabled = False     # 안전율 표의 머리 행이 있는가
    outside = False    # 표 밖의 안전율을 알렸는가
    shifted = False    # 그 표의 머리 행에서 C–E열의 이름이 다른가 — 그러면 그 표의 안전율을 읽지 않는다

    def factor_at(row: int) -> str | None:
        """C–E열 중 값이 있는 첫 칸의 주소. 일반 설정 행의 허용값 · 기본값이나 표 밖의 메모에는 쓰지 않는다."""
        for j in range(3, len(SAFETY_HEAD) + 1):
            cell = ws.cell(row, j)
            if _text(cell.value) is not None:
                return cell.coordinate
        return None

    for r in range(1, ws.max_row + 1):
        a, b = _text(ws[f"A{r}"].value), ws[f"B{r}"]
        if a is None:
            if r in covered:
                continue
            if _text(b.value) is not None:
                errors.append(f"{SETTINGS_SHEET} B{r}: 이름 없는 행에 값 있음 — A열에 설정 이름 입력")
            elif in_safety and factor_at(r):
                errors.append(f"{SETTINGS_SHEET} A{r}:B{r}: 안전율만 있음 — Turn type과 Duty 입력")
            continue
        if _same(a, SETTINGS_HEAD[0]):
            in_safety = shifted = False
            continue
        if _same(a, SAFETY_TITLE):
            continue
        if _same(a, SAFETY_HEAD[0]) and _same(b.value, SAFETY_HEAD[1]):
            in_safety = tabled = True
            heads = zip((ws.cell(r, j) for j in range(3, len(SAFETY_HEAD) + 1)), SAFETY_HEAD[2:])
            wrong = next(((cell, want) for cell, want in heads if not _same(cell.value, want)), None)
            shifted = wrong is not None
            if wrong:
                cell, want = wrong
                name = f"'{_text(cell.value)}'" if _text(cell.value) else "없음"
                errors.append(f"{SETTINGS_SHEET} {cell.coordinate}: 안전율 표의 열 이름 {name} — 이 열은 '{want}'. 표의 안전율을 읽지 않음 — "
                              f"C–E열을 {' · '.join(SAFETY_HEAD[2:])} 순서로 수정 필요")
            continue
        if _name(a) in head_keys:
            key = head_keys[_name(a)]
            try:
                value = _typed_text(b, dated=key == DATED_HEADER)
            except ValueError as err:
                errors.append(f"{SETTINGS_SHEET} B{r} {HEADER_LABELS[key]}: {err}")
                continue
            if value is None:
                continue
            if key in found:
                errors.append(f"{SETTINGS_SHEET} B{r}: {HEADER_LABELS[key]} 중복 (B{found[key]}) — 한 행만 남기기")
            else:
                header[key], found[key] = value, r
            continue
        turn = next((t for t in TURN_TYPES if _same(a, t)), None)
        duty = next((d for d in DUTIES if _same(b.value, d)), None)
        if turn and not in_safety:
            if at := factor_at(r):
                missing = f" · B{r} Duty 누락 또는 잘못된 값" if not duty else ""
                errors.append(f"{SETTINGS_SHEET} {at}: 안전율 표 밖에 값 있음{missing} — 'Turn type | Duty' 머리 행 아래에 입력")
                outside = True
                continue
            if duty:  # 항목 이름만 남은 빈 줄
                continue
        elif turn and duty:
            if shifted:  # 머리 행에서 알렸다
                continue
            pair = turn, duty
            given: dict[str, float] = {}
            for i, name in enumerate(SAFETY_FIELDS):
                cell = ws.cell(row=r, column=3 + i)
                try:
                    n = _checked(name, _percent(cell))
                except ValueError as err:
                    errors.append(f"{SETTINGS_SHEET} {cell.coordinate} Safety factor {pair[0]} · {pair[1]}: "
                                  f"{err} ({cell.value!r})")
                    continue
                if n is not None:
                    given[name] = n
            if given and pair in found:
                errors.append(f"{SETTINGS_SHEET} A{r}: 안전율 줄 {pair[0]} · {pair[1]} 중복 ({found[pair]}행) — 한 행만 남기기")
            elif given:
                safety[pair], found[pair] = given, r
            continue
        col = by_label.get("".join(a.split()).lower())
        if in_safety and col is None and r not in covered and factor_at(r):
            at = f"B{r}: Duty" if turn else f"A{r}: Turn type"
            errors.append(f"{SETTINGS_SHEET} {at} 누락 또는 잘못된 값 — 안전율 표의 Turn type과 Duty 확인 필요")
            continue
        value = _raw(b, percent=bool(col) and col.key in PERCENT_KEYS)
        if value is None:
            continue
        if col is None:
            errors.append(f"{SETTINGS_SHEET} A{r}: 알 수 없는 설정 이름 '{a}' — 양식의 이름을 그대로 입력")
        elif col.key in found:
            errors.append(f"{SETTINGS_SHEET} A{r}: 설정 이름 '{a}' 중복 (B{found[col.key]}) — 한 행만 남기기")
        else:
            settings[col.key], found[col.key] = InputCell(value, f"{SETTINGS_SHEET} B{r} {col.label}"), r
    if not tabled and not outside:
        issues.append(f"{SETTINGS_SHEET}: 안전율 표의 머리 행({' | '.join(SAFETY_HEAD)}) 없음 — 파일의 안전율을 읽지 않음")
    return settings, safety, header, errors


def _read_safety_lines(ws: Any, lines: list[ValveLine], inputs: dict[str, dict[str, InputCell]]) -> list[str]:
    """데이터시트 Settings의 줄별 Turn type · Duty. Table을 정렬해도 같은 안전율을 쓰도록 Line ID로 잇는다."""
    if ws.max_column < 7:
        return []
    if not all(_same(ws.cell(1, j).value, label) for j, label in enumerate(SAFETY_LINE_HEAD, 7)):
        # 열을 끼웠거나 머리 글을 지운 표도 놓치지 않는다. 안전율 표 오른쪽의 다른 메모는 읽지 않는다.
        heads = {_name(c.value) for c in ws[1][5:]}
        shifted = sum(_name(label) in heads for label in SAFETY_LINE_HEAD) >= 2
        pairs = ws.iter_rows(min_row=2, min_col=8, max_col=9, values_only=True)
        if shifted or any(turn in TURN_TYPES and duty in DUTIES for turn, duty in pairs):
            return [f"{SETTINGS_SHEET} G1:I1 — 줄별 조건 표의 열 이름 확인 필요 ({' | '.join(SAFETY_LINE_HEAD)})"]
        return []
    ids = {line.line_id for line in lines}
    seen: set[str] = set()
    errors = []
    for key, turn, duty in ws.iter_rows(min_row=2, min_col=7, max_col=9):
        if all(_text(c.value) is None for c in (key, turn, duty)):
            continue
        line_id = _text(key.value)
        if line_id not in ids or line_id in seen:
            reason = "중복" if line_id in seen else "Table에 없음"
            errors.append(f"{SETTINGS_SHEET} {key.coordinate} Line ID '{line_id or ''}' {reason} — 확인 필요")
            continue
        seen.add(line_id)
        given = inputs.setdefault(line_id, {})
        for cell, col in zip((turn, duty), LINE_COLUMNS[:2]):
            where = f"{SETTINGS_SHEET} {cell.coordinate} {col.label}"
            if col.key in given:
                errors.append(f"{where} 중복 ({given[col.key].where}) — 한 곳에만 입력")
            elif (value := _raw(cell)) is None:
                errors.append(f"{where} 빈 칸 — 입력 필요")
            else:
                given[col.key] = InputCell(value, where)
    return errors


def _text(v: Any) -> str | None:
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s or None


def _typed_text(cell: Any, dated: bool = False) -> str | None:
    """글 칸의 값. 글자 그대로 들이면 안 되는 값은 ValueError(이유 — 할 일)다: 수식 오류 값(#N/A · #REF! — 태그 · 견적서까지 그대로 간다)과
    엑셀이 날짜로 바꾼 값(`3/4` · `1-2`를 치면 날짜가 된다 — Size · 태그가 "2026-03-04 00:00:00"이 된다).
    dated = 날짜를 적는 칸(Created) — 날짜를 받고 시각 없이 적는다."""
    v = cell.value
    if cell.data_type == "e":
        raise ValueError(f"수식 오류 값 ({v}) — 수정한 뒤 다시 가져오기")
    if isinstance(v, (datetime, date, time)):
        day = v.date() if isinstance(v, datetime) and v.time() == time() else v
        if not dated:
            raise ValueError(f"날짜로 저장된 값 ({day}) — 셀 서식을 텍스트로 변경한 뒤 다시 입력")
        return str(day)
    return _text(v)


def _sheet(wb: Any, name: str) -> Any | None:
    """그 이름의 시트 — 대소문자 · 빈칸은 가리지 않는다(`settings` · `Settings `도 Settings 시트다. 이름 하나 때문에
    배치 공통 조건이 말없이 빠지지 않게)."""
    return next((wb[n] for n in wb.sheetnames if _same(n, name)), None)


def _renamed_settings(wb: Any, valves: Any) -> list[str]:
    """Settings 시트가 없는 파일에서 그 꼴의 시트(A · B열에 설정 표나 안전율 표의 머리 행이 있다)의 이름 — `Settings (2)` · `설정`처럼
    이름이 달라 읽지 않는 시트다. 말없이 두면 배치 공통 조건 · 안전율 없이 사이징한다."""
    heads = (SETTINGS_HEAD[:2], SAFETY_HEAD[:2])
    return [ws.title for ws in wb.worksheets if ws is not valves and any(
        _same(a, head[0]) and _same(b, head[1])
        for a, b in ws.iter_rows(max_row=min(ws.max_row, SETTINGS_SCAN_ROWS), max_col=2, values_only=True) for head in heads)]


_FORMULA = re.compile(rb"<f[\s>/]")  # 시트 XML의 수식 칸
HEADER_CELLS = {"quote_number": "D2", "revision": "D3", "customer": "I2", "description": "I3", "assignee": "N2", "created": "N3"}
HEADER_LABELS = {"quote_number": "Quote Number", "revision": "Revision #", "customer": "Customer", "description": "Description",
                 "assignee": "Assignee", "created": "Created"}   # 머리말의 이름표 — 양식에는 끝에 ':'를 붙여 적는다
DATED_HEADER = "created"  # 날짜를 적는 머리말 칸 — 다른 글 칸의 날짜는 엑셀이 바꾼 값이라 오류다(_typed_text)
UNCOMPUTED_SHOWN = 10


@dataclass
class _Layout:
    """입력 시트 하나를 읽는 자리. SST 모양(열 자리)과 Valves 모양(열 이름)은 여기까지만 다르고, 줄은 같은 코드가 읽는다."""

    ws: Any
    units: Units
    first_row: int                         # 첫 밸브 줄
    valve_at: list[tuple[Col, int]]        # 밸브 값 열과 0부터 센 자리 — Col.letter는 이 파일에서의 열 글자다
    line_at: list[tuple[Col, int]]         # 줄 설정 열
    read_cols: set[int]                    # 읽는 열(1부터) — 병합 칸 · 계산값 없는 수식을 이 열에서 찾는다
    header: dict[str, Any] = field(default_factory=dict)     # 이 시트에 적힌 머리말 (SST 표 — Valves 양식은 Settings 시트에 적는다)
    fixed_cells: frozenset[str] = frozenset()                # 줄 밖에서 읽는 칸(머리말 · 단위 칸) — 계산값 없는 수식을 여기서도 찾는다
    number_lines: bool = False             # Line ID 열이 없다 — 줄 차례대로 번호를 붙이고 알리지 않는다


def _uncomputed(source: Path | bytes, layout: _Layout, settings_ws: Any | None) -> list[str]:
    """계산값이 파일에 없는 수식 칸 — 읽는 칸(머리말 · 단위 · 밸브 입력 · 줄 설정 · Settings 시트)만 본다.
    그런 칸은 빈 칸으로 읽혀 값이 말없이 '요구 없음' · 기본값이 된다(엑셀이 아닌 도구가 수식을 써 넣은 파일). 엑셀에서 열어
    저장하면 계산값이 들어간다. 수식이 하나도 없는 파일(대부분)은 다시 읽지 않는다.
    엑셀이 빈 글자로 계산한 수식(`=IF(…,"",…)`)은 계산값이 있는 칸이다 — 값은 없어도 형이 글(str)로 저장된다. 빈 칸으로 읽고 알리지 않는다
    (알리면 엑셀에서 다시 저장해도 풀리지 않는다)."""
    def opened() -> Any:
        return BytesIO(source) if isinstance(source, (bytes, bytearray)) else source

    with zipfile.ZipFile(opened()) as z:
        if not any(_FORMULA.search(z.read(n)) for n in z.namelist() if n.startswith("xl/worksheets/")):
            return []
    formulas = load_workbook(opened())  # 수식 그대로 (layout.ws는 계산값으로 읽은 것이다)
    found = []
    for sheet, table in ((layout.ws, True), (settings_ws, False)):
        if sheet is None:
            continue
        for (row, col), cell in sorted(formulas[sheet.title]._cells.items()):
            computed = sheet._cells.get((row, col))  # 같은 칸을 계산값으로 읽은 것
            if cell.data_type != "f" or getattr(computed, "value", None) is not None or getattr(computed, "data_type", None) == "str":
                continue
            if not table:
                found.append(f"{SETTINGS_SHEET} {cell.coordinate}")
            elif row >= layout.first_row and col in layout.read_cols:
                found.append(f"{row}행 {get_column_letter(col)}열")
            elif cell.coordinate in layout.fixed_cells:
                found.append(cell.coordinate)
    formulas.close()
    out = [f"{where}: 수식의 계산값이 파일에 없어 빈 칸으로 읽힘 — 엑셀에서 열어 저장한 뒤 다시 가져오기"
           for where in found[:UNCOMPUTED_SHOWN]]
    if len(found) > UNCOMPUTED_SHOWN:
        out.append(f"수식의 계산값이 없는 칸이 {len(found) - UNCOMPUTED_SHOWN}칸 더 있음")
    return out


def _units(ws: Any, issues: list[str], errors: list[str]) -> Units:
    """SST 표의 단위 칸 → Batch 단위. 밸브 값을 바꾸는 단위(토크 · 힘 · 길이) 칸이 비면 오류다 — kgf·m로 적은 값을 N·m로 읽으면
    열 배 가까이 틀린다. 결과에만 쓰는 단위(무게 · rim pull)는 기본 단위로 보고 알린다. 모르는 단위는 ValueError."""
    defaults, found = Units(), {}
    for kind, ref in UNIT_CELLS.items():
        text = _text(ws[ref].value)
        if text is None:
            text = getattr(defaults, kind)
            if kind in INPUT_UNITS:
                errors.append(f"{ref}: {UNIT_LABELS[kind]} 단위 칸 비어 있음 — 값을 읽을 단위를 알 수 없음 "
                              f"({' · '.join(UNIT_CHOICES[kind])} 중 하나 입력)")
            else:
                issues.append(f"{ref}: {UNIT_LABELS[kind]} 단위 칸이 비어 있어 기본 단위({text})로 처리")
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
            issues.append(f"{col.letter}{HEADER_ROW} 열 제목이 '{head}' — 양식은 '{col.label.strip()}'. "
                          f"{col.letter}열 값은 {col.label.strip()} 값으로 읽음")
        elif col.unit in UNIT_CELLS and bracket and not _same(unit.rstrip("] "), getattr(units, col.unit)):
            issues.append(f"{col.letter}{HEADER_ROW} 열 제목은 '{head}', 단위 칸 {UNIT_CELLS[col.unit]}는 {getattr(units, col.unit)} — "
                          f"값은 단위 칸({getattr(units, col.unit)})으로 읽음")


def _is_table(ws: Any) -> bool:
    """SST Batch 표인가 — 6행 A열 'Line ID', I열 'Valve required torque'."""
    head = _text(ws["I6"].value)
    return _text(ws["A6"].value) == "Line ID" and head is not None and "torque" in head.lower()


def _table_layout(ws: Any, issues: list[str], errors: list[str]) -> _Layout:
    """SST Batch 표 — 밸브 값은 A–V의 열 자리로, 줄 설정(BH–BW) · 스템(BX–BY) 열은 6행 머리 글이 맞을 때 읽는다.
    단위는 단위 칸, 머리말은 2–3행의 칸이다."""
    units = _units(ws, issues, errors)
    line_cols = _headed_columns(ws, units, issues, errors, LINE_COLUMNS, "줄 설정 열")
    stem_cols = _headed_columns(ws, units, issues, errors, STEM_COLUMNS, "스템 열")
    _input_heads(ws, units, issues)
    valve_at = [(c, column_index_from_string(c.letter) - 1) for c in (*INPUT_COLUMNS, *stem_cols) if c.key]
    line_at = [(c, column_index_from_string(c.letter) - 1) for c in line_cols]
    read = set(range(1, LAST_INPUT_COL + 1)) | {at + 1 for _, at in valve_at + line_at}
    header: dict[str, Any] = {}
    for key, ref in HEADER_CELLS.items():
        try:
            header[key] = _typed_text(ws[ref], dated=key == DATED_HEADER)
        except ValueError as err:
            errors.append(f"{ref} {HEADER_LABELS[key]}: {err}")
    return _Layout(ws, units, FIRST_ROW, valve_at, line_at, read, header, frozenset(UNIT_CELLS.values()) | frozenset(HEADER_CELLS.values()))


def _name(head: Any) -> str:
    """머리 글 · 이름표 → 비교하는 이름. 단위 꼬리([N.m])와 끝의 ':'를 떼고, 대소문자 · 빈칸 · 뺄셈표(− · -)를 가리지 않는다."""
    return "".join(str(head or "").partition("[")[0].split()).lower().replace("−", "-").rstrip(":")


def _header_row(ws: Any) -> int | None:
    """시트 Valves의 머리 줄 — 'Valve required torque' 머리가 있는 첫 행. 위쪽 줄(도움말)을 지우거나 줄을 더해도 찾는다."""
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, HEAD_SEARCH_ROWS)):
        if any(_name(c.value) == _name(REQUIRED_HEAD) for c in row):
            return row[0].row
    return None


def _head_unit(col: Col, head: str, where: str, has_values: bool, units: dict[str, tuple[str, str, bool]], errors: list[str]) -> None:
    """머리 글의 단위([ ] 안)를 본다. 값이 든 토크 · 힘 · 길이 열은 단위가 있어야 하고(units에 모은다: 종류 → (단위, 칸, 값이 있나)),
    같은 종류의 열끼리 같아야 한다. 값이 없는 열은 잘못 읽을 값이 없어 따지지 않는다 — 그 종류에 값이 든 열이 없을 때만 그 단위를 쓴다
    (양식의 MAST 칸을 비워 두고 Valve required torque의 단위만 바꿔도 막히지 않는다).
    단위가 정해진 열(Stroke time [sec] · Voltage [V] …)에 다른 단위가 적혀 있으면 오류다 — 분으로 적은 값을 초로 읽지 않게."""
    unit = head.partition("[")[2].rstrip("] ").strip()
    if col.unit not in INPUT_UNITS:
        if unit and col.unit and not _same(unit, col.unit):
            errors.append(f"{where}: 열 제목 '{head}' — {col.label}에 사용할 수 있는 단위: {col.unit}")
        return
    choices = " · ".join(UNIT_CHOICES[col.unit])
    try:
        known = bool(unit) and factor(col.unit, unit) is not None
    except ValueError:
        known = False
    if not known:
        if has_values and not unit:
            errors.append(f"{where}: 열 제목 '{head}'에 단위 없음 — 값을 읽을 단위를 알 수 없음 "
                          f"('{col.label} [{UNIT_CHOICES[col.unit][0]}]'처럼 {choices} 중 하나 입력)")
        elif has_values:
            errors.append(f"{where}: 열 제목 '{head}'의 단위 '{unit}' — 알 수 없는 단위 ({choices} 중 하나 입력)")
        return
    first = units.get(col.unit)
    if first is None or (has_values and not first[2]):       # 값이 든 열의 단위가 그 종류의 단위다
        units[col.unit] = (unit, where, has_values)
    elif has_values and factor(col.unit, first[0]) != factor(col.unit, unit):
        errors.append(f"{where}: 열 제목 '{head}'의 단위가 {first[1]}({first[0]})와 다름 — {UNIT_LABELS[col.unit]} 단위는 한 가지로 통일 필요")


def _valves_layout(ws: Any, base: Units, issues: list[str], errors: list[str]) -> _Layout:
    """입력 양식(시트 Valves) — 머리 이름으로 열을 찾는다. 아는 이름(NAMED_COLUMNS)의 열만 읽고, 모르는 머리 · 머리 없는 열에
    값이 있으면 오류다(그 값이 말없이 버려지지 않게). 같은 머리가 둘이면 뒤의 것은 읽지 않고 오류로 알린다.
    단위는 머리 글에서 읽는다(_head_unit — 값이 든 열의 단위가 먼저다). 머리에 없는 종류와 결과 단위(무게 · rim pull)는 base —
    지금의 Batch 단위 — 그대로다."""
    head_row = _header_row(ws)
    if head_row is None:
        raise ValueError(f"입력 양식이 아님: 시트 '{VALVES_SHEET}'의 제목 행에 '{REQUIRED_HEAD}' 열 필요 (양식을 다시 내려받기)")
    first = head_row + 1
    known = {_name(c.label): c for c in NAMED_COLUMNS}
    valve_keys = {c.key for c in VALVE_NAMED}
    filled = {col for (row, col), cell in ws._cells.items() if row >= first and cell.value is not None}   # 값이 든 열
    valve_at: list[tuple[Col, int]] = []
    line_at: list[tuple[Col, int]] = []
    seen: dict[str, str] = {}
    head_units: dict[str, tuple[str, str, bool]] = {}
    unknown = False
    for cell in ws[head_row]:
        head = _text(cell.value)
        col = known.get(_name(head)) if head else None
        if col is None:
            if cell.column in filled and head:
                errors.append(f"{cell.coordinate}: 알 수 없는 열 이름 '{head}' — 그 열의 값을 읽지 못함")
                unknown = True
            elif cell.column in filled:
                errors.append(f"{get_column_letter(cell.column)}열: {head_row}행 열 제목 없이 값만 있음 — 열 제목을 입력하거나 값을 삭제")
            continue
        if col.key in seen:
            errors.append(f"{cell.coordinate}: 열 제목 '{head}' 중복 ({seen[col.key]}에도 있음) — 한 열만 남기고 삭제 필요")
            continue
        seen[col.key] = cell.coordinate
        _head_unit(col, head, cell.coordinate, cell.column in filled, head_units, errors)
        (valve_at if col.key in valve_keys else line_at).append((replace(col, letter=get_column_letter(cell.column)), cell.column - 1))
    if unknown:
        errors.append("입력할 수 있는 열 이름: " + " · ".join(c.label for c in NAMED_COLUMNS))
    units = replace(base, **{kind: unit for kind, (unit, *_) in head_units.items()})
    read = {at + 1 for _, at in valve_at + line_at}
    return _Layout(ws, units, first, valve_at, line_at, read, number_lines="line_id" not in seen)


def _used_rows(ws: Any, first_row: int) -> list[int]:
    """값이 든 칸이 하나라도 있는 줄(첫 밸브 줄부터). 서식만 칠해 둔 빈 줄이 수만 개여도 그 줄들은 훑지 않는다
    (openpyxl은 칸을 읽을 때마다 칸을 만든다 — 5만 줄이면 몇 초가 걸렸다)."""
    return sorted({row for (row, _), cell in ws._cells.items() if row >= first_row and cell.value is not None})


def read_batch(source: Path | bytes, base: Units | None = None) -> BatchFile:
    """입력 엑셀을 읽는다. 시트 `Valves`가 있으면 입력 양식(열 이름), 없으면 SST Batch 표(시트 `Table` 또는 첫 시트 — 열 자리)다.
    첫 시트가 SST Batch 표가 아니면 그 시트를 입력 양식으로 읽어 본다(시트 이름을 바꾼 파일).
    base = 지금의 Batch 단위 — 입력 양식이 적지 않는 단위(결과 단위 · 머리에 없는 종류)는 이것을 그대로 둔다."""
    base = base or Units()
    wb = load_workbook(BytesIO(source) if isinstance(source, (bytes, bytearray)) else source, data_only=True)
    issues: list[str] = []
    errors: list[str] = []
    ws = _sheet(wb, VALVES_SHEET)
    if ws is None:
        table = _sheet(wb, SHEET)
        ws = table if table is not None else wb.worksheets[0]
        layout = _table_layout(ws, issues, errors) if _is_table(ws) else _valves_layout(ws, base, issues, errors)
    else:
        layout = _valves_layout(ws, base, issues, errors)
    units, first = layout.units, layout.first_row
    settings_ws = _sheet(wb, SETTINGS_SHEET)
    errors += _uncomputed(source, layout, settings_ws)
    errors += [f"{rng}: 병합된 칸 — 첫 칸 외에는 빈 칸으로 읽힘. 병합을 해제하고 줄마다 값 입력" for rng in _merged_inputs(layout)]
    lines: list[ValveLine] = []
    inputs: dict[str, dict[str, InputCell]] = {}
    valve_at, line_at = layout.valve_at, layout.line_at
    letters = {c.key: c.letter for c, _ in valve_at}
    width = max(at + 1 for _, at in valve_at + line_at)
    for r in _used_rows(ws, first):
        row = next(ws.iter_rows(min_row=r, max_row=r, max_col=width))
        given = {c.key: InputCell(v, f"{r}행 {c.letter}열 {c.label}") for c, at in line_at
                 if (v := _raw(row[at], c.key in PERCENT_KEYS)) is not None}
        if all(_text(row[at].value) is None for _, at in valve_at):
            if given:
                errors.append(f"{r}행: 밸브 값 없이 줄 설정({', '.join(g.where.split(' ', 1)[1] for g in given.values())})만 있음")
            continue
        values: dict[str, Any] = dict.fromkeys(VALVE_KEYS)   # 파일에 없는 열은 빈 칸이다 — Quantity도 1로 보지 않는다
        refused: set[str] = set()  # 틀린 값이 적힌 칸 — 그 칸을 "없다 · 비어 있다"로 또 알리지 않는다
        for c, at in valve_at:
            cell = row[at]
            if c.key in TEXT_KEYS:
                try:
                    values[c.key] = _typed_text(cell)
                except ValueError as err:
                    errors.append(f"{r}행 {c.letter}열 {c.label.strip()}: {err}")
                    refused.add(c.key)
                continue
            try:
                n = _checked(c.key, _percent(cell) if c.key.startswith("sf_") else _number(cell.value))
            except ValueError as err:
                errors.append(f"{r}행 {c.letter}열 {c.label.strip()}: {err} ({cell.value!r}) — 수정한 뒤 다시 가져오기")
                refused.add(c.key)
                n = None
            values[c.key] = units.read(c.unit, n) if c.unit in INPUT_UNITS else n
        if values["line_id"] is None and layout.number_lines:
            values["line_id"] = str(len(lines) + 1)
        elif values["line_id"] is None:
            values["line_id"] = str(r - first + 1)
            issues.append(f"{r}행: Line ID가 없어 줄 번호({values['line_id']})로 지정")
        if values["seating_torque_nm"] is None and "seating_torque_nm" not in refused:
            errors.append(f"{r}행 (Line {values['line_id']}): Valve required torque 없음")
        if values["coupling_type"] and coupling_kind(values["coupling_type"]) is None:
            issues.append(f"{r}행 {letters['coupling_type']}열 Coupling type: 알 수 없는 이름 '{values['coupling_type']}' — 추력 요구로 thrust · "
                          "non-thrust를 정하고 Check로 표시 (사용할 수 있는 이름: thrust · non-thrust · Thrust Base - Threaded · Bore and … Key)")
        if values["quantity"] is None and "quantity" not in refused:  # 빈 칸 = 미확인 — 1로 바꾸지 않는다(사용자 결정 2026-12-05). 견적서는 수량을 채워야 낸다
            issues.append(f"{r}행 (Line {values['line_id']}): Quantity 빈 칸 — 견적서를 만들려면 수량 입력 필요")
        lines.append(ValveLine(**values))
        if given:
            inputs[values["line_id"]] = given
    settings, safety, noted = {}, {}, {}
    if settings_ws is not None:
        settings, safety, noted, more = _read_settings(settings_ws, units, issues)
        errors += more
        if _is_table(ws):
            errors += _read_safety_lines(settings_ws, lines, inputs)
    else:
        errors += [f"시트 '{name}': {SETTINGS_SHEET} 시트의 표가 있으나 시트 이름이 다름 — 읽지 않음. 시트 이름 변경 필요: '{SETTINGS_SHEET}'"
                   for name in _renamed_settings(wb, ws)]
    header = {key: layout.header.get(key) or noted.get(key) for key in HEADER_LABELS}   # 머리말: 그 시트의 칸, 없으면 Settings 시트
    wb.close()
    ids = [ln.line_id for ln in lines]
    for dup in sorted({i for i in ids if ids.count(i) > 1}):
        errors.append(f"Line ID {dup} 중복 — 결과가 Line ID로 저장되어 한 줄이 다른 줄을 덮어씀. 중복되지 않게 수정 필요")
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


def new_table_sheet(units: Units, header: dict[str, Any] | None = None) -> tuple[Workbook, Any]:
    """SST Batch 표 머리(1–6행)를 그린다 — 데이터시트의 꼴이다(SST 양식 A–BC 그대로)."""
    header = header or {}
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    labels = {"C2": "Quote Number:", "C3": "Revision #:", "H2": "Customer:", "H3": "Description:", "M2": "Assignee:",
              "M3": "Created:", "R1": "Units", "R2": "Length", "T2": "Force", "V2": "Torque", "R3": "Mass", "T3": "RimPull"}
    for ref, text in labels.items():
        ws[ref] = text
        ws[ref].font = Font(bold=True)
    for key, ref in HEADER_CELLS.items():
        write_cell(ws[ref], header.get(key))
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
    for i in range(1, column_index_from_string(OUTPUT_COLUMNS[-1].letter) + 1):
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


def add_safety_sheet(wb: Workbook, settings: Settings, pairs: dict[str, tuple[str, str]]) -> None:
    """데이터시트용 Settings — SST 표에는 Included와 안전율 표를 고르는 Turn type · Duty 칸이 없다.
    공통 조건과 쓴 안전율은 입력 양식과 같은 표로 적고, 배치와 다른 줄만 Line ID와 함께 따로 적는다."""
    ws = wb.create_sheet(SETTINGS_SHEET)
    ws.append(SETTINGS_HEAD[:2])
    ws.append((SAFETY_HEAD[0], settings.turn_type))
    ws.append((SAFETY_HEAD[1], settings.duty))
    ws["A5"] = SAFETY_TITLE
    ws["A5"].font = Font(bold=True)
    ws.append(SAFETY_HEAD)
    for turn, duty in dict.fromkeys(pairs.values()):
        sf = settings.safety_for(turn, duty)
        # 빈 칸은 가져올 배치의 값을 물려받는다. 0으로 계산한 칸도 0을 적어 다른 배치의 안전율이 남지 않게 한다.
        modulating = (sf.modulating_pct or 0) if duty == "Modulating" else None
        ws.append((turn, duty, sf.seating_pct or 0, modulating, sf.included_pct or 0))
    for row in (1, 6):
        for cell in ws[row]:
            if cell.value:
                cell.font, cell.fill = WHITE, HEAD_FILL
    overrides = [(i, *pair) for i, pair in pairs.items() if pair != (settings.turn_type, settings.duty)]
    if overrides:
        for j, label in enumerate(SAFETY_LINE_HEAD, 7):
            cell = ws.cell(1, j, label)
            cell.font, cell.fill = WHITE, HEAD_FILL
        for r, values in enumerate(overrides, 2):
            for j, value in enumerate(values, 7):
                write_cell(ws.cell(r, j), value)
    for letter in "ABCDEGHI":
        ws.column_dimensions[letter].width = 22 if letter in "AG" else 16


def add_settings_sheet(wb: Workbook, units: Units) -> None:
    """시트 `Settings` — 배치 공통 조건(`Setting | Value | Allowed values | Default`)과 안전율 표. 줄 설정의 이름이 여기 다 있다."""
    ws = wb.create_sheet(SETTINGS_SHEET)
    ws["A1"] = "Batch settings"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = ("Applies to every line. A blank Value keeps the current Batch settings (the defaults, when run from the command line). "
                f"A value that differs for one line: add a column to the {VALVES_SHEET} sheet with the setting's name as its header (e.g. Voltage [V]).")
    ws["A3"] = (f"The {VALVES_SHEET} sheet also reads these columns when they are added by name: "
                + ", ".join(unit_label(c, units) for c in VALVE_NAMED if c.key not in TEMPLATE_KEYS) + ".")
    ws["A2"].font = ws["A3"].font = NOTE
    row = 4
    for label in HEADER_LABELS.values():       # 견적 머리말 — 이름표 | 값
        row += 1
        ws.cell(row=row, column=1, value=label).font = Font(bold=True)
        ws.cell(row=row, column=2).fill = LINE_FILL
    row += 2
    head_row = row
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
    ws.freeze_panes = f"A{head_row + 1}"


def template_bytes(units: Units | None = None) -> bytes:
    """빈 입력 양식 — 시트 `Valves`(밸브 값 16칸, `TEMPLATE_COLUMNS`) + 시트 `Settings`(견적 머리말 · 배치 공통 · 안전율 표).
    시트 Valves는 1행 도움말, 2행 머리, 3행부터 줄이 전부다. 단위는 머리 글에 있고 머리 칸에서 고른다. 읽을 때는 이 자리가 아니라
    머리 이름으로 찾는다(_valves_layout). 고정 목록(Turn type · 단위)에만 드롭다운을 건다."""
    units = units or Units()
    wb = Workbook()
    ws = wb.active
    ws.title = VALVES_SHEET
    last = TEMPLATE_HEAD_ROW + TEMPLATE_ROWS
    for j, col in enumerate(TEMPLATE_COLUMNS, start=1):
        letter = get_column_letter(j)
        hint = ws.cell(row=TEMPLATE_HEAD_ROW - 1, column=j, value=TEMPLATE_HINTS.get(col.key))
        hint.font, hint.alignment = NOTE, Alignment(wrap_text=True, vertical="bottom")   # 옆 칸에도 글이 있어 줄을 바꿔 다 보이게 한다
        head = ws.cell(row=TEMPLATE_HEAD_ROW, column=j, value=unit_label(col, units))
        head.font = Font(bold=True)
        head.fill = LINE_FILL if col.key in LINE_INPUTS else SUB_FILL      # 줄 설정 열은 빈 칸 = Settings
        head.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[letter].width = 16.7
        if col.unit in INPUT_UNITS:                                         # 단위는 머리 칸에서 고른다
            _dropdown(ws, head.coordinate, tuple(f"{col.label} [{unit}]" for unit in UNIT_CHOICES[col.unit]))
        if _choices(col.key):
            _dropdown(ws, f"{letter}{TEMPLATE_HEAD_ROW + 1}:{letter}{last}", _choices(col.key))
    ws.row_dimensions[TEMPLATE_HEAD_ROW - 1].height = 26
    ws.row_dimensions[TEMPLATE_HEAD_ROW].height = 32
    ws.freeze_panes = f"A{TEMPLATE_HEAD_ROW + 1}"
    add_settings_sheet(wb, units)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
