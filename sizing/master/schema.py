"""원본 엑셀(②③)의 시트 · 열 · 관계 정의 — 이 파일 한 곳에만 둔다 (CLAUDE.md 데이터 규칙).

원본은 평범한 표다 (사용자 결정 2026-12-04, docs/DESIGN.md):
- `master/sizing.xlsx` — 액추에이터(계열 → 크기 → 모델 → 토크표), 기어박스(기어 계열 → 기어), 플랜지, 옵션.
- `master/prices.xlsx` — 가격. 사이징 물건의 이름(키)으로 짠다.
- 값은 그 값이 달린 대상의 표에 한 번 둔다(계열 값은 계열 행에, 크기 값은 크기 행에). 자식 행은 부모 표의 행을 찾아 읽는다.
  크기마다 다른 값이라고 밝혀지면 그 열을 크기 표로 내린다 — 예외를 적는 표는 없다.
- 시트마다 1행 열 키, 2행 짧은 설명 · 단위, 3행부터 값. 출처 · 메모 열은 두지 않는다.
- 값: 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0. 셋을 섞지 않는다.
- 시트 사이 관계는 열의 `ref`로 선언한다. 무결성 점검(checks.py) · 빈 양식(tools/make_master_templates.py)이 이 선언에서 나온다.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

DType = Literal["text", "number", "enum", "list"]

NOT_APPLICABLE = "N/A"
LIST_SEP = "|"
HEADER_ROW, LABEL_ROW, FIRST_DATA_ROW = 1, 2, 3


@dataclass(frozen=True)
class Ref:
    """관계 — 이 열의 값(목록이면 항목마다)이 targets("시트.열") 가운데 한 곳에 있어야 한다.

    allow: 언제나 되는 값 (예: "*" = 모든 크기).
    must: 없으면 오류([Match]를 막는다 — 부모 행이 없는 자식 행). False면 경고(기준표 · 가격처럼 나중에 채워질 수 있는 것).
    """

    targets: tuple[str, ...]
    allow: tuple[str, ...] = ()
    must: bool = True


@dataclass(frozen=True)
class Column:
    key: str
    label: str
    dtype: DType = "text"
    unit: str = ""
    allowed: tuple[str, ...] = ()
    ref: Ref | None = None
    info: bool = False  # 설명 · 표기 열 — 판정에 쓰지 않는다. 비어 있어도 빈 칸(미확인)으로 세지 않는다

    @property
    def header_label(self) -> str:
        """엑셀 2행에 쓰는 짧은 설명 (단위를 붙인다)."""
        return f"{self.label} ({self.unit})" if self.unit else self.label


@dataclass(frozen=True)
class Sheet:
    name: str
    title: str
    key: tuple[str, ...]
    columns: tuple[Column, ...]

    @property
    def keys(self) -> tuple[str, ...]:
        return tuple(c.key for c in self.columns)

    def column(self, key: str) -> Column:
        for c in self.columns:
            if c.key == key:
                return c
        raise KeyError(f"{self.name}: 열 {key} 없음")


@dataclass(frozen=True)
class Workbook:
    name: str
    filename: str
    title: str
    sheets: tuple[Sheet, ...]

    def sheet(self, name: str) -> Sheet:
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(f"{self.filename}: 시트 {name} 없음")


# ── 열 만들기 도우미 ──────────────────────────────────────────────

def num(name: str, label: str, unit: str = "") -> Column:
    return Column(name, label, "number", unit)


def text(name: str, label: str, ref: Ref | None = None) -> Column:
    return Column(name, label, ref=ref)


def info(name: str, label: str) -> Column:
    return Column(name, label, info=True)


def enum(name: str, label: str, allowed: tuple[str, ...], unit: str = "") -> Column:
    return Column(name, label, "enum", unit, allowed)


def listed(name: str, label: str, ref: Ref | None = None) -> Column:
    return Column(name, label + f" ('{LIST_SEP}'로 나눈다)", "list", ref=ref)


def parent(target: str) -> Ref:
    """자식 → 부모 — 부모 행이 없으면 오류."""
    return Ref((target,))


def lookup(*targets: str, allow: tuple[str, ...] = ()) -> Ref:
    """기준표 · 다른 표에서 찾는 값 — 없으면 경고."""
    return Ref(targets, allow, must=False)


YN = ("Y", "N")
PHASES = ("3", "1", "DC")
FREQS = ("50", "60")
FLANGE_STANDARDS = ("ISO5210", "ISO5211")
GEAR_TYPES = ("worm", "bevel")
HANDWHEEL_TYPES = ("top", "side")
TURN_TYPES = ("Multi-turn", "Part-turn", "Linear")
OPTION_GROUPS = ("control", "signal", "fieldbus", "enclosure", "indicator", "power", "mechanical", "coating", "other")
OPTION_TRIGGERS = ("duty=Modulating", "enclosure=Explosionproof", "supply=option")

FLANGE = lookup("Flanges.flange")
SIZE = parent("ActuatorSizes.size")
RANGE_OR_SIZE = ("ActuatorRanges.range", "ActuatorSizes.size")

# ── sizing.xlsx — 액추에이터 · 기어박스 · 플랜지 · 옵션 ────────────────

ACTUATOR_RANGES = Sheet(
    "ActuatorRanges", "Actuator ranges — power supply, enclosure, duty of every size in the range",
    ("range",),
    (
        text("range", "계열 (예: MA)"),
        info("maker", "제조사"),
        info("name_external", "외부 이름 (예: Noah MA)"),
        enum("turn_type", "회전 형식", TURN_TYPES),
        enum("default_selected", "새 배치에서 고른다 (Y · N)", YN),
        info("description", "설명"),
        listed("phases", "상 (3 · 1 · DC)"),
        listed("frequencies", "주파수 Hz (50 · 60)"),
        listed("volts_std", "표준 전압 V"),
        listed("volts_option", "옵션 전압 V — 이 전압이면 옵션(Options.added_when = supply=option)이 붙는다"),
        text("duty_rating", "듀티 정격 (예: S2-15분)"),
        text("ip", "외함 등급 (예: IP68)"),
        num("ambient_min_c", "주위온도 최저", "°C"),
        num("ambient_max_c", "주위온도 최고", "°C"),
        enum("exp", "방폭(Ex d) Y · N", YN),
        num("max_starts_per_hour", "최대 starts/h", "/h"),
        num("max_turns", "최대 출력 회전수 (Limited turns)", "turns"),
        num("modulating_torque_pct", "모듈레이팅 정격 — 최대 토크 대비", "%"),
        num("stall_factor", "stall 배수 (모터 최대 토크 × 배수, MAST 비교)", "×"),
        enum("hw_standard", "표준 핸들 (top · side)", HANDWHEEL_TYPES),
        info("default_control", "Item name 제어 표기 기본값 (예: ON-OFF)"),
        num("tcb_gate_mm_min", "완충 베이스(TCB) 추천 동작 속도 — gate 밸브", "mm/min"),
        num("tcb_globe_mm_min", "완충 베이스(TCB) 추천 동작 속도 — globe 밸브", "mm/min"),
    ),
)

ACTUATOR_SIZES = Sheet(
    "ActuatorSizes", "Actuator sizes — weight and handwheels",
    ("size",),
    (
        text("size", "크기 (예: MA01)"),
        text("range", "계열", parent("ActuatorRanges.range")),
        num("weight_kg", "무게", "kg"),
        num("hw_side_ratio", "사이드 핸들 비 (없으면 N/A)", ":1"),
        num("hw_side_diameter_mm", "사이드 핸들 지름", "mm"),
        num("hw_top_ratio", "탑 핸들 비 (없으면 N/A)", ":1"),
        num("hw_top_diameter_mm", "탑 핸들 지름", "mm"),
    ),
)

ACTUATORS = Sheet(
    "Actuators", "Actuator models — size + output flange: the thrust and key bases",
    ("size", "flange"),
    (
        text("size", "크기", SIZE),
        text("flange", "출력 플랜지 (ISO 5210)", FLANGE),
        num("thrust_max_kn", "Thrust 베이스 최대 추력", "kN"),
        num("thrust_stem_max_mm", "Thrust 베이스 스템 최대", "mm"),
        num("thrust_stem_min_mm", "Thrust 베이스 스템 최소", "mm"),
        num("thrust_max_torque_nm", "Thrust 베이스 최대 토크", "N·m"),
        num("key_bore_max_mm", "Key 베이스 보어 최대", "mm"),
        num("key_bore_min_mm", "Key 베이스 보어 최소", "mm"),
        num("key_max_torque_nm", "Key 베이스 최대 토크", "N·m"),
    ),
)

ACTUATOR_SPEEDS = Sheet(
    "ActuatorSpeeds", "Actuator speeds — torque table per size × phase × kW × Hz × rpm",
    ("size", "phase", "motor_kw", "frequency_hz", "rpm"),
    (
        text("size", "크기", SIZE),
        enum("phase", "상", PHASES),
        num("motor_kw", "모터 출력", "kW"),
        enum("frequency_hz", "주파수", FREQS, "Hz"),
        num("rpm", "출력 회전수", "rpm"),
        num("max_torque_nm", "최대 토크", "N·m"),
        num("rated_torque_nm", "정격 토크", "N·m"),
    ),
)

GEARBOX_RANGES = Sheet(
    "GearboxRanges", "Gearbox ranges — maker, type, enclosure of every gearbox in the range",
    ("series",),
    (
        text("series", "계열 (예: SBWG)"),
        info("maker", "제조사"),
        enum("gear_type", "종류 (worm = part-turn, bevel = multi-turn)", GEAR_TYPES),
        info("input_type", "입력 형식 (예: M = M·O·V 입력 플랜지)"),
        text("ip", "외함 등급"),
        enum("exp", "방폭 Y · N", YN),
        info("description", "설명"),
    ),
)

GEARBOXES = Sheet(
    "Gearboxes", "Gearboxes — worm (part-turn) and bevel (multi-turn); a value the type does not have is N/A",
    ("gearbox",),
    (
        text("gearbox", "기어박스 (품명)"),
        text("series", "계열", parent("GearboxRanges.series")),
        num("ratio", "기어비", ":1"),
        num("mech_advantage", "기계적 이득 (MA)"),
        num("max_input_torque_nm", "최대 입력 토크", "N·m"),
        num("max_output_torque_nm", "최대 출력 토크", "N·m"),
        num("max_thrust_kn", "최대 추력 — 베벨. 웜은 N/A", "kN"),
        num("max_input_rpm", "최대 입력 회전수", "rpm"),
        listed("input_flanges", "입력 플랜지 (ISO 5210) — 붙는 것 모두", FLANGE),
        num("input_shaft_max_mm", "입력축 최대 지름 (Max ΦD)", "mm"),
        listed("output_flanges", "출력 플랜지", FLANGE),
        num("bore_max_mm", "키 보어 최대 (웜 보어 · 베벨 KEY)", "mm"),
        num("stem_max_mm", "TW 나사 스템 최대 (rising stem) — 베벨. 웜은 N/A", "mm"),
        num("weight_kg", "무게", "kg"),
    ),
)

FLANGES = Sheet(
    "Flanges", "Flanges — ISO 5210 (multi-turn) · ISO 5211 (part-turn) limits",
    ("standard", "flange"),
    (
        enum("standard", "규격", FLANGE_STANDARDS),
        text("flange", "플랜지 (예: F10)"),
        num("max_torque_nm", "최대 토크", "N·m"),
        num("max_thrust_kn", "최대 추력 (ISO 5211은 N/A)", "kN"),
        num("pcd_mm", "P.C.D", "mm"),
        info("bolts", "볼트 (예: 4-M10)"),
    ),
)

OPTIONS = Sheet(
    "Options", "Options — added to the Item after sizing",
    ("option",),
    (
        text("option", "옵션 코드 (예: PCU)"),
        enum("group", "묶음", OPTION_GROUPS),
        info("name", "이름"),
        info("description", "설명"),
        listed("available_for", "쓸 수 있는 계열 · 크기 (예: MA)", lookup(*RANGE_OR_SIZE)),
        listed("not_for", "쓸 수 없는 크기 (없으면 N/A)", lookup("ActuatorSizes.size")),
        enum("added_when", "이 요구가 있으면 기본으로 붙는다 (저절로 붙지 않으면 N/A)", OPTION_TRIGGERS),
        info("item_name_token", "Item name 표기 (비우면 옵션 코드)"),
        enum("modulating_rating", "모듈레이팅 정격으로 다시 본다 (Y · N)", YN),
        info("condition", "조건"),
    ),
)

SIZING = Workbook(
    "sizing", "sizing.xlsx", "Sizing data — actuators, gearboxes, options",
    (ACTUATOR_RANGES, ACTUATOR_SIZES, ACTUATORS, ACTUATOR_SPEEDS, GEARBOX_RANGES, GEARBOXES, FLANGES, OPTIONS),
)

# ── prices.xlsx — 가격 ───────────────────────────────────────────

PRICE_META = Sheet(
    "Meta", "Price list — name, currency, date, basis",
    ("item",),
    (
        text("item", "항목 (name · currency · date · basis)"),
        text("value", "값"),
    ),
)

ACTUATOR_PRICES = Sheet(
    "ActuatorPrices", "Actuator prices — size × motor kW",
    ("size", "motor_kw"),
    (
        text("size", "크기", lookup("ActuatorSizes.size")),
        num("motor_kw", "모터 출력", "kW"),
        num("price_krw", "가격", "원"),
    ),
)

OPTION_PRICES = Sheet(
    "OptionPrices", "Option prices — the most specific of size · range · * wins",
    ("option", "applies_to"),
    (
        text("option", "옵션", lookup("Options.option")),
        text("applies_to", "크기 · 계열 · * (모두)", lookup(*RANGE_OR_SIZE, allow=("*",))),
        num("price_krw", "가격", "원"),
    ),
)

GEARBOX_PRICES = Sheet(
    "GearboxPrices", "Gearbox prices — price = cost × markup (computed)",
    ("gearbox",),
    (
        text("gearbox", "기어박스", lookup("Gearboxes.gearbox")),
        num("cost_krw", "원가", "원"),
        num("markup", "배율 (예: 1.2)"),
    ),
)

CUSTOMERS = Sheet(
    "Customers", "Customer multipliers (* = default)",
    ("customer",),
    (
        text("customer", "고객 (* = 기본)"),
        num("multiplier", "배수"),
    ),
)

PRICES = Workbook(
    "prices", "prices.xlsx", "Prices (internal)",
    (PRICE_META, ACTUATOR_PRICES, OPTION_PRICES, GEARBOX_PRICES, CUSTOMERS),
)

WORKBOOKS: tuple[Workbook, ...] = (SIZING, PRICES)
