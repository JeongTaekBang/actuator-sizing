"""원본 엑셀(②③)의 시트 · 열 · 관계 정의 — 이 파일 한 곳에만 둔다 (CLAUDE.md 데이터 규칙).

원본 v3 — 상속 구조 (사용자 결정 2026-12-02, docs/DESIGN.md):
- `master/sizing.xlsx` — 사이징 원본. 액추에이터는 계열 → 크기 → 모델(크기 + 출력 플랜지), 기어는 계열 → 웜 · 베벨.
  값은 한 층에 한 번 둔다. 자식은 부모 값을 물려받는다 — 자식 시트에는 물려받는 열이 없다.
  자식이 부모와 다르면 Overrides 시트에 예외 한 줄을 출처와 함께 적는다.
- `master/configuration.xlsx` — Product options: 모델을 고른 뒤 붙이는 옵션 · 옵션을 붙이는 규칙 · 함께 못 쓰는 옵션.
- `master/prices.xlsx` — 가격. 사이징 물건의 이름(키)으로 짠다.
- 원본은 시험으로 검증한 예제 몇 줄로 시작하고, 나머지는 사람이 채우며 쓰면서 검증한다.
- 시트마다 1행 열 키, 2행 짧은 설명 · 단위, 3행부터 값. 맨 끝 두 열은 source(문서 · 쪽) · note다.
- 값: 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0. 셋을 섞지 않는다. 빈 칸은 "물려받음"이 아니다.
- 관계(Ref · RowRef · Cover) · 부모(Parent) · 물려주는 열(inherit)을 여기 선언한다.
  무결성 점검(checks.py) · 빈 양식(tools/make_master_templates.py)이 이 선언에서 나온다.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

DType = Literal["text", "number", "enum", "list"]
Use = Literal["key", "calc", "check", "display", "meta", "price"]

NOT_APPLICABLE = "N/A"
LIST_SEP = "|"
HEADER_ROW, LABEL_ROW, FIRST_DATA_ROW = 1, 2, 3
LAYOUT = 3  # 원본 구조 판 — 지난 불러온 기록과 다르면 처음 불러오는 원본으로 본다(registry.py)

# 빈 칸을 채워 줄 곳 (빈 칸을 채울 곳별로 묶는다)
NOAH_TECH, NOAH_SALES, SAMBO, RCK = "NOAH 기술", "NOAH 영업", "삼보", "RCK 내부"
PROVIDERS = (NOAH_TECH, NOAH_SALES, SAMBO, RCK)

RefKind = Literal["part", "assoc", "lookup"]


@dataclass(frozen=True)
class Ref:
    """관계 — 이 열의 값(목록이면 항목마다)이 다른 시트 열의 값 가운데 있어야 한다. targets 중 하나에만 있으면 된다.

    kind: part(자식 → 부모) · assoc(짝) · lookup(기준표 찾기). 점검 수준은 `checks.level_of`가 한 번에 정한다.
    allow: 언제나 되는 값 (예: "*" = 모든 크기).
    """

    targets: tuple[str, ...]  # "Sheet.column"
    kind: RefKind = "assoc"
    allow: tuple[str, ...] = ()


@dataclass(frozen=True)
class Column:
    key: str
    label: str
    dtype: DType = "text"
    unit: str = ""
    allowed: tuple[str, ...] = ()
    use: Use = "check"
    provider: str = ""
    ref: Ref | None = None
    inherit: bool = False  # 자식 시트의 행이 물려받는 열 — 자식은 Overrides로만 덮는다

    @property
    def header_label(self) -> str:
        """엑셀 2행에 쓰는 짧은 설명 (단위를 붙인다)."""
        return f"{self.label} ({self.unit})" if self.unit else self.label


@dataclass(frozen=True)
class Parent:
    """이 시트의 행이 물려받는 부모 — 부모 시트와, 부모 키를 든 이 시트의 열."""

    sheet: str
    column: str


@dataclass(frozen=True)
class Cover:
    """거꾸로 덮기 — 다른 시트(source)의 행마다 이 시트에 같은 값(columns)의 행이 있어야 한다 (예: 속도마다 가격 행)."""

    source: str
    columns: tuple[str, ...]
    what: str


@dataclass(frozen=True)
class RowRef:
    """여러 열 관계 — 이 시트의 (columns) 값 묶음이 target 시트의 (target_columns) 값 묶음 가운데 있어야 한다."""

    columns: tuple[str, ...]
    target: str
    target_columns: tuple[str, ...]
    kind: RefKind = "assoc"


@dataclass(frozen=True)
class Sheet:
    name: str
    card: str
    title: str
    key: tuple[str, ...]
    columns: tuple[Column, ...]
    parent: Parent | None = None
    covers: tuple[Cover, ...] = ()
    row_refs: tuple[RowRef, ...] = ()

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
    layout: int = LAYOUT

    def sheet(self, name: str) -> Sheet:
        for s in self.sheets:
            if s.name == name:
                return s
        raise KeyError(f"{self.filename}: 시트 {name} 없음")


# ── 열 만들기 도우미 ──────────────────────────────────────────────

def key(name: str, label: str, dtype: DType = "text", allowed: tuple[str, ...] = (), unit: str = "",
        ref: Ref | None = None) -> Column:
    return Column(name, label, dtype, unit, allowed, "key", ref=ref)


def num(name: str, label: str, unit: str = "", use: Use = "check", provider: str = NOAH_TECH,
        inherit: bool = False) -> Column:
    return Column(name, label, "number", unit, (), use, provider, inherit=inherit)


def text(name: str, label: str, use: Use = "check", provider: str = NOAH_TECH, ref: Ref | None = None,
         inherit: bool = False) -> Column:
    return Column(name, label, "text", "", (), use, provider, ref=ref, inherit=inherit)


def enum(name: str, label: str, allowed: tuple[str, ...], use: Use = "check", provider: str = NOAH_TECH,
         inherit: bool = False) -> Column:
    return Column(name, label, "enum", "", allowed, use, provider, inherit=inherit)


def listed(name: str, label: str, use: Use = "check", provider: str = NOAH_TECH, ref: Ref | None = None,
           inherit: bool = False) -> Column:
    return Column(name, label + f" ('{LIST_SEP}'로 나눈다)", "list", "", (), use, provider, ref=ref, inherit=inherit)


def source() -> Column:
    return Column("source", "출처 (문서 · 쪽, 또는 '사용자 확인 날짜')", "text", "", (), "meta")


def note() -> Column:
    return Column("note", "메모 — 옮겨 적을 때의 설명 (실주문 · 견적 내용은 쓰지 않는다)", "text", "", (), "meta")


YN = ("Y", "N")
PHASES = ("3", "1", "DC")
FREQS = ("50", "60")
FLANGE_STANDARDS = ("ISO5210", "ISO5211")
GEAR_TYPES = ("worm", "bevel")
HANDWHEEL_TYPES = ("top", "side")
TURN_TYPES = ("Multi-turn", "Part-turn", "Linear")
OPTION_GROUPS = ("control", "signal", "fieldbus", "enclosure", "indicator", "power", "mechanical", "coating", "other")
RULE_TRIGGERS = ("duty=Modulating", "enclosure=Explosionproof", "supply=option")

FLANGE = Ref(("Flanges.flange",), "lookup")
SIZE = Ref(("ActuatorSizes.size",), "part")

# ── sizing.xlsx — 사이징 원본 ──────────────────────────────────────

ACTUATOR_RANGES = Sheet(
    "ActuatorRanges", "Actuator", "Actuator ranges — values every size and model inherits",
    ("range",),
    (
        key("range", "계열 (예: MA)"),
        text("maker", "제조사", "display"),
        text("name_external", "외부 이름 (예: Noah MA)", "display"),
        enum("turn_type", "회전 형식", TURN_TYPES, "calc"),
        enum("default_selected", "새 배치에서 고른다 (Y · N)", YN, "display", RCK),
        text("description", "설명", "display"),
        listed("phases", "상 (3 · 1 · DC)", "calc", inherit=True),
        listed("frequencies", "주파수 Hz (50 · 60)", "calc", inherit=True),
        listed("volts_std", "표준 전압 V", "calc", inherit=True),
        listed("volts_option", "옵션 전압 V — Product options에서 옵션을 붙인다", inherit=True),
        text("duty_rating", "듀티 정격 (예: S2-15분)", inherit=True),
        text("ip", "외함 등급 (예: IP68)", inherit=True),
        num("ambient_min_c", "주위온도 최저", "°C", inherit=True),
        num("ambient_max_c", "주위온도 최고", "°C", inherit=True),
        enum("exp", "방폭(Ex d) Y · N", YN, inherit=True),
        num("max_starts_per_hour", "최대 starts/h", "/h", inherit=True),
        num("max_turns", "최대 출력 회전수 (Limited turns)", "turns", inherit=True),
        num("modulating_torque_pct", "모듈레이팅 정격 — 최대 토크 대비", "%", inherit=True),
        num("stall_factor", "stall 배수 (모터 최대 토크 × 배수, MAST 비교)", "×", inherit=True),
        enum("hw_standard", "표준 핸들 (top · side)", HANDWHEEL_TYPES, "display", inherit=True),
        text("default_control", "Item name 제어 표기 기본값 (예: ON-OFF)", "display"),
        source(),
        note(),
    ),
)

ACTUATOR_SIZES = Sheet(
    "ActuatorSizes", "Actuator", "Actuator sizes — inherit the range",
    ("size",),
    (
        key("size", "크기 (예: MA01)"),
        text("range", "계열", "calc", ref=Ref(("ActuatorRanges.range",), "part")),
        num("weight_kg", "무게", "kg", inherit=True),
        num("hw_side_ratio", "사이드 핸들 비 (없으면 N/A)", ":1", inherit=True),
        num("hw_side_diameter_mm", "사이드 핸들 지름", "mm", inherit=True),
        num("hw_top_ratio", "탑 핸들 비 (없으면 N/A)", ":1", inherit=True),
        num("hw_top_diameter_mm", "탑 핸들 지름", "mm", inherit=True),
        source(),
        note(),
    ),
    parent=Parent("ActuatorRanges", "range"),
)

ACTUATORS = Sheet(
    "Actuators", "Actuator", "Actuator models — size + output flange, inherit the size and range",
    ("size", "flange"),
    (
        key("size", "크기", ref=SIZE),
        key("flange", "출력 플랜지 (ISO 5210)", ref=FLANGE),
        num("thrust_max_kn", "Thrust 베이스 최대 추력", "kN"),
        num("thrust_stem_max_mm", "Thrust 베이스 스템 최대", "mm"),
        num("thrust_stem_min_mm", "Thrust 베이스 스템 최소", "mm"),
        num("thrust_max_torque_nm", "Thrust 베이스 최대 토크", "N·m"),
        num("key_bore_max_mm", "Key 베이스 보어 최대", "mm"),
        num("key_bore_min_mm", "Key 베이스 보어 최소", "mm"),
        num("key_max_torque_nm", "Key 베이스 최대 토크", "N·m"),
        source(),
        note(),
    ),
    parent=Parent("ActuatorSizes", "size"),
)

ACTUATOR_SPEEDS = Sheet(
    "ActuatorSpeeds", "Actuator", "Actuator speeds — torque table per size × phase × kW × Hz × rpm",
    ("size", "phase", "motor_kw", "frequency_hz", "rpm"),
    (
        key("size", "크기", ref=SIZE),
        key("phase", "상", "enum", PHASES),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        key("frequency_hz", "주파수", "enum", FREQS, unit="Hz"),
        key("rpm", "출력 회전수", "number", unit="rpm"),
        num("max_torque_nm", "최대 토크", "N·m", "calc"),
        num("rated_torque_nm", "정격 토크", "N·m"),
        source(),
        note(),
    ),
)

GEARBOX_RANGES = Sheet(
    "GearboxRanges", "Gearbox", "Gearbox ranges — values every gearbox of the range inherits",
    ("series",),
    (
        key("series", "계열 (예: SBWG)"),
        text("maker", "제조사", "display", SAMBO),
        enum("gear_type", "종류 (worm = part-turn, bevel = multi-turn)", GEAR_TYPES, "calc", SAMBO),
        text("input_type", "입력 형식 (예: M = M·O·V 입력 플랜지)", "display", SAMBO),
        text("ip", "외함 등급", provider=SAMBO, inherit=True),
        enum("exp", "방폭 Y · N", YN, provider=SAMBO, inherit=True),
        text("description", "설명", "display", SAMBO),
        source(),
        note(),
    ),
)

_SERIES = Ref(("GearboxRanges.series",), "part")


def _gearbox(name: str, title: str, middle: tuple[Column, ...], bore_label: str, after_bore: tuple[Column, ...]) -> Sheet:
    """웜 · 베벨 시트 — 같은 앞 열 · 뒤 열에 종류마다 다른 열을 끼운다 (클래스 하나에 시트 하나)."""
    return Sheet(
        name, "Gearbox", title,
        ("gearbox",),
        (
            key("gearbox", "기어박스 (삼보 품명)"),
            text("series", "계열", "calc", SAMBO, ref=_SERIES),
            num("ratio", "기어비", ":1", "calc", SAMBO),
            num("mech_advantage", "기계적 이득 (MA)", "", "calc", SAMBO),
            num("max_input_torque_nm", "최대 입력 토크", "N·m", "calc", SAMBO),
            num("max_output_torque_nm", "최대 출력 토크", "N·m", "calc", SAMBO),
            *middle,
            num("max_input_rpm", "최대 입력 회전수", "rpm", "check", SAMBO),
            text("input_flange", "입력 플랜지 (ISO 5210)", "check", SAMBO, ref=FLANGE),
            num("input_shaft_mm", "입력축 지름", "mm", "check", SAMBO),
            listed("output_flanges", "출력 플랜지", "check", SAMBO, ref=FLANGE),
            num("bore_max_mm", bore_label, "mm", "check", SAMBO),
            *after_bore,
            num("weight_kg", "무게", "kg", "check", SAMBO),
            source(),
            note(),
        ),
        parent=Parent("GearboxRanges", "series"),
    )


WORM_GEARBOXES = _gearbox(
    "WormGearboxes", "Worm gearboxes — part-turn valves",
    (num("turns_to_close", "닫힘까지 입력 회전 (90°)", "turns", "calc", SAMBO),),
    "보어 최대", (),
)

BEVEL_GEARBOXES = _gearbox(
    "BevelGearboxes", "Bevel gearboxes — multi-turn valves",
    (num("max_thrust_kn", "최대 추력", "kN", "check", SAMBO),),
    "KEY 보어 최대", (num("stem_max_mm", "TW 나사 스템 최대 (rising stem)", "mm", "check", SAMBO),),
)

FLANGES = Sheet(
    "Flanges", "Reference", "Flanges — ISO 5210 limits",
    ("standard", "flange"),
    (
        key("standard", "규격", "enum", FLANGE_STANDARDS),
        key("flange", "플랜지 (예: F10)"),
        num("max_torque_nm", "최대 토크", "N·m"),
        num("max_thrust_kn", "최대 추력 (ISO 5211은 N/A)", "kN"),
        num("pcd_mm", "P.C.D", "mm", "display"),
        text("bolts", "볼트 (예: 4-M10)", "display"),
        source(),
        note(),
    ),
)

OVERRIDES = Sheet(
    "Overrides", "Reference", "Overrides — a child that differs from its parent (source required)",
    ("sheet", "row_key", "column"),
    (
        key("sheet", "자식 시트 (ActuatorSizes · Actuators · WormGearboxes · BevelGearboxes)"),
        key("row_key", "행 키 (키를 |로 잇는다, 예: MA04|F30)"),
        key("column", "덮을 열 (부모에서 물려받는 열)"),
        Column("value", "값 (대상 열의 형으로 읽는다)", "text", "", (), "meta"),
        source(),
        note(),
    ),
)

SIZING = Workbook(
    "sizing", "sizing.xlsx", "Sizing data — actuators and gearboxes",
    (ACTUATOR_RANGES, ACTUATOR_SIZES, ACTUATORS, ACTUATOR_SPEEDS, GEARBOX_RANGES, WORM_GEARBOXES, BEVEL_GEARBOXES,
     FLANGES, OVERRIDES),
)

# ── configuration.xlsx — Product options ──────────────────────────

OPTIONS = Sheet(
    "Options", "Options", "Options — added to the Item after sizing",
    ("option",),
    (
        key("option", "옵션 코드 (예: PCU)"),
        enum("group", "묶음", OPTION_GROUPS, "display"),
        text("name", "이름", "display"),
        text("description", "설명", "display"),
        listed("available_for", "쓸 수 있는 계열 · 크기 (예: MA)", "check",
               ref=Ref(("ActuatorRanges.range", "ActuatorSizes.size"), "assoc")),
        listed("not_for", "쓸 수 없는 크기", "check", ref=Ref(("ActuatorSizes.size",), "assoc")),
        text("item_name_token", "Item name 표기 (비우면 옵션 코드)", "display"),
        enum("modulating_rating", "모듈레이팅 정격으로 다시 본다 (Y · N)", YN, "display"),
        text("condition", "조건", "display"),
        source(),
        note(),
    ),
)

OPTION_RULES = Sheet(
    "OptionRules", "Options", "Option rules — which requirement adds which option",
    ("rule",),
    (
        key("rule", "규칙 번호 (예: R1)"),
        enum("when", "요구", RULE_TRIGGERS, "calc"),
        text("option", "붙일 옵션", "calc", ref=Ref(("Options.option",), "assoc")),
        text("reason", "이유", "display"),
        source(),
        note(),
    ),
)

EXCLUSIONS = Sheet(
    "Exclusions", "Exclusions", "Exclusions — options that cannot go together",
    ("rule",),
    (
        key("rule", "규칙 번호"),
        text("option", "옵션", "calc", ref=Ref(("Options.option",), "assoc")),
        text("excludes", "함께 쓸 수 없는 옵션", "calc", ref=Ref(("Options.option",), "assoc")),
        text("reason", "이유", "display"),
        source(),
        note(),
    ),
)

CONFIGURATION = Workbook(
    "configuration", "configuration.xlsx", "Product options",
    (OPTIONS, OPTION_RULES, EXCLUSIONS),
)

# ── prices.xlsx — 가격 ───────────────────────────────────────────

PRICE_META = Sheet(
    "Meta", "Prices", "Price list",
    ("item",),
    (
        key("item", "항목 (name · currency · date · basis)"),
        text("value", "값", "meta"),
        note(),
    ),
)

ACTUATOR_PRICES = Sheet(
    "ActuatorPrices", "Prices", "Actuator prices — size × motor kW",
    ("size", "motor_kw"),
    (
        key("size", "크기", ref=Ref(("ActuatorSizes.size",), "lookup")),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        num("price_krw", "가격", "원", "price", NOAH_SALES),
        source(),
        note(),
    ),
    covers=(Cover("ActuatorSpeeds", ("size", "motor_kw"), "액추에이터"),),
    row_refs=(RowRef(("size", "motor_kw"), "ActuatorSpeeds", ("size", "motor_kw"), "lookup"),),
)

OPTION_PRICES = Sheet(
    "OptionPrices", "Prices", "Option prices — the most specific of size · range · * wins",
    ("option", "applies_to"),
    (
        key("option", "옵션", ref=Ref(("Options.option",), "lookup")),
        key("applies_to", "크기 · 계열 · * (모두)", ref=Ref(("ActuatorRanges.range", "ActuatorSizes.size"), "lookup", ("*",))),
        num("price_krw", "가격", "원", "price", NOAH_SALES),
        source(),
        note(),
    ),
)

GEARBOX_PRICES = Sheet(
    "GearboxPrices", "Prices", "Gearbox prices — price = cost × markup (computed)",
    ("gearbox",),
    (
        key("gearbox", "기어박스", ref=Ref(("WormGearboxes.gearbox", "BevelGearboxes.gearbox"), "lookup")),
        num("cost_krw", "원가", "원", "price", NOAH_SALES),
        num("markup", "배율 (예: 1.2)", "", "price", NOAH_SALES),
        source(),
        note(),
    ),
    covers=(Cover("WormGearboxes", ("gearbox",), "웜기어"), Cover("BevelGearboxes", ("gearbox",), "베벨기어")),
)

CUSTOMERS = Sheet(
    "Customers", "Prices", "Customer multipliers (* = default)",
    ("customer",),
    (
        key("customer", "고객 (* = 기본)"),
        num("multiplier", "배수", "", "price", RCK),
        source(),
        note(),
    ),
)

PRICES = Workbook(
    "prices", "prices.xlsx", "Prices (internal)",
    (PRICE_META, ACTUATOR_PRICES, OPTION_PRICES, GEARBOX_PRICES, CUSTOMERS),
)

WORKBOOKS: tuple[Workbook, ...] = (SIZING, CONFIGURATION, PRICES)


# ── 상속 ─────────────────────────────────────────────────────────

def sheet_named(name: str) -> Sheet | None:
    return next((s for b in WORKBOOKS for s in b.sheets if s.name == name), None)


def ancestors(sheet: Sheet) -> list[Sheet]:
    """부모 → 조부모 순서."""
    out: list[Sheet] = []
    current = sheet
    while current.parent is not None:
        parent = sheet_named(current.parent.sheet)
        if parent is None:
            break
        out.append(parent)
        current = parent
    return out


def inherited(sheet: Sheet) -> dict[str, tuple[Sheet, Column]]:
    """이 시트의 행이 물려받는 열 — 열 키 → (값을 든 조상 시트, 열). Overrides는 이 열만 덮을 수 있다."""
    out: dict[str, tuple[Sheet, Column]] = {}
    for anc in ancestors(sheet):
        for col in anc.columns:
            if col.inherit and col.key not in out:
                out[col.key] = (anc, col)
    return out
