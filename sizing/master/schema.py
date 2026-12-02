"""원본 엑셀(②③)의 시트·열 정의 — 이 파일 한 곳에만 둔다 (CLAUDE.md 데이터 규칙).

- `master/configuration.xlsx`: SST Data Admin 카드(Actuator · Gearbox · Manual handwheel · Options · Combinations ·
  Exclusions, docs/sst.md) + 참조 표(Flanges · Couplings · PowerSupplies) + Sources · Conflicts.
- `master/prices.xlsx`: 가격. 바뀌는 이유·주기·보안이 기술 데이터와 달라 따로 둔다(docs/DESIGN.md "원본 엑셀").
- 시트마다 1행 열 키, 2행 한글 설명·단위, 3행부터 값이다.
- 값: 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0. 셋을 섞지 않는다.
- 출처는 열 묶음마다 `*_source` 열에 `Sources` 시트의 source_id + 쪽으로 적는다.
- 조합 값(SST `Cb*`)은 표에 두지 않는다. 엔진이 액추에이터·기어 값으로 계산한다.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Literal

DType = Literal["text", "number", "enum", "list"]
Use = Literal["key", "calc", "check", "display", "meta", "price"]

NOT_APPLICABLE = "N/A"
LIST_SEP = "|"
HEADER_ROW, LABEL_ROW, FIRST_DATA_ROW = 1, 2, 3

# 빈 칸을 채워 줄 곳 (협업 요청을 부서별로 묶는다)
NOAH_TECH, NOAH_SALES, SAMBO, RCK = "NOAH 기술", "NOAH 영업", "삼보", "RCK 내부"
PROVIDERS = (NOAH_TECH, NOAH_SALES, SAMBO, RCK)

USE_LABELS = {
    "key": "키 (비면 오류)",
    "calc": "계산 필수 (비면 평가 불가)",
    "check": "점검용 (비면 확인필요)",
    "display": "표시용",
    "meta": "출처·메모",
    "price": "가격",
}


RefKind = Literal["part", "assoc", "lookup", "cite"]


@dataclass(frozen=True)
class Ref:
    """관계 — 이 열의 값(목록이면 항목마다)이 다른 시트 열의 값 가운데 있어야 한다. targets 중 하나에만 있으면 된다.

    kind: part(전체-부분) · assoc(짝) · lookup(기준표 찾기) · cite(출처 인용). 점검 수준은 `level_of`가 한 번에 정한다.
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
    applies_to: tuple[str, ...] = ()  # 시트의 종류 열(kind_column) 값 — 그 종류에만 있는 열. 다른 종류는 N/A
    covers: tuple[str, ...] = ()      # 출처 열(*_source)이 덮는 열 — 그 열에 값이 있는데 출처가 비면 경고

    @property
    def header_label(self) -> str:
        """엑셀 2행에 쓰는 설명 (단위 · 가리키는 곳 · 해당 종류를 붙인다)."""
        out = f"{self.label} ({self.unit})" if self.unit else self.label
        if self.ref:
            out += " → " + " · ".join(self.ref.targets)
        if self.applies_to:
            out += f" [{' · '.join(self.applies_to)}만]"
        return out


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
    kind_column: str | None = None  # 종류 열 (예: Gearboxes.gear_type) — applies_to가 이 값을 본다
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
    layout: int = 1  # 원본 구조 판 (v1 = 시트 14개 한 파일, v2 = 사이징 · 구성 · 가격 세 파일)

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
        applies_to: tuple[str, ...] = ()) -> Column:
    return Column(name, label, "number", unit, (), use, provider, applies_to=applies_to)


def text(name: str, label: str, use: Use = "check", provider: str = NOAH_TECH, ref: Ref | None = None) -> Column:
    return Column(name, label, "text", "", (), use, provider, ref=ref)


def enum(name: str, label: str, allowed: tuple[str, ...], use: Use = "check", provider: str = NOAH_TECH) -> Column:
    return Column(name, label, "enum", "", allowed, use, provider)


def listed(name: str, label: str, use: Use = "check", provider: str = NOAH_TECH, ref: Ref | None = None) -> Column:
    return Column(name, label + f" ('{LIST_SEP}'로 나눈다)", "list", "", (), use, provider, ref=ref)


def source(name: str = "source", what: str = "", covers: tuple[str, ...] = ()) -> Column:
    label = "출처 (Sources id + 쪽)" + (f" — {what}" if what else "")
    return Column(name, label, "text", "", (), "meta", covers=covers)


def note() -> Column:
    return Column("note", "메모 (주문 실적 단서는 여기에만)", "text", "", (), "meta")


YN = ("Y", "N")
PHASES = ("3", "1", "DC")
FREQS = ("50", "60")
FLANGE_STANDARDS = ("ISO5210", "ISO5211")
GEAR_TYPES = ("bevel", "worm")
HANDWHEEL_TYPES = ("top", "side")
COUPLING_TYPES = ("thrust", "non-thrust")
SUPPLY_AVAILABILITY = ("표준", "옵션", "N")
OPTION_GROUPS = ("control", "signal", "fieldbus", "enclosure", "indicator", "power", "mechanical", "coating", "other")
SOURCE_KINDS = ("catalogue", "table", "quote", "guide", "web", "letter", "sst")
CONFLICT_STATUS = ("open", "decided")


# ── configuration.xlsx ────────────────────────────────────────────

ACTUATOR_RANGES = Sheet(
    "ActuatorRanges", "Actuator", "액추에이터 계열 (SST ActuatorRange)",
    ("range",),
    (
        key("range", "계열 (MA·MS)"),
        text("name_external", "SST식 계열 이름 (예: Noah MA)", "display"),
        enum("turn_type", "회전 형식", ("Multi-turn", "Part-turn", "Linear")),
        text("description", "설명", "display"),
        source(),
        note(),
    ),
)

ACTUATORS = Sheet(
    "Actuators", "Actuator", "액추에이터 크기 (SST ActuatorSize)",
    ("size",),
    (
        key("size", "크기 (예: MA01)"),
        text("range", "계열 (ActuatorRanges.range)"),
        listed("flanges", "출력 플랜지 (ISO 5210, Flanges.flange)"),
        source("mount_source", "플랜지"),
        text("duty_rating", "듀티 정격 (예: S2-30분)"),
        text("enclosure_std", "표준 외함 (예: IP68)"),
        num("ambient_min_c", "주위온도 최저", "°C"),
        num("ambient_max_c", "주위온도 최고", "°C"),
        num("weight_kg", "무게", "kg", "check"),
        source("spec_source", "듀티·외함·온도·무게"),
        note(),
    ),
)

ACTUATOR_SPEEDS = Sheet(
    "ActuatorSpeeds", "Actuator", "모터·속도별 토크 — 사이징의 중심 표",
    ("size", "phase", "motor_kw", "frequency_hz", "rpm"),
    (
        key("size", "크기 (Actuators.size)"),
        key("phase", "상", "enum", PHASES),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        key("frequency_hz", "주파수", "enum", FREQS, unit="Hz"),
        key("rpm", "출력 회전수", "number", unit="rpm"),
        num("max_torque_nm", "최대 토크", "N·m", "calc"),
        num("rated_torque_nm", "정격 토크", "N·m"),
        source("torque_source", "토크"),
        note(),
    ),
)

GEARBOXES = Sheet(
    "Gearboxes", "Gearbox", "기어박스 (SST GearboxRange·GearboxSize)",
    ("gearbox",),
    (
        key("gearbox", "기어박스 (삼보 품명, 예: SBWG-35-1SM)"),
        text("maker", "제조사", "display", SAMBO),
        text("series", "계열 (SB-V·SBWG)", "check", SAMBO),
        enum("gear_type", "형식 (bevel = 다회전, worm = 1/4회전)", GEAR_TYPES, "calc", SAMBO),
        num("ratio", "기어비", ":1", "calc", SAMBO),
        num("mech_advantage", "기계적 이득 (MA)", "", "calc", SAMBO),
        num("max_input_torque_nm", "최대 입력 토크", "N·m", "calc", SAMBO),
        num("max_output_torque_nm", "최대 출력 토크", "N·m", "calc", SAMBO),
        num("max_thrust_kn", "최대 추력 (웜은 N/A)", "kN", "check", SAMBO),
        num("turns_to_close", "닫힘까지 입력 회전 (90°, 베벨은 N/A)", "turns", "calc", SAMBO),
        source("perf_source", "성능"),
        text("input_flange", "입력 플랜지 (ISO 5210)", "check", SAMBO),
        text("input_shaft", "입력축 (지름 × 키)", "check", SAMBO),
        listed("output_flanges", "출력 플랜지", "check", SAMBO),
        num("bore_max_mm", "키 보어 최대 (웜 보어 · 베벨 KEY)", "mm", "check", SAMBO),
        num("stem_max_mm", "나사 스템 최대 (베벨 TW, rising stem — 웜은 N/A)", "mm", "check", SAMBO),
        num("weight_kg", "무게", "kg", "check", SAMBO),
        text("ip", "외함 등급", "check", SAMBO),
        source("mount_source", "플랜지·축·보어·무게·외함"),
        note(),
    ),
)

MANUAL_HANDWHEELS = Sheet(
    "ManualHandwheels", "Manual handwheel", "수동 핸들 (SST Manual handwheel)",
    ("size", "hw_type"),
    (
        key("size", "크기 (Actuators.size)"),
        key("hw_type", "형식", "enum", HANDWHEEL_TYPES),
        enum("standard", "표준이면 Y, 옵션이면 N", YN, "display"),
        num("ratio", "핸들 비", ":1"),
        num("diameter_mm", "핸들 지름", "mm"),
        source(),
        note(),
    ),
)

OPTIONS = Sheet(
    "Options", "Options", "옵션 (SST ConfigurationOption)",
    ("option",),
    (
        key("option", "옵션 코드 (예: EXP, PCU, INCHING)"),
        enum("group", "묶음", OPTION_GROUPS),
        text("name_ko", "이름", "display"),
        text("description", "설명", "display"),
        source(),
        note(),
    ),
)

OPTION_AVAILABILITY = Sheet(
    "OptionAvailability", "Options", "크기별 옵션 가능 여부",
    ("size", "option"),
    (
        key("size", "크기 (Actuators.size)"),
        key("option", "옵션 (Options.option)"),
        enum("available", "가능 Y / 불가 N", YN),
        text("condition", "조건 (예: 삼상만 — 비면 조건 없음)", "display"),
        source(),
        note(),
    ),
)

COMBINATIONS = Sheet(
    "Combinations", "Combinations", "붙일 수 있는 액추에이터 × 기어박스 (조합 값은 엔진이 계산)",
    ("actuator_size", "gearbox"),
    (
        key("actuator_size", "액추에이터 크기 (Actuators.size)"),
        key("gearbox", "기어박스 (Gearboxes.gearbox)"),
        enum("allowed", "붙일 수 있으면 Y", YN, "calc", SAMBO),
        text("adaption", "어댑터·플레이트가 필요하면 적는다", "check", SAMBO),
        source(),
        note(),
    ),
)

EXCLUSIONS = Sheet(
    "Exclusions", "Exclusions", "함께 쓸 수 없는 것 (옵션·조합·전원)",
    ("rule",),
    (
        key("rule", "규칙 번호"),
        text("when", "조건 (예: option=EXP)"),
        text("then_not", "불가 (예: option=SCP)"),
        text("reason", "이유", "display"),
        source(),
        note(),
    ),
)

FLANGES = Sheet(
    "Flanges", "참조", "플랜지 한도 (ISO 5210·5211)",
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

COUPLINGS = Sheet(
    "Couplings", "참조", "커플링·베이스 (SST Coupling)",
    ("coupling",),
    (
        key("coupling", "커플링 이름 (예: MA01 F10 THRUST)"),
        text("owner", "붙는 곳 (Actuators.size 또는 Gearboxes.gearbox)"),
        text("flange", "플랜지 (Flanges.flange)"),
        enum("coupling_type", "형식 (thrust = rising stem, non-thrust = bore & key)", COUPLING_TYPES),
        num("max_dim_mm", "최대 치수 (스템·보어)", "mm"),
        num("min_dim_mm", "최소 치수", "mm"),
        text("key_or_thread", "키·나사", "display"),
        num("max_torque_nm", "최대 토크", "N·m"),
        num("max_thrust_kn", "최대 추력 (non-thrust는 N/A)", "kN"),
        source(),
        note(),
    ),
)

POWER_SUPPLIES = Sheet(
    "PowerSupplies", "참조", "전원 (SST PowerSupply, 이름 예: 380-3-60)",
    ("range", "voltage_v", "phase", "frequency_hz"),
    (
        key("range", "계열 (ActuatorRanges.range)"),
        key("voltage_v", "전압", "number", unit="V"),
        key("phase", "상", "enum", PHASES),
        key("frequency_hz", "주파수", "enum", FREQS, unit="Hz"),
        enum("availability", "표준·옵션·불가", SUPPLY_AVAILABILITY),
        text("option", "필요 옵션 (Options.option) — 옵션 전원이면 적는다, 표준이면 N/A", "calc"),
        source(),
        note(),
    ),
)

SOURCES = Sheet(
    "Sources", "메타", "원문서 목록",
    ("source_id",),
    (
        key("source_id", "출처 id (예: GECK-A)"),
        text("title", "문서 이름", "meta"),
        enum("kind", "종류", SOURCE_KINDS, "meta"),
        text("path", "경로 또는 주소", "meta"),
        text("date", "문서 날짜", "meta"),
        note(),
    ),
)

CONFLICTS = Sheet(
    "Conflicts", "메타", "출처끼리 다른 값",
    ("sheet", "row_key", "column"),
    (
        key("sheet", "시트"),
        key("row_key", "행 키 (키 값을 |로 잇는다)"),
        key("column", "열"),
        text("value_a", "값 A", "meta"),
        text("source_a", "출처 A", "meta"),
        text("value_b", "값 B", "meta"),
        text("source_b", "출처 B", "meta"),
        enum("status", "상태", CONFLICT_STATUS, "meta"),
        text("decided", "정한 값과 이유 (누가·언제)", "meta"),
        note(),
    ),
)

CONFIGURATION = Workbook(
    "configuration", "configuration.xlsx", "구성 모델 (SST Data Admin 카드)",
    (ACTUATOR_RANGES, ACTUATORS, ACTUATOR_SPEEDS, GEARBOXES, MANUAL_HANDWHEELS, OPTIONS, OPTION_AVAILABILITY,
     COMBINATIONS, EXCLUSIONS, FLANGES, COUPLINGS, POWER_SUPPLIES, SOURCES, CONFLICTS),
)


# ── prices.xlsx ───────────────────────────────────────────────────

PRICE_META = Sheet(
    "Meta", "가격", "가격표 정보",
    ("item",),
    (
        key("item", "항목 (name · currency · valid_from · valid_to · basis · source_file · sha256)"),
        text("value", "값", "meta"),
        note(),
    ),
)

ACTUATOR_PRICES = Sheet(
    "ActuatorPrices", "가격", "액추에이터 가격 (크기 × 모터 출력)",
    ("size", "motor_kw"),
    (
        key("size", "크기 (Actuators.size)"),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        num("price_krw", "가격", "원", "price", NOAH_SALES),
        source(),
        note(),
    ),
)

OPTION_PRICES = Sheet(
    "OptionPrices", "가격", "옵션 가격 (size가 *면 모든 크기)",
    ("option", "size"),
    (
        key("option", "옵션 (Options.option)"),
        key("size", "크기 (Actuators.size 또는 *)"),
        num("price_krw", "가격", "원", "price", NOAH_SALES),
        source(),
        note(),
    ),
)

GEARBOX_PRICES = Sheet(
    "GearboxPrices", "가격", "기어박스 가격 (판매가 = 원가 × 배율, 계산은 코드가 한다)",
    ("gearbox",),
    (
        key("gearbox", "기어박스 (Gearboxes.gearbox)"),
        num("cost_krw", "원가", "원", "price", NOAH_SALES),
        num("markup", "배율 (예: 1.2)", "", "price", NOAH_SALES),
        source(),
        note(),
    ),
)

CUSTOMERS = Sheet(
    "Customers", "가격", "고객 배수 (customer가 *면 기본)",
    ("customer",),
    (
        key("customer", "고객 (* = 기본)"),
        num("multiplier", "배수", "", "price", RCK),
        source(),
        note(),
    ),
)

PRICES = Workbook(
    "prices", "prices.xlsx", "가격",
    (PRICE_META, ACTUATOR_PRICES, OPTION_PRICES, GEARBOX_PRICES, CUSTOMERS),
)

WORKBOOKS: tuple[Workbook, ...] = (CONFIGURATION, PRICES)
