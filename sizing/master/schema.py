"""원본 엑셀(②③)의 시트 · 열 · 관계 정의 — 이 파일 한 곳에만 둔다 (CLAUDE.md 데이터 규칙).

원본 v2 — 사이징 · 구성 · 가격 세 파일 (사용자 결정 2026-12-02, docs/DESIGN.md "원본 v2"):
- `master/sizing.xlsx` — 사이징 원본. 액추에이터 · 기어박스 두 물건의 정보다. NOAH(기어는 삼보)가 채운다.
  이 파일만 차면 사이징이 된다. 조합 · 성능(SST `Cb*`) · 순위는 엔진이 계산하고 저장하지 않는다.
- `master/configuration.xlsx` — 구성(분칠). 사이징 모델을 고른 뒤 붙이는 옵션 · 붙이는 규칙 · 배제.
- `master/prices.xlsx` — 가격. 사이징 물건의 이름(키)으로 짠다. 바뀌는 이유 · 주기 · 보안이 달라 따로 둔다.
- 시트마다 1행 열 키, 2행 한글 설명 · 단위 · 가리키는 곳, 3행부터 값이다.
- 값: 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0. 셋을 섞지 않는다.
- 출처는 열 묶음마다 `*_source` 열(덮는 열 = covers)에 `Sources` 시트의 source_id + 쪽으로 적는다.
- 관계(Ref) · 여러 열 관계(RowRef) · 거꾸로 덮기(Cover) · 종류별 열(applies_to)을 여기 선언한다.
  무결성 점검(checks.py) · 회신 양식(tools/make_request_forms.py) · 양식 2행 설명이 이 선언에서 나온다.
- 옛 구조(v1, 한 파일 시트 14개)는 sizing/master/migrations/schema_v1.py에 얼려 두었다(옮기기 · 옛 승인본 비교용).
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


RULE_TRIGGERS = ("duty=Modulating", "enclosure=Explosionproof", "supply=option")

FLANGE = Ref(("Flanges.flange",), "lookup")

# ── sizing.xlsx — 사이징 원본 ──────────────────────────────────────

ACTUATOR_RANGES = Sheet(
    "ActuatorRanges", "Actuator", "액추에이터 계열 (MA · MS)",
    ("range",),
    (
        key("range", "계열 (MA · MS)"),
        text("name_external", "SST식 계열 이름 (예: Noah MA)", "display"),
        enum("turn_type", "회전 형식", ("Multi-turn", "Part-turn", "Linear")),
        text("description", "설명", "display"),
        source(),
        note(),
    ),
)

ACTUATORS = Sheet(
    "Actuators", "Actuator", "액추에이터 모델 (크기 + 출력 플랜지) — 사이징에 필요한 액추에이터 정보 전부",
    ("size", "flange"),
    (
        key("size", "크기 (예: MA01)"),
        key("flange", "출력 플랜지 (ISO 5210)", ref=FLANGE),
        text("range", "계열", "calc", ref=Ref(("ActuatorRanges.range",), "part")),
        num("thrust_max_kn", "Thrust 베이스 (rising stem · 나사) 최대 추력", "kN"),
        num("thrust_stem_max_mm", "Thrust 베이스 스템 최대", "mm"),
        num("thrust_stem_min_mm", "Thrust 베이스 스템 최소", "mm"),
        num("thrust_max_torque_nm", "Thrust 베이스 최대 토크", "N·m"),
        num("key_bore_max_mm", "Key 베이스 (non-thrust · 보어와 키) 보어 최대", "mm"),
        num("key_bore_min_mm", "Key 베이스 보어 최소", "mm"),
        num("key_max_torque_nm", "Key 베이스 최대 토크 (뜻 확인필요 — DESIGN 확인할 것 7)", "N·m"),
        source("base_source", "플랜지 · 베이스", ("flange", "thrust_max_kn", "thrust_stem_max_mm", "thrust_stem_min_mm",
                                               "thrust_max_torque_nm", "key_bore_max_mm", "key_bore_min_mm",
                                               "key_max_torque_nm")),
        num("hw_side_ratio", "사이드 핸들 비 (없으면 N/A)", ":1"),
        num("hw_side_diameter_mm", "사이드 핸들 지름", "mm"),
        source("hw_side_source", "사이드 핸들", ("hw_side_ratio", "hw_side_diameter_mm")),
        num("hw_top_ratio", "탑 핸들 비 (없으면 N/A)", ":1"),
        num("hw_top_diameter_mm", "탑 핸들 지름", "mm"),
        source("hw_top_source", "탑 핸들", ("hw_top_ratio", "hw_top_diameter_mm")),
        enum("hw_standard", "표준 핸들", HANDWHEEL_TYPES, "display"),
        listed("phases", "상 (3 · 1 · DC)", "calc"),
        listed("frequencies", "주파수 Hz (50 · 60)", "calc"),
        listed("volts_std", "표준 전압 V", "calc"),
        listed("volts_option", "옵션 전압 V — 구성 단계에서 옵션을 붙인다 (configuration OptionRules supply=option)"),
        source("supply_source", "전원", ("phases", "frequencies", "volts_std", "volts_option")),
        text("duty_rating", "듀티 정격 (예: S2-15분)"),
        text("ip", "외함 등급 (예: IP68)"),
        num("ambient_min_c", "주위온도 최저", "°C"),
        num("ambient_max_c", "주위온도 최고", "°C"),
        num("weight_kg", "무게", "kg"),
        source("spec_source", "듀티 · 외함 · 온도 · 무게", ("duty_rating", "ip", "ambient_min_c", "ambient_max_c", "weight_kg")),
        enum("exp", "방폭(Ex d) 가능 Y / N", YN),
        source("exp_source", "방폭", ("exp",)),
        num("max_starts_per_hour", "최대 starts/h", "/h"),
        num("max_turns", "최대 출력 회전수 (Limited turns)", "turns"),
        source("limits_source", "starts · turns", ("max_starts_per_hour", "max_turns")),
        note(),
    ),
)

ACTUATOR_SPEEDS = Sheet(
    "ActuatorSpeeds", "Actuator", "토크표 — 크기 · 상 · Hz · kW · rpm마다 최대 · 정격 토크 (NOAH 토크표 그대로)",
    ("size", "phase", "motor_kw", "frequency_hz", "rpm"),
    (
        key("size", "크기", ref=Ref(("Actuators.size",), "part")),
        key("phase", "상", "enum", PHASES),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        key("frequency_hz", "주파수", "enum", FREQS, unit="Hz"),
        key("rpm", "출력 회전수", "number", unit="rpm"),
        num("max_torque_nm", "최대 토크", "N·m", "calc"),
        num("rated_torque_nm", "정격 토크", "N·m"),
        source("source", "토크", ("max_torque_nm", "rated_torque_nm")),
        note(),
    ),
)

GEARBOXES = Sheet(
    "Gearboxes", "Gearbox", "기어박스 — 웜(1/4회전) · 베벨(다회전) 한 시트, 종류에만 있는 열은 다른 종류에서 N/A",
    ("gearbox",),
    (
        key("gearbox", "기어박스 (삼보 품명, 예: SBWG-35-1SM)"),
        text("maker", "제조사", "display", SAMBO),
        text("series", "계열 (SB-V · SB-VH · SBWG)", "check", SAMBO),
        enum("gear_type", "종류 (bevel = 다회전, worm = 1/4회전)", GEAR_TYPES, "calc", SAMBO),
        num("ratio", "기어비", ":1", "calc", SAMBO),
        num("mech_advantage", "기계적 이득 (MA)", "", "calc", SAMBO),
        num("max_input_torque_nm", "최대 입력 토크", "N·m", "calc", SAMBO),
        num("max_output_torque_nm", "최대 출력 토크", "N·m", "calc", SAMBO),
        num("max_thrust_kn", "최대 추력", "kN", "check", SAMBO, applies_to=("bevel",)),
        num("turns_to_close", "닫힘까지 입력 회전 (90°)", "turns", "calc", SAMBO, applies_to=("worm",)),
        num("max_input_rpm", "최대 입력 회전수 (Output speed)", "rpm", "check", SAMBO),
        source("perf_source", "성능", ("ratio", "mech_advantage", "max_input_torque_nm", "max_output_torque_nm",
                                       "max_thrust_kn", "turns_to_close", "max_input_rpm")),
        text("input_flange", "입력 플랜지 (ISO 5210) — 액추에이터 Key 베이스와 맞물린다", "check", SAMBO, ref=FLANGE),
        num("input_shaft_mm", "입력축 지름 — 액추에이터 Key 베이스 보어 안에 들어가야 한다", "mm", "check", SAMBO),
        listed("output_flanges", "출력 플랜지", "check", SAMBO, ref=FLANGE),
        num("bore_max_mm", "키 보어 최대 (웜 보어 · 베벨 KEY)", "mm", "check", SAMBO),
        num("stem_max_mm", "나사 스템 최대 (베벨 TW, rising stem)", "mm", "check", SAMBO, applies_to=("bevel",)),
        num("weight_kg", "무게", "kg", "check", SAMBO),
        text("ip", "외함 등급", "check", SAMBO),
        source("mount_source", "플랜지 · 축 · 보어 · 무게 · 외함", ("input_flange", "input_shaft_mm", "output_flanges",
                                                            "bore_max_mm", "stem_max_mm", "weight_kg", "ip")),
        note(),
    ),
    kind_column="gear_type",
)

FLANGES = Sheet(
    "Flanges", "참조", "플랜지 한도 (ISO 5210 · 5211)",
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
    "Conflicts", "메타", "출처끼리 다른 값 (세 파일의 시트 어디든)",
    ("sheet", "row_key", "column"),
    (
        key("sheet", "시트"),
        key("row_key", "행 키 (키 값을 |로 잇는다, * ? 패턴 가능)"),
        key("column", "열"),
        text("value_a", "값 A", "meta"),
        text("source_a", "출처 A", "meta"),
        text("value_b", "값 B", "meta"),
        text("source_b", "출처 B", "meta"),
        enum("status", "상태", CONFLICT_STATUS, "meta"),
        text("decided", "정한 값과 이유 (누가 · 언제)", "meta"),
        note(),
    ),
)

SIZING = Workbook(
    "sizing", "sizing.xlsx", "사이징 원본 — 액추에이터 · 기어박스 (NOAH · 삼보가 채운다)",
    (ACTUATOR_RANGES, ACTUATORS, ACTUATOR_SPEEDS, GEARBOXES, FLANGES, SOURCES, CONFLICTS),
    layout=2,
)

# ── configuration.xlsx — 구성 (분칠) ───────────────────────────────

OPTIONS = Sheet(
    "Options", "Options", "옵션 — 사이징 모델을 고른 뒤 붙인다 (분칠)",
    ("option",),
    (
        key("option", "옵션 코드 (예: EXP, PCU, INCHING)"),
        enum("group", "묶음", OPTION_GROUPS),
        text("name_ko", "이름", "display"),
        text("description", "설명", "display"),
        listed("available_for", "쓸 수 있는 계열 · 크기 (예: MA 또는 MA01 — 없으면 미확인)", "check",
               ref=Ref(("ActuatorRanges.range", "Actuators.size"), "assoc")),
        listed("not_for", "쓸 수 없는 크기", "check", ref=Ref(("Actuators.size",), "assoc")),
        text("condition", "조건 (예: S2-15분 정격)", "display"),
        source("source", "", ("group", "name_ko", "description", "available_for", "not_for", "condition")),
        note(),
    ),
)

OPTION_RULES = Sheet(
    "OptionRules", "Options", "옵션을 붙이는 규칙 — 어떤 요구가 어떤 옵션을 붙이나",
    ("rule",),
    (
        key("rule", "규칙 번호 (예: R1)"),
        enum("when", "요구", RULE_TRIGGERS, "calc"),
        text("option", "붙일 옵션", "calc", ref=Ref(("Options.option",), "assoc")),
        text("reason", "이유", "display"),
        source("source", "", ("when", "option")),
        note(),
    ),
)

EXCLUSIONS = Sheet(
    "Exclusions", "Exclusions", "함께 쓸 수 없는 옵션",
    ("rule",),
    (
        key("rule", "규칙 번호"),
        text("option", "옵션", "calc", ref=Ref(("Options.option",), "assoc")),
        text("excludes", "함께 쓸 수 없는 옵션", "calc", ref=Ref(("Options.option",), "assoc")),
        text("reason", "이유", "display"),
        source("source", "", ("option", "excludes")),
        note(),
    ),
)

CONFIGURATION = Workbook(
    "configuration", "configuration.xlsx", "구성 (분칠) — 사이징 뒤 붙이는 옵션 · 규칙 · 배제",
    (OPTIONS, OPTION_RULES, EXCLUSIONS),
    layout=2,
)

# ── prices.xlsx — 가격 (시트는 v1 그대로, 관계 · 덮기만 선언) ─────────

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
        key("size", "크기", ref=Ref(("Actuators.size",), "lookup")),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        num("price_krw", "가격", "원", "price", NOAH_SALES),
        source(),
        note(),
    ),
    covers=(Cover("ActuatorSpeeds", ("size", "motor_kw"), "액추에이터"),),
    row_refs=(RowRef(("size", "motor_kw"), "ActuatorSpeeds", ("size", "motor_kw"), "lookup"),),
)

OPTION_PRICES = Sheet(
    "OptionPrices", "가격", "옵션 가격 (size가 *면 모든 크기)",
    ("option", "size"),
    (
        key("option", "옵션", ref=Ref(("Options.option",), "lookup")),
        key("size", "크기 (또는 *)", ref=Ref(("Actuators.size",), "lookup", ("*",))),
        num("price_krw", "가격", "원", "price", NOAH_SALES),
        source(),
        note(),
    ),
)

GEARBOX_PRICES = Sheet(
    "GearboxPrices", "가격", "기어박스 가격 (판매가 = 원가 × 배율, 계산은 코드가 한다)",
    ("gearbox",),
    (
        key("gearbox", "기어박스", ref=Ref(("Gearboxes.gearbox",), "lookup")),
        num("cost_krw", "원가", "원", "price", NOAH_SALES),
        num("markup", "배율 (예: 1.2)", "", "price", NOAH_SALES),
        source(),
        note(),
    ),
    covers=(Cover("Gearboxes", ("gearbox",), "기어"),),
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
    "prices", "prices.xlsx", "가격 — 사이징 물건의 이름(키)으로",
    (PRICE_META, ACTUATOR_PRICES, OPTION_PRICES, GEARBOX_PRICES, CUSTOMERS),
    layout=2,
)

WORKBOOKS: tuple[Workbook, ...] = (SIZING, CONFIGURATION, PRICES)
