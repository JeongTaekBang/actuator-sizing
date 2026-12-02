"""사이징 원본(sizing.xlsx)의 도메인 객체 — 상속 나무. 엔진이 보는 것은 이것뿐이다(옵션은 Product options 층 configuration.py).

원본 행(dict)을 받아 객체를 만든다 — 파일 형식은 모른다(층 ④). 값은 빈 칸(None) · N/A(NA) · 실제 값을 그대로 둔다.
- 액추에이터: 계열(ActuatorRange) → 크기(ActuatorSize) → 모델(ActuatorModel = 크기 + 출력 플랜지). 토크표(Speed)는 크기에 붙는다.
  값은 한 층에 한 번 있다. 아래 층은 위 층의 사양(Spec)을 물려받고, Overrides 행이 있으면 그 값으로 덮는다.
  물려받은 값마다 온 곳(Origin: 층 · 행 · 출처)을 든다 — 계산 근거에 보인다.
- 기어: 계열(GearboxRange: 제조사 · 종류 · IP · 방폭) → 웜(WormGearboxes) · 베벨(BevelGearboxes) 한 종. 하위 클래스는 시트가 정하고,
  종류마다 입력 회전수 · 추력 · 스템 · 최소 작동시간을 저마다 정한다(삼보 카탈로그 2020, ISG p.61 · 80–81 · 84–85).
- 옵션은 엔진이 모른다 — 모델을 고른 뒤 Product options(configuration.py)가 붙인다(사용자 결정 2026-12-02).
- 계산에 쓰는 수(빈 칸 · N/A = None)는 객체마다 한 번만 바꿔 둔다(cached_property) — 조합 미리 거르기가 한 줄에 수천 번 돈다.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass
from functools import cached_property
from typing import Any, ClassVar

from sizing.domain.values import NA, known, row_key

Row = dict[str, Any]
Tables = dict[str, list[Row]]

GEAR_MIN_STROKE_S = 5.0  # ISG p.61: multi-turn + part-turn 기어 조합은 최소 5초 (사이징 툴이 막는다)
PART_TURN_ANGLE = 90.0
MATE_OK, MATE_NO, MATE_UNKNOWN = "ok", "no", "unknown"

# 물려주는 열 — 원본 스키마의 inherit 열과 같아야 한다(tests/test_structure.py가 지킨다)
RANGE_SPEC = ("phases", "frequencies", "volts_std", "volts_option", "duty_rating", "ip", "ambient_min_c", "ambient_max_c",
              "exp", "max_starts_per_hour", "max_turns", "modulating_torque_pct", "stall_factor", "hw_standard")
SIZE_SPEC = ("weight_kg", "hw_side_ratio", "hw_side_diameter_mm", "hw_top_ratio", "hw_top_diameter_mm")
GEAR_RANGE_SPEC = ("ip", "exp")


def fmt(x: Any) -> str:
    """숫자를 이름에 넣을 때 쓴다: 2.0 → '2', 24.5 → '24.5'."""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x)


def shown(x: Any) -> str:
    """계산 근거에 보이는 줄 값 — kgf에서 바꾼 976.7333333333335 같은 값을 소수 셋째 자리까지만 적는다(계산은 원래 값으로 한다)."""
    return fmt(round(x, 3)) if isinstance(x, float) else fmt(x)


def num(v: Any) -> float | None:
    """계산에 쓰는 수 — 빈 칸 · N/A는 None."""
    return float(v) if known(v) else None


def listed(v: Any) -> tuple[str, ...] | Any:
    """목록 칸: 값이면 튜플, N/A는 NA(해당 없음 = 빈 목록), 빈 칸은 None(미확인)."""
    if v is None or v is NA:
        return v
    return tuple(v) if isinstance(v, (tuple, list)) else (v,)


def items(v: Any) -> tuple:
    return v if isinstance(v, tuple) else ()


# ── 상속 ─────────────────────────────────────────────────────────

LEVELS = {"ActuatorRanges": "계열", "ActuatorSizes": "크기", "Actuators": "모델", "GearboxRanges": "기어 계열",
          "WormGearboxes": "웜기어", "BevelGearboxes": "베벨기어"}


@dataclass(frozen=True)
class Origin:
    """값이 온 곳 — 원본 시트 · 행 키 · 출처. override = Overrides 행이 덮은 값. 계산 근거 · 판정 출처에 그대로 보인다
    (예: "계열 MA — MA 카탈로그 2025 p.4", "크기 MA02 (Overrides) — NOAH 회신")."""

    sheet: str
    key: str
    source: str | None
    override: bool = False

    def __str__(self) -> str:
        where = f"{LEVELS.get(self.sheet, self.sheet)} {self.key}" + (" (Overrides)" if self.override else "")
        return f"{where} — {self.source}" if self.source else where


@dataclass(frozen=True)
class Spec:
    """물려받는 값 묶음 — 열 → 값, 열 → 온 곳. 아래 층은 위 층의 Spec에 제 값을 더하고 Overrides로 덮는다."""

    values: Mapping[str, Any]
    origins: Mapping[str, Origin]

    @classmethod
    def own(cls, row: Row, fields: Iterable[str], origin: Origin) -> Spec:
        fields = tuple(fields)
        return cls({f: row.get(f) for f in fields}, {f: origin for f in fields})

    def plus(self, child: Spec) -> Spec:
        return Spec({**self.values, **child.values}, {**self.origins, **child.origins})

    def overridden(self, rows: Iterable[Row], sheet: str, key: str, allowed: Iterable[str]) -> Spec:
        """Overrides 행(이 시트 · 이 행)의 값으로 덮는다 — 물려받는 열(allowed)만. 그 밖의 행은 원본 점검이 오류로 알린다."""
        allowed = set(allowed)
        values, origins = dict(self.values), dict(self.origins)
        for r in rows:
            col = r.get("column")
            if col in allowed:
                values[col] = r.get("value")
                origins[col] = Origin(sheet, key, r.get("source"), True)
        return Spec(values, origins)

    def __getitem__(self, field: str) -> Any:
        return self.values.get(field)

    def origin(self, field: str) -> Origin | None:
        return self.origins.get(field)

    def source(self, field: str) -> str | None:
        o = self.origins.get(field)
        return str(o) if o else None


def _empty(fields: Iterable[str], sheet: str, key: str) -> Spec:
    """부모 행이 없을 때(원본 점검이 오류로 막는다)의 빈 사양 — 모든 값이 미확인."""
    return Spec.own({}, fields, Origin(sheet, key, None))


# ── 액추에이터 ───────────────────────────────────────────────────

@dataclass(frozen=True)
class ActuatorRange:
    """계열 한 행 (sizing.xlsx ActuatorRanges) — 크기 · 모델이 물려받는 사양(spec)을 든다."""

    range: str
    maker: Any
    name_external: str | None
    turn_type: str | None
    default_selected: Any
    description: str | None
    default_control: Any
    spec: Spec
    source: str | None

    @classmethod
    def from_row(cls, r: Row) -> ActuatorRange:
        origin = Origin("ActuatorRanges", r["range"], r.get("source"))
        return cls(r["range"], r.get("maker"), r.get("name_external"), r.get("turn_type"), r.get("default_selected"),
                   r.get("description"), r.get("default_control"), Spec.own(r, RANGE_SPEC, origin), r.get("source"))


Range = ActuatorRange  # 이름 (matching.py가 계열 설명을 쓴다)


@dataclass(frozen=True)
class Base:
    """액추에이터 베이스 하나 (모델 행의 Thrust · Key 열 묶음, MA 카탈로그 2025 p.9).

    thrust = 나사 스템(rising stem)을 받아 추력을 받는다 — 치수는 스템 최대 · 최소.
    non-thrust(key) = 보어와 키로 돌린다(추력 없음) — 치수는 보어 최대 · 최소. 기어 조합은 이 베이스로 기어 입력축을 돌린다."""

    kind: str  # "thrust" | "non-thrust"
    size: str
    flange: str
    max_dim_mm: Any
    min_dim_mm: Any
    max_torque_nm: Any
    max_thrust_kn: Any  # key 베이스는 N/A
    source: str | None

    @property
    def name(self) -> str:
        """계산 근거 · 판정에 보이는 이름 (예: MA01 F10 NON-THRUST)."""
        return f"{self.size} {self.flange} {'THRUST' if self.kind == 'thrust' else 'NON-THRUST'}"

    @cached_property
    def torque_limit(self) -> float | None:
        return num(self.max_torque_nm)

    @cached_property
    def dim_max(self) -> float | None:
        return num(self.max_dim_mm)

    @cached_property
    def dim_min(self) -> float | None:
        return num(self.min_dim_mm)


@dataclass(frozen=True)
class Handwheel:
    hw_type: str  # "side" | "top"
    standard: bool
    ratio: Any
    diameter_mm: Any
    source: str | None


@dataclass(frozen=True)
class SupplyRange:
    """모델이 받는 전원 — 상 · 주파수 · 표준 전압 · 옵션 전압 목록 (계열 값을 물려받는다).
    목록이 N/A면 빈 목록(없다), 빈 칸이면 미확인이다."""

    phases: Any
    frequencies: Any
    volts_std: Any
    volts_option: Any
    source: str | None

    @cached_property
    def std_volts(self) -> frozenset[float]:
        return frozenset(float(v) for v in items(self.volts_std))

    @cached_property
    def option_volts(self) -> frozenset[float]:
        return frozenset(float(v) for v in items(self.volts_option))

    def availability(self, voltage: float, phase: str, frequency_hz: str) -> str | None:
        """'표준' · '옵션' · 'N'(사양에 없다) · None(목록이 비어 미확인)."""
        if self.phases is None or self.frequencies is None:
            return None
        if phase not in items(self.phases) or frequency_hz not in items(self.frequencies):
            return "N"
        if voltage in self.std_volts:
            return "표준"
        if voltage in self.option_volts:
            return "옵션"
        return None if self.volts_std is None or self.volts_option is None else "N"

    def voltages(self) -> set[float]:
        return set(self.std_volts | self.option_volts)


def _handwheels(spec: Spec) -> tuple[Handwheel, ...]:
    """핸들 (크기 값) — 비가 N/A인 핸들은 없다."""
    return tuple(Handwheel(kind, spec["hw_standard"] == kind, spec[f"hw_{kind}_ratio"], spec[f"hw_{kind}_diameter_mm"],
                           spec.source(f"hw_{kind}_ratio"))
                 for kind in ("side", "top") if spec[f"hw_{kind}_ratio"] is not NA)


@dataclass(frozen=True)
class ActuatorSize:
    """크기 한 행 (sizing.xlsx ActuatorSizes) — 계열 사양 + 크기 값(무게 · 핸들) + 그 크기의 Overrides."""

    size: str
    actuator_range: ActuatorRange | None
    spec: Spec
    source: str | None

    @property
    def range(self) -> str | None:
        return self.actuator_range.range if self.actuator_range else None

    @property
    def handwheels(self) -> tuple[Handwheel, ...]:
        return _handwheels(self.spec)


@dataclass(frozen=True)
class ActuatorModel:
    """모델 = 크기 + 출력 플랜지 (sizing.xlsx Actuators 한 행 — MA04는 F25 · F30 두 모델). 베이스 두 개를 들고,
    전원 · 듀티 · 외함 · 방폭 · 무게 · 핸들 같은 값은 크기 · 계열에서 물려받는다(spec)."""

    size: str
    flange: str
    actuator_range: ActuatorRange | None
    thrust_base: Base
    key_base: Base
    spec: Spec
    source: str | None

    @classmethod
    def from_row(cls, r: Row, size: ActuatorSize | None, spec: Spec) -> ActuatorModel:
        s, flange, src = r["size"], r["flange"], r.get("source")
        return cls(
            s, flange, size.actuator_range if size else None,
            Base("thrust", s, flange, r.get("thrust_stem_max_mm"), r.get("thrust_stem_min_mm"), r.get("thrust_max_torque_nm"),
                 r.get("thrust_max_kn"), src),
            Base("non-thrust", s, flange, r.get("key_bore_max_mm"), r.get("key_bore_min_mm"), r.get("key_max_torque_nm"), NA, src),
            spec, src,
        )

    # ── 물려받은 값 ──
    @property
    def range(self) -> str | None:
        return self.actuator_range.range if self.actuator_range else None

    @property
    def range_name(self) -> str | None:
        """SST Range name (예: Noah MA)."""
        r = self.actuator_range
        return (r.name_external or r.range) if r else None

    @property
    def maker(self) -> Any:
        return self.actuator_range.maker if self.actuator_range else None

    @property
    def who(self) -> str:
        """빈 칸을 채울 곳 — 판정 문구의 꼬리표 (계열의 제조사)."""
        return str(self.maker) if known(self.maker) else "제조사"

    @property
    def modulating_factor(self) -> float | None:
        """모듈레이팅 정격 = 최대 토크 × 이 비율 (계열 값 modulating_torque_pct). 비면 None — 기본값을 지어내지 않는다."""
        pct = num(self.spec["modulating_torque_pct"])
        return None if pct is None else pct / 100

    @cached_property
    def supply(self) -> SupplyRange:
        s = self.spec
        return SupplyRange(listed(s["phases"]), listed(s["frequencies"]), listed(s["volts_std"]), listed(s["volts_option"]),
                           s.source("volts_std"))

    @property
    def handwheels(self) -> tuple[Handwheel, ...]:
        return _handwheels(self.spec)

    def __getattr__(self, name: str) -> Any:
        """물려받는 열(계열 · 크기 사양)은 이름 그대로 읽는다: model.ip · model.exp · model.weight_kg …"""
        if name in RANGE_SPEC or name in SIZE_SPEC:
            return self.spec[name]
        raise AttributeError(name)

    @property
    def exp_source(self) -> str | None:
        return self.spec.source("exp")

    @property
    def row_key(self) -> str:
        """원본 행 키 (Overrides row_key 꼴)."""
        return row_key(self.size, self.flange)

    def base(self, coupling_type: str) -> Base:
        return self.thrust_base if coupling_type == "thrust" else self.key_base

    def mates(self, gearbox: Gearbox) -> str:
        """기어 입력(M·O·V)이 이 모델의 key 베이스에 맞는가 — 입력 플랜지 = 모델 출력 플랜지이고 입력축이 key 보어
        최소 – 최대 안이면 맞다(MATE_OK). 어긋나면 MATE_NO. 값이 하나라도 비면 MATE_UNKNOWN(⚠ 미확인).
        어댑터 · 플레이트로 붙는 예외 표는 아직 없다 — 예외가 생기면 그때 더한다."""
        flange, shaft = gearbox.input_flange, gearbox.shaft
        bore_max, bore_min = self.key_base.dim_max, self.key_base.dim_min
        if known(flange) and flange != self.flange:
            return MATE_NO
        if shaft is not None and ((bore_max is not None and shaft > bore_max) or (bore_min is not None and shaft < bore_min)):
            return MATE_NO
        if not known(flange) or None in (shaft, bore_max, bore_min):
            return MATE_UNKNOWN
        return MATE_OK


@dataclass(frozen=True)
class Speed:
    """모터 · 속도 변형 하나 (ActuatorSpeeds 한 행). 토크는 50/60 Hz 칸이 같다."""

    size: str
    phase: str
    motor_kw: float
    frequency_hz: str
    rpm: float
    max_torque_nm: Any
    rated_torque_nm: Any
    source: str | None

    @property
    def label(self) -> str:
        return f"{self.size} {fmt(self.motor_kw)}kW {fmt(self.rpm)}rpm"

    @cached_property
    def torque(self) -> float | None:
        """모터 최대 토크 (계산에 쓰는 수)."""
        return num(self.max_torque_nm)

    @property
    def row_key(self) -> str:
        return row_key(self.size, self.phase, self.motor_kw, self.frequency_hz, self.rpm)


# ── 기어박스 ─────────────────────────────────────────────────────

@dataclass(frozen=True)
class GearboxRange:
    """기어 계열 한 행 (sizing.xlsx GearboxRanges) — 제조사 · 종류 · 입력 형식, 기어가 물려받는 IP · 방폭(spec)."""

    series: str
    maker: Any
    gear_type: Any
    input_type: Any
    description: Any
    spec: Spec
    source: str | None

    @classmethod
    def from_row(cls, r: Row) -> GearboxRange:
        origin = Origin("GearboxRanges", r["series"], r.get("source"))
        return cls(r["series"], r.get("maker"), r.get("gear_type"), r.get("input_type"), r.get("description"),
                   Spec.own(r, GEAR_RANGE_SPEC, origin), r.get("source"))


@dataclass(frozen=True)
class Gearbox(ABC):
    """삼보 기어박스 한 종 (WormGearboxes · BevelGearboxes 한 행). 종류(웜 · 베벨)마다 하위 클래스가 회전수 · 추력 · 스템 ·
    최소 작동시간을 정한다. bore_max_mm = 키 보어 최대(웜 보어 · 베벨 KEY). 제조사 · IP · 방폭은 계열에서 물려받는다."""

    name: str
    series: Any
    gearbox_range: GearboxRange | None
    ratio: Any
    mech_advantage: Any
    max_input_torque_nm: Any
    max_output_torque_nm: Any
    max_input_rpm: Any
    input_flange: Any
    input_shaft_mm: Any
    output_flanges: tuple[str, ...]
    bore_max_mm: Any
    weight_kg: Any
    spec: Spec
    source: str | None

    gear_type: ClassVar[str]
    sheet: ClassVar[str]                        # 이 종류의 원본 시트
    valve_turn_type: ClassVar[str]              # 이 기어로 다는 밸브 (Part · Multi — Requirement.required_turn_type)
    takes_thrust: ClassVar[bool] = False       # 밸브 추력을 기어가 받는가 (베벨, ISG p.84–85)
    min_stroke_s: ClassVar[float | None] = None  # 조합의 최소 작동시간 (웜, ISG p.61)
    OWN: ClassVar[tuple[str, ...]] = ()          # 이 종류에만 있는 열

    @classmethod
    def from_row(cls, r: Row, gearbox_range: GearboxRange | None, spec: Spec) -> Gearbox:
        out = r.get("output_flanges")
        common = dict(name=r["gearbox"], series=r.get("series"), gearbox_range=gearbox_range, ratio=r.get("ratio"),
                      mech_advantage=r.get("mech_advantage"), max_input_torque_nm=r.get("max_input_torque_nm"),
                      max_output_torque_nm=r.get("max_output_torque_nm"), max_input_rpm=r.get("max_input_rpm"),
                      input_flange=r.get("input_flange"), input_shaft_mm=r.get("input_shaft_mm"),
                      output_flanges=tuple(listed(out)) if known(out) else (), bore_max_mm=r.get("bore_max_mm"),
                      weight_kg=r.get("weight_kg"), spec=spec, source=r.get("source"))
        return cls(**common, **{k: r.get(k) for k in cls.OWN})

    @property
    def maker(self) -> Any:
        return self.gearbox_range.maker if self.gearbox_range else None

    @property
    def who(self) -> str:
        """빈 칸을 채울 곳 — 판정 문구의 꼬리표 (기어 계열의 제조사)."""
        return str(self.maker) if known(self.maker) else "제조사"

    @property
    def ip(self) -> Any:
        return self.spec["ip"]

    @property
    def exp(self) -> Any:
        return self.spec["exp"]

    @cached_property
    def ma(self) -> float | None:
        """기계적 이득 (계산에 쓰는 수)."""
        return num(self.mech_advantage)

    @cached_property
    def input_limit(self) -> float | None:
        return num(self.max_input_torque_nm)

    @cached_property
    def output_limit(self) -> float | None:
        return num(self.max_output_torque_nm)

    @cached_property
    def ratio_value(self) -> float | None:
        return num(self.ratio)

    @cached_property
    def shaft(self) -> float | None:
        return num(self.input_shaft_mm)

    @abstractmethod
    def turn_basis(self) -> tuple[str, float | None]:
        """입력 회전수를 정하는 값 (이름, 값) — 비면 평가할 수 없다."""

    @abstractmethod
    def input_turns(self, valve_turns: float | None) -> float | None:
        """기어 입력(= 액추에이터) 회전수 (ISG p.80–81). 값이 비면 None."""

    @abstractmethod
    def input_turns_expr(self, valve_turns: float | None) -> str:
        """계산 근거 줄의 입력 회전수 식."""

    def thrust_capacity(self) -> float | None:
        return None

    @abstractmethod
    def stem_limit(self, coupling_type: str) -> tuple[Any, str, str]:
        """밸브 스템 한도 (값, 이름, 조합의 커플링 형식)."""

    def output_rpm(self, input_rpm: float) -> float | None:
        """밸브 쪽 회전수 — multi-turn 기어만 있다."""
        return None


@dataclass(frozen=True)
class WormGearbox(Gearbox):
    """웜기어(SBWG, part-turn): 입력 회전 = Turns to close × 회전각/90, 조합은 최소 5초 (ISG p.61 · 80–81)."""

    turns_to_close: Any = None

    gear_type: ClassVar[str] = "worm"
    sheet: ClassVar[str] = "WormGearboxes"
    valve_turn_type: ClassVar[str] = "Part"
    min_stroke_s: ClassVar[float | None] = GEAR_MIN_STROKE_S
    OWN: ClassVar[tuple[str, ...]] = ("turns_to_close",)

    @cached_property
    def ttc(self) -> float | None:
        return num(self.turns_to_close)

    def turn_basis(self) -> tuple[str, float | None]:
        return "Turns to close", self.ttc

    def input_turns(self, valve_turns: float | None) -> float | None:
        return None if self.ttc is None else self.ttc * PART_TURN_ANGLE / 90

    def input_turns_expr(self, valve_turns: float | None) -> str:
        return f"Turns to close {fmt(self.ttc)}"

    def stem_limit(self, coupling_type: str) -> tuple[Any, str, str]:
        return self.bore_max_mm, "보어 최대", "non-thrust"


@dataclass(frozen=True)
class BevelGearbox(Gearbox):
    """베벨기어(SB-V · SB-VH, multi-turn): 입력 회전 = 밸브 turns × 비. 밸브 추력을 기어가 받는다. 스템은 rising stem이면
    TW(나사 스템 최대), 아니면 KEY 보어 (ISG p.81 · 84–85, 삼보 카탈로그 2020 p.184–191)."""

    max_thrust_kn: Any = None
    stem_max_mm: Any = None

    gear_type: ClassVar[str] = "bevel"
    sheet: ClassVar[str] = "BevelGearboxes"
    valve_turn_type: ClassVar[str] = "Multi"
    takes_thrust: ClassVar[bool] = True
    OWN: ClassVar[tuple[str, ...]] = ("max_thrust_kn", "stem_max_mm")

    @cached_property
    def thrust_limit(self) -> float | None:
        return num(self.max_thrust_kn)

    def turn_basis(self) -> tuple[str, float | None]:
        return "비", self.ratio_value

    def input_turns(self, valve_turns: float | None) -> float | None:
        ratio = self.ratio_value
        return None if ratio is None or valve_turns is None else valve_turns * ratio

    def input_turns_expr(self, valve_turns: float | None) -> str:
        return f"{shown(valve_turns)} turns × 비 {fmt(self.ratio_value)}"

    def thrust_capacity(self) -> float | None:
        return self.thrust_limit

    def stem_limit(self, coupling_type: str) -> tuple[Any, str, str]:
        if coupling_type == "thrust":
            return self.stem_max_mm, "나사 스템 최대(TW)", "thrust"
        return self.bore_max_mm, "KEY 보어 최대", "non-thrust"

    def output_rpm(self, input_rpm: float) -> float | None:
        ratio = self.ratio_value
        return None if not ratio else input_rpm / ratio


GEARBOX_TYPES: tuple[type[Gearbox], ...] = (WormGearbox, BevelGearbox)


@dataclass(frozen=True)
class FlangeLimit:
    standard: str
    flange: str
    max_torque_nm: Any
    max_thrust_kn: Any
    source: str | None


def _rows(tables: Tables, name: str) -> list[Row]:
    return list(tables.get(name, []))


class Catalog:
    """사이징 원본의 객체 나무 — 계열 → 크기 → 모델 · 토크표, 기어 계열 → 웜 · 베벨, 플랜지. 엔진은 이 객체만 본다."""

    def __init__(self, sizing: Tables) -> None:
        overrides: dict[tuple[str, str], list[Row]] = defaultdict(list)
        for r in _rows(sizing, "Overrides"):
            overrides[(r.get("sheet"), str(r.get("row_key")))].append(r)

        self.ranges = {r["range"]: ActuatorRange.from_row(r) for r in _rows(sizing, "ActuatorRanges")}
        self.sizes: dict[str, ActuatorSize] = {}
        for r in _rows(sizing, "ActuatorSizes"):
            rng = self.ranges.get(r.get("range"))
            parent = rng.spec if rng else _empty(RANGE_SPEC, "ActuatorRanges", str(r.get("range")))
            own = Spec.own(r, SIZE_SPEC, Origin("ActuatorSizes", r["size"], r.get("source")))
            spec = parent.overridden(overrides[("ActuatorSizes", r["size"])], "ActuatorSizes", r["size"], RANGE_SPEC).plus(own)
            self.sizes[r["size"]] = ActuatorSize(r["size"], rng, spec, r.get("source"))
        self.models: list[ActuatorModel] = []
        for r in _rows(sizing, "Actuators"):
            size = self.sizes.get(r["size"])
            parent = size.spec if size else _empty(RANGE_SPEC + SIZE_SPEC, "ActuatorSizes", r["size"])
            key = row_key(r["size"], r["flange"])
            spec = parent.overridden(overrides[("Actuators", key)], "Actuators", key, RANGE_SPEC + SIZE_SPEC)
            self.models.append(ActuatorModel.from_row(r, size, spec))
        self.speeds = [Speed(r["size"], r["phase"], r["motor_kw"], r["frequency_hz"], r["rpm"], r.get("max_torque_nm"),
                             r.get("rated_torque_nm"), r.get("source")) for r in _rows(sizing, "ActuatorSpeeds")]

        self.gearbox_ranges = {r["series"]: GearboxRange.from_row(r) for r in _rows(sizing, "GearboxRanges")}
        self.gearboxes: dict[str, Gearbox] = {}
        for cls in GEARBOX_TYPES:
            for r in _rows(sizing, cls.sheet):
                rng = self.gearbox_ranges.get(r.get("series"))
                parent = rng.spec if rng else _empty(GEAR_RANGE_SPEC, "GearboxRanges", str(r.get("series")))
                spec = parent.overridden(overrides[(cls.sheet, r["gearbox"])], cls.sheet, r["gearbox"], GEAR_RANGE_SPEC)
                self.gearboxes[r["gearbox"]] = cls.from_row(r, rng, spec)
        self.flange_limits = {(r["standard"], r["flange"]): FlangeLimit(r["standard"], r["flange"], r.get("max_torque_nm"),
                                                                        r.get("max_thrust_kn"), r.get("source"))
                              for r in _rows(sizing, "Flanges")}

    # ── 찾기 ──
    def default_ranges(self) -> tuple[str, ...]:
        """새 배치에서 고르는 계열 — 원본의 default_selected = Y. 하나도 없으면 모든 계열."""
        chosen = tuple(name for name, r in self.ranges.items() if r.default_selected == "Y")
        return chosen or tuple(self.ranges)

    def models_in(self, ranges: Iterable[str]) -> list[ActuatorModel]:
        wanted = set(ranges)
        return [m for m in self.models if m.range in wanted]

    def models_of(self, size: str) -> list[ActuatorModel]:
        return [m for m in self.models if m.size == size]

    def range_of(self, size: str) -> str | None:
        s = self.sizes.get(size)
        return s.range if s else None

    def speeds_for(self, size: str, phase: str, frequency_hz: str) -> list[Speed]:
        return [s for s in self.speeds if s.size == size and s.phase == phase and s.frequency_hz == frequency_hz]

    def gearboxes_of(self, gear_type: str, series: Iterable[str] = ()) -> list[Gearbox]:
        wanted = set(series)
        return [g for g in self.gearboxes.values() if g.gear_type == gear_type and (not wanted or g.series in wanted)]

    def gearboxes_for(self, valve_turn_type: str, series: Iterable[str] = ()) -> list[Gearbox]:
        """이 밸브(Part · Multi)에 다는 기어 — 웜은 part-turn, 베벨은 multi-turn. series가 있으면 그 계열만."""
        wanted = set(series)
        return [g for g in self.gearboxes.values() if g.valve_turn_type == valve_turn_type and (not wanted or g.series in wanted)]

    def handwheels_for(self, size: str) -> list[Handwheel]:
        """크기의 핸들 (크기 값 — 같은 크기의 모델은 핸들을 물려받는다)."""
        s = self.sizes.get(size)
        return list(s.handwheels) if s else []

    def voltages(self, ranges: Iterable[str]) -> list[float]:
        """계열들이 받는 전압 (표준 · 옵션)."""
        return sorted({v for m in self.models_in(ranges) for v in m.supply.voltages()})

    def output_flanges(self) -> list[str]:
        return sorted({m.flange for m in self.models})


__all__ = ["Catalog", "ActuatorRange", "Range", "ActuatorSize", "ActuatorModel", "Base", "Handwheel", "SupplyRange", "Speed",
           "GearboxRange", "Gearbox", "WormGearbox", "BevelGearbox", "FlangeLimit", "Origin", "Spec", "Row", "Tables",
           "RANGE_SPEC", "SIZE_SPEC", "GEAR_RANGE_SPEC", "fmt", "shown", "num", "listed", "items", "NA", "known",
           "MATE_OK", "MATE_NO", "MATE_UNKNOWN", "GEAR_MIN_STROKE_S"]
