"""사이징 원본(sizing.xlsx)의 도메인 객체. 엔진이 보는 것은 이것뿐이다(옵션은 Product options 층 configuration.py).

원본 행(dict)을 받아 객체를 만든다 — 파일 형식은 모른다(층 ④). 값은 빈 칸(None) · N/A(NA) · 실제 값을 그대로 둔다.
- 액추에이터: 계열(ActuatorRange) → 크기(ActuatorSize) → 모델(ActuatorModel = 크기 + 출력 플랜지). 토크표(Speed)는 크기에 붙는다.
  값은 그 값이 달린 대상의 행에 한 번 있다 — 전원 · 듀티 · 외함은 계열 행에, 무게 · 핸들은 크기 행에, 베이스는 모델 행에.
  모델은 제 행에 없는 값을 크기 · 계열 객체에서 그대로 읽는다(model.weight_kg · model.ip).
- 기어: 계열(GearboxRange: 제조사 · 종류 · IP · 방폭) → 기어 한 종(Gearboxes 한 행). 웜 · 베벨 하위 클래스는 계열의 종류(gear_type)가
  정하고, 종류마다 입력 회전수 · 추력 · 스템 · 최소 작동시간을 저마다 정한다(삼보 카탈로그 2026, ISG p.61 · 80–81 · 84–85).
- 옵션은 엔진이 모른다 — 모델을 고른 뒤 Product options(configuration.py)가 붙인다(사용자 결정 2026-12-02).
- 행을 객체로 옮기는 길은 하나다(from_columns): 클래스의 칸 이름 = 원본의 열 이름. 새 열은 스키마 한 줄 + 칸 한 줄이다.
- 계산에 쓰는 수(빈 칸 · N/A = None)는 객체마다 한 번만 바꿔 둔다(cached_property) — 조합을 미리 제외하는 일이 한 줄에 수천 번 돈다.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections.abc import Iterable
from dataclasses import dataclass, fields
from functools import cached_property
from typing import Any, ClassVar, TypeVar

from sizing.domain.values import NA, known

Row = dict[str, Any]
Tables = dict[str, list[Row]]
T = TypeVar("T")

GEAR_MIN_STROKE_S = 5.0  # ISG p.61: multi-turn + part-turn 기어 조합은 최소 5초 (사이징 툴이 막는다)
PART_TURN_ANGLE = 90.0
MATE_OK, MATE_NO, MATE_UNKNOWN = "ok", "no", "unknown"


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


def from_columns(cls: type[T], row: Row, **given: Any) -> T:
    """원본 한 행을 객체로 옮긴다 — 클래스의 칸과 이름이 같은 열은 그대로 옮기고, 이름이 다르거나 객체 · 묶음인 칸만 given으로 준다.
    그래서 새 열은 스키마 한 줄 + 클래스의 칸 한 줄이면 실린다(빠뜨린 쪽은 tests/test_schema.py가 알린다)."""
    return cls(**{f.name: row.get(f.name) for f in fields(cls) if f.name not in given}, **given)


# ── 액추에이터 ───────────────────────────────────────────────────

@dataclass(frozen=True)
class ActuatorRange:
    """계열 한 행 (sizing.xlsx ActuatorRanges) — 그 계열의 모든 크기 · 모델에 같은 값(전원 · 듀티 · 외함 · 방폭 …)."""

    range: str
    maker: Any = None
    name_external: Any = None
    turn_type: Any = None
    default_selected: Any = None
    description: Any = None
    phases: Any = None
    frequencies: Any = None
    volts_std: Any = None
    volts_option: Any = None
    duty_rating: Any = None
    ip: Any = None
    ambient_min_c: Any = None
    ambient_max_c: Any = None
    exp: Any = None
    max_starts_per_hour: Any = None
    max_turns: Any = None
    modulating_torque_pct: Any = None
    stall_factor: Any = None
    hw_standard: Any = None
    default_control: Any = None
    tcb_gate_mm_min: Any = None
    tcb_globe_mm_min: Any = None

    @classmethod
    def from_row(cls, r: Row) -> ActuatorRange:
        return from_columns(cls, r)


Range = ActuatorRange  # 이름 (matching.py가 계열 설명을 쓴다)


@dataclass(frozen=True)
class Base:
    """액추에이터 베이스 하나 (모델 행의 Thrust · Key 열 묶음, MA 카탈로그 2025 p.9).

    thrust = 나사 스템(rising stem)을 받아 추력을 받는다 — 치수는 스템 최대 · 최소.
    non-thrust(key) = 보어와 키로 돌린다(추력 없음) — 치수는 보어 최대 · 최소. 기어 조합은 이 베이스로 기어 입력축을 돌린다.

    베이스에는 토크 한도가 없다 — 액추에이터 토크는 토크 테이블(`Speed.torque`)의 값이다. 카탈로그 베이스 표(p.8)의 "최대토크"는
    옛 정보라 원본에 두지 않는다(NOAH 확인 2026-12-15, docs/DESIGN.md 열린 질문 1)."""

    kind: str  # "thrust" | "non-thrust"
    size: str
    flange: str
    max_dim_mm: Any
    min_dim_mm: Any
    max_thrust_kn: Any  # key 베이스는 N/A

    @property
    def name(self) -> str:
        """계산 근거 · 판정에 보이는 이름 (예: MA01 F10 NON-THRUST)."""
        return f"{self.size} {self.flange} {'THRUST' if self.kind == 'thrust' else 'NON-THRUST'}"

    @property
    def absent(self) -> bool:
        """이 크기에 그 베이스가 없다 — 최대 치수 칸이 N/A다. 빈 칸은 미확인이지 없는 것이 아니다
        (빈 칸 · N/A · 0을 섞지 않는다 — 사용자 결정 2026-12-18)."""
        return self.max_dim_mm is NA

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


def _volt(value: Any) -> float | None:
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


@dataclass(frozen=True)
class SupplyRange:
    """모델이 받는 전원 — 상 · 주파수 · 표준 전압 · 옵션 전압 목록 (계열 값).
    목록이 N/A면 빈 목록(없다), 빈 칸이면 미확인이다. 숫자로 읽을 수 없는 전압 항목이 있으면(원본 점검이 오류로 막는다)
    그 목록에 없는 전압은 "사양에 없다"가 아니라 미확인이다."""

    phases: Any
    frequencies: Any
    volts_std: Any
    volts_option: Any

    @cached_property
    def std_volts(self) -> frozenset[float]:
        return frozenset(v for v in map(_volt, items(self.volts_std)) if v is not None)

    @cached_property
    def option_volts(self) -> frozenset[float]:
        return frozenset(v for v in map(_volt, items(self.volts_option)) if v is not None)

    @cached_property
    def _unread(self) -> bool:
        return any(_volt(v) is None for v in (*items(self.volts_std), *items(self.volts_option)))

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
        return None if self.volts_std is None or self.volts_option is None or self._unread else "N"

    def voltages(self) -> set[float]:
        return set(self.std_volts | self.option_volts)


@dataclass(frozen=True)
class ActuatorSize:
    """크기 한 행 (sizing.xlsx ActuatorSizes) — 무게 · 핸들. 계열 값은 계열 객체에 있다."""

    size: str
    actuator_range: ActuatorRange | None
    weight_kg: Any = None
    hw_side_ratio: Any = None
    hw_side_diameter_mm: Any = None
    hw_top_ratio: Any = None
    hw_top_diameter_mm: Any = None

    @classmethod
    def from_row(cls, r: Row, actuator_range: ActuatorRange | None) -> ActuatorSize:
        return from_columns(cls, r, actuator_range=actuator_range)

    @property
    def range(self) -> str | None:
        return self.actuator_range.range if self.actuator_range else None

    @property
    def handwheels(self) -> tuple[Handwheel, ...]:
        """핸들 — 비가 N/A인 핸들은 없다. 어느 것이 표준인지는 계열 값(hw_standard)이다."""
        standard = self.actuator_range.hw_standard if self.actuator_range else None
        return tuple(Handwheel(kind, standard == kind, getattr(self, f"hw_{kind}_ratio"), getattr(self, f"hw_{kind}_diameter_mm"))
                     for kind in ("side", "top") if getattr(self, f"hw_{kind}_ratio") is not NA)


RANGE_VALUES = frozenset(f.name for f in fields(ActuatorRange)) - {"range"}                    # 모델이 계열에서 읽는 값
SIZE_VALUES = tuple(f.name for f in fields(ActuatorSize) if f.name not in ("size", "actuator_range"))  # 모델이 크기에서 읽는 값


@dataclass(frozen=True)
class ActuatorModel:
    """모델 = 크기 + 출력 플랜지 (sizing.xlsx Actuators 한 행 — MA04는 F25 · F30 두 모델). 베이스 두 개를 든다.
    무게 · 핸들은 크기 행에서, 전원 · 듀티 · 외함 · 방폭은 계열 행에서 읽는다."""

    size: str
    flange: str
    actuator_size: ActuatorSize | None
    thrust_base: Base
    key_base: Base

    @classmethod
    def from_row(cls, r: Row, size: ActuatorSize | None) -> ActuatorModel:
        """베이스 열 묶음(thrust_* · key_*)만 손으로 담는다 — 열 이름이 베이스마다 다르다. 그 밖의 칸은 이름이 같은 열에서 온다."""
        s, flange = r["size"], r["flange"]
        return from_columns(
            cls, r, actuator_size=size,
            thrust_base=Base("thrust", s, flange, r.get("thrust_stem_max_mm"), r.get("thrust_stem_min_mm"), r.get("thrust_max_kn")),
            key_base=Base("non-thrust", s, flange, r.get("key_bore_max_mm"), r.get("key_bore_min_mm"), NA),
        )

    # ── 크기 · 계열의 값 ──
    @property
    def actuator_range(self) -> ActuatorRange | None:
        return self.actuator_size.actuator_range if self.actuator_size else None

    @property
    def range(self) -> str | None:
        return self.actuator_range.range if self.actuator_range else None

    @property
    def range_name(self) -> str | None:
        """SST Range name (예: Noah MA)."""
        r = self.actuator_range
        return (r.name_external or r.range) if r else None

    @property
    def modulating_factor(self) -> float | None:
        """모듈레이팅 정격 = 최대 토크 × 이 비율 (계열 값 modulating_torque_pct). 비면 None — 기본값을 지어내지 않는다."""
        pct = num(self.modulating_torque_pct)
        return None if pct is None else pct / 100

    @cached_property
    def supply(self) -> SupplyRange:
        return SupplyRange(listed(self.phases), listed(self.frequencies), listed(self.volts_std), listed(self.volts_option))

    @property
    def handwheels(self) -> tuple[Handwheel, ...]:
        return self.actuator_size.handwheels if self.actuator_size else ()

    def __getattr__(self, name: str) -> Any:
        """모델 행에 없는 값은 크기 · 계열 행에서 읽는다: model.weight_kg · model.ip · model.exp …
        그 행이 없으면(원본 점검이 오류로 막는다) 미확인(None)이다."""
        if name in SIZE_VALUES:
            return getattr(self.actuator_size, name) if self.actuator_size else None
        if name in RANGE_VALUES:
            rng = self.actuator_range
            return getattr(rng, name) if rng else None
        raise AttributeError(f"'{type(self).__name__}' object has no attribute '{name}'")

    def base(self, coupling_type: str) -> Base:
        return self.thrust_base if coupling_type == "thrust" else self.key_base

    def mates(self, gearbox: Gearbox) -> str:
        """기어 입력(M·O·V)이 이 모델의 key 베이스에 맞는가. 기어 쪽 값은 삼보 카탈로그 2026 p.36(M·O·V Type Selection Chart)의
        꼴이다 — 붙일 수 있는 입력 플랜지 여럿과 입력축 최대 지름(Max ΦD). 액추에이터의 보어는 축에 맞춰 가공한다(최소 – 최대,
        ISG p.90–91: 기어 입력축 지름에 맞춰 가공해 낸다).
        - key 베이스가 없는 크기(보어 최대가 N/A)에는 붙지 않는다(MATE_NO).
        - 모델 플랜지가 기어의 입력 플랜지에 없으면 붙지 않는다(MATE_NO).
        - 기어의 가장 굵은 축(최대 지름)도 보어 최소에 못 미치면 붙지 않는다(MATE_NO).
        - 최대 지름이 보어 최소 – 최대 안이면 맞다(MATE_OK).
        - 최대 지름이 보어 최대를 넘으면 기어가 더 가는 축으로 나와야 붙는다 — 카탈로그는 최대만 적어 그 축이 되는지를 모른다:
          MATE_UNKNOWN(⚠ 확인필요). 값이 하나라도 비어도 MATE_UNKNOWN.
        어댑터 · 플레이트로 붙는 예외 표는 아직 없다 — 예외가 생기면 그때 더한다."""
        flanges, shaft = gearbox.input_flanges, gearbox.shaft_max
        bore_max, bore_min = self.key_base.dim_max, self.key_base.dim_min
        if self.key_base.absent or (flanges is not None and self.flange not in flanges):
            return MATE_NO
        if shaft is not None and bore_min is not None and shaft < bore_min:
            return MATE_NO
        if flanges is None or None in (shaft, bore_max, bore_min) or shaft > bore_max:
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

    @classmethod
    def from_row(cls, r: Row) -> Speed:
        return from_columns(cls, r)

    @property
    def label(self) -> str:
        return f"{self.size} {fmt(self.motor_kw)}kW {fmt(self.rpm)}rpm"

    @cached_property
    def torque(self) -> float | None:
        """모터 최대 토크 (계산에 쓰는 수)."""
        return num(self.max_torque_nm)


# ── 기어박스 ─────────────────────────────────────────────────────

@dataclass(frozen=True)
class GearboxRange:
    """기어 계열 한 행 (sizing.xlsx GearboxRanges) — 그 계열의 모든 기어에 같은 값(제조사 · 종류 · 입력 형식 · IP · 방폭)."""

    series: str
    maker: Any = None
    gear_type: Any = None
    input_type: Any = None
    ip: Any = None
    exp: Any = None
    description: Any = None

    @classmethod
    def from_row(cls, r: Row) -> GearboxRange:
        return from_columns(cls, r)


GEARBOX_RANGE_VALUES = frozenset(f.name for f in fields(GearboxRange)) - {"series"}            # 기어가 계열에서 읽는 값


@dataclass(frozen=True)
class Gearbox(ABC):
    """기어박스 한 종 (sizing.xlsx Gearboxes 한 행). 종류(웜 · 베벨)마다 하위 클래스가 회전수 · 추력 · 스템 ·
    최소 작동시간을 정한다. bore_max_mm = 키 보어 최대(웜 일반 부시 · 베벨 KEY). 제조사 · 종류 · IP · 방폭은 계열 행에서 읽는다."""

    name: str
    series: Any
    gearbox_range: GearboxRange | None
    ratio: Any
    mech_advantage: Any
    max_input_torque_nm: Any
    max_output_torque_nm: Any
    max_input_rpm: Any
    input_flanges: tuple[str, ...] | None       # 액추에이터를 붙이는 입력 플랜지 모두. None = 미확인(빈 칸), () = 없다(N/A)
    input_shaft_max_mm: Any                     # 입력축 최대 지름 (삼보 M·O·V Max ΦD)
    output_flanges: tuple[str, ...] | None      # None = 미확인(빈 칸), () = 없다(N/A)
    bore_max_mm: Any
    weight_kg: Any

    gear_type: ClassVar[str]                    # 계열의 종류(GearboxRanges.gear_type)가 이 클래스를 고른다
    valve_turn_type: ClassVar[str]              # 이 기어로 다는 밸브 (Part · Multi — Requirement.required_turn_type)
    takes_thrust: ClassVar[bool] = False       # 밸브 추력을 기어가 받는가 (베벨, ISG p.84–85)
    min_stroke_s: ClassVar[float | None] = None  # 조합의 최소 작동시간 (웜, ISG p.61)

    @classmethod
    def from_row(cls, r: Row, gearbox_range: GearboxRange | None) -> Gearbox:
        """하위 클래스(웜 · 베벨)가 더한 칸도 이름이 같은 열에서 같이 온다.
        입력 · 출력 플랜지: 값이면 튜플, N/A는 빈 튜플(없다), 빈 칸은 None(미확인) — 둘을 섞지 않는다."""
        inp, out = listed(r.get("input_flanges")), listed(r.get("output_flanges"))
        return from_columns(cls, r, name=r["gearbox"], gearbox_range=gearbox_range,
                            input_flanges=() if inp is NA else inp, output_flanges=() if out is NA else out)

    @classmethod
    def own_columns(cls) -> tuple[str, ...]:
        """이 종류에만 있는 열 = 하위 클래스가 더한 칸 (다른 종류의 행에서는 N/A)."""
        common = {f.name for f in fields(Gearbox)}
        return tuple(f.name for f in fields(cls) if f.name not in common)

    def __getattr__(self, name: str) -> Any:
        """기어 행에 없는 값은 계열 행에서 읽는다: gearbox.maker · gearbox.ip · gearbox.exp …
        계열 행이 없으면(원본 점검이 오류로 막는다) 미확인(None)이다."""
        if name in GEARBOX_RANGE_VALUES:
            return getattr(self.gearbox_range, name) if self.gearbox_range else None
        raise AttributeError(f"'{type(self).__name__}' object has no attribute '{name}'")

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
    def shaft_max(self) -> float | None:
        """입력축 최대 지름 (계산에 쓰는 수)."""
        return num(self.input_shaft_max_mm)

    @abstractmethod
    def input_turns(self, valve_turns: float | None) -> float | None:
        """기어 입력(= 액추에이터) 회전수 (ISG p.80–81) — 웜 · 베벨 모두 비에서 나온다. 값이 비면 None."""

    @abstractmethod
    def input_turns_expr(self, valve_turns: float | None) -> str:
        """계산 근거 줄의 입력 회전수 식."""

    def thrust_capacity(self) -> float | None:
        return None

    @abstractmethod
    def stem_limit(self, coupling_type: str) -> tuple[Any, str, str]:
        """밸브 스템 한도 (값, 이름, 조합의 커플링 형식)."""

    def extended_bush_limit(self) -> Any:
        """부시를 BLANK로 발주하면 연장형 부시가 나오는 기어의 그 부시 키 보어 최대 — 일반 부시의 한도(stem_limit)보다 작다.
        N/A = 연장형이 기본이 아닌 기어, None = 미확인."""
        return NA

    def output_rpm(self, input_rpm: float) -> float | None:
        """밸브 쪽 회전수 — multi-turn 기어만 있다."""
        return None


@dataclass(frozen=True)
class WormGearbox(Gearbox):
    """웜기어(SBWG, part-turn): 입력 회전(Turns to close) = 비 × 회전각 ÷ 360 — 90°면 비 ÷ 4 (ISG p.80 · 86).
    표에 따로 적지 않고 계산한다. 조합은 최소 5초 (ISG p.61).
    보어 한도는 부시마다 다르다: bore_max_mm = 일반 부시(삼보 카탈로그 2026 p.119), bore_extended_max_mm = 기어 바닥까지 연장한 부시.
    부시를 BLANK로 발주하면 연장형이 나온다 — SBWG-BF · 0은 빼고(삼보 공지 2026-12-23)."""

    bore_extended_max_mm: Any = None

    gear_type: ClassVar[str] = "worm"
    valve_turn_type: ClassVar[str] = "Part"
    min_stroke_s: ClassVar[float | None] = GEAR_MIN_STROKE_S

    def input_turns(self, valve_turns: float | None) -> float | None:
        ratio = self.ratio_value
        return None if ratio is None else ratio * PART_TURN_ANGLE / 360

    def input_turns_expr(self, valve_turns: float | None) -> str:
        return f"비 {fmt(self.ratio_value)} ÷ {fmt(360 / PART_TURN_ANGLE)}"

    def stem_limit(self, coupling_type: str) -> tuple[Any, str, str]:
        return self.bore_max_mm, "보어 최대", "non-thrust"

    def extended_bush_limit(self) -> Any:
        return self.bore_extended_max_mm


@dataclass(frozen=True)
class BevelGearbox(Gearbox):
    """베벨기어(SB-V · SB-VH, multi-turn): 입력 회전 = 밸브 turns × 비. 밸브 추력을 기어가 받는다. 스템은 rising stem이면
    TW(나사 스템 최대), 아니면 KEY 보어 (ISG p.81 · 84–85, 삼보 카탈로그 2026 p.49 · 69 · 186–192)."""

    max_thrust_kn: Any = None
    stem_max_mm: Any = None

    gear_type: ClassVar[str] = "bevel"
    valve_turn_type: ClassVar[str] = "Multi"
    takes_thrust: ClassVar[bool] = True

    @cached_property
    def thrust_limit(self) -> float | None:
        return num(self.max_thrust_kn)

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


# ── 플랜지 ───────────────────────────────────────────────────────

@dataclass(frozen=True)
class Flange:
    """플랜지 한 행 (sizing.xlsx Flanges) — 규격이 그 이름에 정한 한도와 치수다. 같은 이름이라도 규격마다 한도가 다르다
    (F10: ISO 5210은 100 N·m · 40 kN, ISO 5211은 500 N·m이고 추력은 정하지 않는다 — ISG p.88 · p.93)."""

    standard: str
    flange: str
    max_torque_nm: Any = None
    max_thrust_kn: Any = None
    pcd_mm: Any = None
    bolts: Any = None

    @classmethod
    def from_row(cls, r: Row) -> Flange:
        return from_columns(cls, r)


def _rows(tables: Tables, name: str) -> list[Row]:
    return list(tables.get(name, []))


class Catalog:
    """사이징 원본의 객체 — 계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어, 플랜지. 엔진은 이 객체만 본다."""

    def __init__(self, sizing: Tables) -> None:
        self.ranges = {r["range"]: ActuatorRange.from_row(r) for r in _rows(sizing, "ActuatorRanges")}
        self.sizes = {r["size"]: ActuatorSize.from_row(r, self.ranges.get(r.get("range"))) for r in _rows(sizing, "ActuatorSizes")}
        self.models = [ActuatorModel.from_row(r, self.sizes.get(r["size"])) for r in _rows(sizing, "Actuators")]
        self.speeds = [Speed.from_row(r) for r in _rows(sizing, "ActuatorSpeeds")]

        self.gearbox_ranges = {r["series"]: GearboxRange.from_row(r) for r in _rows(sizing, "GearboxRanges")}
        kinds = {cls.gear_type: cls for cls in GEARBOX_TYPES}
        self.gearboxes: dict[str, Gearbox] = {}
        for r in _rows(sizing, "Gearboxes"):
            rng = self.gearbox_ranges.get(r.get("series"))
            cls = kinds.get(rng.gear_type) if rng else None
            if cls is not None:  # 계열 행이 없거나 종류가 빈 기어는 후보가 되지 않는다 (원본 점검이 알린다)
                self.gearboxes[r["gearbox"]] = cls.from_row(r, rng)

        self.flanges = {(r["standard"], r["flange"]): Flange.from_row(r) for r in _rows(sizing, "Flanges")}   # 키 = 규격 + 이름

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

    def speeds_for(self, size: str, phase: str, frequency_hz: str) -> list[Speed]:
        return [s for s in self.speeds if s.size == size and s.phase == phase and s.frequency_hz == frequency_hz]

    def gearboxes_for(self, valve_turn_type: str, series: Iterable[str] = ()) -> list[Gearbox]:
        """이 밸브(Part · Multi)에 다는 기어 — 웜은 part-turn, 베벨은 multi-turn. series가 있으면 그 계열만."""
        wanted = set(series)
        return [g for g in self.gearboxes.values() if g.valve_turn_type == valve_turn_type and (not wanted or g.series in wanted)]

    def voltages(self, ranges: Iterable[str]) -> list[float]:
        """계열들이 받는 전압 (표준 · 옵션)."""
        return sorted({v for m in self.models_in(ranges) for v in m.supply.voltages()})

    def output_flanges(self) -> list[str]:
        """밸브 쪽 출력 플랜지 이름 모두 — 줄의 Flange 칸에서 고르는 값이다. 직결은 모델의 플랜지, 기어 조합은 기어의 출력 플랜지다
        (웜기어의 F05 · F07 · F12 …처럼 액추에이터에는 없는 이름이 있다). 출력 플랜지가 빈 칸 · N/A인 기어는 더할 것이 없다."""
        names = {m.flange for m in self.models}
        for g in self.gearboxes.values():
            names.update(g.output_flanges or ())
        return sorted(names)


__all__ = ["Catalog", "ActuatorRange", "Range", "ActuatorSize", "ActuatorModel", "Base", "Handwheel", "SupplyRange", "Speed",
           "GearboxRange", "Gearbox", "WormGearbox", "BevelGearbox", "GEARBOX_TYPES", "Flange", "Row", "Tables",
           "RANGE_VALUES", "SIZE_VALUES", "GEARBOX_RANGE_VALUES", "from_columns", "fmt", "shown", "num", "listed", "items", "NA", "known",
           "MATE_OK", "MATE_NO", "MATE_UNKNOWN", "GEAR_MIN_STROKE_S"]
