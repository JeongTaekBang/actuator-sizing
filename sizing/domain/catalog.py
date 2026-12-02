"""사이징 원본(sizing.xlsx)과 구성 원본(configuration.xlsx)의 도메인 객체.

원본 행(dict)을 받아 객체를 만든다 — 파일 형식은 모른다(층 ④). 값은 빈 칸(None) · N/A(NA) · 실제 값을 그대로 둔다.
- 액추에이터 모델(크기 + 출력 플랜지, MA 카탈로그 2025 p.9 베이스 표 한 줄): 베이스(thrust · key) · 핸들 · 전원은 값 객체다.
  토크표(Speed)는 크기에 붙는다. 기어 입력과의 짝(`mates`)은 모델의 key 베이스와 기어 입력 플랜지 · 축으로 정한다.
- 기어박스: 웜(part-turn) · 베벨(multi-turn) 하위 클래스가 입력 회전수 · 추력 · 스템 · 최소 작동시간을 저마다 정한다
  (삼보 카탈로그 2020, ISG p.61 · 80–81 · 84–85).
- 옵션 · 옵션 규칙 · 배제는 구성 원본에서 읽는다. 옵션의 쓸 수 있는 크기는 available_for · not_for로 계산한다.
- 계산에 쓰는 수(빈 칸 · N/A = None)는 객체마다 한 번만 바꿔 둔다(cached_property) — 조합 미리 거르기가 한 줄에 수천 번 돈다.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from collections.abc import Iterable
from dataclasses import dataclass
from fnmatch import fnmatchcase
from functools import cached_property
from typing import Any, ClassVar

from sizing.domain.values import NA, known

Row = dict[str, Any]
Tables = dict[str, list[Row]]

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


def _listed(v: Any) -> tuple[str, ...] | Any:
    """목록 칸: 값이면 튜플, N/A는 NA(해당 없음 = 빈 목록), 빈 칸은 None(미확인)."""
    if v is None or v is NA:
        return v
    return tuple(v) if isinstance(v, (tuple, list)) else (v,)


def _items(v: Any) -> tuple:
    return v if isinstance(v, tuple) else ()


@dataclass(frozen=True)
class Range:
    range: str
    name_external: str | None
    turn_type: str | None
    description: str | None = None


# ── 액추에이터 모델 ───────────────────────────────────────────────

@dataclass(frozen=True)
class Base:
    """액추에이터 베이스 하나 (MA 카탈로그 2025 p.9 = GECK-A p.7).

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

    COLUMNS: ClassVar[dict[str, tuple[str, ...]]] = {  # 원본(Actuators) 열 — 출처 충돌을 찾을 때
        "thrust": ("thrust_max_torque_nm", "thrust_max_kn", "thrust_stem_max_mm", "thrust_stem_min_mm"),
        "non-thrust": ("key_max_torque_nm", "key_bore_max_mm", "key_bore_min_mm"),
    }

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

    @property
    def columns(self) -> tuple[str, ...]:
        return self.COLUMNS[self.kind]


@dataclass(frozen=True)
class Handwheel:
    hw_type: str  # "side" | "top"
    standard: bool
    ratio: Any
    diameter_mm: Any
    source: str | None


@dataclass(frozen=True)
class SupplyRange:
    """모델이 받는 전원 — 상 · 주파수 · 표준 전압 · 옵션 전압 목록 (MA 카탈로그 2025 p.4).
    목록이 N/A면 빈 목록(없다), 빈 칸이면 미확인이다."""

    phases: Any
    frequencies: Any
    volts_std: Any
    volts_option: Any
    source: str | None

    COLUMNS: ClassVar[tuple[str, ...]] = ("phases", "frequencies", "volts_std", "volts_option")

    @cached_property
    def std_volts(self) -> frozenset[float]:
        return frozenset(float(v) for v in _items(self.volts_std))

    @cached_property
    def option_volts(self) -> frozenset[float]:
        return frozenset(float(v) for v in _items(self.volts_option))

    def availability(self, voltage: float, phase: str, frequency_hz: str) -> str | None:
        """'표준' · '옵션' · 'N'(사양에 없다) · None(목록이 비어 미확인)."""
        if self.phases is None or self.frequencies is None:
            return None
        if phase not in _items(self.phases) or frequency_hz not in _items(self.frequencies):
            return "N"
        if voltage in self.std_volts:
            return "표준"
        if voltage in self.option_volts:
            return "옵션"
        return None if self.volts_std is None or self.volts_option is None else "N"

    def voltages(self) -> set[float]:
        return set(self.std_volts | self.option_volts)


@dataclass(frozen=True)
class ActuatorModel:
    """액추에이터 모델 = 크기 + 출력 플랜지 (sizing.xlsx Actuators 한 행 — MA04는 F25 · F30 두 모델)."""

    size: str
    flange: str
    range: str | None
    thrust_base: Base
    key_base: Base
    handwheels: tuple[Handwheel, ...]
    supply: SupplyRange
    duty_rating: Any
    ip: Any
    ambient_min_c: Any
    ambient_max_c: Any
    weight_kg: Any
    spec_source: str | None
    exp: Any
    max_starts_per_hour: Any
    max_turns: Any

    @classmethod
    def from_row(cls, r: Row) -> ActuatorModel:
        size, flange, src = r["size"], r["flange"], r.get("base_source")
        return cls(
            size, flange, r.get("range"),
            Base("thrust", size, flange, r.get("thrust_stem_max_mm"), r.get("thrust_stem_min_mm"), r.get("thrust_max_torque_nm"),
                 r.get("thrust_max_kn"), src),
            Base("non-thrust", size, flange, r.get("key_bore_max_mm"), r.get("key_bore_min_mm"), r.get("key_max_torque_nm"), NA, src),
            tuple(Handwheel(kind, r.get("hw_standard") == kind, r.get(f"hw_{kind}_ratio"), r.get(f"hw_{kind}_diameter_mm"),
                            r.get(f"hw_{kind}_source"))
                  for kind in ("side", "top") if r.get(f"hw_{kind}_ratio") is not NA),  # N/A = 그 핸들이 없다
            SupplyRange(_listed(r.get("phases")), _listed(r.get("frequencies")), _listed(r.get("volts_std")),
                        _listed(r.get("volts_option")), r.get("supply_source")),
            r.get("duty_rating"), r.get("ip"), r.get("ambient_min_c"), r.get("ambient_max_c"), r.get("weight_kg"),
            r.get("spec_source"), r.get("exp"), r.get("max_starts_per_hour"), r.get("max_turns"),
        )

    @property
    def row_key(self) -> str:
        """원본 행 키 (Conflicts row_key 꼴)."""
        return f"{self.size}|{self.flange}"

    def base(self, coupling_type: str) -> Base:
        return self.thrust_base if coupling_type == "thrust" else self.key_base

    def mates(self, gearbox: Gearbox) -> str:
        """기어 입력(M·O·V)이 이 모델의 key 베이스에 맞는가 — 입력 플랜지 = 모델 출력 플랜지이고 입력축이 key 보어
        최소 – 최대 안이면 맞다(MATE_OK). 어긋나면 MATE_NO. 값이 하나라도 비면 MATE_UNKNOWN(⚠ 미확인).
        어댑터 · 플레이트로 붙는 예외 표는 아직 없다 — NOAH · 삼보 회신에 예외가 나오면 그때 더한다(DESIGN P4)."""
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
    """모터·속도 변형 하나 (ActuatorSpeeds 한 행). 토크는 50/60 Hz 칸이 같다."""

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
        return "|".join((self.size, self.phase, fmt(self.motor_kw), self.frequency_hz, fmt(self.rpm)))


# ── 기어박스 ─────────────────────────────────────────────────────

@dataclass(frozen=True)
class Gearbox(ABC):
    """삼보 기어박스 한 종 (sizing.xlsx Gearboxes 한 행). 종류(웜 · 베벨)마다 하위 클래스가 회전수 · 추력 · 스템 ·
    최소 작동시간을 정한다. bore_max_mm = 키 보어 최대(웜 보어 · 베벨 KEY)."""

    name: str
    maker: Any
    series: Any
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
    ip: Any
    perf_source: str | None
    mount_source: str | None

    gear_type: ClassVar[str]
    valve_turn_type: ClassVar[str]              # 이 기어로 다는 밸브 (Part · Multi — Requirement.required_turn_type)
    takes_thrust: ClassVar[bool] = False       # 밸브 추력을 기어가 받는가 (베벨, ISG p.84–85)
    min_stroke_s: ClassVar[float | None] = None  # 조합의 최소 작동시간 (웜, ISG p.61)
    OWN: ClassVar[tuple[str, ...]] = ()          # 이 종류에만 있는 열 (스키마 applies_to)

    @classmethod
    def from_row(cls, r: Row) -> Gearbox:
        out = r.get("output_flanges")
        common = dict(name=r["gearbox"], maker=r.get("maker"), series=r.get("series"), ratio=r.get("ratio"),
                      mech_advantage=r.get("mech_advantage"), max_input_torque_nm=r.get("max_input_torque_nm"),
                      max_output_torque_nm=r.get("max_output_torque_nm"), max_input_rpm=r.get("max_input_rpm"),
                      input_flange=r.get("input_flange"), input_shaft_mm=r.get("input_shaft_mm"),
                      output_flanges=tuple(out) if known(out) else (), bore_max_mm=r.get("bore_max_mm"),
                      weight_kg=r.get("weight_kg"), ip=r.get("ip"), perf_source=r.get("perf_source"),
                      mount_source=r.get("mount_source"))
        return cls(**common, **{k: r.get(k) for k in cls.OWN})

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


GEARBOX_TYPES: dict[str, type[Gearbox]] = {c.gear_type: c for c in (WormGearbox, BevelGearbox)}


# ── 구성 (옵션) ──────────────────────────────────────────────────

@dataclass(frozen=True)
class Option:
    code: str
    group: str | None
    name_ko: str | None
    description: str | None
    source: str | None
    available_for: Any = None  # 계열 · 크기 목록 (빈 칸 = 미확인)
    not_for: Any = None        # 쓸 수 없는 크기 (N/A = 없다)
    condition: str | None = None

    def availability(self, size: str, range_: str | None) -> str | None:
        """'Y' · 'N' · None(미확인) — 쓸 수 없는 크기가 먼저다."""
        if size in _items(self.not_for):
            return "N"
        allowed = _items(self.available_for)
        return "Y" if size in allowed or (range_ is not None and range_ in allowed) else None


@dataclass(frozen=True)
class OptionRule:
    """어떤 요구가 어떤 옵션을 붙이나 (configuration OptionRules) — 예: supply=option → HV600."""

    rule: str
    when: str
    option: str
    reason: str | None
    source: str | None


@dataclass(frozen=True)
class Exclusion:
    """함께 쓸 수 없는 옵션 (configuration Exclusions)."""

    rule: str
    option: str
    excludes: str
    reason: str | None
    source: str | None


@dataclass(frozen=True)
class FlangeLimit:
    standard: str
    flange: str
    max_torque_nm: Any
    max_thrust_kn: Any
    source: str | None


@dataclass(frozen=True)
class Conflict:
    sheet: str
    row_key: str
    column: str
    value_a: Any
    source_a: Any
    value_b: Any
    source_b: Any
    status: Any
    decided: Any

    @property
    def open(self) -> bool:
        return self.status != "decided"


def _rows(tables: Tables, name: str) -> list[Row]:
    return list(tables.get(name, []))


class Catalog:
    """사이징 원본 + 구성 원본의 객체. 엔진은 이 객체만 본다."""

    def __init__(self, sizing: Tables, configuration: Tables | None = None) -> None:
        conf = configuration or {}
        self.ranges = {r["range"]: Range(r["range"], r.get("name_external"), r.get("turn_type"), r.get("description"))
                       for r in _rows(sizing, "ActuatorRanges")}
        self.models = [ActuatorModel.from_row(r) for r in _rows(sizing, "Actuators")]
        self.speeds = [Speed(r["size"], r["phase"], r["motor_kw"], r["frequency_hz"], r["rpm"], r.get("max_torque_nm"),
                             r.get("rated_torque_nm"), r.get("source")) for r in _rows(sizing, "ActuatorSpeeds")]
        self.gearboxes = {r["gearbox"]: GEARBOX_TYPES[r["gear_type"]].from_row(r) for r in _rows(sizing, "Gearboxes")
                          if r.get("gear_type") in GEARBOX_TYPES}  # 종류가 빈 기어는 어느 조합에도 들지 않는다
        self.flange_limits = {(r["standard"], r["flange"]): FlangeLimit(r["standard"], r["flange"], r.get("max_torque_nm"),
                                                                        r.get("max_thrust_kn"), r.get("source"))
                              for r in _rows(sizing, "Flanges")}
        self.conflicts = [Conflict(r["sheet"], r["row_key"], r["column"], r.get("value_a"), r.get("source_a"),
                                   r.get("value_b"), r.get("source_b"), r.get("status"), r.get("decided"))
                          for r in _rows(sizing, "Conflicts")]
        self.options = {r["option"]: Option(r["option"], r.get("group"), r.get("name_ko"), r.get("description"), r.get("source"),
                                            _listed(r.get("available_for")), _listed(r.get("not_for")), r.get("condition"))
                        for r in _rows(conf, "Options")}
        self.option_rules = [OptionRule(r["rule"], r.get("when"), r.get("option"), r.get("reason"), r.get("source"))
                             for r in _rows(conf, "OptionRules")]
        self.exclusions = [Exclusion(r["rule"], r.get("option"), r.get("excludes"), r.get("reason"), r.get("source"))
                           for r in _rows(conf, "Exclusions")]

    # ── 찾기 ──
    def models_in(self, ranges: Iterable[str]) -> list[ActuatorModel]:
        wanted = set(ranges)
        return [m for m in self.models if m.range in wanted]

    def models_of(self, size: str) -> list[ActuatorModel]:
        return [m for m in self.models if m.size == size]

    def range_of(self, size: str) -> str | None:
        return next((m.range for m in self.models if m.size == size), None)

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
        """크기의 핸들 (크기 단위 값 — 같은 크기의 모델은 핸들이 같다)."""
        models = self.models_of(size)
        return list(models[0].handwheels) if models else []

    def voltages(self, ranges: Iterable[str]) -> list[float]:
        """계열들이 받는 전압 (표준 · 옵션)."""
        return sorted({v for m in self.models_in(ranges) for v in m.supply.voltages()})

    def output_flanges(self) -> list[str]:
        return sorted({m.flange for m in self.models})

    def availability(self, size: str, option: str) -> Any:
        """'Y' · 'N' · None(미확인)."""
        o = self.options.get(option)
        return None if o is None else o.availability(size, self.range_of(size))

    def availability_note(self, size: str, option: str) -> str | None:
        o = self.options.get(option)
        return o.condition if o is not None and self.availability(size, option) is not None else None

    @property
    def supply_option(self) -> str | None:
        """옵션 전압에 붙이는 옵션 (OptionRules supply=option — 예: HV600). 규칙이 없으면 None."""
        return next((r.option for r in self.option_rules if r.when == "supply=option" and known(r.option)), None)

    def open_conflicts(self, sheet: str, row_key: str, columns: Iterable[str]) -> list[Conflict]:
        """열린 출처 충돌. Conflicts.row_key는 패턴(`MA*`)일 수 있다 — 원본 점검(checks.py)과 같은 fnmatch 규칙."""
        wanted = set(columns)
        return [c for c in self.conflicts if c.open and c.sheet == sheet and fnmatchcase(row_key, str(c.row_key))
                and (c.column == "*" or c.column in wanted)]


__all__ = ["Catalog", "ActuatorModel", "Base", "Handwheel", "SupplyRange", "Speed", "Gearbox", "WormGearbox", "BevelGearbox",
           "Option", "OptionRule", "Exclusion", "FlangeLimit", "Conflict", "Range", "fmt", "shown", "num", "NA", "known",
           "MATE_OK", "MATE_NO", "MATE_UNKNOWN", "GEAR_MIN_STROKE_S"]
