"""요구 — 1단계 기본 설정(AX2009 RQM General 탭 + SST Inputs) + 2단계 밸브 줄(SST Batch 표) → Requirement.

필드 이름은 SST 요구 속성(`a_*`, docs/sst.md)을 따른다. 값은 안쪽 단위(N·m · kN · mm · 초)로 둔다.
"""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from typing import Any

TURN_TYPES = ("Multi", "Part", "Linear")
DUTIES = ("Isolating", "Modulating")
ENCLOSURES = ("Watertight", "Explosionproof")
REQUIRES_GEARBOX = ("Any", "Yes", "No")
COUPLING_TYPES = ("thrust", "non-thrust")


@dataclass(frozen=True)
class SafetyFactor:
    """RQM General 탭 안전율 표 한 줄 (Inside Sales Guide p.97–98). 값은 %."""

    seating_pct: float | None = None
    modulating_pct: float | None = None
    included_pct: float | None = None


@dataclass(frozen=True)
class Units:
    """SST·RQM 단위 칸. 입력 엑셀을 읽고 데이터시트를 쓸 때 쓴다."""

    length: str = "mm"
    mass: str = "kg"
    force: str = "kN"
    rim_pull: str = "N"
    torque: str = "Nm"


@dataclass(frozen=True)
class Settings:
    """1단계 기본 설정 — 새 줄의 기본값 (RQM General · SST Inputs 패널)."""

    turn_type: str = "Multi"
    duty: str = "Isolating"
    phase: str = "3"
    voltage_v: float | None = 380.0
    frequency_hz: str = "60"
    min_starts_per_hour: float | None = None
    enclosure_type: str = "Watertight"
    option_cards: tuple[str, ...] = ()
    coupling_type: str | None = None
    flange_type: str = "Metric"
    output_flange: str | None = None
    stroke_time_tolerance_min_pct: float = 50.0
    stroke_time_tolerance_max_pct: float = 50.0
    max_rim_pull_n: float | None = None
    actuator_ranges: tuple[str, ...] = ("MA",)
    gearbox_ranges: tuple[str, ...] = ()
    requires_gearbox: str = "Any"
    match_torque_only: bool = False
    allow_adaption: bool = False
    safety: dict[tuple[str, str], SafetyFactor] = field(default_factory=dict)
    units: Units = field(default_factory=Units)

    def safety_for(self, turn_type: str, duty: str) -> SafetyFactor:
        return self.safety.get((turn_type, duty), SafetyFactor())

    def with_(self, **changes: Any) -> Settings:
        return replace(self, **changes)


@dataclass(frozen=True)
class ValveLine:
    """2단계 밸브 줄 하나 — SST Batch 표 Input 열(A–V). 단위는 이미 안쪽 단위로 바꿨다."""

    line_id: str
    valve_tag: str | None = None
    quantity: float | None = 1.0
    valve_type: str | None = None
    valve_size: str | None = None
    valve_class: str | None = None
    mast_torque_nm: float | None = None
    mast_thrust_kn: float | None = None
    seating_torque_nm: float | None = None
    modulating_torque_nm: float | None = None
    seating_thrust_kn: float | None = None
    modulating_thrust_kn: float | None = None
    coupling_type: str | None = None
    coupling_dimension_mm: float | None = None
    number_of_turns: float | None = None
    stroke_length_mm: float | None = None
    stroke_time_s: float | None = None
    sf_torque_pct: float | None = None
    sf_modulating_torque_pct: float | None = None
    sf_thrust_pct: float | None = None
    sf_modulating_thrust_pct: float | None = None
    requires_gearbox: str | None = None  # SST a_requires_gearbox (줄 속성). Batch 표에는 열이 없어 2단계 격자에서 고른다. 비면 1단계 값


def with_safety_factor(value: float | None, required_pct: float, included_pct: float = 0.0) -> float | None:
    """밸브 값 → 사이징에 쓰는 요구 값 (Inside Sales Guide p.54–55).

    - Required %: 지정된 SF만 더한다(p.54–55).
    - Included %: 밸브 값에 이미 들어 있는 SF다(사용자 확인 2026-12-02). 두 SF를 겹치지 않는다(p.55: 밸브메이커 SF를 빼고
      사용자 SF를 넣는다). 요구 = max(값, 값 ÷ (1 + Included %) × (1 + Required %)) — 밸브메이커가 준 값 아래로는 내리지 않는다.
    """
    if value is None:
        return None
    if not included_pct:
        return value * (1 + required_pct / 100)
    return max(value, value / (1 + included_pct / 100) * (1 + required_pct / 100))


@dataclass(frozen=True)
class Requirement:
    """사이징에 쓰는 요구 — 줄 값이 있으면 줄 값, 없으면 1단계 기본값."""

    line: ValveLine
    settings: Settings

    # ── SST 속성 이름 그대로 ──
    @property
    def required_turn_type(self) -> str:
        return self.settings.turn_type

    @property
    def requires_gearbox(self) -> str:
        """Any · Yes · No — 줄 값이 있으면 줄 값, 없으면 1단계 값 (SST a_requires_gearbox)."""
        return self.line.requires_gearbox if self.line.requires_gearbox in REQUIRES_GEARBOX else self.settings.requires_gearbox

    @property
    def modulating_duty(self) -> bool:
        return self.settings.duty == "Modulating"

    @property
    def required_option_codes(self) -> frozenset[str]:
        """1단계 설정이 켜는 옵션 — Control type 카드, Modulating → PCU, Explosionproof → EXP.
        구성 기본값과 순위 가격(필요 옵션)이 같은 목록을 쓴다."""
        on = set(self.settings.option_cards)
        if self.modulating_duty:
            on.add("PCU")
        if self.settings.enclosure_type == "Explosionproof":
            on.add("EXP")
        return frozenset(on)

    @property
    def safety(self) -> SafetyFactor:
        return self.settings.safety_for(self.settings.turn_type, self.settings.duty)

    @property
    def seating_safety_factor_pct(self) -> float:
        v = self.line.sf_torque_pct if self.line.sf_torque_pct is not None else self.safety.seating_pct
        return v or 0.0

    @property
    def thrust_safety_factor_pct(self) -> float:
        v = self.line.sf_thrust_pct if self.line.sf_thrust_pct is not None else self.safety.seating_pct
        return v or 0.0

    @property
    def modulating_safety_factor_pct(self) -> float:
        v = self.line.sf_modulating_torque_pct if self.line.sf_modulating_torque_pct is not None else self.safety.modulating_pct
        return v or 0.0

    @property
    def included_safety_factor_pct(self) -> float:
        """밸브 토크 · 추력에 이미 들어 있는 SF. 1단계 안전율 표에만 있다 — 줄별 칸은 두지 않는다(사용자 결정 2026-12-02)."""
        return self.safety.included_pct or 0.0

    @property
    def coupling_type(self) -> str:
        """thrust(rising stem) / non-thrust. 비면 추력 요구가 있으면 thrust로 본다."""
        text = (self.line.coupling_type or self.settings.coupling_type or "").lower()
        if "non" in text or "key" in text or "bore" in text:
            return "non-thrust"
        if "thrust" in text or "thread" in text:
            return "thrust"
        return "thrust" if self.line.seating_thrust_kn else "non-thrust"

    # ── 요구 값 (SF를 넣은 값) — Inside Sales Guide p.54–55, with_safety_factor ──
    @property
    def required_seating_torque_nm(self) -> float | None:
        return with_safety_factor(self.line.seating_torque_nm, self.seating_safety_factor_pct, self.included_safety_factor_pct)

    @property
    def required_seating_thrust_kn(self) -> float | None:
        return with_safety_factor(self.line.seating_thrust_kn, self.thrust_safety_factor_pct, self.included_safety_factor_pct)

    @property
    def required_modulating_torque_nm(self) -> float | None:
        """Included %는 쓰지 않는다 — 모듈레이팅 토크에도 SF가 들어 있는지는 정하지 않았다(DESIGN 확인할 것 24번)."""
        return with_safety_factor(self.line.modulating_torque_nm, self.modulating_safety_factor_pct)

    @property
    def stroke_time_window(self) -> tuple[float, float] | None:
        """SST: 요구 시간 × (1 − Time −%) … × (1 + Time +%) (docs/sst.md, Batch 939로 확인)."""
        t = self.line.stroke_time_s
        if t is None:
            return None
        s = self.settings
        return t * (1 - s.stroke_time_tolerance_min_pct / 100), t * (1 + s.stroke_time_tolerance_max_pct / 100)
