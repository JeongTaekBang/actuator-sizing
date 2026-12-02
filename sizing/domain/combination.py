"""조합 (SST Combination) — 액추에이터 모델 · 속도 [+ 삼보 기어박스]가 밸브 쪽에서 내는 값.

- `DirectDrive`: Multi-turn 밸브에 MA·MS 모델을 바로 단다 — 요구 커플링 형식의 베이스(thrust · non-thrust)로.
- `GearedDrive`: MA·MS 모델 + 삼보 기어. 액추에이터는 non-thrust(key) 베이스로 기어 입력축을 돌린다(MA 카탈로그 2025 p.9).
  기어 종류(웜 part-turn · 베벨 multi-turn)의 차이는 기어박스 하위 클래스(catalog.py)가 안다.
- 조합은 계산만 한다: 밸브 쪽 정격 · 깎지 않은 정격 · 모듈레이팅 정격 · stall 배수 · 입력 회전수 · 추력 · 스템 한도 ·
  플랜지 · 무게 · 미리 거르기. 판정과 계산 근거 줄은 Matcher가 이 값으로 낸다(matching.py).
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass
from typing import ClassVar

from sizing.domain.catalog import MATE_NO, ActuatorModel, Base, Gearbox, Speed, fmt, num, shown
from sizing.domain.requirement import Requirement

MODULATING_TORQUE_FACTOR = 0.5  # MA 카탈로그 2025 p.4 각주: 비례제어 모델은 최대 토크의 50% 미만으로 선정


@dataclass(frozen=True)
class Combination(ABC):
    """조합 하나. flange_note = 같은 크기에 모델이 둘 이상이면(MA04 F25 · F30) 결과 이름에 붙이는 플랜지."""

    model: ActuatorModel
    speed: Speed
    flange_note: str

    gearbox: ClassVar[Gearbox | None] = None

    @property
    @abstractmethod
    def base(self) -> Base:
        """액추에이터 토크 · 치수를 정하는 베이스."""

    @property
    def label(self) -> str:
        """SST Matching result 꼴 (예: MA01 0.4kW 19rpm / SBWG-35-1SM). 모델이 둘인 크기는 플랜지를 붙인다."""
        head = self.speed.label if not self.flange_note else self.speed.label.replace(" ", f"({self.flange_note}) ", 1)
        return head + (f" / {self.gearbox.name}" if self.gearbox else "")

    @abstractmethod
    def rated_torque(self, actuator_torque: float) -> float:
        """밸브 쪽 정격 (CbRatedTorque) — 액추에이터 토크(베이스 한도로 깎은 값 또는 모터 최대)에서."""

    def modulating_torque(self, actuator_torque: float) -> float:
        """모듈레이팅 정격 — 액추에이터 토크의 50% (MA 카탈로그 2025 p.4 각주)."""
        return actuator_torque * MODULATING_TORQUE_FACTOR

    @property
    @abstractmethod
    def stall_ma(self) -> float | None:
        """stall을 밸브 쪽으로 옮기는 배수 (직결 1, 기어 MA) — MAST 비교 (ISG p.56–57)."""

    @abstractmethod
    def input_turns(self, valve_turns: float | None) -> float | None:
        """액추에이터가 도는 회전수 — 작동시간 = 이 값 ÷ rpm × 60."""

    @abstractmethod
    def input_turns_expr(self, valve_turns: float | None) -> str:
        """계산 근거 줄의 회전수 식."""

    min_stroke_s: ClassVar[float | None] = None

    @property
    def takes_thrust(self) -> bool:
        """밸브 추력을 이 조합이 받는가 (직결 베이스 · 베벨기어)."""
        return True

    @abstractmethod
    def thrust_capacity(self) -> float | None:
        """추력 한도 — 직결 thrust 베이스 최대 추력, 베벨기어 최대 추력."""

    @property
    @abstractmethod
    def offered_flanges(self) -> tuple[str, ...]:
        """밸브 쪽 출력 플랜지."""

    @property
    @abstractmethod
    def output_rpm(self) -> float | None:
        """밸브 쪽 회전수 (CbOutputRPM). 웜(part-turn)은 없다."""

    def weights(self) -> tuple[float | None, float | None, float | None]:
        """(액추에이터, 기어, 합계) — 하나라도 미확인이면 합계도 미확인."""
        a = num(self.model.weight_kg)
        return a, None, a

    def screen(self, req: Requirement) -> str | None:
        """평가 전에 거를 이유 (이유별로 센다). 확실히 안 될 때만 — 값이 비면 거르지 않고 평가에 맡긴다."""
        return None


@dataclass(frozen=True)
class DirectDrive(Combination):
    """Multi-turn 직결 — 작동시간 = 밸브 turns ÷ rpm × 60 (ISG p.69–70), 추력 · 스템은 베이스가 받는다."""

    coupling_type: str

    @property
    def base(self) -> Base:
        return self.model.base(self.coupling_type)

    def rated_torque(self, actuator_torque: float) -> float:
        return actuator_torque

    @property
    def stall_ma(self) -> float | None:
        return 1.0

    def input_turns(self, valve_turns: float | None) -> float | None:
        return valve_turns

    def input_turns_expr(self, valve_turns: float | None) -> str:
        return f"{shown(valve_turns)} turns"

    def thrust_capacity(self) -> float | None:
        return num(self.base.max_thrust_kn)

    @property
    def offered_flanges(self) -> tuple[str, ...]:
        return (self.model.flange,)

    @property
    def output_rpm(self) -> float | None:
        return self.speed.rpm


@dataclass(frozen=True)
class GearedDrive(Combination):
    """액추에이터 + 삼보 기어: 밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력) (ISG p.80–81)."""

    gearbox: Gearbox  # type: ignore[assignment]  # 기어 조합에서는 늘 있다

    @property
    def base(self) -> Base:
        return self.model.key_base

    def usable_input(self, actuator_torque: float) -> float:
        """기어에 넣을 수 있는 토크 — 기어 최대 입력이 비면 액추에이터 토크 그대로."""
        g_in = self.gearbox.input_limit
        return min(actuator_torque, g_in) if g_in is not None else actuator_torque

    def rated_torque(self, actuator_torque: float) -> float:
        return min(self.usable_input(actuator_torque) * self.gearbox.ma, self.gearbox.output_limit)

    def modulating_torque(self, actuator_torque: float) -> float:
        """액추에이터 토크의 50%를 기어로 올린다 (MA 카탈로그 2025 p.4 각주)."""
        return self.rated_torque(actuator_torque * MODULATING_TORQUE_FACTOR)

    @property
    def stall_ma(self) -> float | None:
        return self.gearbox.ma

    def input_turns(self, valve_turns: float | None) -> float | None:
        return self.gearbox.input_turns(valve_turns)

    def input_turns_expr(self, valve_turns: float | None) -> str:
        return self.gearbox.input_turns_expr(valve_turns)

    @property
    def min_stroke_s(self) -> float | None:  # type: ignore[override]
        return self.gearbox.min_stroke_s

    @property
    def takes_thrust(self) -> bool:
        return self.gearbox.takes_thrust

    def thrust_capacity(self) -> float | None:
        return self.gearbox.thrust_capacity()

    @property
    def offered_flanges(self) -> tuple[str, ...]:
        return self.gearbox.output_flanges

    @property
    def output_rpm(self) -> float | None:
        return self.gearbox.output_rpm(self.speed.rpm)

    def weights(self) -> tuple[float | None, float | None, float | None]:
        a, g = num(self.model.weight_kg), num(self.gearbox.weight_kg)
        return a, g, (a + g) if a is not None and g is not None else None

    def screen(self, req: Requirement) -> str | None:
        """확실히 안 되는 조합을 평가 전에 거른다. 토크는 모터 최대로 본다 — 베이스 '최대토크'는 뜻이 확인필요라
        (DESIGN 확인할 것 7) 거르지 않고 평가에서 ⚠로 본다."""
        g, sp = self.gearbox, self.speed
        if self.model.mates(g) == MATE_NO:
            return "붙일 수 없는 조합"
        motor_t = sp.torque
        if motor_t is None or g.ma is None or g.output_limit is None:
            return None
        need = req.required_seating_torque_nm
        if need is not None and self.rated_torque(motor_t) < need:
            return "토크 부족"
        thrust, capacity = req.required_seating_thrust_kn, g.thrust_capacity()
        if g.takes_thrust and thrust is not None and capacity is not None and capacity < thrust:
            return "추력 부족"
        turns_in = g.input_turns(req.line.number_of_turns)
        if turns_in is None or req.settings.match_torque_only:
            return None
        t = turns_in / sp.rpm * 60
        if g.min_stroke_s is not None and t < g.min_stroke_s:
            return f"작동시간 {fmt(g.min_stroke_s)}초 미만"
        window = req.stroke_time_window
        if window and not (window[0] <= t <= window[1]):
            return "작동시간 구간 밖"
        return None


__all__ = ["Combination", "DirectDrive", "GearedDrive", "MODULATING_TORQUE_FACTOR"]
