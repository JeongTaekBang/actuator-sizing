"""조합 (SST Combination) — 액추에이터 모델 · 속도 [+ 삼보 기어박스]가 밸브 쪽에서 내는 값.

- `DirectDrive`: Multi-turn 밸브에 액추에이터 모델을 바로 단다 — 요구 커플링 형식의 베이스(thrust · non-thrust)로.
- `GearedDrive`: 액추에이터 모델 + 기어. 액추에이터는 non-thrust(key) 베이스로 기어 입력축을 돌린다(ISG p.80–81).
  기어 종류(웜 part-turn · 베벨 multi-turn)의 차이는 기어박스 하위 클래스(catalog.py)가 안다.
- 조합은 계산만 한다: 밸브 쪽 정격 · 모듈레이팅 정격 · stall 배수 · 입력 회전수 · 추력 · 스템 한도 ·
  플랜지 · 무게 · 미리 제외 · 조합에서 바로 나오는 성능 값. 판정과 계산 근거 줄은 규칙(rules.py)이 이 값으로 낸다.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass
from typing import Any, ClassVar

from sizing.domain.catalog import MATE_NO, ActuatorModel, Base, Gearbox, Speed, fmt, known, num, shown
from sizing.domain.requirement import Requirement
from sizing.domain.units import Quantity
from sizing.domain.values import at_least, at_most


@dataclass(frozen=True)
class Combination(ABC):
    """조합 하나. flange_note = 같은 크기에 모델이 둘 이상이면(MA04 F25 · F30) 키(label)에 붙이는 플랜지."""

    model: ActuatorModel
    speed: Speed
    flange_note: str

    gearbox: ClassVar[Gearbox | None] = None
    output_flange: ClassVar[str | None] = None   # 구성에서 고른 출력 플랜지 — 기어 조합만 (GearedDrive)
    kind: ClassVar[str]           # "direct" | "geared" — 규칙이 어느 조합에 쓰이는지 (rules.Step.kinds)

    @property
    @abstractmethod
    def base(self) -> Base:
        """치수 · 추력을 정하는 베이스."""

    @property
    def label(self) -> str:
        """조합을 가리키는 키 (예: MA01 0.4kW 19rpm / SBWG-35-1SM) — 고른 대안을 이 글로 저장하고 찾는다. 모델이 둘인 크기는
        플랜지를 붙여 가른다. 출력 플랜지는 넣지 않는다(구성에서 바뀐다). 보이는 이름은 `name`이다."""
        head = self.speed.label if not self.flange_note else self.speed.label.replace(" ", f"({self.flange_note}) ", 1)
        return head + (f" / {self.gearbox.name}" if self.gearbox else "")

    def name(self, output_flange: str | None = None) -> str:
        """보이는 이름 (Matching result) — 액추에이터 뒤에 그 모델의 플랜지, 기어 뒤에 그 조합의 출력 플랜지를 붙인다
        (예: MA03 F16 3.7kW 56rpm / SB-V55M F40, 사용자 결정 2026-12-15). 모르는 플랜지는 적지 않는다."""
        own = self.model.flange if known(self.model.flange) else None
        head = self.speed.label.replace(" ", f" {own} ", 1) if own else self.speed.label
        if not self.gearbox:
            return head
        return f"{head} / {self.gearbox.name}" + (f" {output_flange}" if output_flange else "")

    @abstractmethod
    def rated_torque(self, actuator_torque: float) -> float:
        """밸브 쪽 정격 (CbRatedTorque) — 액추에이터 토크(토크 테이블의 최대 토크)에서."""

    @abstractmethod
    def actuator_torque_for(self, valve_torque: float) -> float:
        """밸브 쪽에서 그 토크를 내려면 액추에이터가 내야 하는 토크 — 직결은 그대로, 기어는 ÷ MA (토크 스위치 설정)."""

    def modulating_torque(self, actuator_torque: float) -> float | None:
        """모듈레이팅 정격 — 액추에이터 토크 × 계열의 모듈레이팅 비율(예: MA 50 %). 비율이 비면 None(미확인)."""
        f = self.model.modulating_factor
        return None if f is None else actuator_torque * f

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
    def offered_flanges(self) -> tuple[str, ...] | None:
        """밸브 쪽 출력 플랜지 — None은 미확인(빈 칸), 빈 튜플은 없다(N/A)."""

    @property
    @abstractmethod
    def output_rpm(self) -> float | None:
        """밸브 쪽 회전수 (CbOutputRPM). 웜(part-turn)은 없다."""

    def weights(self) -> tuple[float | None, float | None, float | None]:
        """(액추에이터, 기어, 합계) — 하나라도 미확인이면 합계도 미확인."""
        a = num(self.model.weight_kg)
        return a, None, a

    def screen(self, req: Requirement) -> str | None:
        """평가 전에 제외할 이유 (이유별로 센다). 확실히 안 될 때만 — 값이 비면 제외하지 않고 평가에 맡긴다."""
        return None

    @abstractmethod
    def modulating_expr(self, actuator_torque: float, t: Quantity) -> tuple[str, int]:
        """모듈레이팅 정격의 계산 근거 식(토크는 t가 Batch 단위로 적는다)과 보이는 소수 자리."""

    @abstractmethod
    def thrust_support(self) -> tuple[str, str]:
        """추력을 받는 곳 — (이름, 한도가 비었을 때의 말)."""

    @property
    @abstractmethod
    def flange_owner(self) -> str:
        """밸브 쪽 출력 플랜지를 내는 것 (액추에이터 크기 · 기어 이름)."""

    @abstractmethod
    def performance_values(self, coupling_type: str) -> dict[str, Any]:
        """조합에서 바로 나오는 성능 값 (Performance 필드 이름 → 값) — 평가를 시작할 수 있을 때 넣는다."""


@dataclass(frozen=True)
class DirectDrive(Combination):
    """Multi-turn 직결 — 작동시간 = 밸브 turns ÷ rpm × 60 (ISG p.69–70), 추력 · 스템은 베이스가 받는다."""

    coupling_type: str

    kind: ClassVar[str] = "direct"

    @property
    def base(self) -> Base:
        return self.model.base(self.coupling_type)

    def rated_torque(self, actuator_torque: float) -> float:
        return actuator_torque

    def actuator_torque_for(self, valve_torque: float) -> float:
        return valve_torque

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
    def offered_flanges(self) -> tuple[str, ...] | None:
        return (self.model.flange,) if known(self.model.flange) else None

    @property
    def output_rpm(self) -> float | None:
        return self.speed.rpm

    def modulating_expr(self, actuator_torque: float, t: Quantity) -> tuple[str, int]:
        return f"{t.plain(actuator_torque)} × {fmt(self.model.modulating_torque_pct)}%", 1

    def thrust_support(self) -> tuple[str, str]:
        return "베이스", f"{self.speed.size} 베이스 최대 추력이 비었다"

    @property
    def flange_owner(self) -> str:
        return self.speed.size

    def performance_values(self, coupling_type: str) -> dict[str, Any]:
        a, _g, total = self.weights()
        return {"output_rpm": self.speed.rpm, "actuator_rpm": self.speed.rpm, "gearbox_ratio": 1.0,
                "actuator_weight": a, "weight": total, "flange": self.model.flange}


@dataclass(frozen=True)
class GearedDrive(Combination):
    """액추에이터 + 삼보 기어: 밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력) (ISG p.80–81)."""

    gearbox: Gearbox  # type: ignore[assignment]  # 기어 조합에서는 늘 있다
    output_flange: str | None = None  # type: ignore[misc]  # 구성(Product options)에서 고른 출력 플랜지 — 비면 Flange rating이 기본을 정한다

    kind: ClassVar[str] = "geared"

    @property
    def base(self) -> Base:
        return self.model.key_base

    def usable_input(self, actuator_torque: float) -> float:
        """기어에 넣을 수 있는 토크 — 기어 최대 입력이 비면 액추에이터 토크 그대로."""
        g_in = self.gearbox.input_limit
        return min(actuator_torque, g_in) if g_in is not None else actuator_torque

    def rated_torque(self, actuator_torque: float) -> float:
        return min(self.usable_input(actuator_torque) * self.gearbox.ma, self.gearbox.output_limit)

    def actuator_torque_for(self, valve_torque: float) -> float:
        return valve_torque / self.gearbox.ma

    def modulating_torque(self, actuator_torque: float) -> float | None:
        """액추에이터 모듈레이팅 정격(토크 × 계열 비율)을 기어로 올린다. 비율이 비면 None."""
        f = self.model.modulating_factor
        return None if f is None else self.rated_torque(actuator_torque * f)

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
    def offered_flanges(self) -> tuple[str, ...] | None:
        return self.gearbox.output_flanges

    @property
    def output_rpm(self) -> float | None:
        return self.gearbox.output_rpm(self.speed.rpm)

    def weights(self) -> tuple[float | None, float | None, float | None]:
        a, g = num(self.model.weight_kg), num(self.gearbox.weight_kg)
        return a, g, (a + g) if a is not None and g is not None else None

    def modulating_expr(self, actuator_torque: float, t: Quantity) -> tuple[str, int]:
        """식은 값(modulating_torque)과 같은 길을 적는다 — 액추에이터 모듈레이팅 토크가 기어 최대 입력을 넘으면 그 한도가 보인다."""
        g, f = self.gearbox, self.model.modulating_factor
        torque = f"{t.plain(actuator_torque)} × {fmt(self.model.modulating_torque_pct)}%"
        if f is not None and g.input_limit is not None and not at_most(actuator_torque * f, g.input_limit):
            torque = f"min({torque}, 기어 최대 입력 {t.plain(g.input_limit)})"
        return f"min({torque} × MA {fmt(g.ma)}, {t.plain(g.output_limit)})", 0

    def thrust_support(self) -> tuple[str, str]:
        g = self.gearbox
        return g.name, f"{g.name} 최대 추력이 비었다"

    @property
    def flange_owner(self) -> str:
        return self.gearbox.name

    def performance_values(self, coupling_type: str) -> dict[str, Any]:
        g = self.gearbox
        limit, _what, coupling = g.stem_limit(coupling_type)
        a, gw, total = self.weights()
        return {"gearbox_name": g.name, "gearbox_ratio": g.ratio_value, "gearbox_ma": g.ma,
                "gearbox_rated_torque": g.output_limit, "actuator_rpm": self.speed.rpm, "output_rpm": self.output_rpm,
                "gearbox_rated_thrust": g.thrust_capacity() if g.takes_thrust else None,
                "coupling_type": coupling, "coupling_max_dimension": num(limit),
                "actuator_weight": a, "gearbox_weight": gw, "weight": total, "flange": ", ".join(g.output_flanges or ()) or None}

    def screen(self, req: Requirement) -> str | None:
        """확실히 안 되는 조합을 평가 전에 제외한다. 토크는 모터 최대(토크 테이블 값)로 본다 — 평가와 같은 값이다.
        비교하는 잣대는 규칙과 같다(values.at_least · at_most)."""
        g, sp = self.gearbox, self.speed
        if self.model.mates(g) == MATE_NO:
            return "붙일 수 없는 조합"
        motor_t = sp.torque
        if motor_t is None or g.ma is None or g.output_limit is None:
            return None
        need = req.required_seating_torque_nm
        if need is not None and not at_least(self.rated_torque(motor_t), need):
            return "토크 부족"
        thrust, capacity = req.required_seating_thrust_kn, g.thrust_capacity()
        if g.takes_thrust and thrust is not None and capacity is not None and not at_least(capacity, thrust):
            return "추력 부족"
        turns_in = g.input_turns(req.line.turns)
        if turns_in is None or req.settings.match_torque_only or not sp.rpm > 0:   # rpm ≤ 0은 원본 점검이 오류로 막는다
            return None
        t = turns_in / sp.rpm * 60
        if g.min_stroke_s is not None and not at_least(t, g.min_stroke_s):
            return f"작동시간 {fmt(g.min_stroke_s)}초 미만"
        window = req.stroke_time_window
        if window and not (at_least(t, window[0]) and at_most(t, window[1])):
            return "작동시간 구간 밖"
        return None


__all__ = ["Combination", "DirectDrive", "GearedDrive"]
