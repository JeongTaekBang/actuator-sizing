"""구동 조합 — 다형성의 중심.

`Drive`는 밸브 쪽에서 본 출력(토크, 작동시간, 플랜지, 스템 한도, 추력)을 내놓는 인터페이스다.
- `DirectDrive`: 액추에이터를 밸브에 바로 붙인다.
- `GearedDrive`: 액추에이터 + 기어박스 (4단계. 기어박스 표가 채워지면 같은 인터페이스로 들어온다).
엔진과 점검은 Drive만 보고, 직결인지 기어 조합인지는 모른다.
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass

from .actuator import (Actuator, Capacity, MissingField, MultiTurnActuator, PartTurnActuator, known)
from .project import Motion, Valve
from .quantity import Thrust


@dataclass(frozen=True)
class OpTime:
    seconds: float | None
    formula: str
    missing: tuple[MissingField, ...] = ()
    confidence: str = "확인"


@dataclass(frozen=True)
class StemLimit:
    limit_mm: float | None      # None = 미확인
    basis: str                  # 예: "square 최대", "thrust 베이스 screw 최대"
    missing: tuple[MissingField, ...] = ()


class Drive(ABC):
    actuator: Actuator

    @property
    def motion(self) -> Motion:
        return self.actuator.motion

    @property
    @abstractmethod
    def label(self) -> str: ...

    @abstractmethod
    def capacity(self, mode: str) -> Capacity: ...

    @abstractmethod
    def operating_time(self, valve: Valve, hz: int) -> OpTime: ...

    @abstractmethod
    def output_flanges(self, valve: Valve) -> tuple[str, ...] | None:
        """None = 미확인."""

    @abstractmethod
    def stem_limit(self, valve: Valve) -> StemLimit: ...

    @abstractmethod
    def max_thrust(self, valve: Valve) -> Thrust | None: ...

    @property
    def is_direct(self) -> bool:
        return True


@dataclass(frozen=True)
class DirectDrive(Drive):
    actuator: Actuator

    @property
    def label(self) -> str:
        return self.actuator.label

    def capacity(self, mode: str) -> Capacity:
        return self.actuator.capacity(mode)

    def operating_time(self, valve: Valve, hz: int) -> OpTime:
        a = self.actuator
        if isinstance(a, PartTurnActuator):
            t = a.op_time_s(hz)
            col = f"op_time_{hz}hz_s"
            if t is None:
                return OpTime(None, f"카탈로그 90° 작동시간 ({hz} Hz)", (a.missing(col),))
            if valve.angle_deg != 90:
                # 90°가 아니면 EXT 옵션이다. EXT의 작동시간은 확인필요 (볼트 Noah NA.md 선정 포인트).
                scaled = t * valve.angle_deg / 90.0
                return OpTime(scaled, f"{t:g}초 × {valve.angle_deg:g}° ÷ 90° (EXT, 비례 가정)", confidence="확인필요")
            return OpTime(t, f"카탈로그 90° 작동시간 {t:g}초 ({hz} Hz)")
        if isinstance(a, MultiTurnActuator):
            turns = valve.turns
            if turns is None:
                return OpTime(None, "turns 없음 (lift·pitch·start 또는 turns 입력 필요)")
            if not known(a.rpm):
                return OpTime(None, "rpm 미확인", (a.missing("rpm"),))
            sec = turns / a.rpm * 60.0
            return OpTime(sec, f"{turns:.2f} turns ÷ {a.rpm:g} rpm × 60 = {sec:.1f}초")
        raise TypeError(type(a))

    def output_flanges(self, valve: Valve) -> tuple[str, ...] | None:
        a = self.actuator
        if isinstance(a, PartTurnActuator):
            return a.flanges or None
        if isinstance(a, MultiTurnActuator):
            return tuple(b.flange for b in a.bases) or None
        return None

    def stem_limit(self, valve: Valve) -> StemLimit:
        a = self.actuator
        drive = (valve.stem.drive or "").upper()
        if isinstance(a, PartTurnActuator):
            col = {"SQUARE": "stem_square_max_mm", "STAR": "stem_square_max_mm", "KEY": "stem_key_max_mm"}.get(drive)
            if col is None:
                return StemLimit(None, "스템 형태 미입력")
            v = getattr(a, col)
            basis = "square 최대" if col == "stem_square_max_mm" else "key 최대"
            if v is None:
                return StemLimit(None, basis, (a.missing(col),))
            return StemLimit(v if known(v) else None, basis if known(v) else f"{basis}: 해당 없음")
        if isinstance(a, MultiTurnActuator):
            base = a.base_for(valve.flange)
            if base is None:
                return StemLimit(None, "베이스 미확인")
            thrust_type = bool(valve.stem.rising) or (valve.stem.rising is None and valve.lift_mm)
            if thrust_type:
                v = base.stem_screw_max_mm
                return StemLimit(v if known(v) else None, f"thrust 베이스 screw 최대 ({base.flange})")
            v = base.stem_key_max_mm
            return StemLimit(v if known(v) else None, f"non-thrust 베이스 key 최대 ({base.flange})")
        raise TypeError(type(a))

    def max_thrust(self, valve: Valve) -> Thrust | None:
        a = self.actuator
        if isinstance(a, MultiTurnActuator):
            base = a.base_for(valve.flange)
            if base is not None and known(base.max_thrust_kn):
                return Thrust(base.max_thrust_kn)
        return None
