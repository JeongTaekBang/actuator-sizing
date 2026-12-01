"""구동 조합 — 다형성의 중심.

`Drive`는 밸브 쪽에서 본 출력(토크, 작동시간, 플랜지, 스템 한도, 추력)을 내놓는 인터페이스다.
- `DirectDrive`: 액추에이터를 밸브에 바로 붙인다.
- `GearedDrive`: 액추에이터 + 기어박스. 지금은 MA + 삼보 웜기어(part-turn 밸브)다.
엔진과 대부분의 점검은 Drive만 본다. 기어박스만의 점검(입력 한도 등)은 GearboxCheck가 한다.
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass

from .actuator import (Actuator, Capacity, MissingField, MultiTurnActuator, PartTurnActuator, known)
from .gearbox import WormGearbox
from .project import Motion, SizingPolicy, ValveTag, Valve
from .quantity import Thrust, Torque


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


@dataclass(frozen=True)
class GearedDrive(Drive):
    """액추에이터 + 기어박스 — part-turn 밸브에 MA + 삼보 웜기어 (볼트 기어박스.md part-turn 사이징 순서, 전동 가이드 p.86).

    - 밸브 쪽 출력 = min(액추에이터 출력(MODULATING이면 × 비율), 기어 최대 입력) × MA, 기어 최대 출력 이하.
      MA = 출력 토크 ÷ 입력 토크 (전동 가이드 p.80).
    - 90° 작동시간 = Turns to Close × 회전각/90 ÷ 액추에이터 rpm × 60 (입력 회전수 = 기어비 ÷ 4, 전동 가이드 p.80).
    - 출력 플랜지·스템 한도는 기어박스의 것이다. 액추에이터↔기어 입력 맞춤은 판정하지 않는다(삼보 p.20, NOAH 조립 범위).
    """
    actuator: MultiTurnActuator
    gearbox: WormGearbox

    @property
    def motion(self) -> Motion:
        return Motion.PART_TURN                     # 웜기어는 출력이 90° 돈다

    @property
    def label(self) -> str:
        return f"{self.actuator.label} + {self.gearbox.code}"

    @property
    def is_direct(self) -> bool:
        return False

    @property
    def parts(self) -> tuple:
        return (self.actuator, self.gearbox)

    def capacity(self, mode: str) -> Capacity:
        a, g = self.actuator, self.gearbox
        act = a.capacity(mode)
        if act.torque is None:
            return Capacity(None, missing=(a.missing("max_torque_nm"),))
        miss = tuple(g.missing(c) for c in ("mech_advantage", "max_input_nm", "max_output_nm")
                     if not known(getattr(g, c)))
        if miss:
            return Capacity(None, missing=miss)
        if act.torque.nm <= g.max_input_nm:
            inp, binding = act.torque.nm, "액추에이터"
        else:
            inp, binding = g.max_input_nm, "기어 최대 입력"
        out = inp * g.mech_advantage
        if out > g.max_output_nm:
            out, binding = g.max_output_nm, "기어 최대 출력"
        note = "; ".join(x for x in (act.note, f"밸브 쪽 출력은 {binding}이(가) 묶는다") if x)
        return Capacity(Torque(out), act.factor, note, act.confidence, binding=binding)

    def operating_time(self, valve: Valve, hz: int) -> OpTime:
        a, g = self.actuator, self.gearbox
        if not known(g.turns_to_close):
            return OpTime(None, "Turns to Close 미확인", (g.missing("turns_to_close"),))
        if not known(a.rpm):
            return OpTime(None, "rpm 미확인", (a.missing("rpm"),))
        turns = g.turns_to_close * valve.angle_deg / 90.0
        sec = turns / a.rpm * 60.0
        ang = f" × {valve.angle_deg:g}° ÷ 90°" if valve.angle_deg != 90 else ""
        return OpTime(sec, f"{g.turns_to_close:g} turns{ang} ÷ {a.rpm:g} rpm × 60 = {sec:.1f}초")

    def output_flanges(self, valve: Valve) -> tuple[str, ...] | None:
        return self.gearbox.flanges or None

    def stem_limit(self, valve: Valve) -> StemLimit:
        g = self.gearbox
        basis = f"{g.code} 출력 보어 최대" + (f" (키 {g.stem_key})" if g.stem_key else "")
        if not known(g.stem_bore_max_mm):
            return StemLimit(None, basis, (g.missing("stem_bore_max_mm"),))
        return StemLimit(g.stem_bore_max_mm, basis)

    def max_thrust(self, valve: Valve) -> Thrust | None:
        return None


@dataclass(frozen=True)
class GearNumbers:
    """기어 조합 한 개의 숫자 (점검·엔진 선별·설명이 같은 식을 쓴다). 토크는 모두 N·m 기준 Torque."""
    design: Torque           # 설계 토크 (밸브 쪽) = T × SF
    need: Torque             # 선정 기준 (밸브 쪽) = 설계 ÷ (1 − 마진)
    need_in: Torque          # 필요 입력 = 기준 ÷ MA
    act_full: Torque         # 액추에이터 카탈로그 최대 토크 (토크 스위치 100%)
    act_cap: Torque          # 액추에이터 출력 (MODULATING이면 × 비율)
    capacity: Torque         # 밸브 쪽 최대 출력 (GearedDrive.capacity)
    setting_ratio: float     # 출력 설정 % (단위가 없으면 올림 없이)
    setting_in: Torque       # 설정 토크 (액추에이터 쪽)
    setting_out: Torque      # 설정에서 밸브 쪽 출력 = 설정 토크 × MA
    op_time_s: float | None


def geared_numbers(d: GearedDrive, tag: ValveTag, pol: SizingPolicy) -> GearNumbers | None:
    """None = 계산에 필요한 표 값이 비었다 (capacity().missing에 칸이 있다)."""
    a, g = d.actuator, d.gearbox
    cap = d.capacity(tag.req.mode)
    if cap.torque is None or tag.req.torque is None or not known(a.max_torque_nm):
        return None
    act = a.capacity(tag.req.mode)
    design = pol.design(tag.req.torque)
    need = pol.required_capacity(tag.req.torque)
    full = Torque(a.max_torque_nm)
    ratio = pol.setting_ratio(tag.req.torque, full * g.mech_advantage)     # 올림(설계 ÷ MA ÷ Tmax, 단위)
    if ratio is None:
        ratio = design.nm / (full.nm * g.mech_advantage)
    setting_in = full * ratio
    op = d.operating_time(tag.valve, a.hz)
    return GearNumbers(design, need, need / g.mech_advantage, full, act.torque, cap.torque, ratio, setting_in,
                       setting_in * g.mech_advantage, op.seconds)
