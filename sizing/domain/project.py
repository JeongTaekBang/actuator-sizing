"""① 입력 객체 — 프로젝트, 밸브 태그, 요구, 사이징 상수.

입력 워크북의 칸 글자를 값으로 바꾸는 해석기(parse)도 여기 둔다. 해석기는 글자만 다루고 파일은 모른다.
해석하지 못한 값은 추정해서 채우지 않고 None으로 두며, 저장소가 `[오류] 줄 n`으로 알린다.
"""
from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from enum import Enum
from typing import Optional

from .quantity import Thrust, Torque


class Motion(Enum):
    PART_TURN = "part-turn"
    MULTI_TURN = "multi-turn"


# 밸브 종류 → 출력 형태. 볼트 액추에이터.md 선정 포인트 (전동 가이드 p.8–11):
# 나사 스템 밸브(gate·globe)는 multi-turn, ball·butterfly·plug는 part-turn.
_MOTION_WORDS = [
    ("BUTTERFLY", Motion.PART_TURN), ("BALL", Motion.PART_TURN), ("PLUG", Motion.PART_TURN),
    ("DAMPER", Motion.PART_TURN), ("BFV", Motion.PART_TURN),
    ("GATE", Motion.MULTI_TURN), ("GLOBE", Motion.MULTI_TURN), ("SLUICE", Motion.MULTI_TURN),
    ("PENSTOCK", Motion.MULTI_TURN),
]


def motion_for(valve_type: str | None) -> Motion | None:
    if not valve_type:
        return None
    t = " ".join(str(valve_type).upper().split())
    for word, m in _MOTION_WORDS:
        if word in t:
            return m
    return None


@dataclass(frozen=True)
class OpTimeReq:
    """요구 작동시간. 표기 세 가지: '< 15'(상한), '30'(목표 ± 허용범위), '20~40'(범위)."""
    kind: str                    # "none" | "max" | "target" | "range"
    lo: float | None = None
    hi: float | None = None
    raw: str = ""

    @classmethod
    def parse(cls, text) -> "OpTimeReq":
        if text is None or str(text).strip() == "":
            return cls("none")
        s = str(text).strip().replace("초", "").replace("sec", "").replace("s", "").strip()
        m = re.fullmatch(r"(<=?|≤|max\.?|MAX\.?)\s*([\d.]+)", s, flags=re.I)
        if m:
            return cls("max", None, float(m.group(2)), str(text))
        m = re.fullmatch(r"([\d.]+)\s*(?:~|-|–|to)\s*([\d.]+)", s)
        if m:
            return cls("range", float(m.group(1)), float(m.group(2)), str(text))
        m = re.fullmatch(r"[\d.]+", s)
        if m:
            v = float(s)
            return cls("target", v, v, str(text))
        raise ValueError(f"작동시간 표기를 해석할 수 없다: {text!r}")

    def window(self, tol: float) -> tuple[float | None, float | None]:
        """허용 구간(초). target은 ± tol."""
        if self.kind == "max":
            return (None, self.hi)
        if self.kind == "range":
            return (self.lo, self.hi)
        if self.kind == "target":
            return (self.lo * (1 - tol), self.hi * (1 + tol))
        return (None, None)


@dataclass(frozen=True)
class PowerSupply:
    voltage: int
    phase: str            # "1" | "3" | "DC"
    hz: int | None = None

    @classmethod
    def parse(cls, text) -> Optional["PowerSupply"]:
        if text is None or str(text).strip() == "":
            return None
        s = str(text).upper().replace(" ", "")
        mv = re.search(r"(\d{2,3})V", s) or re.search(r"(?:AC|DC)(\d{2,3})", s)
        if not mv:
            raise ValueError(f"전압을 찾을 수 없다: {text!r}")
        v = int(mv.group(1))
        if "DC" in s and "AC" not in s:
            phase = "DC"
        elif re.search(r"3(상|PH|P\b|Φ)", s) or "삼상" in s:
            phase = "3"
        elif re.search(r"1(상|PH|P\b|Φ)", s) or "단상" in s:
            phase = "1"
        else:
            raise ValueError(f"상(1상/3상/DC)을 찾을 수 없다: {text!r}")
        mh = re.search(r"(50|60)HZ", s)
        return cls(v, phase, int(mh.group(1)) if mh else None)

    def __str__(self) -> str:
        if self.phase == "DC":
            return f"{self.voltage}VDC"
        return f"{self.voltage}V {self.phase}상" + (f" {self.hz}Hz" if self.hz else "")


@dataclass(frozen=True)
class ExReq:
    """방폭 요구. 가스 구역(Zone 1·2)과 분진 구역(Zone 21·22)을 가른다 (볼트 방폭 인증.md, Noah SA.md)."""
    area: str | None = None      # None(비방폭) | "gas" | "dust"
    group: str | None = None     # IIA | IIB | IIC
    tclass: int | None = None    # 1..6 (클수록 표면온도가 낮다)
    raw: str = ""

    @classmethod
    def parse(cls, text) -> "ExReq":
        if text is None or str(text).strip() in ("", "-", "비방폭", "NON-EX", "N/A", "없음"):
            return cls()
        s = str(text).upper()
        if any(k in s for k in ("ZONE 20", "ZONE 21", "ZONE 22", "ZONE20", "ZONE21", "ZONE22", "EX T", "IIIC", "IIIB", " DB", " DC")):
            area = "dust"
        else:
            area = "gas"
        g = re.search(r"II([ABC])", s)
        t = re.search(r"T([1-6])", s)
        return cls(area, f"II{g.group(1)}" if g else None, int(t.group(1)) if t else None, str(text))

    @property
    def required(self) -> bool:
        return self.area is not None


@dataclass(frozen=True)
class Stem:
    drive: str | None = None     # SQUARE | KEY | STAR | THREAD
    size_mm: float | None = None
    threads: str | None = None   # 예: "TR / LH"
    pitch_mm: float | None = None
    starts: int | None = None
    rising: bool | None = None   # Rising/Rotating: Y=rising


@dataclass(frozen=True)
class Valve:
    kind: str
    motion: Motion
    size: str = ""
    pressure_class: str = ""
    flange: str | None = None    # ISO 5211 / 5210 코드 (예: F10)
    stem: Stem = field(default_factory=Stem)
    lift_mm: float | None = None
    turns_given: float | None = None
    angle_deg: float = 90.0

    @property
    def turns(self) -> float | None:
        """multi-turn 회전수 = lift ÷ (pitch × start). 리드 = pitch × start (전동 가이드 p.70–71, 양식-2 X열)."""
        if self.turns_given is not None:
            return self.turns_given
        s = self.stem
        if self.lift_mm is None or not s.pitch_mm:
            return None
        return self.lift_mm / (s.pitch_mm * (s.starts or 1))


CONTROL_WORDS = {
    "PCU": "PCU+PIU", "MODULAT": "PCU+PIU", "CPT": "CPT+PIU", "4-20": "CPT+PIU", "PIU": "PIU",
    "ALS": "ALS", "ATS": "ATS", "LCU": "LCU", "INTEGRAL": "INTEGRAL",
    "MODBUS": "Modbus, Profibus", "PROFIBUS": "Modbus, Profibus",
    "HART": "HART, Foundation Fieldbus", "FOUNDATION": "HART, Foundation Fieldbus", "FF": "HART, Foundation Fieldbus",
}


def parse_control(text) -> frozenset[str]:
    """제어 요구 글자 → ICO 옵션 코드 집합."""
    if text is None:
        return frozenset()
    s = str(text).upper()
    return frozenset(code for word, code in CONTROL_WORDS.items() if word in s)


def parse_mode(text) -> str:
    s = (str(text or "")).upper().replace(" ", "")
    if "MODUL" in s or "PCU" in s or "비례" in s:
        return "MODULATING"
    if "INCH" in s:
        return "INCHING"
    if s in ("", "ON-OFF", "ON/OFF", "ONOFF", "ON–OFF"):
        return "ON-OFF"
    raise ValueError(f"MODE를 해석할 수 없다: {text!r}")


def parse_fail_action(text) -> str:
    """정전 시 동작 요구: NONE(요구 없음) | LAST(제자리) | CLOSE | OPEN."""
    s = (str(text or "")).upper().replace(" ", "")
    if s in ("", "-", "NONE", "없음"):
        return "NONE"
    if "LAST" in s or "STAYPUT" in s or "제자리" in s:
        return "LAST"
    if s in ("F/C", "FC", "FAILCLOSE", "FAIL-CLOSE", "CLOSE") or "CLOSE" in s:
        return "CLOSE"
    if s in ("F/O", "FO", "FAILOPEN", "FAIL-OPEN", "OPEN") or "OPEN" in s:
        return "OPEN"
    raise ValueError(f"Fail action을 해석할 수 없다: {text!r}")


@dataclass(frozen=True)
class Requirement:
    torque: Torque | None
    thrust: Thrust | None = None
    op_time: OpTimeReq = field(default_factory=lambda: OpTimeReq("none"))
    mode: str = "ON-OFF"                     # ON-OFF | INCHING | MODULATING
    power: PowerSupply | None = None
    ip: str | None = None                    # 예: IP67, IP68
    ex: ExReq = field(default_factory=ExReq)
    ambient_min_c: float | None = None
    ambient_max_c: float | None = None
    controls: frozenset[str] = frozenset()   # ICO 옵션 코드
    fail_action: str = "NONE"
    mast: Torque | None = None


@dataclass(frozen=True)
class Decision:
    """사용자가 결과를 보고 정한 것 (입력 시트 오른쪽 끝 결정 열)."""
    selected: str | None = None
    final_unit_price: float | None = None


@dataclass(frozen=True)
class ValveTag:
    line: int                 # 입력 시트의 행 번호 (오류·결과를 되짚는 열쇠)
    sheet: str
    tag: str
    qty: int
    valve: Valve
    req: Requirement
    decision: Decision = field(default_factory=Decision)
    remark: str = ""

    @property
    def motion(self) -> Motion:
        return self.valve.motion


@dataclass(frozen=True)
class SizingPolicy:
    """사이징 상수. 기본은 '미지정'(SF를 더하지 않는다) — 전동 가이드 p.55: SF는 지정될 때만 더한다.

    NOAH MOV 관행(multi-turn): SF 1.5, 토크 마진 10%(÷0.9), 출력 설정 토크 5% 단위 올림.
    근거: 견적서 양식-2(NOAH 25-2633) 72개 태그 재계산(2026-11-24). 확인필요로 시작한다.
    """
    name: str = "미지정"
    sf: float | None = None
    torque_margin: float = 0.0
    setting_step: float | None = None
    op_time_tol: float = 0.20     # target 표기일 때 ± (전동 가이드 p.60: 보통 ±10–20%)
    op_time_margin: float = 0.0   # '< N' 상한 표기일 때 N × (1 − margin) 이하로 고른다
    min_design_kgm: float | None = None   # 설계 토크(요구 × SF)의 최솟값
    shortfall_tol: float = 0.0    # 출력이 기준보다 이만큼(비율) 모자라도 확인필요로 받는다. 기본 0 = 엄격
    confidence: str = "확인"

    def op_time_window(self, req: "OpTimeReq") -> tuple[float | None, float | None]:
        lo, hi = req.window(self.op_time_tol)
        if req.kind == "max" and hi is not None:
            hi = hi * (1.0 - self.op_time_margin)
        return lo, hi

    @property
    def sf_value(self) -> float:
        return self.sf if self.sf else 1.0

    def design(self, raw: Torque) -> Torque:
        """요구 × SF (최솟값이 있으면 그 이상)."""
        d = raw * self.sf_value
        if self.min_design_kgm and d.kgm < self.min_design_kgm:
            return Torque.from_kgm(self.min_design_kgm)
        return d

    def required_capacity(self, raw: Torque) -> Torque:
        """선정 조건의 기준: 요구 × SF ÷ (1 − 마진)."""
        return self.design(raw) / (1.0 - self.torque_margin)

    def setting_ratio(self, raw: Torque, capacity: Torque) -> float | None:
        """출력 설정 토크 비율 = 올림(요구 × SF ÷ 최대 토크, step)."""
        if not self.setting_step:
            return None
        r = self.design(raw).nm / capacity.nm
        return math.ceil(r / self.setting_step - 1e-9) * self.setting_step


POLICY_UNSPECIFIED = SizingPolicy()
# NOAH MOV 관행: 양식-2(NOAH 25-2633) 72개 태그를 Rev G로 재계산해 얻었다(2026-11-24).
# - 72개 모두 최대 토크 ≥ 토크 × 1.5 ÷ 0.9
# - 출력 설정 %는 올림(토크 × 1.5 ÷ 최대 토크, 5%)과 71/72 일치 (예외: MA02 1.5 kW 19 rpm 65.06% → 65%)
# - rpm은 작동시간 ≤ 상한 × 0.9 인 것 가운데 가장 느린 것. 작동시간 ÷ 상한: NOAH 선택 최대 87.9%(행 57–62),
#   같은 모델·kW에서 토크가 맞는 더 느린 rpm(버린 쪽) 최소 92.6% (2026-11-30 재계산)
# - 토크 × 1.5가 2 kg·m보다 작은 14줄은 모두 2 kg·m로 덮어썼다(나머지 58줄은 수식 그대로, 최솟값 3)
POLICY_NOAH_MOV = SizingPolicy(name="NOAH MOV 관행", sf=1.5, torque_margin=0.10, setting_step=0.05,
                               op_time_margin=0.10, min_design_kgm=2.0, confidence="확인필요")
PRESETS = {p.name: p for p in (POLICY_UNSPECIFIED, POLICY_NOAH_MOV)}


PART_TURN_FAMILIES_DEFAULT = frozenset({"NA", "SA"})


@dataclass(frozen=True)
class Project:
    customer: str = ""
    attn: str = ""
    subject: str = ""
    quote_ref: str = ""
    date: str = ""
    hz: int = 60
    policy_multi: SizingPolicy = POLICY_UNSPECIFIED
    policy_part: SizingPolicy = POLICY_UNSPECIFIED
    tags: tuple[ValveTag, ...] = ()
    # Part-turn 밸브의 후보 계열 (AX 'Actuator selection'). 일반 설정에서 고른다. 기본 NA·SA 직결
    pt_families: frozenset[str] = PART_TURN_FAMILIES_DEFAULT

    def policy_for(self, motion: Motion) -> SizingPolicy:
        return self.policy_multi if motion is Motion.MULTI_TURN else self.policy_part
