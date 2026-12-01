"""② 모델 객체 — NOAH 액추에이터.

볼트의 클래스 트리를 따른다: 액추에이터 → 전동 액추에이터 → 부분회전(NA·SA·SR) / 다회전(MA·MS).
이 범위의 제품은 모두 전동이라 '전동' 층은 따로 두지 않았다. 하위 클래스에는 볼트 제품 노트의
"상위와 다른 점"과 "선정 포인트·제약" 가운데 **판단이 달라지는 것만** 넣는다. 차이가 값뿐이면
표(data/catalog)의 행으로 처리한다. 그래서 MA와 MS는 클래스를 따로 두지 않는다.

값이 None이면 미확인(빈 칸), NA(해당 없음)이면 그 모델에 없는 것이다. 둘을 0이나 추정값으로 바꾸지 않는다.
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Mapping

from .project import Motion, PowerSupply
from .quantity import Thrust, Torque


class _NotApplicable:
    """표의 'N/A' — 해당 없음(그 모델에 없다). 미확인(None)과 다르다."""
    _inst = None

    def __new__(cls):
        if cls._inst is None:
            cls._inst = super().__new__(cls)
        return cls._inst

    def __bool__(self) -> bool:
        return False

    def __repr__(self) -> str:
        return "N/A"


NA = _NotApplicable()


def known(v) -> bool:
    return v is not None and v is not NA


@dataclass(frozen=True)
class MissingField:
    """판정에 필요했지만 모델 테이블에서 빈 칸이었던 곳."""
    table: str
    key: str
    column: str
    provider: str = ""

    def __str__(self) -> str:
        who = f"{self.provider} 확인 필요: " if self.provider else ""
        return f"{who}{self.key} {self.column} ({self.table}.csv)"


@dataclass(frozen=True)
class Capacity:
    """판정에 쓰는 출력 토크와 그 근거 (modulating이면 줄어든다). 기어 조합이면 밸브 쪽 출력이다."""
    torque: Torque | None
    factor: float = 1.0
    note: str = ""
    confidence: str = "확인"
    missing: tuple["MissingField", ...] = ()     # torque가 None인 까닭 (모델 표 빈 칸)
    binding: str = ""                            # 기어 조합: 밸브 쪽 출력을 묶는 한도 (액추에이터·기어 최대 입력·최대 출력)


@dataclass(frozen=True)
class EnclosureSpec:
    group: str
    ip_std: str | None
    ip_options: tuple[str, ...]
    ex_std: str | None
    ex_option: str | None
    ex_option_code: str | None
    ambient_min_c: float | None
    ambient_max_c: float | None
    low_temp_options: tuple[float, ...]
    modulating_torque_factor: float | None
    source: str
    conflicted: frozenset[str] = frozenset()


@dataclass(frozen=True)
class PowerOption:
    voltage: int
    phase: str              # "1" | "3" | "DC"
    available: str | None   # Y | OPT | N | None(미확인)
    rated_current_a: float | None
    source: str


@dataclass(frozen=True)
class Actuator(ABC):
    table: str
    key: str                       # 표의 행 키 (빈 칸 보고에 쓴다)
    code: str                      # ICO 가격 키
    family: str
    weight_kg: float | None
    enclosure: EnclosureSpec | None
    powers: tuple[PowerOption, ...]
    options: Mapping[str, str]     # ICO 옵션 코드 → Y | N | FREE | INCL (비면 미확인)
    sources: Mapping[str, str]
    conflicted: frozenset[str] = frozenset()   # conflicts.csv에 걸린 열
    note: str = ""
    providers: Mapping[str, str] = field(default_factory=dict, compare=False, repr=False)

    motion: Motion = Motion.PART_TURN  # 하위 클래스에서 덮어쓴다

    @property
    @abstractmethod
    def label(self) -> str: ...

    @abstractmethod
    def capacity(self, mode: str) -> Capacity: ...

    @property
    def price_key(self) -> str:
        """가격표(ICO·보충표)의 열쇠. part-turn은 모델 코드다."""
        return self.code

    def missing(self, column: str) -> MissingField:
        return MissingField(self.table, self.key, column, self.providers.get(column, ""))

    def power_option(self, supply: PowerSupply) -> PowerOption | None:
        for p in self.powers:
            if p.voltage == supply.voltage and p.phase == supply.phase:
                return p
        return None

    def option_status(self, code: str) -> str | None:
        return self.options.get(code)

    def implied_options(self) -> tuple[str, ...]:
        """이 행(모델·타입)을 고르면 자동으로 따라오는 ICO 옵션."""
        return ()

    def features(self) -> frozenset[str]:
        """이 행이 기본으로 가진 기능 (필요 없는 기능이 붙은 모델은 순위에서 뒤로)."""
        return frozenset()


@dataclass(frozen=True)
class PartTurnActuator(Actuator):
    variant: str = ""                         # SA의 타입 (ON-OFF·PCU·SCP·EXP)
    torque_nm: float | None = None
    op_time_50hz_s: float | None = None
    op_time_60hz_s: float | None = None
    s4_pct: float | None = None
    flanges: tuple[str, ...] = ()             # 빈 tuple = 미확인
    stem_key_max_mm: float | None = None
    stem_square_max_mm: float | None = None
    square_inserts_mm: tuple[float, ...] = ()
    motion: Motion = Motion.PART_TURN

    @property
    def label(self) -> str:
        return f"{self.code} {self.variant}".strip()

    def op_time_s(self, hz: int) -> float | None:
        v = self.op_time_60hz_s if hz == 60 else self.op_time_50hz_s
        return v if known(v) else None

    def capacity(self, mode: str) -> Capacity:
        t = Torque(self.torque_nm) if known(self.torque_nm) else None
        return Capacity(t)


@dataclass(frozen=True)
class NAActuator(PartTurnActuator):
    """Noah NA — modulating은 최대 토크의 50% 부하 기준이다(볼트 Noah NA.md 속성 'Duty', 사양 검토.md).
    NOAH가 확인 중이라 확인필요로 둔다."""

    def capacity(self, mode: str) -> Capacity:
        base = super().capacity(mode)
        if mode == "MODULATING" and base.torque is not None:
            f = (self.enclosure.modulating_torque_factor if self.enclosure else None) or 0.5
            return Capacity(base.torque * f, f, f"modulating은 최대 토크의 {f:.0%} 기준 (볼트 Noah NA.md Duty)",
                            "확인필요")
        return base

    def implied_options(self) -> tuple[str, ...]:
        return ()


@dataclass(frozen=True)
class SAActuator(PartTurnActuator):
    """Noah SA — 방폭은 X 모델, PCU·SCP는 L 모델의 타입으로 고른다(옵션이 아니라 행이 다르다).
    볼트 Noah SA.md: SA003은 방폭형이 없다, 24V는 AC·DC 겸용, 1상만."""

    _FEATURES = {"PCU": "modulating", "SCP": "failsafe", "EXP": "ex"}
    _IMPLIED = {"PCU": ("PCU+PIU",), "SCP": ("SCP",)}

    def features(self) -> frozenset[str]:
        f = self._FEATURES.get(self.variant)
        return frozenset({f}) if f else frozenset()

    def implied_options(self) -> tuple[str, ...]:
        return self._IMPLIED.get(self.variant, ())

    def capacity(self, mode: str) -> Capacity:
        return super().capacity(mode)


@dataclass(frozen=True)
class MABase:
    """MA 베이스 (ISO 5210 플랜지마다 한 행)."""
    flange: str
    stem_key_max_mm: float | None      # Non-thrust 베이스
    stem_screw_max_mm: float | None    # Thrust 베이스
    base_max_torque_nm: float | None   # 카탈로그 값 (Rev G와 충돌 → 판정에 쓰지 않는다)
    max_thrust_kn: float | None
    source: str


@dataclass(frozen=True)
class MultiTurnActuator(Actuator):
    """다회전 (MA·MS). 토크가 모델 × kW × 상 × Hz × rpm마다 다르다 — 이 객체 하나가 그 한 행이다."""
    model: str = ""
    motor_kw: float | None = None
    phase: str = "3"
    hz: int = 60
    rpm: float | None = None
    max_torque_nm: float | None = None
    rated_torque_nm: float | None = None
    bases: tuple[MABase, ...] = ()
    motion: Motion = Motion.MULTI_TURN

    @property
    def label(self) -> str:
        return f"{self.model} {self.motor_kw:g}kW {self.rpm:g}rpm"

    @property
    def price_key(self) -> str:
        """MA·MS 단가는 모델 × 모터 kW로 받는다(data/pricing/ico_supplement.csv, 2026-11-30 사용자 결정).
        ICO에는 MA03 모델 한 행(0원, Temporary)만 있다."""
        return f"{self.model} {self.motor_kw:g}kW"

    def capacity(self, mode: str) -> Capacity:
        if not known(self.max_torque_nm):
            return Capacity(None)
        t = Torque(self.max_torque_nm)
        if mode == "MODULATING":
            f = (self.enclosure.modulating_torque_factor if self.enclosure else None) or 0.5
            return Capacity(t * f, f, f"비례제어는 토크 값의 {f:.0%}를 기준으로 선정 (GECK-Ver.A p.6 주석)")
        return Capacity(t)

    def base_for(self, valve_flange: str | None) -> MABase | None:
        """밸브 플랜지가 있으면 그 베이스, 없으면 토크로 고른다(MA04: 1750 N·m 넘으면 F30).
        base_max_torque는 Rev G와 충돌하는 값이라 MA04처럼 베이스가 둘일 때만 고르는 데 참고한다."""
        if not self.bases:
            return None
        if valve_flange:
            for b in self.bases:
                if b.flange == valve_flange:
                    return b
            return None
        if len(self.bases) == 1:
            return self.bases[0]
        for b in sorted(self.bases, key=lambda b: b.base_max_torque_nm or 0):
            if known(b.base_max_torque_nm) and known(self.max_torque_nm) and self.max_torque_nm <= b.base_max_torque_nm:
                return b
        return self.bases[-1]


@dataclass(frozen=True)
class Conflict:
    table: str
    keys: tuple[str, ...]
    columns: tuple[str, ...]
    value_a: str
    source_a: str
    value_b: str
    source_b: str
    decide_by: str
    status: str
    note: str


@dataclass(frozen=True)
class PriceEntry:
    price: float | None
    status: str          # BASE | PRICE | N/A | FREE | INCL


@dataclass(frozen=True)
class PriceBook:
    """ICO 스냅샷 + 보충표(ICO에 없는 MA·MS·기어박스 키, 가격은 NOAH 영업 회신으로 채운다)."""
    name: str
    currency: str
    valid_to: str
    source_sha256: str
    entries: Mapping[tuple[str, str], PriceEntry]
    supplement_sha256: str = ""

    def base(self, code: str) -> PriceEntry | None:
        return self.entries.get((code, code))

    def option(self, code: str, option: str) -> PriceEntry | None:
        return self.entries.get((code, option))

    def priced_options(self, code: str) -> frozenset[str]:
        """이 모델에서 값이 붙는 옵션(ICO status PRICE). 과거 판매의 구성을 비교할 때 쓴다."""
        return frozenset(o for (m, o), e in self.entries.items() if m == code and o != code and e.status == "PRICE")


@dataclass(frozen=True)
class Catalog:
    """모델 정보 테이블 전체 (저장소가 채운다)."""
    part_turn: tuple[PartTurnActuator, ...]
    multi_turn: tuple[MultiTurnActuator, ...]
    conflicts: tuple[Conflict, ...] = ()
    price_book: PriceBook | None = None
    providers: Mapping[tuple[str, str], str] = field(default_factory=dict)
    worm_gearboxes: tuple = ()     # gearbox.WormGearbox — part-turn 밸브의 MA + 웜기어 조합 (삼보 SBWG)

    def find(self, text: str) -> list[Actuator]:
        """결정 열의 '선택 모델' 글자로 행을 찾는다 (예: 'NA028', 'SA005L PCU', 'MA02 1.5kW 19rpm')."""
        t = " ".join(str(text).upper().split())
        hits = [a for a in self.part_turn + self.multi_turn if a.label.upper() == t]
        if not hits:
            hits = [a for a in self.part_turn if a.code.upper() == t]
        return hits
