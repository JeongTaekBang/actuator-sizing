"""평가 결과 — 조합 하나를 규칙(rules.py)으로 평가한 것 (SST SelectedMatchedProduct)과 그 성능 값 (SST Cb*).

- `Check`: 판정 하나 — RQM Warning 이름(`CheckName`) · 판정 · 말. 규칙의 근거는 rules.py docstring에 둔다(화면 · 결과물에 내지 않는다).
- `TraceLine`: 계산 근거 한 줄 — 무엇을 · 식 · 결과.
- `Performance`: 조합의 성능 값 — 타입 있는 필드. `as_sst()`가 SST 이름(CbRatedTorque …)으로 낸다. 계산하지 않았거나
  미확인인 값(None)은 빼고 낸다(SST 데이터시트의 빈 칸과 같다).
- `FlangeOption`: 조합이 낼 수 있는 출력 플랜지 하나와 그 규격 비교 — Flange rating이 낸다(구성의 Flange 드롭다운이 읽는다).
- `Evaluation`: 평가가 끝난 결과 — 바뀌지 않는다. 순위(ranking.py)는 순위를 붙인 새 결과를 낸다.
  `label`은 조합을 가리키는 키(고른 대안을 저장하고 찾는다), `name`은 플랜지를 붙여 보이는 이름이다(사용자 결정 2026-12-15).
"""

from __future__ import annotations

from dataclasses import dataclass, field
from functools import cached_property
from typing import Any, ClassVar

from sizing.domain.catalog import ActuatorModel, Base, Gearbox, Speed
from sizing.domain.combination import Combination
from sizing.domain.status import Status, worst


class CheckName:
    """AX2009 RQM Warnings 이름 (docs/rqm.md: Limited turns · Low torque · Rim pull …)과 SST 경고 이름(Gearbox RPM,
    docs/sst.md) — 판정 이름은 이것만 쓴다 (글자 그대로 화면 · 데이터시트에 나간다).
    Thrust compensation base는 RQM · SST에 없는 이름이다 — NOAH MA · MS의 완충 베이스(TCB) 옵션 이름 그대로다.
    Flange rating도 RQM · SST에 없다 — 플랜지의 규격 한도(ISO 5210 · ISO 5211)를 조합의 출력과 비교하는 판정이다(ISG p.66–67)."""

    LOW_TORQUE = "Low torque"
    LOW_THRUST = "Low thrust"
    RESULTANT_THRUST = "Resultant thrust"
    STROKE_TIME = "Stroke time"
    COUPLING_DIMENSION = "Coupling dimension"
    ADAPTION = "Adaption"
    FLANGE_RATING = "Flange rating"
    GEARBOX = "Gearbox"
    GEARBOX_RPM = "Gearbox RPM"
    LIMITED_TURNS = "Limited turns"
    RIM_PULL = "Rim pull"
    COUPLING_TYPE = "Coupling type"
    POWER_SUPPLY = "Power supply"
    ENCLOSURE = "Enclosure"
    STARTS = "Starts"
    MAST = "MAST"
    TCB = "Thrust compensation base"


# 판정 이름을 보이는 차례로 한 번 — 화면의 Warnings 보기(줄 × 경고 이름 표, RQM Warnings 탭의 꼴 — docs/rqm.md)가 이 차례로 열을 세운다.
# CheckName의 이름이 모두 한 번씩 든다(시험이 지킨다 — 새 규칙의 이름이 표에서 빠지지 않게).
WARNING_NAMES: tuple[str, ...] = (
    CheckName.LOW_TORQUE, CheckName.LOW_THRUST, CheckName.RESULTANT_THRUST, CheckName.STROKE_TIME, CheckName.LIMITED_TURNS,
    CheckName.COUPLING_TYPE, CheckName.COUPLING_DIMENSION, CheckName.ADAPTION, CheckName.FLANGE_RATING, CheckName.GEARBOX, CheckName.GEARBOX_RPM,
    CheckName.POWER_SUPPLY, CheckName.ENCLOSURE, CheckName.STARTS, CheckName.MAST, CheckName.RIM_PULL, CheckName.TCB)


@dataclass(frozen=True)
class Check:
    """점검 하나의 결과. name은 RQM Warnings 이름을 쓴다(Low torque, Stroke time …)."""

    name: str
    status: Status
    message: str


@dataclass(frozen=True)
class TraceLine:
    """계산 근거 한 줄: 무엇을 · 식 · 결과."""

    label: str
    expr: str
    result: str


@dataclass(frozen=True)
class FlangeOption:
    """조합이 낼 수 있는 출력 플랜지 하나. fit = 규격 한도와 비교한 결과: 0 정격이 한도 안 · 1 정격이 넘는다(요구는 안) ·
    2 요구가 넘는다 · None 한도를 모른다(그 규격에 그 이름의 행이 없다 · 한도가 빈 칸이다) — 고르면 Flange rating이 ⚠다.
    reason = 비교한 글(비교할 값이 없었으면 빈 글). default = 구성에서 고르지 않았을 때의 플랜지."""

    name: str
    fit: int | None
    reason: str
    default: bool = False

    WORDS: ClassVar[dict[int | None, str]] = {0: "규격 이내", 1: "정격이 한도 초과", 2: "요구가 한도 초과", None: "규격 한도 미확인"}

    @property
    def word(self) -> str:
        return self.WORDS[self.fit]


@dataclass(frozen=True)
class Performance:
    """조합의 성능 값 (SST Cb* · 결과 칸). None = 계산하지 않았거나 미확인."""

    rated_torque: float | None = None             # 밸브 쪽 정격 토크
    rated_modulating_torque: float | None = None  # 모듈레이팅 정격
    rated_thrust: float | None = None             # 추력 한도 (직결 thrust 베이스 · 베벨기어)
    output_rpm: float | None = None               # 밸브 쪽 회전수
    weight: float | None = None                   # 조합 무게 (하나라도 미확인이면 미확인)
    rank_price: float | None = None               # 순위 가격
    actuator_rpm: float | None = None
    actuator_weight: float | None = None
    stroke_time: float | None = None              # 작동시간 (s)
    linear_speed: float | None = None             # 스템이 움직이는 속도 (mm/s) = Stroke length ÷ 작동시간
    seating_pct: float | None = None              # % of Seating = 정격 ÷ 밸브 토크 × 100
    torque_setting: float | None = None           # 토크 스위치 설정 — 요구 토크를 내는 액추에이터 토크 (SST에 없는 값)
    torque_setting_pct: float | None = None       # 그 토크 ÷ 모터 최대 토크 × 100
    torque_setting_max: float | None = None       # 설정 상한 — 밸브 쪽 정격을 내는 액추에이터 토크
    torque_setting_max_pct: float | None = None
    modulating_pct: float | None = None
    thrust_pct: float | None = None
    resultant_thrust: float | None = None         # 토크 스위치를 정격까지 쓸 때의 추력 (kN)
    gearbox_name: str | None = None
    gearbox_ratio: float | None = None
    gearbox_ma: float | None = None
    gearbox_rated_torque: float | None = None
    gearbox_rated_thrust: float | None = None
    gearbox_weight: float | None = None
    coupling_type: str | None = None              # 기어 조합의 밸브 쪽 커플링 (thrust · non-thrust)
    coupling_max_dimension: float | None = None
    flange: str | None = None                     # 밸브 쪽 출력 플랜지
    power_supply_name: str | None = None          # SST PowerSupplyName (380-3-60)

    SST: ClassVar[dict[str, str]] = {
        "rated_torque": "CbRatedTorque", "rated_modulating_torque": "CbRatedModulatingTorque",
        "rated_thrust": "CbRatedThrust", "output_rpm": "CbOutputRPM", "weight": "CbWeight", "rank_price": "CbRankPrice",
        "actuator_rpm": "ActuatorSpeedRPM", "actuator_weight": "ActuatorWeight", "stroke_time": "StrokeTimeResult",
        "linear_speed": "ActuatorLinearSpeed",
        "seating_pct": "RatedTorqueSafetyFactorResult", "modulating_pct": "ModulatingTorqueSafetyFactorResult",
        "torque_setting": "TorqueSwitchSetting", "torque_setting_pct": "TorqueSwitchSettingPercent",
        "torque_setting_max": "TorqueSwitchSettingMax", "torque_setting_max_pct": "TorqueSwitchSettingMaxPercent",
        "thrust_pct": "RatedThrustSafetyFactorResult", "resultant_thrust": "ResultantThrustResult",
        "gearbox_name": "GearboxName", "gearbox_ratio": "GearboxRatio", "gearbox_ma": "GearboxMechanicalAdvantage",
        "gearbox_rated_torque": "GearboxRatedTorque", "gearbox_rated_thrust": "GearboxRatedThrust",
        "gearbox_weight": "GearboxWeight", "coupling_type": "CouplingType", "coupling_max_dimension": "CouplingMaxDimension",
        "flange": "Flange", "power_supply_name": "PowerSupplyName",
    }

    def as_sst(self) -> dict[str, Any]:
        """SST 이름 → 값. None(빈 칸)은 뺀다."""
        return {sst: v for name, sst in self.SST.items() if (v := getattr(self, name)) is not None}


@dataclass(frozen=True)
class Evaluation:
    """조합 하나를 평가한 결과 (SST SelectedMatchedProduct) — 판정 · 계산 근거 · 성능 값 · 순위. 바뀌지 않는다."""

    combo: Combination
    checks: tuple[Check, ...] = ()
    trace: tuple[TraceLine, ...] = ()
    performance: Performance = field(default_factory=Performance)
    rank: str = ""
    flange_options: tuple[FlangeOption, ...] = ()   # 낼 수 있는 출력 플랜지가 둘 이상일 때 — 플랜지마다 규격 비교
    flange_fixed: bool = False                      # 출력 플랜지가 줄의 Flange로 정해졌다 — 구성에서 바꾸지 못한다

    @property
    def model(self) -> ActuatorModel:
        return self.combo.model

    @property
    def speed(self) -> Speed:
        return self.combo.speed

    @property
    def base(self) -> Base:
        return self.combo.base

    @property
    def gearbox(self) -> Gearbox | None:
        return self.combo.gearbox

    @property
    def label(self) -> str:
        """조합을 가리키는 키 — 고른 대안을 저장하고 찾는다. 플랜지를 고르거나 줄 값이 바뀌어도 그대로다."""
        return self.combo.label

    @property
    def output_flange(self) -> str | None:
        """밸브 쪽 출력 플랜지 하나 — 정해졌을 때만(조합이 내는 플랜지 가운데 하나)."""
        flange = self.performance.flange
        return flange if flange in (self.combo.offered_flanges or ()) else None

    @property
    def name(self) -> str:
        """보이는 이름 (화면 · 데이터시트 · 견적서) — 조합 이름에 플랜지를 붙인다."""
        return self.combo.name(self.output_flange)

    @property
    def flange_choices(self) -> tuple[FlangeOption, ...]:
        """구성(Product options)에서 고를 수 있는 출력 플랜지 — 낼 수 있는 것이 둘 이상이고 줄의 Flange로 정해지지 않았을 때."""
        return () if self.flange_fixed else self.flange_options

    @property
    def rank_price(self) -> float | None:
        return self.performance.rank_price

    @cached_property
    def status(self) -> Status:
        return worst([c.status for c in self.checks])

    @cached_property
    def values(self) -> dict[str, Any]:
        """SST 이름의 성능 값 (화면 · 데이터시트 · 순위 가격이 읽는다)."""
        return self.performance.as_sst()

    @property
    def warnings(self) -> list[Check]:
        return [c for c in self.checks if c.status is not Status.OK]


@dataclass
class LineResult:
    line_id: str
    matches: list[Evaluation]
    rejected: list[Evaluation]
    input_issues: list[str]
    screened: dict[str, int] = field(default_factory=dict)

    @property
    def best(self) -> Evaluation | None:
        return self.matches[0] if self.matches else None
