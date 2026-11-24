"""순위 — 조건을 통과한 후보 가운데 무엇을 1순위로 낼지.

판정 수준이 언제나 먼저다(충족 > 확인필요 > Clarification > Deviation).
- part-turn: ICO 원가가 낮은 쪽 → 토크가 작은 쪽 → 필요 없는 기능(PCU·SCP·방폭형)이 적은 쪽.
- multi-turn: 작은 모델 → 작은 kW → 느린 rpm. MA·MS는 ICO가 없어 가격으로 고를 수 없다.
  "느린 rpm"은 작동시간 여유(SizingPolicy.op_time_margin)를 둔 허용 구간 안에서다. 이 규칙은 양식-2
  72개 태그에서 얻은 가설이고, 벤치마크(tests/benchmark)로 맞춘다.
"""
from __future__ import annotations

from dataclasses import dataclass

from .actuator import MultiTurnActuator
from .status import Status

_ORDER = {Status.OK: 0, Status.UNVERIFIED: 1, Status.CLARIFY: 2, Status.DEVIATION: 3}


@dataclass(frozen=True)
class RankingPolicy:
    rpm_rule: str = "slowest"     # slowest | fastest

    def key(self, cand, needed_features: frozenset[str]):
        a = cand.drive.actuator
        status = _ORDER.get(cand.rank_status, 9)
        extras = len(a.features() - needed_features)
        direct = 0 if cand.drive.is_direct else 1
        if isinstance(a, MultiTurnActuator):
            rpm = a.rpm or 0.0
            return (status, extras, a.model, a.motor_kw or 0.0, rpm if self.rpm_rule == "slowest" else -rpm,
                    direct, cand.drive.label)
        cost = cand.cost.total if cand.cost and cand.cost.total is not None else float("inf")
        torque = getattr(a, "torque_nm", None) or float("inf")
        return (status, cost, torque, extras, direct, cand.drive.label)
