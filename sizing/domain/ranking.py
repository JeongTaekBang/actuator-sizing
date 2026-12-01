"""순위 — 조건을 통과한 후보 가운데 무엇을 1순위로 낼지.

판정 수준이 언제나 먼저다(충족 > 확인필요 > Clarification > Deviation). 그다음 직결이 기어 조합보다 먼저다.
- part-turn 직결: ICO 원가가 낮은 쪽 → 토크가 작은 쪽 → 필요 없는 기능(PCU·SCP·방폭형)이 적은 쪽.
- part-turn 기어 조합(MA + 웜기어): 기어 최대 출력이 작은 쪽 → 작은 모델 → 작은 kW → 느린 rpm → 긴 작동시간.
  같은 크기의 기본형(M)과 -1SM은 최대 출력이 같아 액추에이터·rpm이 가른다(에스제이브이 수원 EPC로 고정하는 가설).
- multi-turn: 작은 모델 → 작은 kW → 느린 rpm. MA·MS는 ICO가 없어 가격으로 고를 수 없다.
  "느린 rpm"은 작동시간 여유(SizingPolicy.op_time_margin)를 둔 허용 구간 안에서다. 이 규칙은 양식-2
  72개 태그에서 얻은 가설이고, 벤치마크(tests/benchmark)로 맞춘다.
순위 값은 이름을 붙여 내놓는다(components). 화면의 "왜 이 모델인가"가 1·2순위가 처음 갈린 값을 같은 이름으로 읽는다.
"""
from __future__ import annotations

from dataclasses import dataclass

from .actuator import MultiTurnActuator
from .status import Status

_ORDER = {Status.OK: 0, Status.UNVERIFIED: 1, Status.CLARIFY: 2, Status.DEVIATION: 3}


@dataclass(frozen=True)
class RankingPolicy:
    rpm_rule: str = "slowest"     # slowest | fastest

    def components(self, cand, needed_features: frozenset[str]) -> tuple[tuple[str, object], ...]:
        """(이름, 값) — 앞에서부터 작은 쪽이 먼저다. 직결·기어의 꼬리 값은 서로 비교되지 않는다(두 번째 값이 갈라 준다)."""
        d = cand.drive
        a = d.actuator
        head = (("판정", _ORDER.get(cand.rank_status, 9)), ("직결 먼저", 0 if d.is_direct else 1))
        extras = len(a.features() - needed_features)
        if not d.is_direct:
            # 기어 조합 (볼트 기어박스.md part-turn 순서: 밸브 토크로 기어 크기 → 입력 토크로 액추에이터 → 작동시간으로 rpm)
            g = d.gearbox
            op = cand.data("op_time_s") or 0.0
            return head + (("필요 없는 기능", extras), ("기어 최대 출력", g.max_output_nm or float("inf")),
                           ("모델", a.model), ("kW", a.motor_kw or 0.0), ("rpm (느린 쪽)", a.rpm or 0.0),
                           ("작동시간 (긴 쪽)", -op), ("이름", d.label))
        if isinstance(a, MultiTurnActuator):
            rpm = a.rpm or 0.0
            return head + (("필요 없는 기능", extras), ("모델", a.model), ("kW", a.motor_kw or 0.0),
                           ("rpm (느린 쪽)" if self.rpm_rule == "slowest" else "rpm (빠른 쪽)",
                            rpm if self.rpm_rule == "slowest" else -rpm), ("이름", d.label))
        cost = cand.cost.total if cand.cost and cand.cost.total is not None else float("inf")
        torque = getattr(a, "torque_nm", None) or float("inf")
        return head + (("ICO 원가", cost), ("토크", torque), ("필요 없는 기능", extras), ("이름", d.label))

    def key(self, cand, needed_features: frozenset[str]):
        return tuple(v for _name, v in self.components(cand, needed_features))
