"""순위 (SST: 순위 가격 오름차순, 같으면 동순위 "=n") — docs/sst.md.

- 순위 가격(CbRankPrice) 오름차순이 먼저다. ⚠는 순위를 바꾸지 않고 열로만 보인다.
- Multi-turn에서 Requires gearbox가 Any이고 통과한 직결이 있으면 직결 묶음을 기어 조합보다 앞에 둔다
  (ISG p.84: 직결로 안 될 때 기어를 쓴다 — 사용자 결정 2026-12-02). 묶음 안에서는 가격 순이다.
- 순위 가격이 없으면 정격 토크 → kW로 세운다(작은 것부터).
- 같은 순위(같은 가격) 안에서는 요구 작동시간에 가장 가까운 것 → 판정 수준 → 문제 무게 → rpm 순이다. SST 안의 동순위 순서는
  확인하지 못했다. 요구 시간에 가까운 것을 먼저 두면 "허용 상한 안에서 가장 느린 속도"가 되어 NOAH 견적서 양식-2의 고른
  속도와 맞는다(tests/test_form2.py). best practice로 다시 정하는 일은 DESIGN 확인할 것 23번이다.
"""

from __future__ import annotations

from dataclasses import replace

from sizing.domain.evaluation import Evaluation
from sizing.domain.requirement import Requirement


class Ranking:
    """한 줄의 통과한 평가에 순위를 붙인다 — 순서대로 세운 새 평가(rank를 채운 것)를 돌려준다."""

    def __init__(self, req: Requirement) -> None:
        self.target = req.line.stroke_time_s
        self.direct_may_lead = req.required_turn_type == "Multi" and req.requires_gearbox == "Any"

    def order(self, evaluations: list[Evaluation]) -> list[Evaluation]:
        direct_first = self.direct_may_lead and any(e.gearbox is None for e in evaluations)
        target = self.target

        def group(e: Evaluation) -> int:
            return 1 if direct_first and e.gearbox is not None else 0

        def key(e: Evaluation) -> tuple:
            p = e.performance
            known_price = p.rank_price is not None
            price = p.rank_price if known_price else float("inf")
            rated = p.rated_torque if p.rated_torque is not None else 0
            size_key = (0, 0) if known_price else (rated, e.speed.motor_kw)
            stroke = p.stroke_time if p.stroke_time is not None else 0
            closeness = abs(stroke - target) if target else 0
            penalty = sum(c.status.severity for c in e.checks)
            return (group(e), price, *size_key, closeness, e.status.severity, penalty, e.speed.rpm)

        def tier(e: Evaluation) -> tuple:
            p = e.performance
            if p.rank_price is not None:
                return (group(e), p.rank_price)
            return (group(e), p.rated_torque, e.speed.motor_kw)

        ordered = sorted(evaluations, key=key)
        first: dict[tuple, int] = {}
        size: dict[tuple, int] = {}
        for i, e in enumerate(ordered):
            t = tier(e)
            first.setdefault(t, i + 1)
            size[t] = size.get(t, 0) + 1
        return [replace(e, rank=f"={first[tier(e)]}" if size[tier(e)] > 1 else str(first[tier(e)])) for e in ordered]
