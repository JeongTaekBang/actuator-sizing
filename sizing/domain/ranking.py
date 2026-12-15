"""순위 (SST: 순위 가격 오름차순, 같으면 동순위 "=n") — docs/sst.md.

- 순위 가격(CbRankPrice) 오름차순이 먼저다. ⚠는 순위를 바꾸지 않고 열로만 보인다.
- Multi-turn에서 Requires gearbox가 Any이고 통과한 직결이 있으면 직결 묶음을 기어 조합보다 앞에 둔다
  (ISG p.84: 직결로 안 될 때 기어를 쓴다 — 사용자 결정 2026-12-02). 묶음 안에서는 가격 순이다.
- 순위 가격이 없으면 정격 토크 → kW로 세운다(작은 것부터).
- 같은 순위(같은 가격) 안에서는 요구 작동시간에 가장 가까운 것 → 판정 수준 → 문제 무게 → rpm 순이다.
  근거: ISG p.70 — 이상 rpm = turns ÷ 요구 시간, 그 rpm의 작동시간이 요구 시간에 가장 가깝다(사용자 결정 2026-12-02).
  요구 시간은 적은 Stroke time이고, 없으면 밸브 크기로 낸 기본 시간이다(ValveLine.required_stroke_time_s, 2026-12-15).
  SST 안의 동순위 순서는 확인하지 못했다 — 화면에는 SST처럼 "=n"으로 보인다.
- 통과한 조합의 정격은 모두 요구 토크 이상이다(rules.SeatingTorque가 모자라면 떨어뜨린다). "정격이 요구를 채운 조합이 먼저"라는
  순서(2026-12-13)는 베이스 표의 최대토크 때문에 정격이 요구보다 작은 조합이 통과하던 때의 것이라 없앴다(2026-12-15).
"""

from __future__ import annotations

from dataclasses import replace

from sizing.domain.evaluation import Evaluation
from sizing.domain.requirement import Requirement


class Ranking:
    """한 줄의 통과한 평가에 순위를 붙인다 — 순서대로 세운 새 평가(rank를 채운 것)를 돌려준다."""

    def __init__(self, req: Requirement) -> None:
        self.target = req.line.required_stroke_time_s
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
