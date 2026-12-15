"""조합 판정과 순위 — SST Matching (docs/sst.md)과 AX2009 RQM Warnings (docs/rqm.md).

- 후보 = 조합(SST Combination, combination.py). 두 가지다.
  - `DirectDrive`: Multi-turn 밸브에 액추에이터 모델을 바로 단다 (thrust 또는 non-thrust 베이스)
  - `GearedDrive`: 액추에이터 모델 + 기어 — 베벨은 Multi-turn 밸브(ISG p.81, p.84–85, 추력과 스템은 기어가 받는다),
    웜은 Part-turn 밸브(ISG p.80–81). 기어 조합에서 액추에이터는 non-thrust 베이스로 기어 입력축을 돌린다.
- 계열: 줄의 Actuator ranges, 비우면 원본의 기본 선택 계열(Catalog.default_ranges). 엔진은 계열 이름을 모른다.
- 평가 = 규칙(rules.py)을 차례로 돌려 판정 · 계산 근거 · 성능 값을 낸 바뀌지 않는 결과(evaluation.py).
- 순위 = ranking.py (SST: 순위 가격 오름차순, 같으면 동순위 "=n"; Requires gearbox가 Any면 통과한 직결 묶음이 먼저).
- Requires gearbox(SST `a_requires_gearbox`, 줄 값 또는 Batch settings 값): Yes = 기어 조합만, No = 직결만, Any = 둘 다 평가한다.
- 떨어진 조합(rejected)은 가까운 차례로 낸다: 떨어진 항목 수 → 토크 모자람 → 토크 여유. 맞는 것이 없는 줄에서 무엇이
  가장 가까웠는지가 먼저 보인다.
- 조합 값은 SST `Cb*` 이름으로 계산한다. 표에 저장하지 않는다(CLAUDE.md).
"""

from __future__ import annotations

import math
from collections import Counter
from typing import Any, Callable

from sizing.domain.catalog import ActuatorModel, Catalog
from sizing.domain.combination import Combination, DirectDrive, GearedDrive
from sizing.domain.evaluation import Check, CheckName, Evaluation, LineResult, Performance, TraceLine
from sizing.domain.ranking import Ranking
from sizing.domain.requirement import RANGE_TURN_TYPES, Requirement, ValveLine
from sizing.domain.rules import STEPS, Evaluating, Step

MULTI_TURN = RANGE_TURN_TYPES["Multi"]  # 엔진이 다루는 액추에이터 계열의 회전 형식 — 밸브에 바로 달거나 기어 입력축을 돌린다

PriceFn = Callable[[Any], float | None]


def _missing_for_turns(line: ValveLine) -> str | None:
    """스템 칸(Stem pitch · Stem starts)을 적었는데 Turns를 계산하지 못한 까닭 — 값이 없는 칸의 이름.
    스템 칸을 하나도 적지 않은 줄은 None(Turns를 직접 적는 줄이다)."""
    if line.stem_pitch_mm is None and line.stem_starts is None:
        return None
    blank = [name for name, v in (("Stroke length", line.stroke_length_mm), ("Stem pitch", line.stem_pitch_mm),
                                  ("Stem starts", line.stem_starts)) if not v]
    return f"{' · '.join(blank)} 값이 없어 Stroke length ÷ (Stem pitch × Stem starts)로 계산할 수 없다"


class Matcher:
    """후보 조합을 만들고, 규칙으로 평가하고, 순위를 매긴다."""

    def __init__(self, catalog: Catalog, price_of: PriceFn | None = None, steps: tuple[Step, ...] = STEPS) -> None:
        self.catalog = catalog
        self.price_of = price_of or (lambda m: None)
        self._steps = {kind: tuple((s, s.conditional) for s in steps if kind in s.kinds) for kind in ("direct", "geared")}

    # ── 후보 ──
    def ranges(self, req: Requirement) -> tuple[str, ...]:
        """고른 계열 — 비우면 원본의 기본 선택 계열."""
        return tuple(req.settings.actuator_ranges) or self.catalog.default_ranges()

    def _models(self, req: Requirement) -> list[tuple[ActuatorModel, str]]:
        """고른 계열의 모델과 결과 이름에 붙일 플랜지 (같은 크기에 모델이 둘 이상일 때만 — 예: 플랜지가 둘인 크기).
        계열의 회전 형식(원본 ActuatorRanges.turn_type)이 Multi-turn인 모델만 후보다 — 직결(DirectDrive)도 기어 조합(GearedDrive)도
        multi-turn 액추에이터로 계산한다. 그 밖의 형식 · 빈 칸(미확인)인 계열은 후보가 되지 않고, 원본 점검이 경고로 알린다."""
        return [(m, m.flange if len(self.catalog.models_of(m.size)) > 1 else "")
                for m in self.catalog.models_in(self.ranges(req)) if m.turn_type == MULTI_TURN]

    def candidates(self, req: Requirement) -> tuple[list[Combination], Counter]:
        s = req.settings
        screened: Counter = Counter()
        out: list[Combination] = []
        rg, turn = req.requires_gearbox, req.required_turn_type
        if turn == "Multi" and rg != "Yes":
            for model, note in self._models(req):
                for speed in self.catalog.speeds_for(model.size, s.phase, s.frequency_hz):
                    out.append(DirectDrive(model, speed, note, req.coupling_type))
        if turn in ("Multi", "Part") and rg != "No":
            out += self._geared(req, turn, screened)
        return out, screened

    def _geared(self, req: Requirement, turn: str, screened: Counter) -> list[Combination]:
        """모델 × 속도 × 이 밸브에 다는 기어. 확실히 안 되는 조합은 평가 전에 제외하고 이유별로 센다."""
        s = req.settings
        gears = self.catalog.gearboxes_for(turn, s.gearbox_ranges)
        out: list[Combination] = []
        for model, note in self._models(req):
            for speed in self.catalog.speeds_for(model.size, s.phase, s.frequency_hz):
                for gear in gears:
                    combo = GearedDrive(model, speed, note, gear)
                    reason = combo.screen(req)
                    if reason:
                        screened[reason] += 1
                    else:
                        out.append(combo)
        return out

    # ── 한 줄 ──
    def match(self, req: Requirement) -> LineResult:
        issues = self.input_issues(req)
        candidates, screened = self.candidates(req)
        evaluated = [self.evaluate(c, req) for c in candidates]
        ok = [e for e in evaluated if e.status.selectable]
        need = req.required_seating_torque_nm
        rejected = sorted((e for e in evaluated if not e.status.selectable), key=lambda e: self._distance(e, need))
        return LineResult(req.line.line_id, Ranking(req).order(ok), rejected, issues, dict(screened))

    @staticmethod
    def _distance(e: Evaluation, need: float | None) -> tuple[int, float, float]:
        """떨어진 조합이 얼마나 가까웠나 — (떨어진 항목 수, 토크 모자람 비율, 토크 여유 비율). 작을수록 가깝다."""
        failed = sum(1 for c in e.checks if not c.status.selectable)
        rated = e.performance.rated_torque
        if not need or rated is None:
            return failed, math.inf, 0.0
        gap = (need - rated) / need
        return failed, max(gap, 0.0), max(-gap, 0.0)

    def input_issues(self, req: Requirement) -> list[str]:
        out = []
        s = req.settings
        for r in self.ranges(req):
            if not any(self.catalog.speeds_for(m.size, s.phase, s.frequency_hz) for m in self.catalog.models_in([r])):
                rng = self.catalog.ranges.get(r)
                why = f" ({rng.description})" if rng and rng.description else ""
                out.append(f"{r}: 원본에 {s.phase}상 {s.frequency_hz} Hz 크기 · 속도 값이 없어 이 계열은 후보가 없다{why}")
        if req.line.seating_torque_nm is None:
            out.append("Valve required torque가 없다")
        if req.required_turn_type == "Multi" and req.line.turns is None:
            out.append("Turns가 없다 — " + (_missing_for_turns(req.line) or "작동시간을 계산할 수 없다"))
        if req.required_turn_type == "Part" and req.requires_gearbox == "No":
            out.append("Part-turn 밸브는 기어박스가 필요하다 — Requires gearbox가 No다")
        if req.required_turn_type == "Linear":
            out.append("Linear는 이 도구의 범위 밖이다")
        return out

    def evaluate(self, combo: Combination, req: Requirement) -> Evaluation:
        """조합 하나를 규칙 차례(rules.STEPS)로 평가한다. 값이 비어 평가할 수 없으면 앞 규칙에서 멈춘다."""
        ctx = Evaluating(combo, req, self.catalog, self.price_of)
        for step, conditional in self._steps[combo.kind]:
            if conditional and not step.applies(ctx):
                continue
            step.apply(ctx)
            if ctx.stopped:
                break
        return ctx.finish()


__all__ = ["Matcher", "Evaluation", "LineResult", "Check", "CheckName", "TraceLine", "Performance", "PriceFn"]
