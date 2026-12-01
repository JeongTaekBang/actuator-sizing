"""사이징 엔진 — 태그마다 후보를 만들고, 점검을 돌리고, 순위를 매긴다.

엔진은 Drive 인터페이스만 본다. 직결(DirectDrive)과 기어 조합(GearedDrive, 4단계)을 같은 방식으로 평가한다.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from .domain.actuator import Catalog, MissingField
from .domain.checks import DEFAULT_CHECKS, Check, CheckContext
from .domain.drive import DirectDrive, Drive
from .domain.pricing import CostBreakdown, cost_for
from .domain.project import Motion, PowerSupply, Project, ValveTag
from .domain.ranking import RankingPolicy
from .domain.status import Status, worst
from .domain.trace import Verdict


@dataclass(frozen=True)
class Candidate:
    drive: Drive
    verdicts: tuple[Verdict, ...]
    status: Status
    needs_options: tuple[str, ...]
    missing: tuple[MissingField, ...]
    cost: CostBreakdown | None
    rank_status: Status = Status.OK

    @property
    def label(self) -> str:
        return self.drive.label

    def data(self, key, default=None):
        for v in self.verdicts:
            if key in v.data:
                return v.data[key]
        return default

    def verdict(self, row) -> Verdict | None:
        return next((v for v in self.verdicts if v.row is row), None)

    @property
    def problems(self) -> list[Verdict]:
        return [v for v in self.verdicts if v.status is not Status.OK]

    def identity(self) -> dict:
        """독립 검증기가 원본 표의 행을 다시 찾는 열쇠."""
        a = self.drive.actuator
        if a.motion is Motion.MULTI_TURN:
            return {"table": a.table, "model": a.model, "motor_kw": a.motor_kw, "hz": a.hz, "rpm": a.rpm}
        return {"table": a.table, "code": a.code, "type": getattr(a, "variant", "")}


@dataclass(frozen=True)
class Selection:
    tag: ValveTag
    best: Candidate | None
    alternatives: tuple[Candidate, ...] = ()
    rejected: tuple[Candidate, ...] = ()
    not_evaluable: tuple[Candidate, ...] = ()
    input_errors: tuple[str, ...] = ()
    chosen_by_user: bool = False
    notes: tuple[str, ...] = ()

    @property
    def status(self) -> Status:
        if self.input_errors:
            return Status.CLARIFY
        if self.best is None:
            return Status.NOT_EVALUABLE if self.not_evaluable and not self.rejected else Status.FAIL
        return self.best.status


@dataclass
class SizingEngine:
    catalog: Catalog
    checks: tuple[Check, ...] = DEFAULT_CHECKS
    ranking: RankingPolicy = field(default_factory=RankingPolicy)

    def candidates(self, tag: ValveTag, hz: int, families: frozenset[str] | None = None) -> list[Drive]:
        """후보 Drive. part-turn은 일반 설정에서 고른 계열만(AX 'Actuator selection'), multi-turn은 그 Hz의 MA 행."""
        if tag.motion is Motion.PART_TURN:
            return [DirectDrive(a) for a in self.catalog.part_turn if families is None or a.family in families]
        return [DirectDrive(a) for a in self.catalog.multi_turn if a.hz == hz]

    def evaluate(self, ctx: CheckContext) -> Candidate:
        verdicts = tuple(c.evaluate(ctx) for c in self.checks if c.applies(ctx))
        needs = tuple(dict.fromkeys(o for v in verdicts for o in v.needs_options))
        missing = tuple(dict.fromkeys(m for v in verdicts for m in v.missing))
        cost = cost_for(ctx.actuator, needs, self.catalog.price_book)
        return Candidate(ctx.drive, verdicts, worst(v.status for v in verdicts), needs, missing, cost,
                         worst(v.ranking_status for v in verdicts))

    @staticmethod
    def needed_features(tag: ValveTag) -> frozenset[str]:
        f = set()
        if tag.req.mode == "MODULATING":
            f.add("modulating")
        if tag.req.fail_action in ("CLOSE", "OPEN"):
            f.add("failsafe")
        if tag.req.ex.required:
            f.add("ex")
        return frozenset(f)

    def select(self, tag: ValveTag, project: Project, power: PowerSupply | None = None) -> Selection:
        errors = []
        if tag.req.torque is None:
            errors.append("요구 토크가 없다")
        if errors:
            return Selection(tag, None, input_errors=tuple(errors))
        hz = (power.hz if power and power.hz else None) or project.hz
        policy = project.policy_for(tag.motion)
        cands = [self.evaluate(CheckContext(tag, d, policy, hz, self.catalog, power))
                 for d in self.candidates(tag, hz, project.pt_families)]
        need = self.needed_features(tag)
        ok = sorted((c for c in cands if c.status.selectable), key=lambda c: self.ranking.key(c, need))
        rejected = tuple(c for c in cands if c.status is Status.FAIL)
        not_eval = tuple(c for c in cands if c.status is Status.NOT_EVALUABLE)
        best, chosen, notes = (ok[0] if ok else None), False, []
        if tag.decision.selected:
            want = " ".join(tag.decision.selected.upper().split())
            pick = [c for c in cands if c.label.upper() == want]
            if not pick:
                # 코드만 적었으면(SA005L, MA02) 그 코드의 후보 가운데 순위가 가장 높은 것. 표 순서로 고르지 않는다
                pick = sorted((c for c in cands if c.drive.actuator.code.upper() == want),
                              key=lambda c: (not c.status.selectable, self.ranking.key(c, need)))
            if pick:
                best, chosen = pick[0], True
                notes.append(f"사용자 선택: {pick[0].label}")
            else:
                notes.append(f"선택 모델 '{tag.decision.selected}'을(를) 후보에서 찾지 못했다")
        alts = tuple(c for c in ok if c is not best)
        return Selection(tag, best, alts, rejected, not_eval, chosen_by_user=chosen, notes=tuple(notes))

    def run(self, project: Project, power_for=None) -> list[Selection]:
        """power_for(tag) → PowerSupply: 태그 값 또는 프로젝트 공통값 (저장소가 정한다)."""
        out = []
        for tag in project.tags:
            pw = power_for(tag) if power_for else tag.req.power
            out.append(self.select(tag, project, pw))
        return out
