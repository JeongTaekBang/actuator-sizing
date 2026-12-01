"""사이징 엔진 — 태그마다 후보를 만들고, 점검을 돌리고, 순위를 매긴다.

엔진은 Drive 인터페이스만 본다. 직결(DirectDrive)과 기어 조합(GearedDrive: MA + 삼보 웜기어)을 같은 점검으로 평가한다.
- 후보 계열은 일반 설정에서 고른다(AX 'Actuator selection'): part-turn은 NA·SA 직결과 MA+웜기어, multi-turn은 MA 직결.
- MA+웜기어는 MA 행(그 Hz) × 웜기어 표의 모든 조합이다(SJV 15대면 약 85,000개). 확실히 안 되는 조합은 점검과 같은 식
  (drive.geared_numbers)으로 평가 전에 거르고, 이유별로 센다(Selection.screened). 가까운 탈락은 평가해 남긴다.
  거른 조합도 이름으로 고르면(결정·화면) 그 자리에서 만들어 평가한다(drive_for_label).
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field

from .domain.actuator import Catalog, MissingField
from .domain.checks import DEFAULT_CHECKS, Check, CheckContext
from .domain.drive import DirectDrive, Drive, GearedDrive, geared_numbers
from .domain.pricing import CostBreakdown, cost_for_drive
from .domain.project import Motion, PowerSupply, Project, ValveTag
from .domain.ranking import RankingPolicy
from .domain.status import Status, worst
from .domain.trace import Verdict

FAMILY_WORM = "MA+WORM"
SKIPPED = "순위 뒤쪽 평가 생략 (통과)"
EPS = 1e-9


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
        if not self.drive.is_direct:
            return {"table": a.table, "model": a.model, "motor_kw": a.motor_kw, "hz": a.hz, "rpm": a.rpm,
                    "gearbox": self.drive.gearbox.code}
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
    screened: tuple[tuple[str, int], ...] = ()     # 평가 전에 거른 기어 조합 (이유, 개수)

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
    screen: bool = True            # False = 기어 조합을 거르지 않고 모두 평가한다 (시험에서 같은 결과인지 본다)
    keep_passing: int = 40         # 통과 조합 가운데 순위 앞쪽만 평가한다
    keep_clean: int = 15           # + 판정이 더 나을 수 있는 조합(입력 한도 충족 등)의 앞쪽

    def candidates(self, tag: ValveTag, hz: int, families: frozenset[str] | None = None) -> list[Drive]:
        """직결 후보. part-turn은 일반 설정에서 고른 계열만(AX 'Actuator selection'), multi-turn은 그 Hz의 MA 행."""
        if tag.motion is Motion.PART_TURN:
            return [DirectDrive(a) for a in self.catalog.part_turn if families is None or a.family in families]
        return [DirectDrive(a) for a in self.catalog.multi_turn if a.hz == hz]

    def geared_drives(self, hz: int) -> list[GearedDrive]:
        """MA(그 Hz) × 웜기어 표의 모든 조합 (part-turn 밸브용)."""
        return [GearedDrive(a, g) for g in self.catalog.worm_gearboxes for a in self.catalog.multi_turn if a.hz == hz]

    def screen_geared(self, drives: list[GearedDrive], tag: ValveTag, policy) -> tuple[list, list, dict]:
        """(평가할 조합, 평가해 남길 가까운 탈락, 이유별 거른 수). 점검과 같은 식(geared_numbers)으로 '확실히 안 되는'
        조합만 거른다: 토크(기어 최대 출력·액추에이터), 작동시간 구간, 기어 입력 한도, 설정 출력. 표 빈 칸은 거르지 않는다.
        통과하는 조합은 순위 앞쪽(기어 최대 출력 → 모델 → kW → 느린 rpm → 긴 작동시간)만 평가한다. 판정이 순위보다 먼저라
        뒤쪽이 더 나은 판정으로 이길 수 있는 조합(입력 한도 충족·5초 이상·부족 없음)은 따로 앞쪽을 평가한다.
        나머지는 '순위 뒤쪽 평가 생략'으로 센다(이름으로 고르면 평가한다)."""
        if not self.screen:
            return list(drives), [], {}
        lo, hi = policy.op_time_window(tag.req.op_time)
        tol = policy.shortfall_tol
        keep, counts, torque_near, gear_short, other_near = [], Counter(), {}, {}, []
        passing: list[tuple[tuple, bool, GearedDrive]] = []
        for d in drives:
            n = geared_numbers(d, tag, policy)
            if n is None:
                keep.append(d)
                continue
            floor = n.need.nm * (1 - tol) - EPS
            if n.capacity.nm < floor:
                reason = "기어 최대 출력 부족" if d.gearbox.max_output_nm < floor else "액추에이터 토크 부족"
            elif n.op_time_s is not None and ((lo is not None and n.op_time_s < lo - EPS)
                                              or (hi is not None and n.op_time_s > hi + EPS)):
                reason = "작동시간 구간 밖"
            elif n.setting_in.nm > d.gearbox.max_input_nm + EPS:
                reason = "기어 입력 한도 초과"
            elif n.setting_out.nm > d.gearbox.max_output_nm + EPS:
                reason = "설정 출력이 기어 최대 출력 초과"
            else:
                a = d.actuator
                pre = (d.gearbox.max_output_nm, a.model, a.motor_kw or 0.0, a.rpm or 0.0, -(n.op_time_s or 0.0), d.label)
                clean = (n.act_full.nm <= d.gearbox.max_input_nm + EPS and n.capacity.nm + EPS >= n.need.nm
                         and (n.op_time_s is None or n.op_time_s >= 5))
                passing.append((pre, clean, d))
                continue
            counts[reason] += 1
            if reason in ("기어 최대 출력 부족", "액추에이터 토크 부족"):
                # 기어마다 가장 가까운 조합 하나 — '한 크기 아래 기어'와 '같은 기어의 더 작은 액추에이터'를 설명한다
                pool = gear_short if reason == "기어 최대 출력 부족" else torque_near
                best = pool.get(d.gearbox.code)
                if best is None or n.capacity.nm > best[0]:
                    pool[d.gearbox.code] = (n.capacity.nm, d)
            elif len(other_near) < 3:
                other_near.append(d)
        passing.sort(key=lambda x: x[0])
        chosen = {id(d) for _p, _c, d in passing[:self.keep_passing]}
        chosen |= {id(d) for _p, _c, d in [x for x in passing if x[1]][:self.keep_clean]}
        keep += [d for _p, _c, d in passing if id(d) in chosen]
        if len(passing) > len(chosen):
            counts[SKIPPED] = len(passing) - len(chosen)
        near = [d for _c, d in sorted(gear_short.values(), key=lambda x: -x[0])[:2]] \
            + [d for _c, d in torque_near.values()] + other_near
        return keep, near, dict(counts)

    def drive_for_label(self, label: str, hz: int) -> Drive | None:
        """이름(예: 'MA01 0.75kW 19rpm + SBWG-35-1SM')으로 기어 조합을 만든다 — 거른 조합도 고를 수 있게."""
        want = " ".join(str(label).upper().split())
        if " + " not in want:
            return None
        act_l, gear_l = (x.strip() for x in want.split(" + ", 1))
        a = next((x for x in self.catalog.multi_turn if x.hz == hz and x.label.upper() == act_l), None)
        g = next((x for x in self.catalog.worm_gearboxes if x.code.upper() == gear_l), None)
        return GearedDrive(a, g) if a and g else None

    def evaluate(self, ctx: CheckContext) -> Candidate:
        verdicts = tuple(c.evaluate(ctx) for c in self.checks if c.applies(ctx))
        needs = tuple(dict.fromkeys(o for v in verdicts for o in v.needs_options))
        missing = tuple(dict.fromkeys(m for v in verdicts for m in v.missing))
        cost = cost_for_drive(ctx.drive, needs, self.catalog.price_book)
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

        def ev(d):
            return self.evaluate(CheckContext(tag, d, policy, hz, self.catalog, power))

        cands = [ev(d) for d in self.candidates(tag, hz, project.pt_families)]
        notes, screened = [], {}
        if tag.motion is Motion.PART_TURN and FAMILY_WORM in project.pt_families:
            drives = self.geared_drives(hz)
            keep, near, screened = self.screen_geared(drives, tag, policy)
            cands += [ev(d) for d in keep + near]
            if screened:
                skipped = screened.get(SKIPPED, 0)
                fails = sorted(((k, v) for k, v in screened.items() if k != SKIPPED), key=lambda x: -x[1])
                notes.append(f"MA + 웜기어 조합 {len(drives):,}개: 확실히 안 되는 {sum(v for _k, v in fails):,}개는 평가 전에 "
                             "걸렀다 — " + " · ".join(f"{k} {v:,}" for k, v in fails)
                             + (f" / 통과하지만 순위 뒤쪽인 {skipped:,}개는 평가를 생략했다(이름으로 고르면 평가한다)"
                                if skipped else ""))
        need = self.needed_features(tag)
        best, chosen = None, False
        if tag.decision.selected:
            want = " ".join(tag.decision.selected.upper().split())
            pick = [c for c in cands if c.label.upper() == want]
            if not pick:
                built = self.drive_for_label(want, hz)
                if built is not None:
                    pick = [ev(built)]
                    cands.append(pick[0])
            if not pick:
                # 코드만 적었으면(SA005L, MA02) 그 코드의 후보 가운데 순위가 가장 높은 것. 표 순서로 고르지 않는다
                pick = sorted((c for c in cands if c.drive.actuator.code.upper() == want),
                              key=lambda c: (not c.status.selectable, self.ranking.key(c, need)))
            if pick:
                best, chosen = pick[0], True
                notes.insert(0, f"사용자 선택: {pick[0].label}")
            else:
                notes.insert(0, f"선택 모델 '{tag.decision.selected}'을(를) 후보에서 찾지 못했다")
        ok = sorted((c for c in cands if c.status.selectable), key=lambda c: self.ranking.key(c, need))
        rejected = tuple(c for c in cands if c.status is Status.FAIL)
        not_eval = tuple(c for c in cands if c.status is Status.NOT_EVALUABLE)
        if not chosen:
            best = ok[0] if ok else None
        alts = tuple(c for c in ok if c is not best)
        return Selection(tag, best, alts, rejected, not_eval, chosen_by_user=chosen, notes=tuple(notes),
                         screened=tuple(sorted(screened.items())))

    def run(self, project: Project, power_for=None) -> list[Selection]:
        """power_for(tag) → PowerSupply: 태그 값 또는 프로젝트 공통값 (저장소가 정한다)."""
        out = []
        for tag in project.tags:
            pw = power_for(tag) if power_for else tag.req.power
            out.append(self.select(tag, project, pw))
        return out
