"""조합 거르기와 순위 — SST Matching (docs/sst.md)과 AX2009 RQM Warnings (docs/rqm.md).

- 후보 = 조합(SST Combination, sizing/domain/combination.py). 두 가지다.
  - `DirectDrive`: Multi-turn 밸브에 MA·MS 모델을 바로 단다 (thrust 또는 non-thrust 베이스)
  - `GearedDrive`: MA·MS 모델 + 삼보 기어 — 베벨은 Multi-turn 밸브(ISG p.81, p.84–85, 추력과 스템은 기어가 받는다),
    웜은 Part-turn 밸브(ISG p.80–81). 기어 조합에서 액추에이터는 non-thrust 베이스로 기어 입력축을 돌린다(MA 카탈로그 2025 p.9).
  계산(정격 · 작동시간 · 한도)은 조합과 기어박스 객체가 하고, 이 모듈은 판정 · 계산 근거 줄 · 순위를 낸다.
- Requires gearbox(SST `a_requires_gearbox`, 줄 값 또는 1단계 값): Yes = 기어 조합만, No = 직결만,
  Any = 둘 다 평가하고 직결이 하나라도 통과하면 직결을 먼저 세운다(ISG p.84 수동 사이징 순서 — 직결로 안 될 때 기어,
  사용자 결정 2026-12-02). 기어 조합은 그 뒤에 대안으로 남는다.
- 조합 값은 SST `Cb*` 이름으로 계산한다. 표에 저장하지 않는다(CLAUDE.md).
- 순위: 순위 가격(CbRankPrice) 오름차순, 같으면 동순위 "=n"(SST). 가격이 없으면 정격 토크 → kW. ⚠는 순위를 바꾸지 않는다.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from typing import Any, Callable

from sizing.domain.catalog import MATE_NO, MATE_UNKNOWN, ActuatorModel, Base, Catalog, Gearbox, Speed, SupplyRange, fmt, known, num, shown
from sizing.domain.combination import Combination, DirectDrive, GearedDrive
from sizing.domain.requirement import Requirement
from sizing.domain.status import Status, worst

MAST_STALL_FACTORS = (1.5, 2.0)  # ISG p.56–57: MAST와 비교하는 stall 배수 — IQ·CKc 1.5, 비지능형 2. MA는 미확인

# 엔진이 계산에 쓰는 원본 열 — 이 열에 열린 출처 충돌이 있으면 ⚠ (CLAUDE.md: 문서끼리 다르면 Conflicts)
SPEED_COLUMNS = ("max_torque_nm", "rpm")
GEAR_COLUMNS = ("ratio", "mech_advantage", "max_input_torque_nm", "max_output_torque_nm", "max_thrust_kn", "turns_to_close",
                "bore_max_mm", "stem_max_mm")


@dataclass(frozen=True)
class Check:
    """점검 하나의 결과. name은 RQM Warnings 이름을 쓴다(Low torque, Stroke time …)."""

    name: str
    status: Status
    message: str
    source: str | None = None


@dataclass(frozen=True)
class TraceLine:
    """계산 근거 한 줄: 무엇을 · 식 · 결과 · 출처. 화면과 데이터시트가 같은 줄을 쓴다."""

    label: str
    expr: str
    result: str
    source: str | None = None


@dataclass
class Match:
    """조합 하나를 평가한 것 (SST SelectedMatchedProduct) — 조합과 판정 · 계산 근거 · 값 · 순위.
    model · speed · base · gearbox는 조합의 것을 그대로 가리킨다(평가 중 자주 읽어 바로 둔다)."""

    combo: Combination
    checks: list[Check] = field(default_factory=list)
    trace: list[TraceLine] = field(default_factory=list)
    values: dict[str, Any] = field(default_factory=dict)
    rank_price: float | None = None
    rank: str = ""
    model: ActuatorModel = field(init=False, repr=False)
    speed: Speed = field(init=False, repr=False)
    base: Base = field(init=False, repr=False)
    gearbox: Gearbox | None = field(init=False, repr=False)

    def __post_init__(self) -> None:
        c = self.combo
        self.model, self.speed, self.base, self.gearbox = c.model, c.speed, c.base, c.gearbox

    @property
    def label(self) -> str:
        return self.combo.label

    @property
    def status(self) -> Status:
        return worst([c.status for c in self.checks])

    @property
    def warnings(self) -> list[Check]:
        return [c for c in self.checks if c.status is not Status.OK]


@dataclass
class LineResult:
    line_id: str
    matches: list[Match]
    rejected: list[Match]
    input_issues: list[str]
    screened: dict[str, int] = field(default_factory=dict)

    @property
    def best(self) -> Match | None:
        return self.matches[0] if self.matches else None


def _sf_expr(value: Any, required_pct: float, included_pct: float) -> str:
    """요구 값 식(계산 근거 줄). Included %가 있으면 두 SF를 겹치지 않는 식을 보인다(ISG p.55, with_safety_factor)."""
    if not included_pct:
        return f"{shown(value)} × (1 + {shown(required_pct)}%)"
    return f"max({shown(value)}, {shown(value)} ÷ (1 + {shown(included_pct)}%) × (1 + {shown(required_pct)}%))"


def _pct(part: float | None, whole: float | None) -> float | None:
    if part is None or not whole:
        return None
    return part / whole * 100


def _modulating_need(req: Requirement) -> float | None:
    """모듈레이팅 요구: 줄 값이 있으면 그 값(0도 실제 0이다), 비면 시팅 요구."""
    mod = req.required_modulating_torque_nm
    return req.required_seating_torque_nm if mod is None else mod


def _modulating_base(req: Requirement) -> float | None:
    """% of Modulating의 분모 — SF를 넣기 전 밸브 값."""
    line = req.line
    return line.seating_torque_nm if line.modulating_torque_nm is None else line.modulating_torque_nm


PriceFn = Callable[[Match], float | None]


class Matcher:
    """후보 조합을 만들고 점검하고 순위를 매긴다."""

    def __init__(self, catalog: Catalog, price_of: PriceFn | None = None) -> None:
        self.catalog = catalog
        self.price_of = price_of or (lambda m: None)

    # ── 후보 ──
    def _models(self, req: Requirement) -> list[tuple[ActuatorModel, str]]:
        """고른 계열의 모델과 결과 이름에 붙일 플랜지 (같은 크기에 모델이 둘 이상일 때만 — MA04 F25 · F30)."""
        return [(m, m.flange if len(self.catalog.models_of(m.size)) > 1 else "")
                for m in self.catalog.models_in(req.settings.actuator_ranges)]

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
        """모델 × 속도 × 이 밸브에 다는 기어. 확실히 안 되는 조합은 평가 전에 거르고 이유별로 센다."""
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
        evaluated = [self.evaluate(Match(c), req) for c in candidates]
        ok = [m for m in evaluated if m.status.selectable]
        rejected = [m for m in evaluated if not m.status.selectable]
        self.rank(ok, req)
        return LineResult(req.line.line_id, ok, rejected, issues, dict(screened))

    def input_issues(self, req: Requirement) -> list[str]:
        out = []
        s = req.settings
        for r in s.actuator_ranges:
            if not any(self.catalog.speeds_for(m.size, s.phase, s.frequency_hz) for m in self.catalog.models_in([r])):
                rng = self.catalog.ranges.get(r)
                why = f" ({rng.description})" if rng and rng.description else ""
                out.append(f"{r}: 구성 모델에 {s.phase}상 {s.frequency_hz} Hz 크기 · 속도 값이 없어 이 계열은 후보가 없다{why}")
        if req.line.seating_torque_nm is None:
            out.append("Valve required torque가 없다")
        if req.required_turn_type == "Multi" and req.line.number_of_turns is None:
            out.append("Turns가 없다 — 작동시간을 계산할 수 없다")
        if req.required_turn_type == "Part" and req.requires_gearbox == "No":
            out.append("Part-turn 밸브에 MA·MS를 쓰려면 기어박스가 필요하다 — Requires gearbox가 No다")
        if req.required_turn_type == "Linear":
            out.append("Linear는 이 도구의 범위 밖이다 (MA Linear kit은 나중)")
        return out

    def evaluate(self, m: Match, req: Requirement) -> Match:
        ok = self._evaluate_geared(m, req) if isinstance(m.combo, GearedDrive) else self._evaluate_direct(m, req)
        if ok:
            self._common(m, req)
        return m

    # ── 액추에이터 토크 (모터 최대, 베이스 한도) ──
    def _actuator_torque(self, m: Match) -> tuple[float, float] | None:
        """(베이스 한도로 깎은 토크, 모터 최대 토크). 베이스 '최대토크'는 뜻이 확인필요라(DESIGN 확인할 것 7) 깎은 값으로
        계산하되, 판정이 그 값에 달리면 _torque_check가 ❌ 대신 ⚠로 둔다."""
        sp, base = m.speed, m.base
        motor_t = sp.torque
        if motor_t is None:
            m.checks.append(Check("Low torque", Status.NOT_EVALUABLE, f"{sp.label} 최대 토크가 비었다 (NOAH 기술)", sp.source))
            return None
        base_t = base.torque_limit
        act_t = min(motor_t, base_t) if base_t is not None else motor_t
        m.trace.append(TraceLine("액추에이터 토크",
                                 f"모터 최대 {fmt(motor_t)}" + (f", {base.name} 최대 {fmt(base_t)} 중 작은 값" if base_t is not None else ""),
                                 f"{fmt(act_t)} N·m", sp.source))
        if base_t is None:
            m.checks.append(Check("Low torque", Status.CHECK, f"{base.name} 최대 토크 미확인 — 모터 최대 토크로 봤다 (NOAH 기술)",
                                  base.source))
        return act_t, motor_t

    def _torque_check(self, m: Match, req: Requirement, rated: float, uncapped: float | None = None) -> None:
        """요구 토크 ≤ 정격(밸브 쪽). 요구 토크는 지정된 SF만 더하고, 밸브 토크에 들어 있는 SF(Included %)와 겹치지 않는다
        (ISG p.54–55, requirement.with_safety_factor). uncapped = 베이스 한도로 깎지 않은 정격 — 그것으로는 되면 ⚠."""
        need = req.required_seating_torque_nm
        m.values["CbRatedTorque"] = rated
        if need is None:
            m.checks.append(Check("Low torque", Status.CLARIFY, "Valve required torque가 없다"))
            return
        m.trace.append(TraceLine("요구 토크", _sf_expr(req.line.seating_torque_nm, req.seating_safety_factor_pct,
                                                     req.included_safety_factor_pct), f"{need:.1f} N·m", "ISG-2026 p.54–55"))
        m.values["RatedTorqueSafetyFactorResult"] = _pct(rated, req.line.seating_torque_nm)
        if rated >= need:
            m.checks.append(Check("Low torque", Status.OK, f"{rated:.0f} ≥ {need:.1f} N·m"))
        elif uncapped is not None and uncapped >= need:
            m.checks.append(Check("Low torque", Status.CHECK,
                                  f"베이스 최대 토크로 깎으면 {rated:.0f} < {need:.1f} N·m, 모터 최대로는 {uncapped:.0f} N·m — "
                                  "베이스 '최대토크'의 뜻 확인필요 (DESIGN 확인할 것 7)", m.base.source))
        else:
            short = (need - rated) / need * 100
            m.checks.append(Check("Low torque", Status.FAIL, f"{rated:.0f} < {need:.1f} N·m ({short:.1f}% 모자람)"))

    def _modulating_check(self, m: Match, req: Requirement, mod_rated: float, expr: str, digits: int) -> None:
        """모듈레이팅 정격 ≥ 모듈레이팅 요구 (MA 카탈로그 2025 p.4 각주: 최대 토크의 50% 미만). digits = 보이는 소수 자리."""
        m.values["CbRatedModulatingTorque"] = mod_rated
        if not req.modulating_duty:
            return
        mod_need = _modulating_need(req)
        if mod_need is None:
            return
        rated = f"{mod_rated:.{digits}f}"
        m.trace.append(TraceLine("모듈레이팅 정격", expr, f"{rated} N·m", "MA-KR-2025 p.4"))
        m.values["ModulatingTorqueSafetyFactorResult"] = _pct(mod_rated, _modulating_base(req))
        status = Status.OK if mod_rated >= mod_need else Status.FAIL
        m.checks.append(Check("Low torque", status,
                              f"모듈레이팅 {rated} {'≥' if status is Status.OK else '<'} {mod_need:.1f} N·m", "MA-KR-2025 p.4"))

    def _time_check(self, m: Match, req: Requirement, t: float, minimum: float | None = None) -> None:
        m.values["StrokeTimeResult"] = t
        relax = req.settings.match_torque_only
        if minimum is not None and t < minimum:
            m.checks.append(Check("Stroke time", Status.CHECK if relax else Status.FAIL,
                                  f"{t:.1f} s < 기어 조합 최소 {fmt(minimum)} s", "ISG-2026 p.61"))
        window = req.stroke_time_window
        if window is None:
            m.checks.append(Check("Stroke time", Status.CLARIFY, "Stroke time 요구가 없다 — 시간으로 거르지 않았다"))
            return
        lo, hi = window
        inside = lo <= t <= hi
        m.checks.append(Check("Stroke time", Status.OK if inside else (Status.CHECK if relax else Status.FAIL),
                              f"{t:.1f} s, 허용 {lo:.1f}–{hi:.1f} s"))

    def _stroke(self, m: Match, req: Requirement, source: str) -> None:
        """작동시간 = 액추에이터 회전수 ÷ rpm × 60 — 직결은 밸브 turns, 기어는 기어 입력 회전수 (ISG p.69–70 · 80–81)."""
        combo, sp = m.combo, m.speed
        turns = req.line.number_of_turns
        turns_in = combo.input_turns(turns)
        if turns_in is None:
            m.checks.append(Check("Stroke time", Status.CLARIFY, "Turns가 없어 작동시간을 계산할 수 없다"))
            return
        t = turns_in / sp.rpm * 60
        m.trace.append(TraceLine("작동시간", f"{combo.input_turns_expr(turns)} ÷ {fmt(sp.rpm)} rpm × 60", f"{t:.1f} s", source))
        self._time_check(m, req, t, combo.min_stroke_s)

    def _thrust_check(self, m: Match, req: Requirement, rated: float, where: str, blank: str, source: str | None) -> None:
        """요구 추력 ≤ 추력 한도(액추에이터 thrust 베이스 또는 베벨기어), resultant thrust (ISG p.67–72 · p.84–85, SST로 확인)."""
        v = m.values
        capacity = m.combo.thrust_capacity()
        v["CbRatedThrust"] = capacity
        need = req.required_seating_thrust_kn
        if not need:  # 빈 칸(미확인) 또는 실제 0 kN(추력 요구 없음) — 0을 '요구 있음'으로 보지 않는다
            return
        if req.coupling_type != "thrust":
            m.checks.append(Check("Low thrust", Status.FAIL, "추력 요구가 있는데 non-thrust 베이스다"))
        elif capacity is None:
            m.checks.append(Check("Low thrust", Status.NOT_EVALUABLE, blank))
        else:
            m.trace.append(TraceLine("요구 추력", _sf_expr(req.line.seating_thrust_kn, req.thrust_safety_factor_pct,
                                                         req.included_safety_factor_pct), f"{need:.1f} kN", "ISG-2026 p.54–55"))
            v["RatedThrustSafetyFactorResult"] = _pct(capacity, req.line.seating_thrust_kn)
            ok = capacity >= need
            m.checks.append(Check("Low thrust", Status.OK if ok else Status.FAIL,
                                  f"{where} {fmt(capacity)} {'≥' if ok else '<'} {need:.1f} kN", source))
            if req.included_safety_factor_pct:
                m.checks.append(Check("Low thrust", Status.CHECK,
                                      f"추력에도 Included {shown(req.included_safety_factor_pct)}%를 적용했다 — "
                                      "밸브메이커가 추력 값에도 SF를 넣었는지 확인한다", "ISG-2026 p.55"))
        if req.line.seating_torque_nm:
            resultant = req.line.seating_thrust_kn * rated / req.line.seating_torque_nm
            v["ResultantThrustResult"] = resultant
            m.trace.append(TraceLine("Resultant thrust",
                                     f"{shown(req.line.seating_thrust_kn)} × {fmt(round(rated, 1))} ÷ {shown(req.line.seating_torque_nm)}",
                                     f"{resultant:.1f} kN", "ISG-2026 p.67–72"))
            if capacity is not None and resultant > capacity:
                m.checks.append(Check("Resultant thrust", Status.CHECK,
                                      f"토크 스위치를 정격까지 쓰면 추력 {resultant:.1f} kN > {where} {fmt(capacity)} kN — 설정 토크를 낮춘다",
                                      "ISG-2026 p.67–72"))

    def _flange_check(self, m: Match, req: Requirement, what: str) -> None:
        """출력 플랜지 (RQM p.98: Adaption allowed면 어댑터로, Match torque only면 플랜지를 보지 않고 경고만)."""
        want, s = req.settings.output_flange, req.settings
        if not want:
            return
        offered = m.combo.offered_flanges
        if want in offered:
            m.checks.append(Check("Adaption", Status.OK, f"{want} = {what} 플랜지"))
        elif s.allow_adaption:
            m.checks.append(Check("Adaption", Status.CHECK, f"{want} ≠ {', '.join(offered) or '미확인'} — 어댑터가 필요하다"))
        elif s.match_torque_only:
            m.checks.append(Check("Adaption", Status.CHECK, f"{want} ≠ {', '.join(offered) or '미확인'} — Match torque only라 경고만",
                                  "ISG-2026 p.98"))
        else:
            m.checks.append(Check("Adaption", Status.FAIL, f"{want} ≠ {', '.join(offered) or '미확인'}"))

    def _weights(self, m: Match) -> None:
        a, g, total = m.combo.weights()
        m.values.update({"ActuatorWeight": a, "CbWeight": total})
        if m.gearbox is not None:
            m.values["GearboxWeight"] = g

    # ── Multi-turn 직결 ──
    def _evaluate_direct(self, m: Match, req: Requirement) -> bool:
        sp, base, v = m.speed, m.base, m.values
        got = self._actuator_torque(m)
        if got is None:
            return False
        rated, motor_t = got
        self._torque_check(m, req, m.combo.rated_torque(rated), m.combo.rated_torque(motor_t))
        mod_rated = m.combo.modulating_torque(rated)
        self._modulating_check(m, req, mod_rated, f"{fmt(rated)} × 50%", 1)

        # 추력 (thrust 베이스) · resultant thrust
        self._thrust_check(m, req, rated, "베이스", f"{sp.size} 베이스 최대 추력이 비었다 (NOAH 기술)", base.source)

        v.update({"CbOutputRPM": m.combo.output_rpm, "ActuatorSpeedRPM": sp.rpm, "GearboxRatio": 1.0})
        self._stroke(m, req, "ISG-2026 p.69–70")

        # 커플링 치수 (SST Coupling Max/Min dimension) — 베이스의 스템(thrust) · 보어(key)
        dim = req.line.coupling_dimension_mm
        if dim is not None:
            mx, mn = base.dim_max, base.dim_min
            if mx is None:
                m.checks.append(Check("Coupling dimension", Status.CHECK, f"{base.name} 최대 치수 미확인 (NOAH 기술)"))
            else:
                ok = dim <= mx and (mn is None or dim >= mn)
                status = Status.OK if ok else (Status.CHECK if req.settings.match_torque_only else Status.FAIL)
                m.checks.append(Check("Coupling dimension", status,
                                      f"{fmt(dim)} mm, {base.name} 허용 {fmt(mn) if mn else '-'}–{fmt(mx)} mm", base.source))

        self._flange_check(m, req, sp.size)
        self._weights(m)
        v["Flange"] = m.model.flange
        return True

    # ── 액추에이터 + 삼보 기어: part-turn 웜 (ISG p.80–81) · multi-turn 베벨 (ISG p.81, p.84–85) ──
    def _evaluate_geared(self, m: Match, req: Requirement) -> bool:
        """밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력).

        - 필요 입력 = 요구 토크 ÷ MA ≤ 기어 최대 입력 (ISG p.80–81).
        - 입력 회전 · 최소 작동시간 · 추력 · 스템 한도는 기어 종류가 정한다(WormGearbox · BevelGearbox).
        - 기어 입력이 액추에이터 key 베이스에 맞는지(짝)는 ActuatorModel.mates가 정한다 — 값이 비면 ⚠ 미확인.
        """
        combo, sp, g, v = m.combo, m.speed, m.gearbox, m.values
        assert isinstance(combo, GearedDrive) and g is not None
        got = self._actuator_torque(m)
        if got is None:
            return False
        act_t, motor_t = got
        ma, g_in, g_out = g.ma, g.input_limit, g.output_limit
        missing = [n for n, x in (("MA", ma), ("최대 출력", g_out), g.turn_basis()) if x is None]
        if missing:
            m.checks.append(Check("Low torque", Status.NOT_EVALUABLE, f"{g.name} {', '.join(missing)}가 비었다 (삼보)", g.perf_source))
            return False
        rated = combo.rated_torque(act_t)
        v.update({"GearboxName": g.name, "GearboxRatio": g.ratio_value, "GearboxMechanicalAdvantage": ma,
                  "GearboxRatedTorque": g_out, "ActuatorSpeedRPM": sp.rpm})
        m.trace.append(TraceLine("밸브 쪽 정격 (CbRatedTorque)",
                                 f"min({fmt(combo.usable_input(act_t))} × MA {fmt(ma)}, 기어 최대 출력 {fmt(g_out)})",
                                 f"{rated:.0f} N·m", g.perf_source))
        self._torque_check(m, req, rated, combo.rated_torque(motor_t))

        # 기어 입력 한도 (ISG p.80–81: 입력 토크 = 밸브 토크 ÷ MA)
        need = req.required_seating_torque_nm
        if g_in is None:
            m.checks.append(Check("Gearbox", Status.CHECK, f"{g.name} 최대 입력 토크 미확인 (삼보)", g.perf_source))
        else:
            if need is not None:
                need_in = need / ma
                m.trace.append(TraceLine("기어 입력 토크", f"{need:.1f} ÷ MA {fmt(ma)}", f"{need_in:.1f} N·m (최대 {fmt(g_in)})",
                                         "ISG-2026 p.80–81"))
                if need_in > g_in:
                    m.checks.append(Check("Gearbox", Status.FAIL, f"필요 입력 {need_in:.1f} > {g.name} 최대 입력 {fmt(g_in)} N·m"))
            if act_t > g_in:
                m.checks.append(Check("Gearbox", Status.CHECK,
                                      f"액추에이터 최대 {fmt(act_t)} > {g.name} 최대 입력 {fmt(g_in)} N·m — 토크 스위치를 최대 입력 이하로 설정",
                                      "ISG-2026 p.80–81"))

        mod_rated = combo.modulating_torque(act_t)
        self._modulating_check(m, req, mod_rated, f"min({fmt(act_t)} × 50% × MA {fmt(ma)}, {fmt(g_out)})", 0)

        # 추력 (베벨: 기어가 받는다)
        if combo.takes_thrust:
            v["GearboxRatedThrust"] = combo.thrust_capacity()
            self._thrust_check(m, req, rated, g.name, f"{g.name} 최대 추력이 비었다 (삼보)", g.perf_source)

        self._stroke(m, req, "ISG-2026 p.80–81")
        if combo.output_rpm is not None:
            v["CbOutputRPM"] = combo.output_rpm

        # 기어 입력이 액추에이터 key 베이스에 맞는가 (짝 — 입력 플랜지 · 축)
        mate = m.model.mates(g)
        if mate == MATE_UNKNOWN:
            m.checks.append(Check("Adaption", Status.CHECK, f"{sp.size} + {g.name} 입력 플랜지·축이 맞는지 미확인 (삼보)"))
        elif mate == MATE_NO:
            m.checks.append(Check("Adaption", Status.FAIL, f"{sp.size} + {g.name}은 붙일 수 없다 — 입력 플랜지·축이 key 베이스와 다르다",
                                  g.mount_source))

        # 밸브 스템 ≤ 기어 출력 (기어 종류가 정한다: 베벨 rising stem = TW, 그 밖 = 키 보어)
        limit, what, coupling = g.stem_limit(req.coupling_type)
        limit = num(limit)
        v.update({"CouplingType": coupling, "CouplingMaxDimension": limit})
        dim = req.line.coupling_dimension_mm
        if dim is not None:
            if limit is None:
                m.checks.append(Check("Coupling dimension", Status.CHECK, f"{g.name} {what} 미확인 (삼보)"))
            else:
                ok = dim <= limit
                status = Status.OK if ok else (Status.CHECK if req.settings.match_torque_only else Status.FAIL)
                m.checks.append(Check("Coupling dimension", status,
                                      f"{fmt(dim)} mm {'≤' if ok else '>'} {g.name} {what} {fmt(limit)} mm", g.mount_source))

        self._flange_check(m, req, g.name)
        self._weights(m)
        v["Flange"] = ", ".join(g.output_flanges) or None
        return True

    # ── 공통: 전원 · 외함 · starts · MAST · 순위 가격 ──
    def _common(self, m: Match, req: Requirement) -> None:
        model, sp, s = m.model, m.speed, req.settings
        add = m.checks.append
        needed = set(req.required_option_codes)  # 순위 가격 · 구성 기본값에 들어갈 옵션
        if s.voltage_v is not None:
            name = f"{fmt(s.voltage_v)}-{s.phase}-{s.frequency_hz}"
            m.values["PowerSupplyName"] = name
            supply = model.supply
            avail = supply.availability(s.voltage_v, s.phase, s.frequency_hz)
            if avail == "N":
                add(Check("Power supply", Status.FAIL, f"{name}은 {model.range} 전원 사양에 없다"))
            elif avail is None:
                add(Check("Power supply", Status.CHECK, f"{name} 가능 여부 미확인 (NOAH 기술)", supply.source))
            elif avail == "옵션":
                option = self.catalog.supply_option
                if not known(option):
                    add(Check("Power supply", Status.CHECK, f"{name}은 옵션 전원인데 필요한 옵션이 원본에 없다 (NOAH 기술)", supply.source))
                else:
                    needed.add(option)
                    has = self.catalog.availability(sp.size, option)
                    add(Check("Power supply", {"Y": Status.OK, "N": Status.FAIL}.get(has, Status.CHECK),
                              f"{name} 옵션 전원 — {option} 옵션이 필요하다 ({sp.size} {has or '가능 여부 미확인'})", supply.source))
            else:
                add(Check("Power supply", Status.OK, f"{name} {avail}", supply.source))
        m.values["RequiredOptions"] = tuple(sorted(o for o in needed if o in self.catalog.options))
        if s.enclosure_type == "Explosionproof":
            avail = self.catalog.availability(sp.size, "EXP")
            add(Check("Enclosure", {"Y": Status.OK, "N": Status.FAIL}.get(avail, Status.CHECK), f"방폭(EXP) 옵션 {avail or '미확인'}"))
            if m.gearbox is not None:
                add(Check("Enclosure", Status.CHECK, f"{m.gearbox.name} 방폭 여부 미확인 (삼보)"))
        if s.min_starts_per_hour:
            add(Check("Starts", Status.CHECK, f"요구 {fmt(s.min_starts_per_hour)}회/h — MA 최대 starts/hour 미확인 (NOAH 기술)"))
        self._mast_check(m, req)
        self._source_conflicts(m, req)
        m.rank_price = self.price_of(m)
        m.values["CbRankPrice"] = m.rank_price

    def _mast_check(self, m: Match, req: Requirement) -> None:
        """MAST (ISG p.56–57): multi-turn은 오작동 때 정격의 140% 이상에서 stall할 수 있어 MAST와는 stall을 비교한다
        (IQ·CKc 1.5배, 비지능형 2배). MA의 배수는 확인하지 못했다 → 2배로도 MAST 안이면 ✅, 아니면 ⚠ 확인필요.

        stall = 모터 최대 토크(× 기어 MA). 베이스 · 기어 출력 한도는 stall을 막지 못하므로 깎지 않는다.
        MAST 추력은 stall 토크가 낼 추력(밸브 추력 × stall ÷ 밸브 토크)과 비교한다.
        """
        line = req.line
        if line.mast_torque_nm is None and line.mast_thrust_kn is None:
            return
        motor_t, ma = m.speed.torque, m.combo.stall_ma
        if motor_t is None or ma is None:
            return
        lo, hi = (motor_t * ma * f for f in MAST_STALL_FACTORS)
        gear = f" × MA {fmt(ma)}" if m.gearbox else ""
        m.trace.append(TraceLine("Stall (MAST 비교)", f"모터 최대 {fmt(motor_t)}{gear} × 1.5–2", f"{lo:.0f}–{hi:.0f} N·m",
                                 "ISG-2026 p.56–57"))
        checks = []
        if line.mast_torque_nm is not None:
            checks.append(("N·m", lo, hi, line.mast_torque_nm))
        if line.mast_thrust_kn is not None and line.seating_thrust_kn and line.seating_torque_nm:
            per_nm = line.seating_thrust_kn / line.seating_torque_nm
            checks.append(("kN", lo * per_nm, hi * per_nm, line.mast_thrust_kn))
        for unit, s_lo, s_hi, mast in checks:
            if s_hi <= mast:
                m.checks.append(Check("MAST", Status.OK, f"stall 최대 {s_hi:.1f} ≤ MAST {fmt(mast)} {unit}", "ISG-2026 p.56–57"))
            else:
                m.checks.append(Check("MAST", Status.CHECK,
                                      f"stall {s_lo:.1f}–{s_hi:.1f} {unit} (1.5–2배, MA 배수 미확인) > MAST {fmt(mast)} {unit} — "
                                      "토크 스위치 설정과 밸브메이커 확인 (확인필요)", "ISG-2026 p.56–57"))

    def _source_conflicts(self, m: Match, req: Requirement) -> None:
        """계산에 쓴 원본 값에 열린 출처 충돌(Conflicts)이 있으면 ⚠ — 어느 문서 값을 쓸지 정하기 전까지 판정은 확인필요다."""
        s = req.settings
        model_columns = m.base.columns
        rows: list[tuple[str, str, tuple[str, ...]]] = [("ActuatorSpeeds", m.speed.row_key, SPEED_COLUMNS)]
        if m.gearbox is not None:
            rows.append(("Gearboxes", m.gearbox.name, GEAR_COLUMNS + (("output_flanges",) if s.output_flange else ())))
        elif s.output_flange:
            model_columns += ("flange",)
        if s.voltage_v is not None:
            model_columns += SupplyRange.COLUMNS
        rows.insert(1, ("Actuators", m.model.row_key, model_columns))
        for sheet, key, columns in rows:
            for c in self.catalog.open_conflicts(sheet, key, columns):
                m.checks.append(Check("Source conflict", Status.CHECK,
                                      f"{sheet} {key} {c.column}: {c.value_a} ({c.source_a}) / {c.value_b} ({c.source_b}) — 확인필요"))

    # ── 순위 (SST: 순위 가격 오름차순, 같으면 동순위 "=n") ──
    @staticmethod
    def rank(matches: list[Match], req: Requirement) -> None:
        """SST처럼 순위 가격(CbRankPrice) 오름차순이 먼저다. ⚠는 순위를 바꾸지 않고 열로만 보인다(docs/sst.md).

        Multi-turn에서 Requires gearbox가 Any이고 통과한 직결이 있으면 직결 묶음을 기어 조합보다 앞에 둔다
        (ISG p.84: 직결로 안 될 때 기어를 쓴다 — 사용자 결정 2026-12-02). 묶음 안에서는 가격 순이다.
        순위 가격이 없으면 정격 토크 → kW로 세운다(작은 것부터). 같은 순위(같은 가격) 안에서는 요구 작동시간에 가장
        가까운 것 → 판정 수준 → 문제 무게 → rpm 순이다. SST 안의 동순위 순서는 확인하지 못했다. 요구 시간에 가까운 것을
        먼저 두면 "허용 상한 안에서 가장 느린 속도"가 되어 NOAH 견적서 양식-2의 고른 속도와 맞는다(tests/test_form2.py).
        """
        target = req.line.stroke_time_s
        direct_first = (req.required_turn_type == "Multi" and req.requires_gearbox == "Any"
                        and any(m.gearbox is None for m in matches))

        def group(m: Match) -> int:
            return 1 if direct_first and m.gearbox is not None else 0

        def penalty(m: Match) -> int:
            return sum(c.status.severity for c in m.checks)

        def key(m: Match) -> tuple:
            known_price = m.rank_price is not None
            price = m.rank_price if known_price else float("inf")
            size_key = (0, 0) if known_price else (m.values.get("CbRatedTorque", 0), m.speed.motor_kw)
            closeness = abs(m.values.get("StrokeTimeResult", 0) - target) if target else 0
            return (group(m), price, *size_key, closeness, m.status.severity, penalty(m), m.speed.rpm)

        matches.sort(key=key)

        def tier(m: Match) -> tuple:
            if m.rank_price is not None:
                return (group(m), m.rank_price)
            return (group(m), m.values.get("CbRatedTorque"), m.speed.motor_kw)

        groups: dict[tuple, int] = {}
        for i, m in enumerate(matches):
            groups.setdefault(tier(m), i + 1)
        sizes: dict[tuple, int] = {}
        for m in matches:
            sizes[tier(m)] = sizes.get(tier(m), 0) + 1
        for m in matches:
            t = tier(m)
            m.rank = (f"={groups[t]}" if sizes[t] > 1 else str(groups[t]))
