"""조합 거르기와 순위 — SST Matching (docs/sst.md)과 AX2009 RQM Warnings (docs/rqm.md).

- 후보 = 조합(SST Combination). 세 가지다.
  - Multi-turn 밸브: MA·MS 직결 (thrust 또는 non-thrust 베이스)
  - Multi-turn 밸브: MA·MS + 삼보 베벨기어 (ISG p.81, p.84–85). 추력과 스템은 기어가 받는다
  - Part-turn 밸브: MA·MS + 삼보 웜기어
  - 기어 조합에서 액추에이터는 non-thrust 베이스로 기어 입력축을 돌린다(MA 카탈로그 2025 p.9).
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

from sizing.domain.catalog import Catalog, Coupling, Gearbox, Speed, fmt
from sizing.domain.requirement import Requirement
from sizing.domain.status import Status, worst
from sizing.domain.values import NA, known

MODULATING_TORQUE_FACTOR = 0.5  # MA 카탈로그 2025 p.4 각주: 비례제어 모델은 최대 토크의 50% 미만으로 선정
GEAR_MIN_STROKE_S = 5.0  # ISG p.61: multi-turn + part-turn 기어 조합은 최소 5초 (사이징 툴이 막는다)
PART_TURN_ANGLE = 90.0
MAST_STALL_FACTORS = (1.5, 2.0)  # ISG p.56–57: MAST와 비교하는 stall 배수 — IQ·CKc 1.5, 비지능형 2. MA는 미확인

# 엔진이 계산에 쓰는 원본 열 — 이 열에 열린 출처 충돌이 있으면 ⚠ (CLAUDE.md: 문서끼리 다르면 Conflicts)
SPEED_COLUMNS = ("max_torque_nm", "rpm")
COUPLING_COLUMNS = ("max_torque_nm", "max_thrust_kn", "max_dim_mm", "min_dim_mm")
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
    """조합 하나와 그 계산 값 (SST SelectedMatchedProduct)."""

    speed: Speed
    coupling: Coupling | None
    gearbox: Gearbox | None = None
    flange_note: str = ""
    checks: list[Check] = field(default_factory=list)
    trace: list[TraceLine] = field(default_factory=list)
    values: dict[str, Any] = field(default_factory=dict)
    rank_price: float | None = None
    rank: str = ""

    @property
    def status(self) -> Status:
        return worst([c.status for c in self.checks])

    @property
    def label(self) -> str:
        """SST Matching result 꼴 (예: MA01 0.4kW 19rpm / SBWG-35-1SM). 플랜지가 둘인 크기는 플랜지를 붙인다."""
        head = self.speed.label if not self.flange_note else self.speed.label.replace(" ", f"({self.flange_note}) ", 1)
        return head + (f" / {self.gearbox.name}" if self.gearbox else "")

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


def _num(v: Any) -> float | None:
    return float(v) if known(v) else None


def _shown(x: Any) -> str:
    """계산 근거에 보이는 줄 값 — kgf에서 바꾼 976.7333333333335 같은 값을 소수 셋째 자리까지만 적는다(계산은 원래 값으로 한다)."""
    return fmt(round(x, 3)) if isinstance(x, float) else fmt(x)


def _sf_expr(value: Any, required_pct: float, included_pct: float) -> str:
    """요구 값 식(계산 근거 줄). Included %가 있으면 두 SF를 겹치지 않는 식을 보인다(ISG p.55, with_safety_factor)."""
    if not included_pct:
        return f"{_shown(value)} × (1 + {_shown(required_pct)}%)"
    return f"max({_shown(value)}, {_shown(value)} ÷ (1 + {_shown(included_pct)}%) × (1 + {_shown(required_pct)}%))"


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
    """후보를 만들고 점검하고 순위를 매긴다."""

    def __init__(self, catalog: Catalog, price_of: PriceFn | None = None) -> None:
        self.catalog = catalog
        self.price_of = price_of or (lambda m: None)

    # ── 후보 ──
    def _couplings(self, size: str, coupling_type: str) -> list[tuple[Coupling | None, str]]:
        found = self.catalog.couplings_for(size, coupling_type)
        if not found:
            return [(None, "")]
        many = len({c.flange for c in found}) > 1
        return [(c, c.flange if many and c.flange else "") for c in found]

    def candidates(self, req: Requirement) -> tuple[list[Match], Counter]:
        s = req.settings
        screened: Counter = Counter()
        out: list[Match] = []
        rg = req.requires_gearbox
        if req.required_turn_type == "Multi":
            if rg != "Yes":
                for act in self.catalog.sizes_in(s.actuator_ranges):
                    for coupling, note in self._couplings(act.size, req.coupling_type):
                        for speed in self.catalog.speeds_for(act.size, s.phase, s.frequency_hz):
                            out.append(Match(speed, coupling, None, note))
            if rg != "No":
                out += self._gear_candidates(req, "bevel", screened)
        elif req.required_turn_type == "Part" and rg != "No":
            out += self._gear_candidates(req, "worm", screened)
        return out, screened

    def _gear_candidates(self, req: Requirement, gear_type: str, screened: Counter) -> list[Match]:
        """액추에이터(non-thrust 베이스) × 속도 × 기어. 확실히 안 되는 조합은 평가 전에 거르고 이유별로 센다."""
        s = req.settings
        gears = self.catalog.gearboxes_of(gear_type, s.gearbox_ranges)
        out: list[Match] = []
        for act in self.catalog.sizes_in(s.actuator_ranges):
            for coupling, note in self._couplings(act.size, "non-thrust"):
                for speed in self.catalog.speeds_for(act.size, s.phase, s.frequency_hz):
                    for gear in gears:
                        reason = self._screen_gear(speed, gear, req)
                        if reason:
                            screened[reason] += 1
                        else:
                            out.append(Match(speed, coupling, gear, note))
        return out

    @staticmethod
    def _gear_input_turns(g: Gearbox, req: Requirement) -> float | None:
        """기어 입력(= 액추에이터) 회전수 (ISG p.80–81).

        웜(part-turn): Turns to close × 회전각/90. 베벨(multi-turn): 밸브 turns × 비. 값이 비면 None.
        """
        if g.gear_type == "worm":
            ttc = _num(g.turns_to_close)
            return None if ttc is None else ttc * PART_TURN_ANGLE / 90
        ratio, turns = _num(g.ratio), req.line.number_of_turns
        return None if ratio is None or turns is None else turns * ratio

    def _screen_gear(self, sp: Speed, g: Gearbox, req: Requirement) -> str | None:
        """확실히 안 되는 조합을 평가 전에 거른다(이유별로 센다). 값이 비면 거르지 않고 평가에 맡긴다.

        토크는 모터 최대로 본다 — 베이스 '최대토크'는 뜻이 확인필요라(DESIGN 확인할 것 7) 거르지 않고 평가에서 ⚠로 본다.
        """
        combo = self.catalog.combination(sp.size, g.name)
        if combo is not None and combo.get("allowed") == "N":
            return "붙일 수 없는 조합"
        act_t, ma, g_in, g_out = (_num(sp.max_torque_nm), _num(g.mech_advantage), _num(g.max_input_torque_nm),
                                  _num(g.max_output_torque_nm))
        if None in (act_t, ma, g_out):
            return None
        need = req.required_seating_torque_nm
        if need is not None:
            usable = min(act_t, g_in) if g_in is not None else act_t
            if min(usable * ma, g_out) < need:
                return "토크 부족"
        thrust, g_f = req.required_seating_thrust_kn, _num(g.max_thrust_kn)
        if g.gear_type == "bevel" and thrust is not None and g_f is not None and g_f < thrust:
            return "추력 부족"
        turns_in = self._gear_input_turns(g, req)
        if turns_in is None or req.settings.match_torque_only:
            return None
        t = turns_in / sp.rpm * 60
        if g.gear_type == "worm" and t < GEAR_MIN_STROKE_S:
            return "작동시간 5초 미만"
        window = req.stroke_time_window
        if window and not (window[0] <= t <= window[1]):
            return "작동시간 구간 밖"
        return None

    # ── 한 줄 ──
    def match(self, req: Requirement) -> LineResult:
        issues = self.input_issues(req)
        candidates, screened = self.candidates(req)
        evaluated = [self.evaluate(m, req) for m in candidates]
        ok = [m for m in evaluated if m.status.selectable]
        rejected = [m for m in evaluated if not m.status.selectable]
        self.rank(ok, req)
        return LineResult(req.line.line_id, ok, rejected, issues, dict(screened))

    def input_issues(self, req: Requirement) -> list[str]:
        out = []
        s = req.settings
        for r in s.actuator_ranges:
            if not any(self.catalog.speeds_for(a.size, s.phase, s.frequency_hz) for a in self.catalog.sizes_in([r])):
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
        ok = self._geared(m, req) if m.gearbox else self._direct(m, req)
        if ok:
            self._common(m, req)
        return m

    # ── 액추에이터 토크 (모터 최대, 베이스 한도) ──
    def _actuator_torque(self, m: Match) -> tuple[float, float] | None:
        """(베이스 한도로 깎은 토크, 모터 최대 토크). 베이스 '최대토크'는 뜻이 확인필요라(DESIGN 확인할 것 7) 깎은 값으로
        계산하되, 판정이 그 값에 달리면 _torque_check가 ❌ 대신 ⚠로 둔다."""
        sp, cp = m.speed, m.coupling
        motor_t = _num(sp.max_torque_nm)
        if motor_t is None:
            m.checks.append(Check("Low torque", Status.NOT_EVALUABLE, f"{sp.label} 최대 토크가 비었다 (NOAH 기술)", sp.source))
            return None
        base_t = _num(cp.max_torque_nm) if cp else None
        act_t = min(motor_t, base_t) if base_t is not None else motor_t
        m.trace.append(TraceLine("액추에이터 토크",
                                 f"모터 최대 {fmt(motor_t)}" + (f", {cp.name} 최대 {fmt(base_t)} 중 작은 값" if base_t is not None else ""),
                                 f"{fmt(act_t)} N·m", sp.source))
        if cp is not None and base_t is None:
            m.checks.append(Check("Low torque", Status.CHECK, f"{cp.name} 최대 토크 미확인 — 모터 최대 토크로 봤다 (NOAH 기술)",
                                  cp.source))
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
                                  "베이스 '최대토크'의 뜻 확인필요 (DESIGN 확인할 것 7)", m.coupling.source if m.coupling else None))
        else:
            short = (need - rated) / need * 100
            m.checks.append(Check("Low torque", Status.FAIL, f"{rated:.0f} < {need:.1f} N·m ({short:.1f}% 모자람)"))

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

    def _thrust_check(self, m: Match, req: Requirement, rated: float, capacity: float | None, where: str,
                      blank: str, source: str | None) -> None:
        """요구 추력 ≤ 추력 한도(액추에이터 thrust 베이스 또는 베벨기어), resultant thrust (ISG p.67–72 · p.84–85, SST로 확인)."""
        v = m.values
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
                                      f"추력에도 Included {_shown(req.included_safety_factor_pct)}%를 적용했다 — "
                                      "밸브메이커가 추력 값에도 SF를 넣었는지 확인한다", "ISG-2026 p.55"))
        if req.line.seating_torque_nm:
            resultant = req.line.seating_thrust_kn * rated / req.line.seating_torque_nm
            v["ResultantThrustResult"] = resultant
            m.trace.append(TraceLine("Resultant thrust",
                                     f"{_shown(req.line.seating_thrust_kn)} × {fmt(round(rated, 1))} ÷ {_shown(req.line.seating_torque_nm)}",
                                     f"{resultant:.1f} kN", "ISG-2026 p.67–72"))
            if capacity is not None and resultant > capacity:
                m.checks.append(Check("Resultant thrust", Status.CHECK,
                                      f"토크 스위치를 정격까지 쓰면 추력 {resultant:.1f} kN > {where} {fmt(capacity)} kN — 설정 토크를 낮춘다",
                                      "ISG-2026 p.67–72"))

    def _flange_check(self, m: Match, req: Requirement, offered: tuple[str, ...], what: str) -> None:
        """출력 플랜지 (RQM p.98: Adaption allowed면 어댑터로, Match torque only면 플랜지를 보지 않고 경고만)."""
        want, s = req.settings.output_flange, req.settings
        if not want:
            return
        if want in offered:
            m.checks.append(Check("Adaption", Status.OK, f"{want} = {what} 플랜지"))
        elif s.allow_adaption:
            m.checks.append(Check("Adaption", Status.CHECK, f"{want} ≠ {', '.join(offered) or '미확인'} — 어댑터가 필요하다"))
        elif s.match_torque_only:
            m.checks.append(Check("Adaption", Status.CHECK, f"{want} ≠ {', '.join(offered) or '미확인'} — Match torque only라 경고만",
                                  "ISG-2026 p.98"))
        else:
            m.checks.append(Check("Adaption", Status.FAIL, f"{want} ≠ {', '.join(offered) or '미확인'}"))

    # ── Multi-turn 직결 ──
    def _direct(self, m: Match, req: Requirement) -> bool:
        sp, cp, act = m.speed, m.coupling, self.catalog.actuators.get(m.speed.size)
        v = m.values
        got = self._actuator_torque(m)
        if got is None:
            return False
        rated, motor_t = got
        self._torque_check(m, req, rated, motor_t)

        # 모듈레이팅 (MA 카탈로그 2025 p.4 각주: 최대 토크의 50% 미만)
        mod_rated = rated * MODULATING_TORQUE_FACTOR
        v["CbRatedModulatingTorque"] = mod_rated
        need = req.required_seating_torque_nm
        if req.modulating_duty:
            mod_need = _modulating_need(req)
            if mod_need is not None:
                m.trace.append(TraceLine("모듈레이팅 정격", f"{fmt(rated)} × 50%", f"{mod_rated:.1f} N·m", "MA-KR-2025 p.4"))
                v["ModulatingTorqueSafetyFactorResult"] = _pct(mod_rated, _modulating_base(req))
                status = Status.OK if mod_rated >= mod_need else Status.FAIL
                m.checks.append(Check("Low torque", status,
                                      f"모듈레이팅 {mod_rated:.1f} {'≥' if status is Status.OK else '<'} {mod_need:.1f} N·m",
                                      "MA-KR-2025 p.4"))

        # 추력 (thrust 베이스) · resultant thrust
        self._thrust_check(m, req, rated, _num(cp.max_thrust_kn) if cp else None, "베이스",
                           f"{sp.size} 베이스 최대 추력이 비었다 (NOAH 기술)", cp.source if cp else None)

        # 작동시간 = turns ÷ rpm × 60 (ISG p.69–70)
        turns = req.line.number_of_turns
        v.update({"CbOutputRPM": sp.rpm, "ActuatorSpeedRPM": sp.rpm, "GearboxRatio": 1.0})
        if turns is None:
            m.checks.append(Check("Stroke time", Status.CLARIFY, "Turns가 없어 작동시간을 계산할 수 없다"))
        else:
            t = turns / sp.rpm * 60
            m.trace.append(TraceLine("작동시간", f"{_shown(turns)} turns ÷ {fmt(sp.rpm)} rpm × 60", f"{t:.1f} s", "ISG-2026 p.69–70"))
            self._time_check(m, req, t)

        # 커플링 치수 (SST Coupling Max/Min dimension)
        dim = req.line.coupling_dimension_mm
        if dim is not None:
            if cp is None:
                m.checks.append(Check("Coupling dimension", Status.NOT_EVALUABLE, f"{sp.size} {req.coupling_type} 베이스 값이 없다"))
            else:
                mx, mn = _num(cp.max_dim_mm), _num(cp.min_dim_mm)
                if mx is None:
                    m.checks.append(Check("Coupling dimension", Status.CHECK, f"{cp.name} 최대 치수 미확인 (NOAH 기술)"))
                else:
                    ok = dim <= mx and (mn is None or dim >= mn)
                    status = Status.OK if ok else (Status.CHECK if req.settings.match_torque_only else Status.FAIL)
                    m.checks.append(Check("Coupling dimension", status,
                                          f"{fmt(dim)} mm, {cp.name} 허용 {fmt(mn) if mn else '-'}–{fmt(mx)} mm", cp.source))

        self._flange_check(m, req, (cp.flange,) if cp and cp.flange else (act.flanges if act else ()), sp.size)
        v["CbWeight"] = _num(act.weight_kg) if act else None
        v["ActuatorWeight"] = v["CbWeight"]
        v["Flange"] = cp.flange if cp and cp.flange else (", ".join(act.flanges) if act else None)
        return True

    # ── 액추에이터 + 삼보 기어: part-turn 웜 (ISG p.80–81) · multi-turn 베벨 (ISG p.81, p.84–85) ──
    def _geared(self, m: Match, req: Requirement) -> bool:
        """밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력).

        - 필요 입력 = 요구 토크 ÷ MA ≤ 기어 최대 입력 (ISG p.80–81).
        - 입력 회전 = 웜: Turns to close × 각도/90 · 베벨: 밸브 turns × 비. 작동시간 = 입력 회전 ÷ rpm × 60.
          웜 조합은 최소 5초다(ISG p.61). 베벨에는 이 규칙이 없다.
        - 베벨은 추력을 기어가 받는다: 요구 추력·resultant thrust ≤ 기어 최대 추력 (ISG p.84–85).
          스템은 rising stem(thrust)이면 TW(나사 스템 최대), 아니면 KEY 보어와 비교한다(삼보 카탈로그 2020 p.184–191).
        """
        sp, g, act = m.speed, m.gearbox, self.catalog.actuators.get(m.speed.size)
        v = m.values
        bevel = g.gear_type == "bevel"
        got = self._actuator_torque(m)
        if got is None:
            return False
        act_t, motor_t = got
        ma, g_in, g_out, ratio, ttc = (_num(g.mech_advantage), _num(g.max_input_torque_nm), _num(g.max_output_torque_nm),
                                       _num(g.ratio), _num(g.turns_to_close))
        needed = (("MA", ma), ("최대 출력", g_out)) + ((("비", ratio),) if bevel else (("Turns to close", ttc),))
        missing = [n for n, x in needed if x is None]
        if missing:
            m.checks.append(Check("Low torque", Status.NOT_EVALUABLE, f"{g.name} {', '.join(missing)}가 비었다 (삼보)", g.perf_source))
            return False
        usable = min(act_t, g_in) if g_in is not None else act_t
        rated = min(usable * ma, g_out)
        v.update({"GearboxName": g.name, "GearboxRatio": ratio, "GearboxMechanicalAdvantage": ma,
                  "GearboxRatedTorque": g_out, "ActuatorSpeedRPM": sp.rpm})
        m.trace.append(TraceLine("밸브 쪽 정격 (CbRatedTorque)",
                                 f"min({fmt(usable)} × MA {fmt(ma)}, 기어 최대 출력 {fmt(g_out)})", f"{rated:.0f} N·m", g.perf_source))
        uncapped = min((min(motor_t, g_in) if g_in is not None else motor_t) * ma, g_out)
        self._torque_check(m, req, rated, uncapped)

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

        # 모듈레이팅: 액추에이터 토크의 50% (MA 카탈로그 p.4 각주)를 기어로 올린다
        mod_rated = min(min(act_t * MODULATING_TORQUE_FACTOR, g_in if g_in is not None else act_t) * ma, g_out)
        v["CbRatedModulatingTorque"] = mod_rated
        if req.modulating_duty:
            mod_need = _modulating_need(req)
            if mod_need is not None:
                m.trace.append(TraceLine("모듈레이팅 정격", f"min({fmt(act_t)} × 50% × MA {fmt(ma)}, {fmt(g_out)})",
                                         f"{mod_rated:.0f} N·m", "MA-KR-2025 p.4"))
                v["ModulatingTorqueSafetyFactorResult"] = _pct(mod_rated, _modulating_base(req))
                status = Status.OK if mod_rated >= mod_need else Status.FAIL
                m.checks.append(Check("Low torque", status,
                                      f"모듈레이팅 {mod_rated:.0f} {'≥' if status is Status.OK else '<'} {mod_need:.1f} N·m",
                                      "MA-KR-2025 p.4"))

        # 추력 (베벨: 기어가 받는다)
        if bevel:
            g_f = _num(g.max_thrust_kn)
            v["GearboxRatedThrust"] = g_f
            self._thrust_check(m, req, rated, g_f, g.name, f"{g.name} 최대 추력이 비었다 (삼보)", g.perf_source)

        # 작동시간
        turns_in = self._gear_input_turns(g, req)
        if turns_in is None:
            m.checks.append(Check("Stroke time", Status.CLARIFY, "Turns가 없어 작동시간을 계산할 수 없다"))
        else:
            t = turns_in / sp.rpm * 60
            expr = (f"{_shown(req.line.number_of_turns)} turns × 비 {fmt(ratio)} ÷ {fmt(sp.rpm)} rpm × 60" if bevel
                    else f"Turns to close {fmt(ttc)} ÷ {fmt(sp.rpm)} rpm × 60")
            m.trace.append(TraceLine("작동시간", expr, f"{t:.1f} s", "ISG-2026 p.80–81"))
            self._time_check(m, req, t, None if bevel else GEAR_MIN_STROKE_S)
        if bevel:
            v["CbOutputRPM"] = sp.rpm / ratio

        # 붙일 수 있는가 (Combinations 카드)
        combo = self.catalog.combination(sp.size, g.name)
        if combo is None:
            m.checks.append(Check("Adaption", Status.CHECK, f"{sp.size} + {g.name} 입력 플랜지·축이 맞는지 미확인 (삼보)"))
        elif combo.get("allowed") == "N":
            m.checks.append(Check("Adaption", Status.FAIL, f"{sp.size} + {g.name}은 붙일 수 없다", combo.get("source")))
        elif known(combo.get("adaption")):
            m.checks.append(Check("Adaption", Status.CHECK, f"어댑터 필요: {combo.get('adaption')}", combo.get("source")))

        # 밸브 스템 ≤ 기어 출력 (베벨 rising stem = TW, 그 밖 = 키 보어)
        threaded = bevel and req.coupling_type == "thrust"
        limit = _num(g.stem_max_mm if threaded else g.bore_max_mm)
        what = "나사 스템 최대(TW)" if threaded else ("KEY 보어 최대" if bevel else "보어 최대")
        v.update({"CouplingType": "thrust" if threaded else "non-thrust", "CouplingMaxDimension": limit})
        dim = req.line.coupling_dimension_mm
        if dim is not None:
            if limit is None:
                m.checks.append(Check("Coupling dimension", Status.CHECK, f"{g.name} {what} 미확인 (삼보)"))
            else:
                ok = dim <= limit
                status = Status.OK if ok else (Status.CHECK if req.settings.match_torque_only else Status.FAIL)
                m.checks.append(Check("Coupling dimension", status,
                                      f"{fmt(dim)} mm {'≤' if ok else '>'} {g.name} {what} {fmt(limit)} mm", g.mount_source))

        self._flange_check(m, req, g.output_flanges, g.name)
        a_w, g_w = (_num(act.weight_kg) if act else None), _num(g.weight_kg)
        v.update({"ActuatorWeight": a_w, "GearboxWeight": g_w, "CbWeight": (a_w + g_w) if a_w is not None and g_w is not None else None,
                  "Flange": ", ".join(g.output_flanges) or None})
        return True

    # ── 공통: 전원 · 외함 · starts · MAST · 순위 가격 ──
    def _common(self, m: Match, req: Requirement) -> None:
        sp, act, s = m.speed, self.catalog.actuators.get(m.speed.size), req.settings
        add = m.checks.append
        needed = set(req.required_option_codes)  # 순위 가격 · 구성 기본값에 들어갈 옵션
        if act is not None and s.voltage_v is not None:
            sup = self.catalog.supply(act.range or "", s.voltage_v, s.phase, s.frequency_hz)
            name = f"{fmt(s.voltage_v)}-{s.phase}-{s.frequency_hz}"
            m.values["PowerSupplyName"] = name
            if sup is None or sup.availability in ("N", NA):
                add(Check("Power supply", Status.FAIL, f"{name}은 {act.range} 전원 사양에 없다"))
            elif sup.availability is None:
                add(Check("Power supply", Status.CHECK, f"{name} 가능 여부 미확인 (NOAH 기술)", sup.source))
            elif sup.availability == "옵션":
                if not known(sup.option):
                    add(Check("Power supply", Status.CHECK, f"{name}은 옵션 전원인데 필요한 옵션이 원본에 없다 (NOAH 기술)", sup.source))
                else:
                    needed.add(sup.option)
                    avail = self.catalog.availability(sp.size, sup.option)
                    add(Check("Power supply", {"Y": Status.OK, "N": Status.FAIL}.get(avail, Status.CHECK),
                              f"{name} 옵션 전원 — {sup.option} 옵션이 필요하다 ({sp.size} {avail or '가능 여부 미확인'})", sup.source))
            else:
                add(Check("Power supply", Status.OK, f"{name} {sup.availability}", sup.source))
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
        motor_t = _num(m.speed.max_torque_nm)
        ma = _num(m.gearbox.mech_advantage) if m.gearbox else 1.0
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
        rows: list[tuple[str, str, tuple[str, ...]]] = [("ActuatorSpeeds", m.speed.row_key, SPEED_COLUMNS)]
        if m.coupling is not None:
            rows.append(("Couplings", m.coupling.name, COUPLING_COLUMNS))
        if m.gearbox is not None:
            rows.append(("Gearboxes", m.gearbox.name, GEAR_COLUMNS + (("output_flanges",) if s.output_flange else ())))
        elif s.output_flange:
            rows.append(("Actuators", m.speed.size, ("flanges",)))
        act = self.catalog.actuators.get(m.speed.size)
        if act is not None and s.voltage_v is not None:
            sup = self.catalog.supply(act.range or "", s.voltage_v, s.phase, s.frequency_hz)
            if sup is not None:
                rows.append(("PowerSupplies", sup.row_key, ("availability",)))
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
