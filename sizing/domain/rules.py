"""판정 규칙 — AX2009 RQM Warnings(docs/rqm.md)마다 규칙 객체 하나. 조합 하나를 평가할 때 `STEPS` 차례로 돈다.

- 규칙은 평가 중인 조합(`Evaluating`)을 보고 판정(Check) · 계산 근거(TraceLine) · 성능 값(Performance 필드)을 더한다.
- 어느 조합에 쓰이는지는 `kinds`(직결 · 기어)와 `applies`가 정한다. 값이 비어 평가할 수 없으면 앞 규칙이 평가를 멈춘다.
- `STEPS` 차례가 곧 판정 · 계산 근거 줄의 차례다 — 화면 · 데이터시트 · 엔진 스냅숏(tools/engine_snapshot.py)이 이 차례를 본다.
- 근거(Inside Sales Guide 쪽수 · NOAH · 삼보 문서)는 규칙 docstring과 판정 출처에 적는다.
"""

from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from functools import cached_property
from typing import Any, Callable, ClassVar

from sizing.domain.catalog import MATE_NO, MATE_UNKNOWN, ActuatorModel, Catalog, Gearbox, Speed, SupplyRange, fmt, known, num, shown
from sizing.domain.combination import Combination
from sizing.domain.evaluation import Check, CheckName, Evaluation, Performance, TraceLine
from sizing.domain.requirement import Requirement
from sizing.domain.status import Status

MAST_STALL_FACTORS = (1.5, 2.0)  # ISG p.56–57: MAST와 비교하는 stall 배수 — IQ·CKc 1.5, 비지능형 2. MA는 미확인

# 엔진이 계산에 쓰는 원본 열 — 이 열에 열린 출처 충돌이 있으면 ⚠ (CLAUDE.md: 문서끼리 다르면 Conflicts)
SPEED_COLUMNS = ("max_torque_nm", "rpm")
GEAR_COLUMNS = ("ratio", "mech_advantage", "max_input_torque_nm", "max_output_torque_nm", "max_thrust_kn", "turns_to_close",
                "bore_max_mm", "stem_max_mm")


def _sf_expr(value: Any, required_pct: float, included_pct: float) -> str:
    """요구 값 식(계산 근거 줄). Included %가 있으면 두 SF를 겹치지 않는 식을 보인다(ISG p.55, with_safety_factor)."""
    if not included_pct:
        return f"{shown(value)} × (1 + {shown(required_pct)}%)"
    return f"max({shown(value)}, {shown(value)} ÷ (1 + {shown(included_pct)}%) × (1 + {shown(required_pct)}%))"


def _pct(part: float | None, whole: float | None) -> float | None:
    if part is None or not whole:
        return None
    return part / whole * 100


@dataclass
class Evaluating:
    """평가 중인 조합 — 규칙이 판정 · 계산 근거 · 성능 값을 쌓는다. 끝나면 `finish`가 바뀌지 않는 Evaluation을 낸다."""

    combo: Combination
    req: Requirement
    catalog: Catalog
    price_of: Callable[[Any], float | None]
    checks: list[Check] = field(default_factory=list)
    trace: list[TraceLine] = field(default_factory=list)
    perf: dict[str, Any] = field(default_factory=dict)  # Performance 필드 이름 → 값
    needed_options: set[str] = field(default_factory=set)
    stopped: bool = False
    actuator_torque: float = 0.0  # 베이스 한도로 깎은 액추에이터 토크 (ActuatorTorque가 정한다)
    motor_torque: float = 0.0

    # 순위 가격(price_of)이 Evaluation처럼 읽는다
    @property
    def model(self) -> ActuatorModel:
        return self.combo.model

    @property
    def speed(self) -> Speed:
        return self.combo.speed

    @property
    def gearbox(self) -> Gearbox | None:
        return self.combo.gearbox

    @property
    def values(self) -> dict[str, Any]:
        """지금까지의 성능 값을 SST 이름으로 (Performance.as_sst와 같은 꼴)."""
        return {Performance.SST[k]: v for k, v in self.perf.items() if v is not None}

    @cached_property
    def rated(self) -> float:
        """밸브 쪽 정격 (CbRatedTorque) — ActuatorTorque가 액추에이터 토크를 정한 뒤에 읽는다."""
        return self.combo.rated_torque(self.actuator_torque)

    def check(self, name: str, status: Status, message: str, source: str | None = None) -> None:
        self.checks.append(Check(name, status, message, source))

    def explain(self, label: str, expr: str, result: str, source: str | None = None) -> None:
        self.trace.append(TraceLine(label, expr, result, source))

    def finish(self) -> Evaluation:
        return Evaluation(self.combo, tuple(self.checks), tuple(self.trace), Performance(**self.perf))


class Step(ABC):
    """평가의 한 걸음. kinds = 쓰이는 조합 (direct · geared). 요구에 따라 쓰일지가 갈리면 applies를 바꾼다."""

    kinds: ClassVar[tuple[str, ...]] = ("direct", "geared")

    def applies(self, ctx: Evaluating) -> bool:
        return True

    @property
    def conditional(self) -> bool:
        """applies를 바꾼 걸음인가 — 아니면 엔진이 묻지 않고 돈다."""
        return type(self).applies is not Step.applies

    @abstractmethod
    def apply(self, ctx: Evaluating) -> None:
        """판정 · 계산 근거 · 성능 값을 더한다. 평가를 멈추려면 ctx.stopped = True."""


class Rule(Step):
    """RQM Warning 하나 (name). 한 규칙이 다른 이름의 판정을 함께 낼 수 있다(예: Low thrust · Resultant thrust)."""

    name: ClassVar[str]


# ── 평가할 수 있는가 ─────────────────────────────────────────────

class ActuatorTorque(Rule):
    """액추에이터 토크 = min(모터 최대, 베이스 최대토크). 베이스 '최대토크'는 뜻이 확인필요라(DESIGN 확인할 것 7) 깎은 값으로
    계산하되, 판정이 그 값에 달리면 SeatingTorque가 ❌ 대신 ⚠로 둔다. 모터 최대 토크가 비면 평가할 수 없다."""

    name = CheckName.LOW_TORQUE

    def apply(self, ctx: Evaluating) -> None:
        sp, base = ctx.combo.speed, ctx.combo.base
        motor_t = sp.torque
        if motor_t is None:
            ctx.check(self.name, Status.NOT_EVALUABLE, f"{sp.label} 최대 토크가 비었다 (NOAH 기술)", sp.source)
            ctx.stopped = True
            return
        base_t = base.torque_limit
        act_t = min(motor_t, base_t) if base_t is not None else motor_t
        ctx.explain("액추에이터 토크",
                    f"모터 최대 {fmt(motor_t)}" + (f", {base.name} 최대 {fmt(base_t)} 중 작은 값" if base_t is not None else ""),
                    f"{fmt(act_t)} N·m", sp.source)
        if base_t is None:
            ctx.check(self.name, Status.CHECK, f"{base.name} 최대 토크 미확인 — 모터 최대 토크로 봤다 (NOAH 기술)", base.source)
        ctx.actuator_torque, ctx.motor_torque = act_t, motor_t


class GearData(Rule):
    """기어 성능 값 — MA · 최대 출력 · 회전수를 정하는 값(웜 Turns to close · 베벨 비)이 비면 평가할 수 없다.
    밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력) (ISG p.80–81)."""

    name = CheckName.LOW_TORQUE
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        g = ctx.combo.gearbox
        missing = [n for n, x in (("MA", g.ma), ("최대 출력", g.output_limit), g.turn_basis()) if x is None]
        if missing:
            ctx.check(self.name, Status.NOT_EVALUABLE, f"{g.name} {', '.join(missing)}가 비었다 (삼보)", g.perf_source)
            ctx.stopped = True
            return
        ctx.explain("밸브 쪽 정격 (CbRatedTorque)",
                    f"min({fmt(ctx.combo.usable_input(ctx.actuator_torque))} × MA {fmt(g.ma)}, 기어 최대 출력 {fmt(g.output_limit)})",
                    f"{ctx.rated:.0f} N·m", g.perf_source)


class CombinationValues(Step):
    """조합에서 바로 나오는 성능 값 (rpm · 기어 값 · 무게 · 플랜지 · 기어 조합의 커플링) — 평가할 수 있을 때만 넣는다."""

    def apply(self, ctx: Evaluating) -> None:
        ctx.perf.update(ctx.combo.performance_values(ctx.req.coupling_type))


# ── 토크 ───────────────────────────────────────────────────────

class SeatingTorque(Rule):
    """요구 토크 ≤ 밸브 쪽 정격. 요구 토크는 지정된 SF만 더하고, 밸브 토크에 들어 있는 SF(Included %)와 겹치지 않는다
    (ISG p.54–55, requirement.with_safety_factor). 베이스 한도로 깎지 않은 정격으로는 되면 ⚠(베이스 '최대토크' 뜻 확인필요)."""

    name = CheckName.LOW_TORQUE

    def apply(self, ctx: Evaluating) -> None:
        req, rated = ctx.req, ctx.rated
        uncapped = ctx.combo.rated_torque(ctx.motor_torque)
        need = req.required_seating_torque_nm
        ctx.perf["rated_torque"] = rated
        if need is None:
            ctx.check(self.name, Status.CLARIFY, "Valve required torque가 없다")
            return
        ctx.explain("요구 토크", _sf_expr(req.line.seating_torque_nm, req.seating_safety_factor_pct, req.included_safety_factor_pct),
                    f"{need:.1f} N·m", "ISG-2026 p.54–55")
        ctx.perf["seating_pct"] = _pct(rated, req.line.seating_torque_nm)
        if rated >= need:
            ctx.check(self.name, Status.OK, f"{rated:.0f} ≥ {need:.1f} N·m")
        elif uncapped >= need:
            ctx.check(self.name, Status.CHECK,
                      f"베이스 최대 토크로 깎으면 {rated:.0f} < {need:.1f} N·m, 모터 최대로는 {uncapped:.0f} N·m — "
                      "베이스 '최대토크'의 뜻 확인필요 (DESIGN 확인할 것 7)", ctx.combo.base.source)
        else:
            short = (need - rated) / need * 100
            ctx.check(self.name, Status.FAIL, f"{rated:.0f} < {need:.1f} N·m ({short:.1f}% 모자람)")


class GearboxInput(Rule):
    """기어 입력 한도 (ISG p.80–81): 필요 입력 = 요구 토크 ÷ MA ≤ 기어 최대 입력. 액추에이터 토크가 최대 입력보다 크면
    토크 스위치를 최대 입력 이하로 설정한다."""

    name = CheckName.GEARBOX
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        g, need = ctx.combo.gearbox, ctx.req.required_seating_torque_nm
        g_in, ma = g.input_limit, g.ma
        if g_in is None:
            ctx.check(self.name, Status.CHECK, f"{g.name} 최대 입력 토크 미확인 (삼보)", g.perf_source)
            return
        if need is not None:
            need_in = need / ma
            ctx.explain("기어 입력 토크", f"{need:.1f} ÷ MA {fmt(ma)}", f"{need_in:.1f} N·m (최대 {fmt(g_in)})", "ISG-2026 p.80–81")
            if need_in > g_in:
                ctx.check(self.name, Status.FAIL, f"필요 입력 {need_in:.1f} > {g.name} 최대 입력 {fmt(g_in)} N·m")
        if ctx.actuator_torque > g_in:
            ctx.check(self.name, Status.CHECK,
                      f"액추에이터 최대 {fmt(ctx.actuator_torque)} > {g.name} 최대 입력 {fmt(g_in)} N·m — 토크 스위치를 최대 입력 이하로 설정",
                      "ISG-2026 p.80–81")


class ModulatingTorque(Rule):
    """모듈레이팅 정격 ≥ 모듈레이팅 요구 (MA 카탈로그 2025 p.4 각주: 비례제어는 최대 토크의 50% 미만으로 선정).
    모듈레이팅 요구는 줄 값(0도 실제 0), 비면 시팅 요구다. % of Modulating의 분모는 SF를 넣기 전 밸브 값이다."""

    name = CheckName.LOW_TORQUE

    def apply(self, ctx: Evaluating) -> None:
        req = ctx.req
        mod_rated = ctx.combo.modulating_torque(ctx.actuator_torque)
        ctx.perf["rated_modulating_torque"] = mod_rated
        if not req.modulating_duty:
            return
        mod = req.required_modulating_torque_nm
        mod_need = req.required_seating_torque_nm if mod is None else mod
        if mod_need is None:
            return
        expr, digits = ctx.combo.modulating_expr(ctx.actuator_torque)
        rated = f"{mod_rated:.{digits}f}"
        ctx.explain("모듈레이팅 정격", expr, f"{rated} N·m", "MA-KR-2025 p.4")
        line = req.line
        ctx.perf["modulating_pct"] = _pct(mod_rated, line.seating_torque_nm if line.modulating_torque_nm is None
                                          else line.modulating_torque_nm)
        status = Status.OK if mod_rated >= mod_need else Status.FAIL
        ctx.check(self.name, status, f"모듈레이팅 {rated} {'≥' if status is Status.OK else '<'} {mod_need:.1f} N·m", "MA-KR-2025 p.4")


# ── 추력 · 시간 · 치수 · 플랜지 ─────────────────────────────────

class Thrust(Rule):
    """요구 추력 ≤ 추력 한도(직결 thrust 베이스 또는 베벨기어), resultant thrust (ISG p.67–72 · p.84–85, SST로 확인).
    추력 0 kN은 실제 0(추력 요구 없음)이다. 웜기어는 밸브 추력을 받지 않는다."""

    name = CheckName.LOW_THRUST

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.combo.takes_thrust

    def apply(self, ctx: Evaluating) -> None:
        req, rated = ctx.req, ctx.rated
        capacity = ctx.combo.thrust_capacity()
        where, blank, source = ctx.combo.thrust_support()
        ctx.perf["rated_thrust"] = capacity
        need = req.required_seating_thrust_kn
        if not need:  # 빈 칸(미확인) 또는 실제 0 kN(추력 요구 없음) — 0을 '요구 있음'으로 보지 않는다
            return
        if req.coupling_type != "thrust":
            ctx.check(self.name, Status.FAIL, "추력 요구가 있는데 non-thrust 베이스다")
        elif capacity is None:
            ctx.check(self.name, Status.NOT_EVALUABLE, blank)
        else:
            ctx.explain("요구 추력", _sf_expr(req.line.seating_thrust_kn, req.thrust_safety_factor_pct, req.included_safety_factor_pct),
                        f"{need:.1f} kN", "ISG-2026 p.54–55")
            ctx.perf["thrust_pct"] = _pct(capacity, req.line.seating_thrust_kn)
            ok = capacity >= need
            ctx.check(self.name, Status.OK if ok else Status.FAIL, f"{where} {fmt(capacity)} {'≥' if ok else '<'} {need:.1f} kN", source)
            if req.included_safety_factor_pct:
                ctx.check(self.name, Status.CHECK,
                          f"추력에도 Included {shown(req.included_safety_factor_pct)}%를 적용했다 — "
                          "밸브메이커가 추력 값에도 SF를 넣었는지 확인한다", "ISG-2026 p.55")
        if req.line.seating_torque_nm:
            resultant = req.line.seating_thrust_kn * rated / req.line.seating_torque_nm
            ctx.perf["resultant_thrust"] = resultant
            ctx.explain("Resultant thrust",
                        f"{shown(req.line.seating_thrust_kn)} × {fmt(round(rated, 1))} ÷ {shown(req.line.seating_torque_nm)}",
                        f"{resultant:.1f} kN", "ISG-2026 p.67–72")
            if capacity is not None and resultant > capacity:
                ctx.check(CheckName.RESULTANT_THRUST, Status.CHECK,
                          f"토크 스위치를 정격까지 쓰면 추력 {resultant:.1f} kN > {where} {fmt(capacity)} kN — 설정 토크를 낮춘다",
                          "ISG-2026 p.67–72")


class StrokeTime(Rule):
    """작동시간 = 액추에이터 회전수 ÷ rpm × 60 — 직결은 밸브 turns, 기어는 기어 입력 회전수 (ISG p.69–70 · 80–81).
    허용 = 요구 시간 × (1 − Time −%) … × (1 + Time +%) (SST). 기어 조합의 최소 시간(웜 5초, ISG p.61). Match torque only면
    시간은 경고만 한다(RQM p.98)."""

    name = CheckName.STROKE_TIME

    def apply(self, ctx: Evaluating) -> None:
        combo, req = ctx.combo, ctx.req
        turns = req.line.number_of_turns
        turns_in = combo.input_turns(turns)
        if turns_in is None:
            ctx.check(self.name, Status.CLARIFY, "Turns가 없어 작동시간을 계산할 수 없다")
            return
        t = turns_in / combo.speed.rpm * 60
        ctx.explain("작동시간", f"{combo.input_turns_expr(turns)} ÷ {fmt(combo.speed.rpm)} rpm × 60", f"{t:.1f} s", combo.stroke_source)
        ctx.perf["stroke_time"] = t
        relax, minimum = req.settings.match_torque_only, combo.min_stroke_s
        if minimum is not None and t < minimum:
            ctx.check(self.name, Status.CHECK if relax else Status.FAIL, f"{t:.1f} s < 기어 조합 최소 {fmt(minimum)} s", "ISG-2026 p.61")
        window = req.stroke_time_window
        if window is None:
            ctx.check(self.name, Status.CLARIFY, "Stroke time 요구가 없다 — 시간으로 거르지 않았다")
            return
        lo, hi = window
        inside = lo <= t <= hi
        ctx.check(self.name, Status.OK if inside else (Status.CHECK if relax else Status.FAIL), f"{t:.1f} s, 허용 {lo:.1f}–{hi:.1f} s")


class Pairing(Rule):
    """기어 입력이 액추에이터 key 베이스에 맞는가 (ActuatorModel.mates — 입력 플랜지 · 축). 값이 비면 ⚠ 미확인."""

    name = CheckName.ADAPTION
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        sp, g = ctx.combo.speed, ctx.combo.gearbox
        mate = ctx.combo.model.mates(g)
        if mate == MATE_UNKNOWN:
            ctx.check(self.name, Status.CHECK, f"{sp.size} + {g.name} 입력 플랜지·축이 맞는지 미확인 (삼보)")
        elif mate == MATE_NO:
            ctx.check(self.name, Status.FAIL, f"{sp.size} + {g.name}은 붙일 수 없다 — 입력 플랜지·축이 key 베이스와 다르다",
                      g.mount_source)


class BaseDimension(Rule):
    """밸브 스템 · 축 ≤ 액추에이터 베이스 (SST Coupling Max/Min dimension) — thrust 베이스 스템, key 베이스 보어."""

    name = CheckName.COUPLING_DIMENSION
    kinds = ("direct",)

    def apply(self, ctx: Evaluating) -> None:
        dim = ctx.req.line.coupling_dimension_mm
        if dim is None:
            return
        base = ctx.combo.base
        mx, mn = base.dim_max, base.dim_min
        if mx is None:
            ctx.check(self.name, Status.CHECK, f"{base.name} 최대 치수 미확인 (NOAH 기술)")
            return
        ok = dim <= mx and (mn is None or dim >= mn)
        status = Status.OK if ok else (Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL)
        ctx.check(self.name, status, f"{fmt(dim)} mm, {base.name} 허용 {fmt(mn) if mn else '-'}–{fmt(mx)} mm", base.source)


class StemDimension(Rule):
    """밸브 스템 ≤ 기어 출력 — 기어 종류가 정한다: 베벨 rising stem = TW(나사 스템 최대), 그 밖 = 키 보어
    (삼보 카탈로그 2020 p.184–191 · 194–202)."""

    name = CheckName.COUPLING_DIMENSION
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        dim = ctx.req.line.coupling_dimension_mm
        if dim is None:
            return
        g = ctx.combo.gearbox
        limit, what, _coupling = g.stem_limit(ctx.req.coupling_type)
        limit = num(limit)
        if limit is None:
            ctx.check(self.name, Status.CHECK, f"{g.name} {what} 미확인 (삼보)")
            return
        ok = dim <= limit
        status = Status.OK if ok else (Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL)
        ctx.check(self.name, status, f"{fmt(dim)} mm {'≤' if ok else '>'} {g.name} {what} {fmt(limit)} mm", g.mount_source)


class OutputFlange(Rule):
    """출력 플랜지 (RQM p.98: Adaption allowed면 어댑터로, Match torque only면 플랜지를 보지 않고 경고만)."""

    name = CheckName.ADAPTION

    def apply(self, ctx: Evaluating) -> None:
        s = ctx.req.settings
        want = s.output_flange
        if not want:
            return
        offered, what = ctx.combo.offered_flanges, ctx.combo.flange_owner
        if want in offered:
            ctx.check(self.name, Status.OK, f"{want} = {what} 플랜지")
        elif s.allow_adaption:
            ctx.check(self.name, Status.CHECK, f"{want} ≠ {', '.join(offered) or '미확인'} — 어댑터가 필요하다")
        elif s.match_torque_only:
            ctx.check(self.name, Status.CHECK, f"{want} ≠ {', '.join(offered) or '미확인'} — Match torque only라 경고만", "ISG-2026 p.98")
        else:
            ctx.check(self.name, Status.FAIL, f"{want} ≠ {', '.join(offered) or '미확인'}")


# ── 전원 · 외함 · starts · MAST · 출처 충돌 ─────────────────────

class PowerSupply(Rule):
    """전원 (SST PowerSupplyName 380-3-60): 모델의 표준 · 옵션 전압 · 상 · 주파수 (MA 카탈로그 2025 p.4). 옵션 전압은
    붙일 옵션(구성 OptionRules supply=option)이 필요하고, 그 옵션을 그 크기에 쓸 수 있어야 한다."""

    name = CheckName.POWER_SUPPLY

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.req.settings.voltage_v is not None

    def apply(self, ctx: Evaluating) -> None:
        s, model, size = ctx.req.settings, ctx.combo.model, ctx.combo.speed.size
        name = f"{fmt(s.voltage_v)}-{s.phase}-{s.frequency_hz}"
        ctx.perf["power_supply_name"] = name
        supply = model.supply
        avail = supply.availability(s.voltage_v, s.phase, s.frequency_hz)
        if avail == "N":
            ctx.check(self.name, Status.FAIL, f"{name}은 {model.range} 전원 사양에 없다")
        elif avail is None:
            ctx.check(self.name, Status.CHECK, f"{name} 가능 여부 미확인 (NOAH 기술)", supply.source)
        elif avail == "옵션":
            option = ctx.catalog.supply_option
            if not known(option):
                ctx.check(self.name, Status.CHECK, f"{name}은 옵션 전원인데 필요한 옵션이 원본에 없다 (NOAH 기술)", supply.source)
            else:
                ctx.needed_options.add(option)
                has = ctx.catalog.availability(size, option)
                ctx.check(self.name, {"Y": Status.OK, "N": Status.FAIL}.get(has, Status.CHECK),
                          f"{name} 옵션 전원 — {option} 옵션이 필요하다 ({size} {has or '가능 여부 미확인'})", supply.source)
        else:
            ctx.check(self.name, Status.OK, f"{name} {avail}", supply.source)


class RequiredOptions(Step):
    """이 조합에 필요한 옵션 — 1단계 설정(Control type 카드 · Modulating → PCU · Explosionproof → EXP)과 옵션 전압의 옵션.
    구성 기본값과 순위 가격이 쓴다(P6에서 구성 단계로 옮긴다)."""

    def apply(self, ctx: Evaluating) -> None:
        needed = set(ctx.req.required_option_codes) | ctx.needed_options
        ctx.perf["required_options"] = tuple(sorted(o for o in needed if o in ctx.catalog.options))


class Enclosure(Rule):
    """외함: 방폭 요구면 EXP 옵션을 그 크기에 쓸 수 있어야 한다. 기어의 방폭 여부는 삼보 확인 전까지 ⚠."""

    name = CheckName.ENCLOSURE

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.req.settings.enclosure_type == "Explosionproof"

    def apply(self, ctx: Evaluating) -> None:
        avail = ctx.catalog.availability(ctx.combo.speed.size, "EXP")
        ctx.check(self.name, {"Y": Status.OK, "N": Status.FAIL}.get(avail, Status.CHECK), f"방폭(EXP) 옵션 {avail or '미확인'}")
        if ctx.combo.gearbox is not None:
            ctx.check(self.name, Status.CHECK, f"{ctx.combo.gearbox.name} 방폭 여부 미확인 (삼보)")


class Starts(Rule):
    """Starts: 요구 시동 횟수 — MA 최대 starts/hour가 원본에 없어(NOAH 기술) 지금은 ⚠."""

    name = CheckName.STARTS

    def applies(self, ctx: Evaluating) -> bool:
        return bool(ctx.req.settings.min_starts_per_hour)

    def apply(self, ctx: Evaluating) -> None:
        ctx.check(self.name, Status.CHECK,
                  f"요구 {fmt(ctx.req.settings.min_starts_per_hour)}회/h — MA 최대 starts/hour 미확인 (NOAH 기술)")


class Mast(Rule):
    """MAST (ISG p.56–57): multi-turn은 오작동 때 정격의 140% 이상에서 stall할 수 있어 MAST와는 stall을 비교한다
    (IQ·CKc 1.5배, 비지능형 2배). MA의 배수는 확인하지 못했다 → 2배로도 MAST 안이면 ✅, 아니면 ⚠ 확인필요.

    stall = 모터 최대 토크(× 기어 MA). 베이스 · 기어 출력 한도는 stall을 막지 못하므로 깎지 않는다.
    MAST 추력은 stall 토크가 낼 추력(밸브 추력 × stall ÷ 밸브 토크)과 비교한다."""

    name = CheckName.MAST

    def applies(self, ctx: Evaluating) -> bool:
        line = ctx.req.line
        return line.mast_torque_nm is not None or line.mast_thrust_kn is not None

    def apply(self, ctx: Evaluating) -> None:
        line = ctx.req.line
        motor_t, ma = ctx.combo.speed.torque, ctx.combo.stall_ma
        if motor_t is None or ma is None:
            return
        lo, hi = (motor_t * ma * f for f in MAST_STALL_FACTORS)
        gear = f" × MA {fmt(ma)}" if ctx.combo.gearbox else ""
        ctx.explain("Stall (MAST 비교)", f"모터 최대 {fmt(motor_t)}{gear} × 1.5–2", f"{lo:.0f}–{hi:.0f} N·m", "ISG-2026 p.56–57")
        checks = []
        if line.mast_torque_nm is not None:
            checks.append(("N·m", lo, hi, line.mast_torque_nm))
        if line.mast_thrust_kn is not None and line.seating_thrust_kn and line.seating_torque_nm:
            per_nm = line.seating_thrust_kn / line.seating_torque_nm
            checks.append(("kN", lo * per_nm, hi * per_nm, line.mast_thrust_kn))
        for unit, s_lo, s_hi, mast in checks:
            if s_hi <= mast:
                ctx.check(self.name, Status.OK, f"stall 최대 {s_hi:.1f} ≤ MAST {fmt(mast)} {unit}", "ISG-2026 p.56–57")
            else:
                ctx.check(self.name, Status.CHECK,
                          f"stall {s_lo:.1f}–{s_hi:.1f} {unit} (1.5–2배, MA 배수 미확인) > MAST {fmt(mast)} {unit} — "
                          "토크 스위치 설정과 밸브메이커 확인 (확인필요)", "ISG-2026 p.56–57")


class SourceConflict(Rule):
    """계산에 쓴 원본 값에 열린 출처 충돌(Conflicts)이 있으면 ⚠ — 어느 문서 값을 쓸지 정하기 전까지 판정은 확인필요다."""

    name = CheckName.SOURCE_CONFLICT

    def apply(self, ctx: Evaluating) -> None:
        s, combo = ctx.req.settings, ctx.combo
        model_columns = combo.base.columns
        rows: list[tuple[str, str, tuple[str, ...]]] = [("ActuatorSpeeds", combo.speed.row_key, SPEED_COLUMNS)]
        if combo.gearbox is not None:
            rows.append(("Gearboxes", combo.gearbox.name, GEAR_COLUMNS + (("output_flanges",) if s.output_flange else ())))
        elif s.output_flange:
            model_columns += ("flange",)
        if s.voltage_v is not None:
            model_columns += SupplyRange.COLUMNS
        rows.insert(1, ("Actuators", combo.model.row_key, model_columns))
        for sheet, key, columns in rows:
            for c in ctx.catalog.open_conflicts(sheet, key, columns):
                ctx.check(self.name, Status.CHECK,
                          f"{sheet} {key} {c.column}: {c.value_a} ({c.source_a}) / {c.value_b} ({c.source_b}) — 확인필요")


class RankPrice(Step):
    """순위 가격 (SST CbRankPrice) — 가격은 서비스가 정한다(price_of). 지금은 액추에이터 + 필요 옵션 + 기어(P6에서 옵션을 뺀다)."""

    def apply(self, ctx: Evaluating) -> None:
        ctx.perf["rank_price"] = ctx.price_of(ctx)


STEPS: tuple[Step, ...] = (
    ActuatorTorque(), GearData(), CombinationValues(),
    SeatingTorque(), GearboxInput(), ModulatingTorque(), Thrust(), StrokeTime(),
    Pairing(), BaseDimension(), StemDimension(), OutputFlange(),
    PowerSupply(), RequiredOptions(), Enclosure(), Starts(), Mast(), SourceConflict(),
    RankPrice(),
)
