"""판정 규칙 — AX2009 RQM Warnings(docs/rqm.md)마다 규칙 객체 하나. 조합 하나를 평가할 때 `STEPS` 차례로 돈다.

- 규칙은 평가 중인 조합(`Evaluating`)을 보고 판정(Check) · 계산 근거(TraceLine) · 성능 값(Performance 필드)을 더한다.
- 어느 조합에 쓰이는지는 `kinds`(직결 · 기어)와 `applies`가 정한다. 값이 비어 평가할 수 없으면 앞 규칙이 평가를 멈춘다.
- `STEPS` 차례가 곧 판정 · 계산 근거 줄의 차례다 — 화면 · 데이터시트가 이 차례를 본다.
- 근거(Inside Sales Guide 쪽수 · NOAH · 삼보 문서)는 규칙 docstring에 적는다 — 판정 사유 · 화면에는 내지 않는다.
- 판정 사유 · 계산 근거의 숫자는 그 줄의 Batch 단위로 적는다(`ctx.torque` · `ctx.force` · `ctx.length`, units.Quantity).
  계산은 안쪽 단위(N·m · kN · mm)로 한다.
- 엔진은 옵션을 모른다(사용자 결정 2026-12-02): 전원 · 방폭은 모델이 받는지만 본다. 옵션은 Product options가 붙인다.
"""

from __future__ import annotations

import math
import re
from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from functools import cached_property
from typing import Any, Callable, ClassVar

from sizing.domain.catalog import MATE_NO, MATE_UNKNOWN, ActuatorModel, Catalog, Gearbox, Speed, fmt, known, num, shown
from sizing.domain.combination import Combination
from sizing.domain.evaluation import Check, CheckName, Evaluation, FlangeOption, Performance, TraceLine
from sizing.domain.requirement import SECONDS_PER_INCH, VALVE_KINDS, Requirement, ValveLine, slow_by_default, valve_kind, valve_size_inches
from sizing.domain.status import Status
from sizing.domain.units import Quantity
from sizing.domain.values import NA, at_least, at_most, same

ISG_STALL_BAND = (1.5, 2.0)  # ISG p.56–57: MAST와 비교하는 stall 배수 — IQ·CKc 1.5, 비지능형 2. 계열 값(stall_factor)이 비면 이 띠로 본다



def _sf_expr(q: Quantity, value: Any, required_pct: float, included_pct: float) -> str:
    """요구 값 식(계산 근거 줄) — SST 식(requirement.with_safety_factor). Included %가 있으면 나누는 항을 보인다."""
    v = q.plain(value, 3)
    if not included_pct:
        return f"{v} × (1 + {shown(required_pct)}%)"
    return f"{v} × (1 + {shown(required_pct)}%) ÷ (1 + {shown(included_pct)}%)"


def _more_digits(write: Callable[[float, int], str], *pairs: tuple[float, int, float, int]) -> int:
    """비교하는 두 값을 판정 글에 적을 때 더할 소수 자리. pairs = (값, 소수 자리, 비교할 값, 소수 자리) …
    반올림한 글자가 실제 대소와 어긋나게 읽히면(19.08 < 19.092가 '19.1 < 19.09'로, 94.74 > 94.71이 '94.7 – 94.7'로)
    바로 읽힐 때까지 한 자리씩 늘린다 — 어긋나지 않으면 0이라 글이 그대로다. 원본의 값(한도)은 자리를 넉넉히 준다."""
    def order(a: float, b: float) -> int:
        return 0 if same(a, b) else (-1 if a < b else 1)

    for extra in range(6):
        if all(order(float(write(a, da + extra)), float(write(b, db + extra))) == order(a, b) for a, da, b, db in pairs):
            return extra
    return 0


def _beside(text: str, value: float, other: float, shown: str) -> str:
    """비교하는 상대(other, 글 shown) 옆에 적는 값 value의 글 text. 딱 맞는 두 값은 자리를 늘려도 같은 수로 읽히지 않을 수 있다 —
    두 글의 반올림 자리가 달라, 다른 단위에서 '15.3 ≥ 15.31' · '6836.7 ≥ 6837'처럼 틀린 부등식이 된다(_more_digits는 0을 낸다).
    그때는 상대의 글로 적는다. 같은 수로 읽히거나('150 ≥ 150.0') 딱 맞지 않는 값이면 text 그대로다."""
    return shown if same(value, other) and float(text) != float(shown) else text


def _seconds(value: float, digits: int) -> str:
    return f"{value:.{digits}f}"


EXACT = 9  # 원본에 적힌 값(한도)을 _more_digits에서 비교할 때 쓰는 자리 — 반올림하지 않은 값으로 본다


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
    stopped: bool = False
    flange_options: tuple[FlangeOption, ...] = ()  # 낼 수 있는 출력 플랜지마다 규격 비교 (FlangeRating이 정한다)
    flange_fixed: bool = False                     # 출력 플랜지가 줄의 Flange로 정해졌다
    actuator_torque: float = 0.0  # 토크 테이블의 최대 토크 (ActuatorTorque가 정한다)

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

    # 사유 · 계산 근거의 숫자를 그 줄의 Batch 단위로 적는 것
    @cached_property
    def torque(self) -> Quantity:
        return self.req.settings.units.quantity("torque")

    @cached_property
    def force(self) -> Quantity:
        return self.req.settings.units.quantity("force")

    @cached_property
    def length(self) -> Quantity:
        return self.req.settings.units.quantity("length")

    def check(self, name: str, status: Status, message: str) -> None:
        self.checks.append(Check(name, status, message))

    def explain(self, label: str, expr: str, result: str) -> None:
        self.trace.append(TraceLine(label, expr, result))

    def finish(self) -> Evaluation:
        return Evaluation(self.combo, tuple(self.checks), tuple(self.trace), Performance(**self.perf),
                          flange_options=self.flange_options, flange_fixed=self.flange_fixed)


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
    """액추에이터 토크 = 토크 테이블의 최대 토크(그 크기 · 상 · kW · Hz · rpm의 행 — MA 카탈로그 p.3). 그 칸이 비면 평가할 수 없다.
    카탈로그 베이스 표(p.8)의 "최대토크"는 옛 정보라 쓰지 않는다(NOAH 확인 2026-12-15, docs/DESIGN.md 열린 질문 1)."""

    name = CheckName.LOW_TORQUE

    def apply(self, ctx: Evaluating) -> None:
        sp = ctx.combo.speed
        torque = sp.torque
        if torque is None:
            ctx.check(self.name, Status.NOT_EVALUABLE, f"{sp.label} 최대 토크 빈 칸")
            ctx.stopped = True
            return
        t = ctx.torque
        ctx.explain("액추에이터 토크", f"모터 최대 {t.plain(torque)}", f"{t.plain(torque)} {t.name}")
        ctx.actuator_torque = torque


class GearData(Rule):
    """기어 성능 값 — MA · 최대 출력 · 비(입력 회전수를 정한다)가 비면 평가할 수 없다.
    밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력) (ISG p.80–81)."""

    name = CheckName.LOW_TORQUE
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        g = ctx.combo.gearbox
        missing = [n for n, x in (("기계적 이득(MA)", g.ma), ("최대 출력", g.output_limit), ("비", g.ratio_value)) if x is None]
        if missing:
            ctx.check(self.name, Status.NOT_EVALUABLE, f"{g.name} {', '.join(missing)} 빈 칸")
            ctx.stopped = True
            return
        t = ctx.torque
        ctx.explain("밸브 쪽 정격 (CbRatedTorque)",
                    f"min({t.plain(ctx.combo.usable_input(ctx.actuator_torque))} × MA {fmt(g.ma)}, 기어 최대 출력 {t.plain(g.output_limit)})",
                    f"{t.fixed(ctx.rated, 0)} {t.name}")


class CombinationValues(Step):
    """조합에서 바로 나오는 성능 값 (rpm · 기어 값 · 무게 · 플랜지 · 기어 조합의 커플링) — 평가할 수 있을 때만 넣는다."""

    def apply(self, ctx: Evaluating) -> None:
        ctx.perf.update(ctx.combo.performance_values(ctx.req.coupling_type))


# ── 토크 ───────────────────────────────────────────────────────

class SeatingTorque(Rule):
    """요구 토크 ≤ 밸브 쪽 정격. 요구 토크 = 밸브 토크 × (1 + Required %) ÷ (1 + Included %) — SST 식
    (docs/sst.md 사용 안내서 7쪽 · ISG p.54–55, requirement.with_safety_factor)."""

    name = CheckName.LOW_TORQUE

    def apply(self, ctx: Evaluating) -> None:
        req, rated, t = ctx.req, ctx.rated, ctx.torque
        need = req.required_seating_torque_nm
        ctx.perf["rated_torque"] = rated
        if need is None:
            ctx.check(self.name, Status.CLARIFY, "Valve required torque 없음")
            return
        ctx.explain("요구 토크", _sf_expr(t, req.line.seating_torque_nm, req.seating_safety_factor_pct, req.included_safety_factor_pct),
                    f"{t.fixed(need, 1)} {t.name}")
        ctx.perf["seating_pct"] = _pct(rated, req.line.seating_torque_nm)
        x = _more_digits(t.fixed, (rated, 0, need, 1))
        want = t.fixed(need, 1 + x)
        have = _beside(t.fixed(rated, x), rated, need, want)
        if at_least(rated, need):
            ctx.check(self.name, Status.OK, f"{have} ≥ {want} {t.name}")
        else:
            short = (need - rated) / need * 100
            ctx.check(self.name, Status.FAIL, f"{have} < {want} {t.name} ({short:.1f}% 부족)")


class GearboxInput(Rule):
    """기어 입력 한도 (ISG p.80–81): 필요 입력 = 요구 토크 ÷ MA ≤ 기어 최대 입력. 액추에이터 토크가 최대 입력보다 크면
    토크 스위치를 최대 입력 이하로 설정한다."""

    name = CheckName.GEARBOX
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        g, need, t = ctx.combo.gearbox, ctx.req.required_seating_torque_nm, ctx.torque
        g_in, ma = g.input_limit, g.ma
        if g_in is None:
            ctx.check(self.name, Status.CHECK, f"{g.name} 최대 입력 토크 미확인")
            return
        if need is not None:
            need_in = need / ma
            ctx.explain("기어 입력 토크", f"{t.fixed(need, 1)} ÷ MA {fmt(ma)}", f"{t.fixed(need_in, 1)} {t.name} (최대 {t.plain(g_in)})")
            if not at_most(need_in, g_in):
                x = _more_digits(t.fixed, (need_in, 1, g_in, EXACT))
                ctx.check(self.name, Status.FAIL,
                          f"필요 입력 {t.fixed(need_in, 1 + x)} > {g.name} 최대 입력 {t.plain(g_in)} {t.name}")
        if not at_most(ctx.actuator_torque, g_in):
            ctx.check(self.name, Status.CHECK,
                      f"액추에이터 최대 {t.plain(ctx.actuator_torque)} > {g.name} 최대 입력 {t.plain(g_in)} {t.name} — "
                      "토크 스위치를 최대 입력 이하로 설정")


class TorqueSetting(Step):
    """토크 스위치 설정 — 판정이 아니라 표시 값이다(조합을 떨어뜨리지 않는다). NOAH 견적 양식의 Output setting torque다.

    필요 설정 = 요구 토크를 내는 액추에이터 토크(기어 조합은 ÷ MA), 설정 상한 = 밸브 쪽 정격을 내는 액추에이터 토크 —
    기어 조합은 기어 최대 입력 · 기어 최대 출력 ÷ MA 가운데 작은 값이고 직결은 100 %다. % = 그 토크 ÷ 모터 최대 토크(토크표 값) × 100:
    정격 토크는 토크 스위치를 100 %로 둔 값이다(ISG p.56, 기어 한도는 p.80–81). MA의 설정 눈금이 토크표의 최대 토크 기준인지와
    설정 범위(IQ3는 40–100 %, ISG p.79)는 확인필요라, 이 값으로는 판정하지 않는다(docs/learn.md S5). 요구 토크가 없으면 상한만 낸다."""

    def apply(self, ctx: Evaluating) -> None:
        combo, motor, t = ctx.combo, ctx.actuator_torque, ctx.torque
        if not motor:
            return
        via = f" ÷ MA {fmt(combo.gearbox.ma)}" if combo.gearbox else ""

        def put(name: str, label: str, valve_torque: float, source: str) -> None:
            torque = combo.actuator_torque_for(valve_torque)
            pct = torque / motor * 100
            ctx.perf[name], ctx.perf[f"{name}_pct"] = torque, pct
            ctx.explain(label, f"{source}{via} ÷ 모터 최대 {t.plain(motor)}", f"{t.fixed(torque, 1)} {t.name} ({pct:.1f}%)")

        need = ctx.req.required_seating_torque_nm
        if need is not None:
            put("torque_setting", "토크 스위치 설정 (필요)", need, t.fixed(need, 1))
        put("torque_setting_max", "토크 스위치 설정 (상한)", ctx.rated, f"정격 {t.fixed(ctx.rated, 0)}")


class GearboxRpm(Rule):
    """Gearbox RPM (SST 경고 — docs/sst.md 사용 안내서 9쪽): 액추에이터 속도가 기어박스의 최대 입력 RPM을 넘으면 경고한다.
    SST처럼 그 조합을 떨어뜨리지 않는다. 기어의 최대 입력 RPM(Gearboxes.max_input_rpm)이 비면 비교하지 않는다 —
    빈 칸은 원본 점검의 빈 칸 목록에 있다."""

    name = CheckName.GEARBOX_RPM
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        g, rpm = ctx.combo.gearbox, ctx.combo.speed.rpm
        limit = num(g.max_input_rpm)
        if limit is not None and not at_most(rpm, limit):
            ctx.check(self.name, Status.CHECK, f"액추에이터 {fmt(rpm)} rpm > {g.name} 최대 입력 {fmt(limit)} rpm")


class ModulatingTorque(Rule):
    """모듈레이팅 정격 ≥ 모듈레이팅 요구. 모듈레이팅 정격 = 최대 토크 × 계열의 모듈레이팅 비율(계열 값, 예: MA 50 % —
    MA 카탈로그 2025 p.4 각주). 비율이 비면 기본값을 지어내지 않고 ⚠다. 비율이 N/A면 모듈레이팅 정격이 없는 계열이다 — ❌
    (빈 칸과 다르다 — 사용자 결정 2026-12-18). 최대 토크는 토크 테이블의 값이다.
    모듈레이팅 요구는 줄 값(0도 실제 0) × (1 + Modulating %) ÷ (1 + Included %)이고(SST 식), 비면 시팅 요구다.
    % of Modulating의 분모는 SF를 넣기 전 밸브 값이다."""

    name = CheckName.LOW_TORQUE

    def apply(self, ctx: Evaluating) -> None:
        req, model, t = ctx.req, ctx.combo.model, ctx.torque
        mod_rated = ctx.combo.modulating_torque(ctx.actuator_torque)
        ctx.perf["rated_modulating_torque"] = mod_rated
        if not req.modulating_duty:
            return
        mod = req.required_modulating_torque_nm
        mod_need = req.required_seating_torque_nm if mod is None else mod
        if mod_need is None:
            return
        if model.modulating_torque_pct is NA:
            ctx.check(self.name, Status.FAIL, f"{model.range_name} 모듈레이팅 정격 없음")
            return
        if mod_rated is None:
            ctx.check(self.name, Status.CHECK, f"{model.range_name} 모듈레이팅 정격 비율 미확인")
            return
        expr, digits = ctx.combo.modulating_expr(ctx.actuator_torque, t)
        ctx.explain("모듈레이팅 정격", expr, f"{t.fixed(mod_rated, digits)} {t.name}")
        line = req.line
        ctx.perf["modulating_pct"] = _pct(mod_rated, line.seating_torque_nm if line.modulating_torque_nm is None
                                          else line.modulating_torque_nm)
        x = _more_digits(t.fixed, (mod_rated, digits, mod_need, 1))
        want = t.fixed(mod_need, 1 + x)
        have = _beside(t.fixed(mod_rated, digits + x), mod_rated, mod_need, want)
        if at_least(mod_rated, mod_need):
            ctx.check(self.name, Status.OK, f"모듈레이팅 {have} ≥ {want} {t.name}")
        else:
            ctx.check(self.name, Status.FAIL, f"모듈레이팅 {have} < {want} {t.name}")


# ── 추력 · 시간 · 치수 · 플랜지 ─────────────────────────────────

class Thrust(Rule):
    """요구 추력 ≤ 추력 한도(직결 thrust 베이스 또는 베벨기어), resultant thrust (ISG p.67–72 · p.84–85, SST로 확인).
    추력 0 kN은 실제 0(추력 요구 없음)이다. 웜기어는 밸브 추력을 받지 않는다.
    직결의 한도는 thrust 베이스의 정격(원본 `Actuators.thrust_max_kn` — MA 카탈로그 베이스 표 p.8의 최대 추력)이다:
    ISG p.84는 요구 추력을 채우는 "thrust base rating"의 크기를 찾고, resultant thrust를 "rated thrust of the actuator"와
    비교한다(p.69 · p.84). 그 플랜지의 ISO 5210 추력은 한도에 넣지 않는다 — 표는 플랜지를 고르는 길잡이라(ISG p.66–67 · p.88)
    FlangeRating이 ⚠로 본다(사용자 결정 2026-12-15: ISG대로). 베이스 표의 최대 추력이 지금도 맞는 값인지는 NOAH에 확인하지
    못했다(같은 표의 최대토크는 옛 정보였다, docs/DESIGN.md 열린 질문 25).

    resultant thrust가 추력 한도를 넘는 조합은 떨어뜨리지 않고 ⚠ Resultant thrust로 알린다(사용자 결정 2026-12-15) —
    토크 스위치 설정을 낮추면 추력도 같이 낮아지므로 설정을 낮춰 쓸 수 있다. ISG p.69는 사이징 도구가 그런 액추에이터를
    돌려주지 않는다고 적고, RQM의 Warnings 표(p.102)에는 Resultant thrust 칸이 있다. SST가 어느 쪽인지는 확인하지 못했다.

    Coupling type(줄 · Batch settings)이 thrust인데 추력 값이 없으면(빈 칸 · 0) 한도와 비교하지 못한다 — 떨어뜨리지 않고
    ⚠ 확인필요로 알린다. 나사 스템 밸브인데 밸브메이커가 추력을 주지 않은 줄이 그렇다:
    결과는 내고, 추력을 보지 않았다는 것을 남긴다(사용자 결정 2026-12-13). Coupling type이 자동이면 추력이 없는 줄은
    non-thrust로 보므로 이 줄이 나오지 않는다."""

    name = CheckName.LOW_THRUST

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.combo.takes_thrust

    def apply(self, ctx: Evaluating) -> None:
        req, rated, t, k = ctx.req, ctx.rated, ctx.torque, ctx.force
        capacity = ctx.combo.thrust_capacity()
        where, blank = ctx.combo.thrust_support()
        ctx.perf["rated_thrust"] = capacity
        need = req.required_seating_thrust_kn
        if not need:  # 빈 칸(미확인) 또는 실제 0 kN(추력 요구 없음) — 0을 '요구 있음'으로 보지 않는다
            if req.coupling_type == "thrust":  # thrust라고 정한 줄인데 비교할 추력이 없다
                limit = blank if capacity is None else f"{where} 최대 {k.plain(capacity)} {k.name}"
                ctx.check(self.name, Status.CHECK, f"Valve required thrust 없음 — 추력 비교하지 않음 ({limit})")
            return
        if req.coupling_type != "thrust":
            ctx.check(self.name, Status.FAIL, "추력 요구가 있으나 non-thrust 베이스")
        elif capacity is None:
            ctx.check(self.name, Status.NOT_EVALUABLE, blank)
        else:
            ctx.explain("요구 추력", _sf_expr(k, req.line.seating_thrust_kn, req.thrust_safety_factor_pct, req.included_safety_factor_pct),
                        f"{k.fixed(need, 1)} {k.name}")
            ctx.perf["thrust_pct"] = _pct(capacity, req.line.seating_thrust_kn)
            ok = at_least(capacity, need)
            x = _more_digits(k.fixed, (need, 1, capacity, EXACT))
            limit = k.plain(capacity)
            ctx.check(self.name, Status.OK if ok else Status.FAIL,
                      f"{where} {limit} {'≥' if ok else '<'} {_beside(k.fixed(need, 1 + x), need, capacity, limit)} {k.name}")
        if req.line.seating_torque_nm:
            resultant = req.line.seating_thrust_kn * rated / req.line.seating_torque_nm
            ctx.perf["resultant_thrust"] = resultant
            ctx.explain("Resultant thrust",
                        f"{k.plain(req.line.seating_thrust_kn, 3)} × {t.plain(rated, 1)} ÷ {t.plain(req.line.seating_torque_nm, 3)}",
                        f"{k.fixed(resultant, 1)} {k.name}")
            if capacity is not None and not at_most(resultant, capacity):
                x = _more_digits(k.fixed, (resultant, 1, capacity, EXACT))
                ctx.check(CheckName.RESULTANT_THRUST, Status.CHECK,
                          f"토크 스위치를 정격까지 사용하면 추력 {k.fixed(resultant, 1 + x)} {k.name} > {where} {k.plain(capacity)} {k.name} — "
                          "설정 토크를 낮춰야 함")


class ModulatingThrust(Rule):
    """모듈레이팅 추력 (SST 입력 Modulating thrust · 결과 "Mod. thrust : % modulating" — docs/sst.md).
    요구 = 밸브 값 × (1 + Modulating %) ÷ (1 + Included %). 원본에는 모듈레이팅 추력 정격이 없다(추력 한도 하나뿐이다) —
    요구가 추력 한도를 넘으면 ❌이고, 넘지 않아도 모듈레이팅 정격을 모르므로 ⚠ 확인필요다.
    시팅 추력 없이 모듈레이팅 추력만 있어 non-thrust 베이스로 본 줄도 ⚠로 알린다."""

    name = CheckName.LOW_THRUST

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.combo.takes_thrust and ctx.req.modulating_duty and bool(ctx.req.line.modulating_thrust_kn)

    def apply(self, ctx: Evaluating) -> None:
        req, k = ctx.req, ctx.force
        need = req.required_modulating_thrust_kn
        if req.coupling_type != "thrust":
            if not req.line.seating_thrust_kn:   # 시팅 추력이 있으면 Thrust 규칙이 이미 ❌로 막았다
                ctx.check(self.name, Status.CHECK, f"Modulating thrust {k.plain(req.line.modulating_thrust_kn)} {k.name} 있음, "
                          "Valve required thrust 없음 — non-thrust 베이스로 처리 (확인필요)")
            return
        capacity = ctx.combo.thrust_capacity()
        where, blank = ctx.combo.thrust_support()
        ctx.explain("모듈레이팅 요구 추력", _sf_expr(k, req.line.modulating_thrust_kn, req.modulating_thrust_safety_factor_pct,
                                             req.included_safety_factor_pct), f"{k.fixed(need, 1)} {k.name}")
        if capacity is None:
            ctx.check(self.name, Status.CHECK, f"모듈레이팅 추력 {k.fixed(need, 1)} {k.name} — {blank}")
            return
        want = _beside(k.fixed(need, 1 + _more_digits(k.fixed, (need, 1, capacity, EXACT))), need, capacity, k.plain(capacity))
        if not at_least(capacity, need):
            ctx.check(self.name, Status.FAIL, f"모듈레이팅 추력 {want} > {where} {k.plain(capacity)} {k.name}")
        else:
            ctx.check(self.name, Status.CHECK, f"모듈레이팅 추력 {want} ≤ {where} {k.plain(capacity)} {k.name} — "
                      "모듈레이팅 추력 정격 미확인")


class StrokeTime(Rule):
    """작동시간 = 액추에이터 회전수 ÷ rpm × 60 — 직결은 밸브 turns, 기어는 기어 입력 회전수 (ISG p.69–70 · 80–81).
    허용 = 요구 시간 × (1 − Time −%) … × (1 + Time +%) (SST). 기어 조합의 최소 시간(웜 5초, ISG p.61). Match torque only면
    시간은 경고만 한다(RQM p.98).

    Stroke time을 적지 않은 줄의 요구 시간은 밸브 크기 1인치(25 mm)당 5초다 — ISG p.60("If no operating time is specified, use
    12” (300 mm) / minute as a default") · 게이트 p.71 · 파트턴 p.77. 글로브 · 초크는 ISG p.72가 "default to slow operation"이라고
    적어 기본 시간을 내지 않는다. Size는 단위가 적힌 글만 읽는다(requirement.valve_size_inches) — 사용자 결정 2026-12-15.
    기본 시간도 없는 줄은 작동시간을 비교하지 않고 Input missing으로 알린다."""

    name = CheckName.STROKE_TIME

    @staticmethod
    def _explain_turns(ctx: Evaluating) -> None:
        """Turns를 스템 값으로 계산할 수 있으면 그 식을 계산 근거에 적는다 — 리드 = Pitch × Starts, Turns = Stroke length ÷ 리드
        (ISG p.70–71). Turns를 따로 적은 줄은 적은 값을 쓰고, 계산값은 비교해 보게 같이 적는다."""
        line, d = ctx.req.line, ctx.length
        computed = line.computed_turns
        if computed is None:
            return
        lead = d.plain(line.stem_lead_mm)
        ctx.explain("스템 리드", f"Pitch {d.plain(line.stem_pitch_mm)} × Starts {fmt(line.stem_starts)}", f"{lead} {d.name}")
        typed = "" if line.number_of_turns is None else f" (사이징에 사용한 값은 입력한 Turns {shown(line.number_of_turns)})"
        ctx.explain("Turns", f"Stroke length {d.plain(line.stroke_length_mm)} ÷ 리드 {lead}", f"{shown(computed)}{typed}")

    @staticmethod
    def _linear_speed(ctx: Evaluating, stroke_time: float) -> None:
        """Linear speed = Stroke length ÷ 작동시간 — 스템이 움직이는 속도(SST Batch 표 Linear speed [mm/sec] 열).
        SST가 다회전 줄의 이 열에 무엇을 넣는지는 확인하지 못했다(docs/sst.md 확인필요) — 이 도구는 스템 속도를 넣는다.
        Stroke length가 없는 줄 · Part-turn 줄(직선 행정이 없다)은 내지 않는다. 단위는 그 열대로 mm/sec로 고정한다."""
        stroke = ctx.req.line.stroke_length_mm
        if not stroke or not stroke_time > 0 or ctx.req.required_turn_type == "Part":
            return
        speed = stroke / stroke_time
        ctx.explain("Linear speed", f"Stroke length {shown(stroke)} mm ÷ {stroke_time:.1f} s", f"{speed:.2f} mm/sec ({speed * 60:.0f} mm/min)")
        ctx.perf["linear_speed"] = speed

    @staticmethod
    def _default_time(ctx: Evaluating) -> str:
        """Stroke time이 비어 밸브 크기로 낸 요구 시간이면 그 식을 계산 근거에 적고, 사유 글에 붙일 말을 돌려준다(아니면 빈 글)."""
        line = ctx.req.line
        t = line.default_stroke_time_s
        if line.stroke_time_s is not None or t is None:
            return ""
        size = str(line.valve_size).strip()
        ctx.explain("기본 Stroke time", f"Size {size} = {shown(valve_size_inches(size))} in × {fmt(SECONDS_PER_INCH)} s", f"{shown(t)} s")
        return f" (Stroke time이 비어 있어 기본 {shown(t)} s 적용 — Size {size}, 1 in당 {fmt(SECONDS_PER_INCH)} s)"

    @staticmethod
    def _no_time(line: ValveLine) -> str:
        """요구 시간이 없는 까닭 — Stroke time도 밸브 크기로 낸 기본 시간도 없다."""
        if slow_by_default(line.valve_type):
            return "Stroke time 요구 없음 — 작동시간 비교하지 않음 (Globe · Choke는 Size로 기본 시간을 정하지 않음)"
        size = str(line.valve_size or "").strip()
        if not size:
            return "Stroke time 요구 없음, Size도 빈 칸 — 작동시간 비교하지 않음"
        return f"Stroke time 요구 없음, Size도 크기로 읽을 수 없음: '{size}' (DN100 · 4\"처럼 단위와 함께 입력) — 작동시간 비교하지 않음"

    def apply(self, ctx: Evaluating) -> None:
        combo, req = ctx.combo, ctx.req
        turns = req.line.turns
        self._explain_turns(ctx)
        by_size = self._default_time(ctx)
        turns_in = combo.input_turns(turns)
        if turns_in is None:
            ctx.check(self.name, Status.CLARIFY, "Turns 없음 — 작동시간 계산 불가")
            return
        if not combo.speed.rpm > 0:   # 원본 점검이 오류로 막는 값이다 — 여기서는 멈추지 않는다
            ctx.check(self.name, Status.CLARIFY, f"rpm {fmt(combo.speed.rpm)} — 작동시간 계산 불가")
            return
        t = turns_in / combo.speed.rpm * 60
        ctx.explain("작동시간", f"{combo.input_turns_expr(turns)} ÷ {fmt(combo.speed.rpm)} rpm × 60", f"{t:.1f} s")
        ctx.perf["stroke_time"] = t
        self._linear_speed(ctx, t)
        relax, minimum = req.settings.match_torque_only, combo.min_stroke_s
        if minimum is not None and not at_least(t, minimum):
            x = _more_digits(_seconds, (t, 1, minimum, EXACT))
            ctx.check(self.name, Status.CHECK if relax else Status.FAIL, f"{t:.{1 + x}f} s < 기어 조합 최소 {fmt(minimum)} s")
        window = req.stroke_time_window
        if window is None:
            ctx.check(self.name, Status.CLARIFY, self._no_time(req.line))
            return
        lo, hi = window
        inside = at_least(t, lo) and at_most(t, hi)
        d = 1 + _more_digits(_seconds, (t, 1, lo, 1), (t, 1, hi, 1))
        ctx.check(self.name, Status.OK if inside else (Status.CHECK if relax else Status.FAIL),
                  f"{t:.{d}f} s, 허용 {lo:.{d}f}–{hi:.{d}f} s{by_size}")


class LimitedTurns(Rule):
    """Limited turns (RQM Warnings — docs/rqm.md, ISG p.102): 액추에이터가 도는 회전수(직결 = 밸브 turns, 기어 = 기어 입력
    회전수)가 계열의 최대 출력 회전수(ActuatorRanges.max_turns)를 넘으면 ⚠. 넘을 때 어떻게 하는지(리미트 기어 등)는
    원문서에서 확인하지 못했다 — 떨어뜨리지 않고 확인필요로 둔다. 값이 비면 비교하지 않는다(빈 칸 목록에 있다)."""

    name = CheckName.LIMITED_TURNS

    def apply(self, ctx: Evaluating) -> None:
        model = ctx.combo.model
        limit, turns = num(model.max_turns), ctx.combo.input_turns(ctx.req.line.turns)
        if limit is not None and turns is not None and not at_most(turns, limit):
            ctx.check(self.name, Status.CHECK, f"액추에이터 회전수 {fmt(turns)} > {model.range_name} 최대 {fmt(limit)} turns (확인필요)")


class CouplingType(Rule):
    """Coupling type은 SST에서 고르는 목록이다(docs/sst.md 사용 안내서 6쪽). 아는 이름(requirement.COUPLING_KINDS)이 아니면
    글자로 추측하지 않고 추력 요구로 thrust · non-thrust를 정한 뒤 ⚠ 확인필요로 알린다."""

    name = CheckName.COUPLING_TYPE

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.req.coupling_unknown

    def apply(self, ctx: Evaluating) -> None:
        req = ctx.req
        why = "Valve required thrust가 있어" if req.coupling_type == "thrust" else "Valve required thrust가 없어"
        ctx.check(self.name, Status.CHECK, f"'{req.coupling_text}': 알 수 없는 Coupling type — {why} {req.coupling_type}로 처리 (확인필요)")


class RimPull(Rule):
    """Rim pull (RQM Warnings — docs/rqm.md, ISG p.101: 림풀이 줄의 Max. Rim pull을 넘으면 경고한다). 원본에는 핸드휠 림풀을
    낼 값(효율 · 림풀)이 없다 — Max rim pull을 받고도 비교하지 못했다는 것을 ⚠ 확인필요로 알린다."""

    name = CheckName.RIM_PULL

    def applies(self, ctx: Evaluating) -> bool:
        return bool(ctx.req.settings.max_rim_pull_n)

    def apply(self, ctx: Evaluating) -> None:
        q = ctx.req.settings.units.quantity("rim_pull")
        ctx.check(self.name, Status.CHECK, f"Max rim pull {q.plain(ctx.req.settings.max_rim_pull_n)} {q.name} — "
                  f"{ctx.combo.speed.size} 핸드휠 림풀 값이 마스터 데이터에 없어 비교 불가 (확인필요)")


class Pairing(Rule):
    """기어 입력이 액추에이터 key 베이스에 맞는가 — 액추에이터와 기어박스 사이다(밸브 쪽은 OutputFlange · StemDimension).
    맞는지는 ActuatorModel.mates가 정하고, 사유에는 비교한 값을 적는다: 기어 입력 플랜지(여럿) ↔ 모델 플랜지, 기어 입력축 최대
    지름 ↔ key 베이스 보어 최소 – 최대. 값이 비면 ⚠ 미확인이고 원본에 없는 값을 알린다. key 베이스가 없는 크기(보어 최대 N/A)는
    맞지 않는 것이다 — "베이스 없음"을 적는다. 입력축 최대가 보어 최대를 넘으면
    더 가는 축이 되는지를 ⚠ 확인필요로 묻는다(삼보 카탈로그 2026 p.36은 최대만 적는다). 맞으면 값을 적은 OK 줄을 낸다.
    맞지 않는 조합은 평가 전에 제외된다(GearedDrive.screen) — 여기의 ❌는 그 제외를 거치지 않은 평가에서만 난다."""

    name = CheckName.ADAPTION
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        model, g, base = ctx.combo.model, ctx.combo.gearbox, ctx.combo.base
        mate = model.mates(g)
        message = f"{g.name} {self._flange(ctx)} · {self._shaft(ctx)}"
        if mate == MATE_NO:
            ctx.check(self.name, Status.FAIL, f"{message} — 장착 불가")
        elif mate == MATE_UNKNOWN:
            gear = [n for n, there in (("입력 플랜지", g.input_flanges is not None), ("입력축", g.shaft_max is not None)) if not there]
            bore = [n for n, v in (("최소", base.dim_min), ("최대", base.dim_max)) if v is None]
            missing = (["기어 " + " · ".join(gear)] if gear else []) + (["베이스 보어 " + " · ".join(bore)] if bore else [])
            asks = [f"마스터 데이터에 없는 값: {', '.join(missing)}"] if missing else []
            if g.shaft_max is not None and base.dim_max is not None and g.shaft_max > base.dim_max:
                asks.append(f"축을 {ctx.length.plain(base.dim_max)} {ctx.length.name} 이하로 제작할 수 있는지 확인 필요")
            ctx.check(self.name, Status.CHECK, f"{message} — {'; '.join(asks)}")
        else:
            ctx.check(self.name, Status.OK, message)

    @staticmethod
    def _flange(ctx: Evaluating) -> str:
        """기어 입력 플랜지(여럿) ↔ 모델 플랜지 — 모델 플랜지가 그 안에 있으면 그 플랜지로 붙는다."""
        size, own, flanges = ctx.combo.speed.size, ctx.combo.model.flange, ctx.combo.gearbox.input_flanges
        if flanges is None:
            return f"입력 플랜지 미확인({size} 쪽은 {own})"
        if own in flanges:
            return f"입력 플랜지 {own} = {size} {own}"
        return f"입력 플랜지 {', '.join(flanges) or '없음'} ≠ {size} {own}"

    @staticmethod
    def _shaft(ctx: Evaluating) -> str:
        """기어 입력축 최대 지름 ↔ key 베이스 보어 최소 – 최대. 치수는 그 줄의 Batch 단위다."""
        base, shaft, d = ctx.combo.base, ctx.combo.gearbox.shaft_max, ctx.length
        if base.absent:
            return f"{base.name} 베이스 없음"
        mx, mn = base.dim_max, base.dim_min

        def size(v: float) -> str:
            return f"{d.plain(v)} {d.name}"

        if mx is not None and mn is not None:
            allowed = f"{base.name} 허용 {d.plain(mn)}–{size(mx)}"
        elif mx is not None:
            allowed = f"{base.name} 최대 {size(mx)}"
        elif mn is not None:
            allowed = f"{base.name} 최소 {size(mn)}"
        else:
            allowed = f"{base.name} 보어 미확인"
        if shaft is None:
            return f"입력축 미확인({allowed})"
        if mx is not None and shaft > mx:      # 비교하는 잣대는 ActuatorModel.mates와 같다
            return f"입력축 최대 {size(shaft)} > {base.name} 최대 {size(mx)}"
        if mn is not None and shaft < mn:
            return f"입력축 최대 {size(shaft)} < {base.name} 최소 {size(mn)}"
        if mx is not None and mn is None:
            return f"입력축 최대 {size(shaft)} ≤ {allowed}"
        if mn is not None and mx is None:
            return f"입력축 최대 {size(shaft)} ≥ {allowed}"
        return f"입력축 최대 {size(shaft)}, {allowed}"


class BaseDimension(Rule):
    """밸브 스템 · 축이 액추에이터 베이스의 최소 – 최대 안인가 (SST Coupling Max/Min dimension) — thrust 베이스 스템,
    key 베이스 보어. 최대를 넘거나 최소에 못 미치면 ❌. 최소가 빈 칸이면 최대 안이어도 ⚠(미확인) — 기어 짝 맞추기
    (ActuatorModel.mates)와 같다. 아래 한도가 없는 베이스는 원본에 0을 적는다.

    thrust 베이스인데 스템 지름(Coupling dimension)이 빈 칸이면 비교하지 못한다 — 떨어뜨리지 않고 ⚠ 확인필요로 알리고
    베이스가 받는 최대를 적는다(사용자 결정 2026-12-13 — 그 값을 견적 조건으로 쓴다). non-thrust 베이스의 빈 칸은 말하지 않는다.

    그 줄이 쓰는 베이스가 이 크기에 없으면(최대 칸이 N/A — `Base.absent`) 치수를 적지 않아도 ❌다. 빈 칸(미확인)과 다르다
    (원본의 값 규칙: 빈 칸 = 미확인 · N/A = 해당 없음 — 사용자 결정 2026-12-18). Match torque only면 치수를 넘은 것처럼 ⚠다."""

    name = CheckName.COUPLING_DIMENSION
    kinds = ("direct",)

    def apply(self, ctx: Evaluating) -> None:
        dim = ctx.req.line.coupling_dimension_mm
        base = ctx.combo.base
        if base.absent:
            ctx.check(self.name, Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL, f"{base.name} 베이스 없음")
            return
        mx, mn = base.dim_max, base.dim_min
        d = ctx.length
        if dim is None:
            if base.kind == "thrust":
                limit = f"{base.name} 최대 치수 미확인" if mx is None else f"{base.name} 최대 {d.plain(mx)} {d.name}"
                ctx.check(self.name, Status.CHECK, f"Coupling dimension 없음 — 스템 지름 비교하지 않음 ({limit})")
            return
        if mx is None and mn is not None and not at_least(dim, mn):
            ctx.check(self.name, Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL,
                      f"{d.plain(dim)} {d.name} < {base.name} 최소 {d.plain(mn)} {d.name} — 최대 치수 미확인")
            return
        if mx is None:
            ctx.check(self.name, Status.CHECK, f"{base.name} 최대 치수 미확인")
            return
        ok = at_most(dim, mx) and (mn is None or at_least(dim, mn))
        if ok and mn is None:
            ctx.check(self.name, Status.CHECK, f"{d.plain(dim)} {d.name} ≤ {base.name} 최대 {d.plain(mx)} {d.name} — 최소 치수 미확인")
            return
        status = Status.OK if ok else (Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL)
        ctx.check(self.name, status,
                  f"{d.plain(dim)} {d.name}, {base.name} 허용 {d.plain(mn) if mn is not None else '-'}–{d.plain(mx)} {d.name}")


class ThrustCompensationBase(Rule):
    """완충 베이스(TCB, Thrust Compensation Base) — 스템 속도가 추천 속도 이상이면 적용을 확인하라고 알린다. 떨어뜨리지 않는다.

    근거: NOAH MA 카탈로그 p.4 · MS 카탈로그 p.4 · p.9 — 베이스에 스프링을 넣어 "고속 작동 때"의 축방향 동하중 · 스템 하중을 받는
    옵션이고, 추천 동작 속도는 globe 300 mm/min · gate 600 mm/min이다(원본 ActuatorRanges.tcb_*_mm_min).
    카탈로그는 그 속도 "이상"인지 적지 않는다 — 고속 작동용이므로 이상으로 읽는다(사용자 확인 2026-12-07). 방향이 원문서에 없으므로
    확인필요다: 이상이면 ⚠만 내고, 미만이라고 "충족"을 내지 않는다(판정 줄이 없다).
    비교한 값은 이상이든 미만이든 계산 근거에 한 줄로 남긴다(판정이 아니다) — 판정 줄이 없는 것이 느려서인지 보지 않아서인지 알 수 있게.
    결과 카드 Coupling의 Thrust compensation base 칸이 그 줄을 보인다.

    직결 thrust 베이스 줄만 본다 — 추력을 받는 것이 액추에이터 베이스일 때다(기어 조합은 기어가 받는다).
    밸브 종류는 Type 글에서 읽는다(requirement.valve_kind). gate · globe가 아니면 두 추천 속도 중 낮은 쪽과 비교하고 그렇다고 적는다.
    스템 속도(Stroke length가 없다) · 원본의 추천 속도가 없으면 보지 않는다 — 빈 칸은 원본 점검의 빈 칸 목록에 있다."""

    name = CheckName.TCB
    kinds = ("direct",)

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.combo.base.kind == "thrust"

    def apply(self, ctx: Evaluating) -> None:
        speed, model = ctx.perf.get("linear_speed"), ctx.combo.model
        if speed is None:
            return
        limits = {kind: num(getattr(model, f"tcb_{kind}_mm_min")) for kind in VALVE_KINDS}
        kind = valve_kind(ctx.req.line.valve_type)
        limit = limits[kind] if kind else min((v for v in limits.values() if v is not None), default=None)
        if limit is None:
            return
        mm_min = speed * 60
        fast = at_least(mm_min, limit)
        d = _more_digits(_seconds, (mm_min, 0, limit, EXACT))
        against = (f"{kind.capitalize()} 추천 {fmt(limit)} mm/min" if kind
                   else f"{fmt(limit)} mm/min (Type이 Gate · Globe가 아니어서 낮은 쪽 추천 속도와 비교)")
        ctx.explain(self.name, f"스템 속도 {mm_min:.{d}f} mm/min · {against}", f"{mm_min:.{d}f} {'≥' if fast else '<'} {fmt(limit)} mm/min")
        if fast:
            ctx.check(self.name, Status.CHECK, f"스템 속도 {mm_min:.{d}f} mm/min ≥ {against} — 완충 베이스(TCB) 적용 확인 필요")


class StemDimension(Rule):
    """밸브 스템 ≤ 기어 출력 — 기어 종류가 정한다: 베벨 rising stem = TW(나사 스템 최대), 그 밖 = 키 보어
    (삼보 카탈로그 2026 p.49 · 69 · 119).

    웜기어는 부시마다 한도가 다르다(삼보 공지 2026-12-23): 부시를 BLANK로 발주하면 연장형이 나오고 그 보어 한도가 일반 부시보다
    작다. 연장형 한도를 넘어도 일반 부시 안이면 떨어뜨리지 않고 ⚠로 알린다 — 일반 부시로 발주하면 된다. 연장형 한도가 빈 칸이면
    ⚠(미확인), N/A(연장형이 기본이 아닌 크기 · 베벨)면 보지 않는다.

    나사 스템을 받는 조합(베벨기어 · Coupling type thrust)인데 스템 지름이 빈 칸이면 비교하지 못한다 — 떨어뜨리지 않고
    ⚠ 확인필요로 알리고 기어가 받는 최대를 적는다(BaseDimension과 같다 — 사용자 결정 2026-12-13).

    그 줄이 쓰는 출력이 기어에 없으면(한도 칸이 N/A — 나사 스템 출력이 없는 베벨기어 · 키 보어가 없는 기어) 치수를 적지 않아도 ❌다.
    빈 칸(미확인)과 다르다(사용자 결정 2026-12-18). Match torque only면 치수를 넘은 것처럼 ⚠다."""

    name = CheckName.COUPLING_DIMENSION
    kinds = ("geared",)

    def apply(self, ctx: Evaluating) -> None:
        dim = ctx.req.line.coupling_dimension_mm
        g = ctx.combo.gearbox
        limit, what, coupling = g.stem_limit(ctx.req.coupling_type)
        if limit is NA:
            ctx.check(self.name, Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL,
                      f"{g.name} {'나사 스템 출력' if coupling == 'thrust' else '키 보어'} 없음")
            return
        limit = num(limit)
        d = ctx.length
        if dim is None:
            if coupling == "thrust":
                known_limit = f"{g.name} {what} 미확인" if limit is None else f"{g.name} {what} {d.plain(limit)} {d.name}"
                ctx.check(self.name, Status.CHECK, f"Coupling dimension 없음 — 스템 지름 비교하지 않음 ({known_limit})")
            return
        if limit is None:
            ctx.check(self.name, Status.CHECK, f"{g.name} {what} 미확인")
            return
        size, own = f"{d.plain(dim)} {d.name}", f"{what} {d.plain(limit)} {d.name}"
        extended = g.extended_bush_limit()
        if not at_most(dim, limit):
            ctx.check(self.name, Status.CHECK if ctx.req.settings.match_torque_only else Status.FAIL, f"{size} > {g.name} {own}")
        elif extended is NA:
            ctx.check(self.name, Status.OK, f"{size} ≤ {g.name} {own}")
        elif extended is None:
            ctx.check(self.name, Status.CHECK, f"{size} ≤ {g.name} {own} — 연장형 부시 보어 최대 미확인")
        elif at_most(dim, extended):
            ctx.check(self.name, Status.OK, f"{size} ≤ {g.name} 연장형 부시 보어 최대 {d.plain(extended)} {d.name}")
        else:
            ctx.check(self.name, Status.CHECK,
                      f"{size} > {g.name} 연장형 부시 보어 최대 {d.plain(extended)} {d.name} — 일반 부시로 발주 필요 ({own})")


class OutputFlange(Rule):
    """출력 플랜지 (RQM p.98: Adaption allowed면 어댑터로, Match torque only면 플랜지를 보지 않고 경고만).
    조합의 출력 플랜지가 빈 칸이면 ⚠(미확인)이다 — 맞지 않는다고 떨어뜨리지 않는다. N/A(없다)는 맞지 않는 것이다."""

    name = CheckName.ADAPTION

    def apply(self, ctx: Evaluating) -> None:
        s = ctx.req.settings
        want = s.output_flange
        if not want:
            return
        offered, what = ctx.combo.offered_flanges, ctx.combo.flange_owner
        if offered is None:
            ctx.check(self.name, Status.CHECK, f"{what} 출력 플랜지 미확인")
            return
        differs = f"{want} ≠ {', '.join(offered) or '없음'}"
        if want in offered:
            ctx.check(self.name, Status.OK, f"{want} = {what} 플랜지")
        elif s.allow_adaption:
            ctx.check(self.name, Status.CHECK, f"{differs} — 어댑터 필요")
        elif s.match_torque_only:
            ctx.check(self.name, Status.CHECK, f"{differs} — Match torque only이므로 경고만 표시")
        else:
            ctx.check(self.name, Status.FAIL, differs)


class FlangeRating(Rule):
    """Flange rating: 밸브 쪽 플랜지의 규격 한도와 조합의 출력을 비교한다 — 규격은 플랜지 이름마다 넘길 수 있는 토크(와 추력)를 정한다
    (ISO 5210: multi-turn · linear, 토크 · 추력 / ISO 5211: part-turn, 토크 — ISG p.10 · p.14, 표는 p.88 · p.93).

    ISG p.66–67: 사이징 도구는 조합의 출력 토크와 resultant thrust를 알려 줄 뿐 맞는 플랜지를 가리키지 않는다. 기어박스는 크기마다
    플랜지가 둘 이상이라, 조합의 출력 토크(나사 스템 게이트 밸브는 resultant thrust도)를 부록의 표와 비교해 맞는 플랜지를 고른다 —
    "it must be checked". 그 손 확인을 판정으로 옮긴 것이다. SST에는 없는 판정이다.

    - 비교하는 값: 정격 토크(CbRatedTorque)와 Resultant thrust(Thrust 규칙이 앞에서 낸 값 — 추력이 있는 줄만).
    - 줄의 Flange(밸브 쪽, ISG p.14)와 조합의 출력 플랜지(ISG p.66–67)를 본다. 어댑터로 두 플랜지를 연결하면 양쪽의
      한도를 확인하되 한 줄로 판정한다. 이름이 같으면 한 번만 비교하고 쓰지 않는 대안은 판정에 넣지 않는다.
    - 조합의 플랜지(기어는 낼 수 있는 플랜지가 둘 이상이다): 구성(Product options)에서 고른 것(GearedDrive.output_flange)이 있으면
      그것, 없으면 기본이다 — 위 ISG의 손 확인대로 ① 정격 토크 · Resultant thrust가 한도 안인 것 가운데 가장 작은 것,
      ② 없으면 요구 값이 한도 안인 가장 작은 것, ③ 그것도 없으면 가장 큰 것. 한도를 모르는 플랜지는 기본으로 고르지 않는다.
      ISG p.66: 도구는 고른 기어의 기본 플랜지를 내고 사람이 확인한다 — 다른 플랜지는 구성에서 바꾼다(AX의 configuration처럼).
      낼 수 있는 플랜지마다의 비교는 계산 근거(출력 플랜지)와 Evaluation.flange_options에 남긴다.
    - 넘어도 떨어뜨리지 않는다(OK · ⚠뿐): 표는 플랜지를 고르는 길잡이이고(ISG p.88 · p.93), 제조사 정격이 제 플랜지의 규격 값보다 큰
      제품이 있다(원본의 토크표가 그렇다). 요구가 한도 안이면 토크 스위치 설정을 낮추거나 정격 토크 · 추력을 밸브메이커에 알리고
      (ISG p.14: 더 작은 밸브 플랜지에 맞출 때는 정격을 밸브메이커에 알려야 한다), 요구부터 넘으면 밸브의 플랜지가 그 힘에 맞는지
      밸브메이커에 묻는다(ISG p.14: 플랜지가 어긋나면 경보로 본다 — 밸브메이커가 안전율을 셈에 넣지 않았을 수 있다).
    - 한도를 모르면(그 규격에 그 이름의 행이 없다 — F20 · 비교할 값이 있는데 그 한도가 빈 칸이다) ⚠다 — 비교하지 못한 것을
      통과로 보이지 않는다(2026-12-19. 그 전에는 판정을 내지 않았다). `N/A`는 해당 없음이라 비교하지 않는다(ISO 5211의 추력).
      출력 플랜지 이름 자체가 빈 칸이면 줄에 Flange가 있을 때는 Adaption, 없을 때는 여기서 미확인을 알린다.
    - 직결 모델의 제 플랜지도 같이 본다: 추력 한도(Thrust)는 제조사의 베이스 정격이고, 그 플랜지의 규격 추력은 여기서만 비교한다.
      ISG p.66은 직결을 문제 삼지 않는다(도구가 그 토크 · 추력에 맞는 액추에이터를 찾는다 — Rotork 액추에이터는 규격대로
      설계한다, p.14). 원본의 직결 모델은 정격이 제 플랜지의 규격 값보다 큰 칸이 많아 그 전제와 달라 직결에도 낸다 —
      ISG보다 엄격한 채로 둔다(사용자 결정 2026-12-23)."""

    name = CheckName.FLANGE_RATING
    LOWER: ClassVar[str] = "설정 토크를 낮추거나 밸브메이커에 정격 전달 필요"
    ASK: ClassVar[str] = "밸브메이커에 밸브 플랜지 확인 필요"
    UNKNOWN: ClassVar[str] = "플랜지 한도 확인 필요"
    ADVICE: ClassVar[dict[int | None, str]] = {1: LOWER, 2: ASK, None: UNKNOWN}

    def apply(self, ctx: Evaluating) -> None:
        req, combo = ctx.req, ctx.combo
        standard = "ISO5211" if req.required_turn_type == "Part" else "ISO5210"
        wanted = req.settings.output_flange
        offered = combo.offered_flanges
        if offered is None and not wanted:  # 빈 칸은 미확인. N/A(빈 튜플)는 해당 없음이다.
            ctx.check(self.name, Status.CHECK, f"{combo.flange_owner} 출력 플랜지 미확인")
            return
        offered = offered or ()
        judged = {f: self._judge(ctx, standard, f) for f in dict.fromkeys(((wanted,) if wanted else ()) + offered)}
        fixed = wanted in offered
        default = wanted if fixed else offered[0] if len(offered) == 1 else self._default(offered, judged)
        picked = combo.output_flange if not fixed and combo.output_flange in offered else None
        own = picked or default
        if own:
            ctx.perf["flange"] = own
        if len(offered) > 1:
            ctx.flange_options = tuple(FlangeOption(f, *judged[f], default=f == default) for f in offered)
            ctx.flange_fixed = fixed
            why = "줄의 Flange" if fixed else "선택한 플랜지" if picked else "기본"
            for f in offered:
                fit, compared = judged[f]
                ctx.explain("출력 플랜지", compared or "비교할 값 없음",
                            f"{f}: {FlangeOption.WORDS[fit]}" + (f" — {why}" if f == own else ""))
        # 어댑터가 있으면 밸브와 출력 양쪽이 하중을 받는다. 경고 수와 순위에는 한 번만 반영한다.
        parts = []
        status = Status.OK
        sides = (("밸브 ", wanted), ("출력 ", own)) if wanted and own and wanted != own else (("", wanted or own),)
        for side, flange in sides:
            if not flange:
                continue
            fit, compared = judged[flange]
            if not compared:
                continue
            if fit != 0:
                status = Status.CHECK
                compared += f" — {self.ADVICE[fit]}"
            parts.append(f"{side}{flange}: {compared}")
        if not own:  # 어느 출력 플랜지도 한도를 다 알지 못해 기본을 정하지 못했다.
            unknown = " · ".join(f for f in offered if judged[f][1])
            if unknown:
                status = Status.CHECK
                parts.append(f"{unknown}: {self._unknown(standard)} — {self.UNKNOWN}")
        if parts:
            ctx.check(self.name, status, " / ".join(parts))

    @staticmethod
    def _unknown(standard: str) -> str:
        return f"규격 한도 미확인 (ISO {standard[3:]})"

    @staticmethod
    def _judge(ctx: Evaluating, standard: str, flange: str) -> tuple[int | None, str]:
        """그 플랜지의 규격 한도와 조합의 출력을 비교한 것 — (FlangeOption.fit, 비교한 글). 비교할 값(토크 · 추력)이 있는데
        그 한도를 모르면(그 규격에 그 이름의 행이 없다 · 빈 칸이다) fit은 None이고 글에 '한도 미확인'이 남는다.
        비교할 값이 없으면 (None, "")."""
        req = ctx.req
        row = ctx.catalog.flanges.get((standard, flange))
        loads = ((ctx.torque, "max_torque_nm", "토크", "정격", "요구", ctx.rated, 0, req.required_seating_torque_nm),
                 (ctx.force, "max_thrust_kn", "추력", "Resultant thrust", "요구 추력", ctx.perf.get("resultant_thrust"), 1,
                  req.required_seating_thrust_kn))
        if row is None:                                    # 그 규격에 없는 이름이다 (F20)
            has_torque = ctx.rated is not None or req.required_seating_torque_nm is not None
            return None, FlangeRating._unknown(standard) if has_torque else ""
        parts, fit, blank = [], 0, False
        for q, column, limit_word, rated_word, need_word, rated, digits, need in loads:
            cell = getattr(row, column)
            if cell is NA or (rated is None and need is None):   # 해당 없음(ISO 5211의 추력) · 그 힘이 없는 줄
                continue
            limit = num(cell)
            if limit is None:                              # 빈 칸 — 미확인. 0이나 다른 값으로 바꾸지 않는다
                parts.append(f"{limit_word} 한도 미확인")
                blank = True
                continue
            # 밸브 토크가 0이면 Resultant thrust는 구할 수 없어도 요구 추력의 한도 초과는 알 수 있다.
            pairs = [(value, places, limit, EXACT) for value, places in ((rated, digits), (need, 1)) if value is not None]
            x = _more_digits(q.fixed, *pairs)
            top = f"한도 {q.plain(limit)}"
            want = _beside(q.fixed(need, 1 + x), need, limit, q.plain(limit)) if need is not None else ""
            if need is not None and not at_most(need, limit):
                parts.append(f"{need_word} {want} > {top} {q.name}")
                fit = 2
            elif rated is not None:
                have = _beside(q.fixed(rated, digits + x), rated, limit, q.plain(limit))
                if not at_most(rated, limit):
                    parts.append(f"{rated_word} {have} > {top}{f' ≥ {need_word} {want}' if want else ''} {q.name}")
                    fit = max(fit, 1)
                else:
                    parts.append(f"{rated_word} {have} ≤ {top} {q.name}")
        return (None if blank else fit, f"{' · '.join(parts)} (ISO {standard[3:]})") if parts else (None, "")

    @staticmethod
    def _default(offered: tuple[str, ...], judged: dict[str, tuple[int | None, str]]) -> str | None:
        """기본 플랜지 — 한도 안의 가장 작은 것, 없으면 요구가 한도 안인 가장 작은 것, 그것도 없으면 가장 큰 것.
        한도를 모르는 플랜지는 고르지 않는다(하나도 비교하지 못하면 None)."""
        comparable = [f for f in offered if judged[f][0] is not None]
        for level in (0, 1):
            fits = [f for f in comparable if judged[f][0] == level]
            if fits:
                return min(fits, key=_flange_size)
        return max(comparable, key=_flange_size, default=None)


def _flange_size(name: str) -> float:
    """플랜지 이름의 숫자 (F16 → 16) — 클수록 큰 플랜지다. 숫자가 없는 이름은 가장 큰 것으로 본다."""
    found = re.search(r"\d+(?:\.\d+)?", name)
    return float(found.group()) if found else math.inf


# ── 전원 · 외함 · starts · MAST ───────────────────────────────

class PowerSupply(Rule):
    """전원 (SST PowerSupplyName 380-3-60): 모델의 계열 값인 표준 · 옵션 전압 · 상 · 주파수.
    옵션 전압이면 모델은 받는다 — 붙일 옵션(Options.added_when = supply=option, 예: HV600)은 Product options가 붙인다."""

    name = CheckName.POWER_SUPPLY

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.req.settings.voltage_v is not None

    def apply(self, ctx: Evaluating) -> None:
        s, model = ctx.req.settings, ctx.combo.model
        name = f"{fmt(s.voltage_v)}-{s.phase}-{s.frequency_hz}"
        ctx.perf["power_supply_name"] = name
        supply = model.supply
        avail = supply.availability(s.voltage_v, s.phase, s.frequency_hz)
        if avail == "N":
            ctx.check(self.name, Status.FAIL, f"{name}: {model.range} 전원 사양에 없음")
        elif avail is None:
            ctx.check(self.name, Status.CHECK, f"{name} 가능 여부 미확인")
        elif avail == "옵션":
            ctx.check(self.name, Status.OK, f"{name} 옵션 전압 — Configuration에서 옵션이 추가됨")
        else:
            ctx.check(self.name, Status.OK, f"{name} {avail}")


class Enclosure(Rule):
    """외함: 방폭 요구면 모델이 방폭(Ex d)으로 나와야 한다 — 계열 값 exp. 기어는 기어 계열 값 exp.
    비면 ⚠(미확인). 방폭 옵션(EXP)은 Product options가 붙인다."""

    name = CheckName.ENCLOSURE

    def applies(self, ctx: Evaluating) -> bool:
        return ctx.req.settings.enclosure_type == "Explosionproof"

    def apply(self, ctx: Evaluating) -> None:
        model = ctx.combo.model
        exp = model.exp if known(model.exp) else None
        ctx.check(self.name, {"Y": Status.OK, "N": Status.FAIL}.get(exp, Status.CHECK),
                  f"방폭(Ex d) {exp or '미확인'} ({model.size})")
        g = ctx.combo.gearbox
        if g is not None:
            g_exp = g.exp if known(g.exp) else None
            ctx.check(self.name, {"Y": Status.OK, "N": Status.FAIL}.get(g_exp, Status.CHECK),
                      f"방폭 {g_exp or '미확인'} ({g.name})")


class Starts(Rule):
    """Starts: 요구 시동 횟수 ≤ 계열의 최대 starts/h (ISG p.15–17). 비면 ⚠(미확인)."""

    name = CheckName.STARTS

    def applies(self, ctx: Evaluating) -> bool:
        return bool(ctx.req.settings.min_starts_per_hour)

    def apply(self, ctx: Evaluating) -> None:
        need, model = ctx.req.settings.min_starts_per_hour, ctx.combo.model
        have = num(model.max_starts_per_hour)
        if have is None:
            ctx.check(self.name, Status.CHECK, f"요구 {fmt(need)}회/h — {model.range_name} 최대 starts/h 미확인")
        elif at_least(have, need):
            ctx.check(self.name, Status.OK, f"{fmt(have)} ≥ {fmt(need)}회/h")
        else:
            ctx.check(self.name, Status.FAIL, f"{fmt(have)} < {fmt(need)}회/h")


class Mast(Rule):
    """MAST (ISG p.56–57): multi-turn은 오작동 때 정격의 140% 이상에서 stall할 수 있어 MAST와는 stall을 비교한다.
    stall 배수는 계열 값(stall_factor)이다. 비면 ISG의 띠(IQ·CKc 1.5배, 비지능형 2배)로 보고, 2배로도 MAST 안이면 ✅,
    아니면 ⚠ 확인필요 — 사유 글은 1.5배로도 넘는지(띠 > MAST), 2배일 때만 넘는지(MAST가 띠 안)를 나눠 적는다.
    배수를 알면 그 배수로 보고, 넘으면 ⚠(토크 스위치 설정 · 밸브메이커 확인).

    stall = 모터 최대 토크(× 기어 MA). 기어의 입력 · 출력 한도는 stall을 막지 못하므로 그 한도로 제한하지 않는다.
    MAST 추력은 stall 토크가 낼 추력(밸브 추력 × stall ÷ 밸브 토크)과 비교한다 — 밸브 추력 · 토크가 없어 비교하지 못하면
    말없이 건너뛰지 않고 ⚠로 알린다."""

    name = CheckName.MAST

    def applies(self, ctx: Evaluating) -> bool:
        line = ctx.req.line
        return line.mast_torque_nm is not None or line.mast_thrust_kn is not None

    def apply(self, ctx: Evaluating) -> None:
        line, model = ctx.req.line, ctx.combo.model
        motor_t, ma = ctx.combo.speed.torque, ctx.combo.stall_ma
        if motor_t is None or ma is None:
            return
        factor = num(model.stall_factor)
        band = (factor, factor) if factor is not None else ISG_STALL_BAND
        lo, hi = (motor_t * ma * f for f in band)
        gear = f" × MA {fmt(ma)}" if ctx.combo.gearbox else ""
        times = fmt(factor) if factor is not None else "1.5–2"
        t = ctx.torque
        ctx.explain("Stall (MAST 비교)", f"모터 최대 {t.plain(motor_t)}{gear} × {times}",
                    f"{t.fixed(lo, 0)} {t.name}" if lo == hi else f"{t.fixed(lo, 0)}–{t.fixed(hi, 0)} {t.name}")
        checks = []
        if line.mast_torque_nm is not None:
            checks.append((t, lo, hi, line.mast_torque_nm))
        if line.mast_thrust_kn is not None and line.seating_thrust_kn and line.seating_torque_nm:
            per_nm = line.seating_thrust_kn / line.seating_torque_nm
            checks.append((ctx.force, lo * per_nm, hi * per_nm, line.mast_thrust_kn))
        for q, s_lo, s_hi, mast in checks:
            if at_most(s_hi, mast):
                ctx.check(self.name, Status.OK, f"stall 최대 {q.fixed(s_hi, 1)} ≤ MAST {q.plain(mast)} {q.name}")
            elif factor is None:
                over = (f"· 2배이면 MAST {q.plain(mast)} {q.name} 초과" if at_most(s_lo, mast)   # MAST가 띠 안에 있다
                        else f"> MAST {q.plain(mast)} {q.name}")
                ctx.check(self.name, Status.CHECK,
                          f"stall {q.fixed(s_lo, 1)}–{q.fixed(s_hi, 1)} {q.name} (1.5–2배, {model.range_name} 배수 미확인) {over} "
                          "— 토크 스위치 설정과 밸브메이커 확인 (확인필요)")
            else:
                ctx.check(self.name, Status.CHECK,
                          f"stall {q.fixed(s_hi, 1)} {q.name} > MAST {q.plain(mast)} {q.name} — 토크 스위치 설정과 밸브메이커 확인")
        if line.mast_thrust_kn is not None and not (line.seating_thrust_kn and line.seating_torque_nm):
            k = ctx.force
            ctx.check(self.name, Status.CHECK, f"MAST 추력 {k.plain(line.mast_thrust_kn)} {k.name} — Valve required thrust · torque가 "
                      "없어 stall 추력과 비교 불가")


class RankPrice(Step):
    """순위 가격 (SST CbRankPrice) — 가격은 서비스가 정한다(price_of): 액추에이터 + 기어, 사이징 물건만이다."""

    def apply(self, ctx: Evaluating) -> None:
        ctx.perf["rank_price"] = ctx.price_of(ctx)


STEPS: tuple[Step, ...] = (
    ActuatorTorque(), GearData(), CombinationValues(),
    SeatingTorque(), GearboxInput(), TorqueSetting(), GearboxRpm(), ModulatingTorque(), Thrust(), ModulatingThrust(), StrokeTime(), LimitedTurns(),
    Pairing(), CouplingType(), BaseDimension(), ThrustCompensationBase(), StemDimension(), OutputFlange(), FlangeRating(),
    PowerSupply(), Enclosure(), Starts(), Mast(), RimPull(),
    RankPrice(),
)
