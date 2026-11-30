"""④ 판단 — 점검표 행마다 하나씩, 선정에 영향을 주는 점검.

모든 점검은 같은 인터페이스(`Check.evaluate(ctx) → Verdict`)를 다르게 구현한다. 근거는 클래스 docstring과
`source`에 적는다. 점검이 내는 상태:
- 충족 / 확인필요(근거에 빈 칸·충돌·확인필요 규칙) / Clarification(요구가 비었다) / Deviation(예외로 낼 수 있다)
- 불가(안 된다) / 평가 불가(계산에 꼭 필요한 모델 값이 비었다)

결선·도장·문서·상업 행은 사이징과 무관해 여기서 판정하지 않는다.
"""
from __future__ import annotations

import re
from abc import ABC, abstractmethod
from dataclasses import dataclass

from .actuator import Catalog, MissingField, MultiTurnActuator, PartTurnActuator, SAActuator, known
from .checklist import ChecklistRow as Row
from .drive import Drive
from .project import Motion, PowerSupply, SizingPolicy, ValveTag
from .quantity import Thrust, Torque
from .status import Status, worst
from .trace import TraceLine, Verdict

EPS = 1e-9


@dataclass(frozen=True)
class CheckContext:
    tag: ValveTag
    drive: Drive
    policy: SizingPolicy
    hz: int
    catalog: Catalog
    power: PowerSupply | None       # 태그 값이 없으면 프로젝트 공통값

    @property
    def actuator(self):
        return self.drive.actuator


class Check(ABC):
    row: Row
    source: str = ""

    @abstractmethod
    def evaluate(self, ctx: CheckContext) -> Verdict: ...

    def v(self, status: Status, message: str = "", **kw) -> Verdict:
        return Verdict(self.row, status, message, source=kw.pop("source", self.source), **kw)


def _opt(actuator, code: str) -> tuple[Status, str]:
    """ICO 옵션 가능 여부 → (상태, 설명)."""
    s = actuator.option_status(code)
    if s in ("Y", "FREE", "INCL"):
        return Status.OK, {"Y": "옵션", "FREE": "무상 포함", "INCL": "기본 포함"}[s]
    if s == "N":
        return Status.FAIL, "ICO 가격표에서 N/A"
    return Status.UNVERIFIED, "옵션 가능 여부·가격 미확인"


# ---------------------------------------------------------------- 밸브: 맞는 밸브
class MotionCheck(Check):
    """밸브의 움직임과 구동 형태가 맞는가. 나사 스템 밸브는 multi-turn, ball·butterfly·plug는 part-turn
    (볼트 액추에이터.md 선정 포인트, 전동 가이드 p.8–11). 90°가 아니면 EXT 옵션(볼트 Noah NA.md)."""
    row = Row.VALVE_TYPE
    source = "볼트 액추에이터.md 선정 포인트 (전동 가이드 p.8–11)"

    def evaluate(self, ctx):
        tag, d = ctx.tag, ctx.drive
        if tag.motion is not d.motion:
            return self.v(Status.FAIL, f"{tag.motion.value} 밸브에 {d.motion.value} 구동")
        if d.motion is Motion.PART_TURN and tag.valve.angle_deg != 90:
            st, why = _opt(ctx.actuator, "EXT")
            if st is Status.FAIL:
                return self.v(Status.FAIL, f"회전각 {tag.valve.angle_deg:g}° → EXT {why}")
            return self.v(Status.UNVERIFIED, f"회전각 {tag.valve.angle_deg:g}° → EXT ({why}), EXT 작동시간 확인필요",
                          needs_options=("EXT",))
        return self.v(Status.OK, f"{tag.motion.value}")


# ---------------------------------------------------------------- 밸브: 토크 / 추력
class TorqueThrustCheck(Check):
    """출력 ≥ 요구 × SF ÷ (1 − 마진). 실제 SF = 출력 ÷ 원래 요구 (볼트 견적.md: NOAH가 계산한 SF를 옮기지 않고
    다시 계산한다). 추력은 요구 × SF ≤ 최대 추력 (전동 가이드 p.55: gate valve는 토크·추력에 같은 SF).
    multi-turn은 출력 설정 토크 %도 계산한다(SizingPolicy.setting_step)."""
    row = Row.TORQUE_THRUST
    source = "전동 가이드 p.55–57, 볼트 견적.md 절차 2, SizingPolicy"

    def evaluate(self, ctx):
        tag, d, pol, a = ctx.tag, ctx.drive, ctx.policy, ctx.actuator
        raw = tag.req.torque
        cap = d.capacity(tag.req.mode)
        if cap.torque is None:
            col = "max_torque_nm" if isinstance(a, MultiTurnActuator) else "torque_nm"
            return self.v(Status.NOT_EVALUABLE, "최대 토크 미확인", missing=(a.missing(col),))
        need = pol.required_capacity(raw)
        sf_txt = f"SF {pol.sf:g}" if pol.sf else "SF 미지정(적용 안 함)"
        floor = (f", 최소 {pol.min_design_kgm:g} kg·m" if pol.min_design_kgm
                 and (raw * pol.sf_value).kgm < pol.min_design_kgm else "")
        trace = [TraceLine("요구 토크", f"{raw.kgm:.2f} kg·m × {pol.sf_value:g} ({sf_txt}{floor})",
                           f"{pol.design(raw).kgm:.2f} kg·m")]
        if pol.torque_margin:
            trace.append(TraceLine("선정 기준", f"{pol.design(raw).kgm:.2f} ÷ (1 − {pol.torque_margin:g})",
                                   f"{need.kgm:.2f} kg·m ({need.nm:.0f} N·m)", pol.name))
        trace.append(TraceLine("출력 토크", f"{d.label}" + (f" × {cap.factor:g}" if cap.factor != 1 else ""),
                               f"{cap.torque.kgm:.2f} kg·m ({cap.torque.nm:.0f} N·m)",
                               a.sources.get("torque", "") + (f"; {cap.note}" if cap.note else "")))
        data = {"capacity": cap.torque, "need": need, "actual_sf": cap.torque.nm / raw.nm if raw.nm else None}
        trace.append(TraceLine("실제 SF", f"{cap.torque.nm:.0f} ÷ {raw.nm:.0f} N·m",
                               f"{data['actual_sf']:.2f}" if data["actual_sf"] else "-"))
        status, notes = Status.OK, []
        if cap.torque.nm + EPS < need.nm:
            short = 1 - cap.torque.nm / need.nm
            if short > pol.shortfall_tol + EPS:
                # 몇 % 모자란지 적는다: 프로젝트의 부족 허용오차를 켤지 사람이 정할 수 있게
                return self.v(Status.FAIL, f"토크 부족 {cap.torque.kgm:.2f} < {need.kgm:.2f} kg·m ({short:.1%} 부족)",
                              trace=tuple(trace), data=data)
            status = Status.UNVERIFIED
            notes.append(f"기준보다 {short:.1%} 부족 — 허용오차 {pol.shortfall_tol:.0%} 안")
        if cap.confidence != "확인":
            status = Status.UNVERIFIED
            notes.append(cap.note)
        if {"max_torque_nm", "torque_nm"} & a.conflicted:
            status = Status.UNVERIFIED
            notes.append("토크표 출처 충돌 (conflicts.csv)")
        # 출력 설정 토크 (multi-turn 토크 스위치)
        ratio = pol.setting_ratio(raw, cap.torque) if isinstance(a, MultiTurnActuator) else None
        if ratio is not None:
            data["setting_ratio"] = ratio
            data["setting_torque"] = cap.torque * ratio
            trace.append(TraceLine("출력 설정 토크", f"올림({pol.design(raw).kgm:.2f} ÷ {cap.torque.kgm:.2f}, "
                                   f"{pol.setting_step:.0%})", f"{ratio:.0%} = {(cap.torque * ratio).kgm:.2f} kg·m"))
        # MAST: 설정 토크(없으면 최대 토크) ≤ 밸브 MAST (전동 가이드 p.56–57)
        if tag.req.mast is not None:
            lim = data.get("setting_torque") or cap.torque
            trace.append(TraceLine("MAST", f"{lim.kgm:.2f} ≤ {tag.req.mast.kgm:.2f} kg·m"))
            if lim.nm > tag.req.mast.nm + EPS:
                return self.v(Status.FAIL, "MAST 초과", trace=tuple(trace), data=data)
        # 추력 (multi-turn)
        if isinstance(a, MultiTurnActuator) and tag.req.thrust and tag.req.thrust.kn > 0:
            mx = d.max_thrust(tag.valve)
            design = tag.req.thrust * pol.sf_value
            if mx is None:
                base = a.base_for(tag.valve.flange)
                miss = (a.missing("max_thrust_kn"),) if base is not None else ()
                return self.v(Status.NOT_EVALUABLE, "최대 추력 미확인", missing=miss, trace=tuple(trace), data=data)
            trace.append(TraceLine("추력", f"{design.kgf:,.0f} kgf ({design.kn:.1f} kN) ≤ {mx.kn:g} kN",
                                   "", "GECK-Ver.A p.7 최대 추력"))
            if design.kn > mx.kn + EPS:
                over = design.kn / mx.kn - 1
                if over > pol.shortfall_tol + EPS:
                    return self.v(Status.FAIL, f"추력 부족 {design.kn:.1f} > {mx.kn:g} kN ({over:.1%} 초과)",
                                  trace=tuple(trace), data=data)
                status = Status.UNVERIFIED
                notes.append(f"추력이 최대보다 {over:.1%} 많다 — 허용오차 {pol.shortfall_tol:.0%} 안")
        cmp = "≥" if cap.torque.nm + EPS >= need.nm else "<"     # 허용오차 안으로 모자라면 '<'
        msg = f"출력 {cap.torque.kgm:.2f} {cmp} {need.kgm:.2f} kg·m, 실제 SF {data['actual_sf']:.2f}"
        if notes:
            msg += " — " + "; ".join(notes)
        return self.v(status, msg, trace=tuple(trace), data=data)


# ---------------------------------------------------------------- 작동: 작동시간
class OpTimeCheck(Check):
    """요구 작동시간 안에 드는가. 표기: '< N'(상한, 정책의 작동시간 여유를 둔다), '목표 ± 허용범위', '범위'.
    요구가 없으면 계산값만 보인다(전동 가이드 p.60: 미지정 시 밸브 크기 12"당 1분 — 견적서에 가정으로 적는다)."""
    row = Row.OP_TIME
    source = "전동 가이드 p.60–61, SizingPolicy"

    def evaluate(self, ctx):
        tag, d, pol = ctx.tag, ctx.drive, ctx.policy
        op = d.operating_time(tag.valve, ctx.hz)
        if op.seconds is None:
            if op.missing:
                return self.v(Status.NOT_EVALUABLE, op.formula, missing=op.missing)
            return self.v(Status.CLARIFY, op.formula)
        trace = [TraceLine("작동시간", op.formula, f"{op.seconds:.1f}초")]
        data = {"op_time_s": op.seconds}
        req = tag.req.op_time
        if req.kind == "none":
            return self.v(Status.OK, f"{op.seconds:.1f}초 (요구 없음)", trace=tuple(trace), data=data)
        lo, hi = pol.op_time_window(req)
        rng = f"{'' if lo is None else f'{lo:.1f}'}~{'' if hi is None else f'{hi:.1f}'}초"
        trace.append(TraceLine("허용 구간", f"요구 {req.raw}" + (f", 여유 {pol.op_time_margin:.0%}" if req.kind == 'max' and pol.op_time_margin else ""), rng))
        if (lo is not None and op.seconds < lo - EPS) or (hi is not None and op.seconds > hi + EPS):
            return self.v(Status.FAIL, f"{op.seconds:.1f}초, 허용 {rng}", trace=tuple(trace), data=data)
        st = Status.UNVERIFIED if op.confidence != "확인" else Status.OK
        return self.v(st, f"{op.seconds:.1f}초 (허용 {rng})", trace=tuple(trace), data=data)


# ---------------------------------------------------------------- 밸브: 마운팅·스템
class MountingCheck(Check):
    """플랜지가 맞는가, 스템이 들어가는가.
    - 밸브 플랜지가 액추에이터에 없으면 불가 (볼트 MRC Global (UK) 견적: 토크가 맞아도 플랜지로 NA019를 뺐다).
    - part-turn 스템이 최대치를 넘으면 Deviation: bracket·coupling은 조립 쪽 scope (볼트 견적.md 점검표).
    - multi-turn 스템이 베이스 보어를 넘으면 불가: 한 크기 올린다 (볼트 기어박스.md 사이징 순서, 전동 가이드 p.84).
    - NA의 스템 가공은 Bush-SQ(square·key) 또는 Bush-STAR 옵션 (볼트 Noah NA.md Bushing)."""
    row = Row.MOUNTING
    source = "볼트 견적.md 점검표, Noah NA.md 플랜지·스템 최대치, 기어박스.md"

    def evaluate(self, ctx):
        tag, d, a = ctx.tag, ctx.drive, ctx.actuator
        v = tag.valve
        statuses, msgs, trace, missing, needs = [], [], [], [], []
        neutral: list[Status] = []   # 순위에 쓰지 않는 상태 (스템 Deviation)
        flanges = d.output_flanges(v)
        flange_cols = {"flange_std", "flange_alt", "flanges"}
        if not v.flange:
            statuses.append(Status.CLARIFY)
            msgs.append("밸브 플랜지 미입력" + (f" (액추에이터: {'/'.join(flanges)})" if flanges else ""))
        elif flanges is None:
            statuses.append(Status.UNVERIFIED)
            msgs.append(f"{v.flange}: 액추에이터 플랜지 미확인")
            missing.append(a.missing("flange_std" if isinstance(a, PartTurnActuator) else "flange"))
        elif v.flange not in flanges:
            return self.v(Status.FAIL, f"플랜지 불일치: 밸브 {v.flange}, 액추에이터 {'/'.join(flanges)}")
        else:
            if flange_cols & a.conflicted:
                statuses.append(Status.UNVERIFIED)
                msgs.append(f"{v.flange} (플랜지 출처 충돌 → NOAH 확인)")
            else:
                statuses.append(Status.OK)
                msgs.append(v.flange)
        s = v.stem
        if s.size_mm:
            lim = d.stem_limit(v)
            if lim.limit_mm is None:
                if lim.missing:
                    statuses.append(Status.UNVERIFIED)
                    missing.extend(lim.missing)
                    msgs.append(f"스템 {s.size_mm:g} mm: {lim.basis} 미확인")
                elif "미입력" in lim.basis:
                    statuses.append(Status.CLARIFY)
                    msgs.append("스템 형태(square·key·star) 미입력")
                else:
                    statuses.append(Status.FAIL)
                    msgs.append(f"스템 {lim.basis}")
            else:
                trace.append(TraceLine("스템", f"{s.size_mm:g} mm ≤ {lim.limit_mm:g} mm ({lim.basis})"))
                if s.size_mm > lim.limit_mm + EPS:
                    if d.motion is Motion.MULTI_TURN:
                        return self.v(Status.FAIL, f"스템 {s.size_mm:g} > {lim.limit_mm:g} mm ({lim.basis})",
                                      trace=tuple(trace))
                    neutral.append(Status.DEVIATION)
                    msgs.append(f"스템 {s.size_mm:g} > {lim.limit_mm:g} mm ({lim.basis}) — bracket·coupling은 조립 쪽 scope")
                elif isinstance(a, SAActuator) and (s.drive or "").upper() == "SQUARE":
                    ok = {a.stem_square_max_mm, *a.square_inserts_mm}
                    if s.size_mm not in ok:
                        neutral.append(Status.DEVIATION)
                        msgs.append(f"SA는 square {'/'.join(f'{x:g}' for x in sorted(ok, reverse=True))}만 (인서트), {s.size_mm:g} mm는 가공 필요")
                    else:
                        statuses.append(Status.OK)
                else:
                    statuses.append(Status.OK)
                    if isinstance(a, PartTurnActuator) and not isinstance(a, SAActuator):
                        code = "Bush-STAR" if (s.drive or "").upper() == "STAR" else "Bush-SQ"
                        st, why = _opt(a, code)
                        if st is Status.FAIL:
                            statuses.append(Status.DEVIATION)
                            msgs.append(f"{code} {why}")
                        else:
                            needs.append(code)
        # 스템 때문에 액추에이터를 키우지 않는다(볼트 견적.md: bracket·coupling은 조립 쪽 scope, Noah NA.md Bushing).
        # 그래서 스템 Deviation은 결과에는 보이되 순위에는 쓰지 않는다.
        return self.v(worst(statuses + neutral), "; ".join(m for m in msgs if m), needs_options=tuple(needs),
                      trace=tuple(trace), missing=tuple(missing), rank_status=worst(statuses))


# ---------------------------------------------------------------- 전원
class PowerCheck(Check):
    """요구 전원을 그 모델이 만드는가. 220VDC는 NA·SA 모두 만들지 않는다(볼트 Noah NA.md·Noah SA.md 전원,
    사양 검토.md 자주 걸리는 요구). NA의 DC 전원은 옵션(DCM, ICO DC24V)."""
    row = Row.POWER
    source = "electrical.csv (GECK 제원·표준 사양), 볼트 Noah NA.md·SA.md 전원"

    def evaluate(self, ctx):
        a, sup = ctx.actuator, ctx.power
        if sup is None:
            return self.v(Status.CLARIFY, "전원 미입력")
        if isinstance(a, PartTurnActuator) and sup.phase == "DC" and sup.voltage not in (12, 24):
            return self.v(Status.FAIL, f"{sup}: NOAH는 만들지 않는다", source="볼트 Noah NA.md·Noah SA.md 전원 (220VDC 미제작)")
        if isinstance(a, MultiTurnActuator) and sup.hz and sup.hz != a.hz:
            return self.v(Status.FAIL, f"{sup.hz} Hz 전원, 이 행은 {a.hz} Hz")
        p = a.power_option(sup)
        if p is None:
            if not any(x.phase == sup.phase for x in a.powers):
                return self.v(Status.FAIL, f"{sup}: 이 모델에 그 상의 전원이 없다")
            return self.v(Status.UNVERIFIED, f"{sup}: 카탈로그에 없는 전압 — NOAH 확인",
                          missing=(MissingField("electrical", f"{a.code} {sup}", "available", "NOAH 기술"),))
        if p.available == "N":
            return self.v(Status.FAIL, f"{sup}: 카탈로그 '–' (공급 안 됨)")
        if p.available is None:
            return self.v(Status.UNVERIFIED, f"{sup}: 공급 가능 여부 미확인",
                          missing=(MissingField("electrical", f"{a.code} {sup}", "available", "NOAH 기술"),))
        if p.available == "OPT" and sup.phase == "DC":
            if sup.voltage == 24 and isinstance(a, PartTurnActuator):
                st, why = _opt(a, "DC24V")
                if st is Status.FAIL:
                    return self.v(Status.FAIL, f"{sup}: DC24V {why}")
                return self.v(st, f"{sup} (DC24V {why})", needs_options=("DC24V",))
            return self.v(Status.UNVERIFIED, f"{sup}: 옵션 전압, 가격 항목 미확인")
        return self.v(Status.OK, f"{sup}" + (" (옵션 전압)" if p.available == "OPT" else ""))


# ---------------------------------------------------------------- 외함: IP·방폭·주위온도
def _ex_parts(marking: str | None) -> tuple[str | None, int | None]:
    if not marking:
        return None, None
    g = re.search(r"II([ABC])", marking)
    t = re.search(r"T([1-6])", marking)
    return (f"II{g.group(1)}" if g else None), (int(t.group(1)) if t else None)


class EnclosureCheck(Check):
    """IP, 방폭, 주위온도.
    - IP67을 NEMA 4/4X로 보지 않는다 (볼트 IP 등급.md). IP68 옵션은 ICO 가격 항목이 없어 확인필요.
    - 방폭은 가스 구역만 인증(볼트 Noah SA.md ATEX·IECEx 인증 범위, 사양 검토.md). 분진 구역 요구는 불가.
    - SA의 방폭은 X 모델(SA005X·SA009X), SA003은 방폭형이 없다. NA·MA는 EXP 옵션."""
    row = Row.EX
    source = "enclosure.csv (GECK 표준·옵션 사양), 볼트 방폭 인증.md, Noah SA.md"

    def evaluate(self, ctx):
        a, req = ctx.actuator, ctx.tag.req
        enc = a.enclosure
        statuses, msgs, needs, missing = [], [], [], []
        if enc is None:
            return self.v(Status.UNVERIFIED, "외함 사양 미확인")
        # IP
        if req.ip:
            want = req.ip.upper().replace(" ", "")
            if want == (enc.ip_std or "").upper():
                statuses.append(Status.OK)
                msgs.append(want)
            elif want in [x.upper() for x in enc.ip_options]:
                statuses.append(Status.UNVERIFIED)
                msgs.append(f"{want} 옵션 (가격 항목 미확인)")
            elif want == "IP67" and (enc.ip_std or "").upper() == "IP68":
                statuses.append(Status.OK)
                msgs.append("IP68 (IP67 요구 충족)")
            else:
                statuses.append(Status.DEVIATION)
                msgs.append(f"{want} 요구, 제품 {enc.ip_std}")
        # 방폭
        ex = req.ex
        if ex.required:
            if ex.area == "dust":
                return self.v(Status.FAIL, "분진 구역 요구 — 가스 방폭만 인증", source=self.source)
            marking, code = (enc.ex_std, None) if enc.ex_std else (enc.ex_option, enc.ex_option_code)
            if not marking:
                return self.v(Status.FAIL, "방폭형이 없다")
            g, t = _ex_parts(marking)
            if ex.group and g and ex.group > g:
                return self.v(Status.FAIL, f"가스 그룹 {ex.group} 요구, 제품 {g}")
            if ex.tclass and t and t < ex.tclass:
                return self.v(Status.FAIL, f"T{ex.tclass} 요구, 제품 T{t}")
            if code:
                st, why = _opt(a, code)
                if st is Status.FAIL:
                    return self.v(Status.FAIL, f"{code} {why}")
                statuses.append(st)
                needs.append(code)
                msgs.append(f"{marking} ({code} {why})")
            else:
                statuses.append(Status.OK)
                msgs.append(marking)
        # 주위온도
        lo, hi = req.ambient_min_c, req.ambient_max_c
        if lo is not None or hi is not None:
            amin, amax = enc.ambient_min_c, enc.ambient_max_c
            if hi is not None:
                if amax is None:
                    statuses.append(Status.UNVERIFIED)
                    msgs.append("최고 주위온도 미확인")
                elif hi > amax:
                    statuses.append(Status.FAIL)
                    msgs.append(f"최고 {hi:g}°C > {amax:g}°C")
                elif "ambient_max_c" in enc.conflicted and (ex.required or hi > 55):
                    statuses.append(Status.UNVERIFIED)
                    msgs.append(f"최고 {hi:g}°C — 주위온도 출처 충돌 (인증서 범위 확인)")
            if lo is not None:
                if amin is None:
                    statuses.append(Status.UNVERIFIED)
                    msgs.append("최저 주위온도 미확인")
                elif lo < amin:
                    opt = next((t for t in sorted(enc.low_temp_options, reverse=True) if t <= lo), None)
                    if opt is None:
                        statuses.append(Status.FAIL)
                        msgs.append(f"최저 {lo:g}°C < {amin:g}°C, 저온 옵션 없음")
                    else:
                        st, why = _opt(a, f"{opt:g}")
                        statuses.append(Status.FAIL if st is Status.FAIL else st)
                        needs.append(f"{opt:g}")
                        msgs.append(f"저온 {opt:g}°C 옵션 ({why})")
        if not statuses:
            return self.v(Status.OK, "요구 없음")
        return self.v(worst(statuses), "; ".join(msgs), needs_options=tuple(needs), missing=tuple(missing))


# ---------------------------------------------------------------- 작동: Duty / 제어
class ControlCheck(Check):
    """Modulating과 제어 옵션. NA·MA는 PCU 옵션, SA는 L 모델의 PCU 타입이어야 한다(볼트 Noah SA.md 모델 표기).
    INCHING은 on-off와 같은 duty로 본다(EN 15714-2 Class B, 볼트 전동 액추에이터.md Duty별)."""
    row = Row.DUTY
    source = "볼트 Noah NA.md·SA.md 옵션, 전동 액추에이터.md Duty별, options.csv"

    def evaluate(self, ctx):
        a, req = ctx.actuator, ctx.tag.req
        statuses, msgs, needs = [Status.OK], [req.mode], []
        wanted = set(req.controls)
        if req.mode == "MODULATING":
            wanted.add("PCU+PIU")
        if isinstance(a, SAActuator):
            if "PCU+PIU" in wanted and a.variant != "PCU":
                return self.v(Status.FAIL, "modulating은 SA L 모델 PCU 타입")
            wanted -= set(a.implied_options())
        for code in sorted(wanted):
            st, why = _opt(a, code)
            if st is Status.FAIL:
                return self.v(Status.FAIL, f"{code} {why}")
            statuses.append(st)
            needs.append(code)
            msgs.append(f"{code} ({why})")
        return self.v(worst(statuses), ", ".join(msgs), needs_options=tuple(needs))


# ---------------------------------------------------------------- 안전: Fail-safe
class FailSafeCheck(Check):
    """정전 시 동작. NA·SA·MA는 스프링이 없어 정전 시 제자리에 멈춘다('fail in last position'은 기본형으로 맞춘다).
    정해 둔 위치가 필요하면 SCP: NA는 SCP 옵션(NA080까지, 방폭 인증 없음), SA는 L 모델의 SCP 타입.
    SCP는 충전이 끝나야 동작하고 한 번만 움직인다 (볼트 Noah SA.md, Noah NA.md, 사양 검토.md)."""
    row = Row.FAILSAFE
    source = "볼트 Noah NA.md·SA.md 선정 포인트, 사양 검토.md 자주 걸리는 요구"

    def evaluate(self, ctx):
        a, req = ctx.actuator, ctx.tag.req
        fa = req.fail_action
        if fa in ("NONE", "LAST"):
            return self.v(Status.OK, "정전 시 제자리" if fa == "LAST" else "요구 없음")
        if isinstance(a, MultiTurnActuator):
            return self.v(Status.FAIL, f"F/{fa[0]} 요구 — MA에는 fail-safe가 없다")
        note = "SCP: 충전이 끝나야 동작하고 정전 시 한 번만 움직인다"
        if isinstance(a, SAActuator):
            if a.variant != "SCP":
                return self.v(Status.FAIL, f"F/{fa[0]} 요구 — SA는 L 모델 SCP 타입")
            if req.ex.required:
                return self.v(Status.UNVERIFIED, f"{note}; 방폭 SCP의 KCs 범위 확인필요")
            return self.v(Status.OK, note)
        if req.ex.required:
            return self.v(Status.FAIL, "NA의 SCP는 방폭 인증이 없다")
        st, why = _opt(a, "SCP")
        if st is Status.FAIL:
            return self.v(Status.FAIL, f"SCP {why}")
        return self.v(st, f"{note} (SCP {why})", needs_options=("SCP",))


DEFAULT_CHECKS: tuple[Check, ...] = (
    MotionCheck(), TorqueThrustCheck(), OpTimeCheck(), MountingCheck(),
    PowerCheck(), EnclosureCheck(), ControlCheck(), FailSafeCheck(),
)
