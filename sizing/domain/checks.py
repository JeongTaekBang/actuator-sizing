"""④ 판단 — 점검표 행마다 하나씩, 선정에 영향을 주는 점검.

모든 점검은 같은 인터페이스(`Check.evaluate(ctx) → Verdict`)를 다르게 구현한다. 근거는 클래스 docstring과
`source`에 적는다. 점검이 내는 상태:
- 충족 / 확인필요(근거에 빈 칸·충돌·확인필요 규칙) / Clarification(요구가 비었다) / Deviation(예외로 낼 수 있다)
- 불가(안 된다) / 평가 불가(계산에 꼭 필요한 모델 값이 비었다)

계산 근거(TraceLine)에는 단계 열쇠와 계산에 들어간 값(TraceVar: 입력·설정·모델 표 어디서 왔는지)을 함께 남긴다.
화면·결과 워크북의 '산출 근거'가 이것을 용어집(sizing/output/explain.py)과 엮어 보인다.
토크 표시 단위: multi-turn은 견적서 양식-2와 같은 kg·m, part-turn은 밸브 데이터와 같은 N·m.
결선·도장·문서·상업 행은 사이징과 무관해 여기서 판정하지 않는다.
"""
from __future__ import annotations

import re
from abc import ABC, abstractmethod
from dataclasses import dataclass

from .actuator import Catalog, MissingField, MultiTurnActuator, PartTurnActuator, SAActuator, known
from .checklist import ChecklistRow as Row
from .drive import Drive, geared_numbers
from .project import POLICY_NOAH_MOV, Motion, PowerSupply, SizingPolicy, ValveTag
from .quantity import Thrust, Torque
from .status import Status, worst
from .trace import TraceLine, TraceVar, Verdict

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

    def applies(self, ctx: CheckContext) -> bool:
        """이 후보에 이 점검을 돌리는가 (기어 조합에만 도는 점검이 있다)."""
        return True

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


# ---------------------------------------------------------------- 계산 근거의 값 (어디서 왔는지)
def _nm(x: float) -> str:
    return f"{x:,.1f}" if abs(x) < 1000 else f"{x:,.0f}"


def tq(tag: ValveTag, t: Torque) -> str:
    """토크 글자 (단위 없이): multi-turn kg·m 소수 둘째, part-turn N·m."""
    return f"{t.kgm:.2f}" if tag.motion is Motion.MULTI_TURN else _nm(t.nm)


def tq_unit(tag: ValveTag) -> str:
    return "kg·m" if tag.motion is Motion.MULTI_TURN else "N·m"


def tq_both(tag: ValveTag, t: Torque) -> str:
    if tag.motion is Motion.MULTI_TURN:
        return f"{t.kgm:.2f} kg·m ({t.nm:,.0f} N·m)"
    return f"{_nm(t.nm)} N·m ({t.kgm:.2f} kg·m)"


def torque_var(key: str, tag: ValveTag, t: Torque | None, origin: str, ref: str = "", source: str = "",
               flag: str = "") -> TraceVar:
    if t is None:
        return TraceVar(key, None, tq_unit(tag), origin, ref, source, flag)
    v = round(t.kgm, 3) if tag.motion is Motion.MULTI_TURN else round(t.nm, 2)
    return TraceVar(key, v, tq_unit(tag), origin, ref, source, flag)


def valve_torque_var(tag: ValveTag) -> TraceVar:
    ref = "torque_kgm" if tag.motion is Motion.MULTI_TURN else "torque_nm"
    return torque_var("valve_torque", tag, tag.req.torque, "input", ref)


def setting_var(key: str, pol: SizingPolicy, motion: Motion, value, unit: str = "") -> TraceVar:
    """일반 설정 값. NOAH MOV 관행이면 프리셋 칸을 가리킨다."""
    prefix = "mt" if motion is Motion.MULTI_TURN else "pt"
    field = {"sf": "sf", "torque_margin": "margin", "setting_step": "step", "op_time_margin": "time_margin",
             "shortfall_tol": "shortfall_tol", "min_design": "preset"}.get(key, key)
    ref = f"{prefix}_preset" if (pol.name == POLICY_NOAH_MOV.name and key != "shortfall_tol") else f"{prefix}_{field}"
    if key == "op_time_tol":
        ref = "time_tol"
    return TraceVar(key, value, unit, "setting", ref)


def model_var(key: str, a, column: str, value, unit: str = "", source_key: str = "torque") -> TraceVar:
    flag = "⚠ 출처 충돌" if column in a.conflicted else ("미확인" if value is None else "")
    return TraceVar(key, value, unit, "model", f"{a.table}|{a.key}|{column}", a.sources.get(source_key, ""), flag)


def _max_torque_column(a) -> str:
    return "max_torque_nm" if isinstance(a, MultiTurnActuator) else "torque_nm"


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
        if d.motion is Motion.PART_TURN and d.is_direct and tag.valve.angle_deg != 90:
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
    multi-turn은 출력 설정 토크 %도 계산한다(SizingPolicy.setting_step). 설정 %는 토크 스위치 눈금 = 액추에이터의
    카탈로그 최대 토크 기준이다(MODULATING으로 줄인 토크 기준이 아니다)."""
    row = Row.TORQUE_THRUST
    source = "전동 가이드 p.55–57, 볼트 견적.md 절차 2, SizingPolicy"

    def evaluate(self, ctx):
        if not ctx.drive.is_direct:
            return self._geared(ctx)
        tag, d, pol, a = ctx.tag, ctx.drive, ctx.policy, ctx.actuator
        raw = tag.req.torque
        cap = d.capacity(tag.req.mode)
        if cap.torque is None:
            return self.v(Status.NOT_EVALUABLE, "최대 토크 미확인", missing=(a.missing(_max_torque_column(a)),))
        unit = tq_unit(tag)
        need = pol.required_capacity(raw)
        design = pol.design(raw)
        sf_txt = f"SF {pol.sf:g}" if pol.sf else "SF 미지정(적용 안 함)"
        floored = bool(pol.min_design_kgm and (raw * pol.sf_value).kgm < pol.min_design_kgm)
        floor = f", 최소 {pol.min_design_kgm:g} kg·m" if floored else ""
        design_vars = (valve_torque_var(tag), setting_var("sf", pol, tag.motion, pol.sf))
        if floored:
            design_vars += (setting_var("min_design", pol, tag.motion, pol.min_design_kgm, "kg·m"),)
        trace = [TraceLine("설계 토크", f"{tq(tag, raw)} {unit} × {pol.sf_value:g} ({sf_txt}{floor})",
                           tq_both(tag, design), key="design", vars=design_vars)]
        if pol.torque_margin:
            trace.append(TraceLine("선정 기준", f"{tq(tag, design)} ÷ (1 − {pol.torque_margin:g})", tq_both(tag, need),
                                   pol.name, key="need",
                                   vars=(setting_var("torque_margin", pol, tag.motion, pol.torque_margin * 100, "%"),)))
        col = _max_torque_column(a)
        cap_vars = (model_var("act_max_torque", a, col, getattr(a, col), "N·m"),)
        if cap.factor != 1:
            enc = a.enclosure
            cap_vars += (TraceVar("modulating_factor", cap.factor, "", "model",
                                  f"enclosure|{enc.group if enc else a.code}|modulating_torque_factor",
                                  enc.source if enc else "", "" if cap.confidence == "확인" else "확인필요"),)
        enough = cap.torque.nm + EPS >= need.nm
        trace.append(TraceLine("출력 토크", f"{d.label}" + (f" × {cap.factor:g}" if cap.factor != 1 else ""),
                               tq_both(tag, cap.torque), a.sources.get("torque", "") + (f"; {cap.note}" if cap.note else ""),
                               key="capacity", vars=cap_vars, ok=enough))
        data = {"capacity": cap.torque, "need": need, "actual_sf": cap.torque.nm / raw.nm if raw.nm else None}
        trace.append(TraceLine("실제 SF", f"{tq(tag, cap.torque)} ÷ {tq(tag, raw)} {unit}",
                               f"{data['actual_sf']:.2f}" if data["actual_sf"] else "-", key="actual_sf"))
        status, notes = Status.OK, []
        if not enough:
            short = 1 - cap.torque.nm / need.nm
            if short > pol.shortfall_tol + EPS:
                # 몇 % 모자란지 적는다: 프로젝트의 부족 허용오차를 켤지 사람이 정할 수 있게
                return self.v(Status.FAIL, f"토크 부족 {tq(tag, cap.torque)} < {tq(tag, need)} {unit} ({short:.1%} 부족)",
                              trace=tuple(trace), data=data)
            status = Status.UNVERIFIED
            notes.append(f"기준보다 {short:.1%} 부족 — 허용오차 {pol.shortfall_tol:.0%} 안")
        if cap.confidence != "확인":
            status = Status.UNVERIFIED
            notes.append(cap.note)
        if {"max_torque_nm", "torque_nm"} & a.conflicted:
            status = Status.UNVERIFIED
            notes.append("토크표 출처 충돌 (conflicts.csv)")
        # 출력 설정 토크 (multi-turn 토크 스위치): 눈금은 카탈로그 최대 토크 기준
        if isinstance(a, MultiTurnActuator) and d.is_direct and known(a.max_torque_nm):
            full = Torque(a.max_torque_nm)
            ratio = pol.setting_ratio(raw, full)
            if ratio is not None:
                data["setting_ratio"] = ratio
                data["setting_torque"] = full * ratio
                trace.append(TraceLine("출력 설정 토크", f"올림({design.kgm:.2f} ÷ {full.kgm:.2f}, {pol.setting_step:.0%})",
                                       f"{ratio:.0%} = {(full * ratio).kgm:.2f} kg·m", key="setting",
                                       vars=(setting_var("setting_step", pol, tag.motion, pol.setting_step * 100, "%"),)))
        # MAST: 설정 토크(없으면 출력 토크) ≤ 밸브 MAST (전동 가이드 p.56–57)
        if tag.req.mast is not None:
            lim = data.get("setting_torque") or cap.torque
            over = lim.nm > tag.req.mast.nm + EPS
            trace.append(TraceLine("MAST", f"{tq(tag, lim)} {'>' if over else '≤'} {tq(tag, tag.req.mast)} {unit}", key="mast",
                                   vars=(torque_var("mast", tag, tag.req.mast, "input",
                                                    "mast_kgm" if tag.motion is Motion.MULTI_TURN else "mast_nm"),),
                                   ok=not over))
            if over:
                return self.v(Status.FAIL, "MAST 초과", trace=tuple(trace), data=data)
        # 추력 (multi-turn)
        if isinstance(a, MultiTurnActuator) and tag.req.thrust and tag.req.thrust.kn > 0:
            mx = d.max_thrust(tag.valve)
            design_t = tag.req.thrust * pol.sf_value
            if mx is None:
                base = a.base_for(tag.valve.flange)
                miss = (a.missing("max_thrust_kn"),) if base is not None else ()
                return self.v(Status.NOT_EVALUABLE, "최대 추력 미확인", missing=miss, trace=tuple(trace), data=data)
            over = design_t.kn > mx.kn + EPS
            base = a.base_for(tag.valve.flange)
            trace.append(TraceLine("추력", f"{design_t.kgf:,.0f} kgf ({design_t.kn:.1f} kN) {'>' if over else '≤'} {mx.kn:g} kN", "",
                                   "GECK-Ver.A p.7 최대 추력", key="thrust",
                                   vars=(TraceVar("thrust", round(tag.req.thrust.kgf, 1), "kgf", "input", "thrust_kgf"),
                                         TraceVar("max_thrust", mx.kn, "kN", "model",
                                                  f"actuator_ma_base|{a.model} {base.flange if base else ''}|max_thrust_kn",
                                                  base.source if base else "")),
                                   ok=not over))
            if over:
                o = design_t.kn / mx.kn - 1
                if o > pol.shortfall_tol + EPS:
                    return self.v(Status.FAIL, f"추력 부족 {design_t.kn:.1f} > {mx.kn:g} kN ({o:.1%} 초과)",
                                  trace=tuple(trace), data=data)
                status = Status.UNVERIFIED
                notes.append(f"추력이 최대보다 {o:.1%} 많다 — 허용오차 {pol.shortfall_tol:.0%} 안")
        cmp = "≥" if enough else "<"     # 허용오차 안으로 모자라면 '<'
        msg = f"출력 {tq(tag, cap.torque)} {cmp} {tq(tag, need)} {unit}, 실제 SF {data['actual_sf']:.2f}"
        if notes:
            msg += " — " + "; ".join(notes)
        return self.v(status, msg, trace=tuple(trace), data=data)


    def _geared(self, ctx):
        """기어 조합 (MA + 웜기어): 밸브 쪽 출력 = min(액추에이터 출력, 기어 최대 입력) × MA, 기어 최대 출력 이하.
        설정 % = 올림(설계 ÷ MA ÷ 액추에이터 최대 토크, 단위) — 토크 스위치는 액추에이터에 있다
        (볼트 기어박스.md part-turn 사이징 순서, 전동 가이드 p.80, 86). 입력 한도·설정 출력은 GearboxCheck가 본다."""
        tag, d, pol = ctx.tag, ctx.drive, ctx.policy
        a, g = d.actuator, d.gearbox
        raw = tag.req.torque
        n = geared_numbers(d, tag, pol)
        cap = d.capacity(tag.req.mode)
        if n is None:
            miss = cap.missing or (a.missing("max_torque_nm"),)
            return self.v(Status.NOT_EVALUABLE, "기어 조합 출력 미확인 (" + ", ".join(f"{m.key} {m.column}" for m in miss)
                          + ")", missing=miss)
        gsrc = g.sources.get("torque", "")
        sf_txt = f"SF {pol.sf:g}" if pol.sf else "SF 미지정(적용 안 함)"
        trace = [TraceLine("설계 토크", f"{_nm(raw.nm)} N·m × {pol.sf_value:g} ({sf_txt})", tq_both(tag, n.design),
                           key="design", vars=(valve_torque_var(tag), setting_var("sf", pol, tag.motion, pol.sf)))]
        if pol.torque_margin:
            trace.append(TraceLine("선정 기준", f"{_nm(n.design.nm)} ÷ (1 − {pol.torque_margin:g})", tq_both(tag, n.need),
                                   pol.name, key="need",
                                   vars=(setting_var("torque_margin", pol, tag.motion, pol.torque_margin * 100, "%"),)))
        gear_ok = g.max_output_nm + EPS >= n.need.nm
        trace.append(TraceLine("기어 최대 출력", f"{g.code} {g.max_output_nm:,.0f} N·m {'≥' if gear_ok else '<'} 기준 "
                                               f"{_nm(n.need.nm)} N·m",
                               "", gsrc, key="gear_out",
                               vars=(TraceVar("gear_max_output", g.max_output_nm, "N·m", "model",
                                              f"gearbox_worm|{g.code}|max_output_nm", gsrc),), ok=gear_ok))
        trace.append(TraceLine("필요 입력 토크", f"{_nm(n.need.nm)} ÷ MA {g.mech_advantage:g}", f"{_nm(n.need_in.nm)} N·m",
                               gsrc, key="need_in",
                               vars=(TraceVar("mech_advantage", g.mech_advantage, "", "model",
                                              f"gearbox_worm|{g.code}|mech_advantage", gsrc),)))
        act_vars = (model_var("act_max_torque", a, "max_torque_nm", a.max_torque_nm, "N·m"),)
        if cap.factor != 1:
            enc = a.enclosure
            act_vars += (TraceVar("modulating_factor", cap.factor, "", "model",
                                  f"enclosure|{enc.group if enc else a.code}|modulating_torque_factor",
                                  enc.source if enc else ""),)
        act_ok = n.act_cap.nm + EPS >= n.need_in.nm
        trace.append(TraceLine("액추에이터 토크", a.label + (f" × {cap.factor:g}" if cap.factor != 1 else ""),
                               f"{_nm(n.act_cap.nm)} N·m (필요 입력 {_nm(n.need_in.nm)} N·m)", a.sources.get("torque", ""),
                               key="act_torque", vars=act_vars, ok=act_ok))
        enough = cap.torque.nm + EPS >= n.need.nm
        expr = f"min({_nm(n.act_cap.nm)}, 기어 최대 입력 {g.max_input_nm:g}) × {g.mech_advantage:g}" + \
            (f", 기어 최대 출력 {g.max_output_nm:,.0f}까지" if cap.binding == "기어 최대 출력" else "")
        trace.append(TraceLine("밸브 쪽 최대 출력", expr, tq_both(tag, cap.torque), cap.note, key="gear_capacity",
                               vars=(TraceVar("gear_max_input", g.max_input_nm, "N·m", "model",
                                              f"gearbox_worm|{g.code}|max_input_nm", gsrc),), ok=enough))
        data = {"capacity": cap.torque, "need": n.need, "actual_sf": cap.torque.nm / raw.nm if raw.nm else None,
                "setting_ratio": n.setting_ratio, "setting_torque": n.setting_in, "setting_out": n.setting_out, "gear": n}
        trace.append(TraceLine("실제 SF", f"{_nm(cap.torque.nm)} ÷ {_nm(raw.nm)} N·m", f"{data['actual_sf']:.2f}",
                               key="actual_sf"))
        step = f"{pol.setting_step:.0%}" if pol.setting_step else "단위 미지정 — 올림 없이"
        trace.append(TraceLine("출력 설정 토크", f"올림({_nm(n.design.nm)} ÷ {g.mech_advantage:g} ÷ {_nm(n.act_full.nm)}, {step})",
                               f"{n.setting_ratio:.0%} = {_nm(n.setting_in.nm)} N·m → 밸브 쪽 {_nm(n.setting_out.nm)} N·m",
                               key="gear_setting",
                               vars=(setting_var("setting_step", pol, tag.motion,
                                                 pol.setting_step * 100 if pol.setting_step else None, "%"),)))
        status, notes = Status.OK, []
        if not enough:
            short = 1 - cap.torque.nm / n.need.nm
            why = {"기어 최대 출력": "기어 최대 출력", "기어 최대 입력": "기어 최대 입력 × MA",
                   "액추에이터": "액추에이터 토크 × MA"}.get(cap.binding, cap.binding)
            if short > pol.shortfall_tol + EPS:
                return self.v(Status.FAIL, f"토크 부족 {_nm(cap.torque.nm)} < {_nm(n.need.nm)} N·m ({short:.1%} 부족, "
                                           f"{why}에 묶임)", trace=tuple(trace), data=data)
            status = Status.UNVERIFIED
            notes.append(f"기준보다 {short:.1%} 부족 — 허용오차 {pol.shortfall_tol:.0%} 안")
        if cap.confidence != "확인":
            status = Status.UNVERIFIED
            notes.append(cap.note)
        if "max_torque_nm" in a.conflicted or {"mech_advantage", "max_input_nm", "max_output_nm"} & g.conflicted:
            status = Status.UNVERIFIED
            notes.append("토크·기어 표 출처 충돌 (conflicts.csv)")
        if tag.req.mast is not None:
            over = n.setting_out.nm > tag.req.mast.nm + EPS
            trace.append(TraceLine("MAST", f"설정에서 밸브 쪽 {_nm(n.setting_out.nm)} {'>' if over else '≤'} "
                                           f"{_nm(tag.req.mast.nm)} N·m",
                                   key="mast", vars=(torque_var("mast", tag, tag.req.mast, "input", "mast_nm"),),
                                   ok=not over))
            if over:
                return self.v(Status.FAIL, "MAST 초과", trace=tuple(trace), data=data)
        cmp = "≥" if enough else "<"
        msg = (f"출력 {_nm(cap.torque.nm)} {cmp} {_nm(n.need.nm)} N·m ({a.label} × {g.code} MA {g.mech_advantage:g}), "
               f"실제 SF {data['actual_sf']:.2f}")
        if notes:
            msg += " — " + "; ".join(notes)
        return self.v(status, msg, trace=tuple(trace), data=data)

# ---------------------------------------------------------------- 작동: 작동시간
class OpTimeCheck(Check):
    """요구 작동시간 안에 드는가. 표기: '< N'(상한, 정책의 작동시간 여유를 둔다), '목표 ± 허용범위', '범위'.
    요구가 없으면 계산값만 보인다(전동 가이드 p.60: 미지정 시 밸브 크기 12"당 1분 — 견적서에 가정으로 적는다)."""
    row = Row.OP_TIME
    source = "전동 가이드 p.60–61, SizingPolicy"

    @staticmethod
    def _time_lines(tag, d) -> list[TraceLine]:
        """작동시간 앞 단계: multi-turn 직결은 회전수(lift ÷ (pitch × start))."""
        v = tag.valve
        a = d.actuator
        if d.is_direct and isinstance(a, MultiTurnActuator) and v.turns_given is None and v.turns is not None:
            return [TraceLine("회전수", f"{v.lift_mm:g} ÷ ({v.stem.pitch_mm:g} × {v.stem.starts or 1})",
                              f"{v.turns:.2f} turns", key="turns",
                              vars=(TraceVar("lift", v.lift_mm, "mm", "input", "lift"),
                                    TraceVar("pitch", v.stem.pitch_mm, "mm", "input", "pitch"),
                                    TraceVar("starts", v.stem.starts or 1, "", "input", "start")))]
        return []

    @staticmethod
    def _time_vars(tag, d, hz) -> tuple[TraceVar, ...]:
        a = d.actuator
        if not d.is_direct:
            g = d.gearbox
            return (TraceVar("turns_to_close", g.turns_to_close, "turns", "model",
                             f"gearbox_worm|{g.code}|turns_to_close", g.sources.get("torque", "")),
                    model_var("rpm", a, "rpm", a.rpm, "rpm"))
        if isinstance(a, PartTurnActuator):
            col = f"op_time_{hz}hz_s"
            return (model_var("op_time_catalog", a, col, a.op_time_s(hz), "초"),)
        out = (model_var("rpm", a, "rpm", a.rpm, "rpm"),)
        if tag.valve.turns_given is not None:
            out = (TraceVar("turns", tag.valve.turns_given, "turns", "input", "turns"),) + out
        return out

    def evaluate(self, ctx):
        tag, d, pol = ctx.tag, ctx.drive, ctx.policy
        op = d.operating_time(tag.valve, ctx.hz)
        if op.seconds is None:
            if op.missing:
                return self.v(Status.NOT_EVALUABLE, op.formula, missing=op.missing)
            return self.v(Status.CLARIFY, op.formula)
        trace = self._time_lines(tag, d)
        data = {"op_time_s": op.seconds}
        req = tag.req.op_time
        line = TraceLine("작동시간", op.formula, f"{op.seconds:.1f}초", key="op_time" if d.is_direct else "gear_op_time",
                         vars=self._time_vars(tag, d, ctx.hz))
        if req.kind == "none":
            return self.v(Status.OK, f"{op.seconds:.1f}초 (요구 없음)", trace=tuple(trace + [line]), data=data)
        lo, hi = pol.op_time_window(req)
        rng = f"{'' if lo is None else f'{lo:.1f}'}~{'' if hi is None else f'{hi:.1f}'}초"
        inside = not ((lo is not None and op.seconds < lo - EPS) or (hi is not None and op.seconds > hi + EPS))
        win_vars = [TraceVar("op_time_req", req.raw, "", "input", "op_time")]
        if req.kind == "max" and pol.op_time_margin:
            win_vars.append(setting_var("op_time_margin", pol, tag.motion, pol.op_time_margin * 100, "%"))
        if req.kind == "target":
            win_vars.append(setting_var("op_time_tol", pol, tag.motion, pol.op_time_tol * 100, "%"))
        trace.append(TraceLine("허용 구간", f"요구 {req.raw}" + (f", 여유 {pol.op_time_margin:.0%}"
                                                              if req.kind == 'max' and pol.op_time_margin else ""),
                               rng, key="op_window", vars=tuple(win_vars)))
        trace.append(TraceLine(line.label, line.expr, line.result, key=line.key, vars=line.vars, ok=inside))
        if not inside:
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
        part = getattr(d, "gearbox", None) or a           # 기어 조합이면 기어박스 출력 플랜지·보어
        fl_vars = (TraceVar("valve_flange", v.flange, "", "input", "flange"),
                   TraceVar("act_flanges", "/".join(flanges) if flanges else None, "", "model",
                            f"{part.table}|{part.key}|flanges", part.sources.get("mount", "")))
        if not v.flange:
            statuses.append(Status.CLARIFY)
            msgs.append("밸브 플랜지 미입력" + (f" (액추에이터: {'/'.join(flanges)})" if flanges else ""))
        elif flanges is None:
            statuses.append(Status.UNVERIFIED)
            msgs.append(f"{v.flange}: 액추에이터 플랜지 미확인")
            missing.append(part.missing("flange_std" if part is not a or isinstance(a, PartTurnActuator) else "flange"))
        elif v.flange not in flanges:
            trace.append(TraceLine("플랜지", f"밸브 {v.flange} ∈ {'/'.join(flanges)}", "없다", key="flange",
                                   vars=fl_vars, ok=False))
            return self.v(Status.FAIL, f"플랜지 불일치: 밸브 {v.flange}, 액추에이터 {'/'.join(flanges)}",
                          trace=tuple(trace))
        else:
            trace.append(TraceLine("플랜지", f"밸브 {v.flange} ∈ {'/'.join(flanges)}", "있다", key="flange",
                                   vars=fl_vars, ok=True))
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
                over = s.size_mm > lim.limit_mm + EPS
                trace.append(TraceLine("스템", f"{s.size_mm:g} mm {'>' if over else '≤'} {lim.limit_mm:g} mm ({lim.basis})",
                                       key="stem",
                                       vars=(TraceVar("stem_size", s.size_mm, "mm", "input",
                                                      "stem_dia" if tag.motion is Motion.MULTI_TURN else "stem_mm"),
                                             TraceVar("stem_limit", lim.limit_mm, "mm", "model", lim.basis,
                                                      part.sources.get("mount", ""))),
                                       ok=not over))
                if over:
                    if d.motion is Motion.MULTI_TURN or not d.is_direct:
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


# ---------------------------------------------------------------- 기계: 기어박스 (기어 조합에만)
class GearboxCheck(Check):
    """기어 조합의 기어박스 점검 (볼트 기어박스.md 선정 포인트·제약).
    - 입력 토크 한도 (IW Mk2 p.7, 전동 가이드 p.81 — "액추에이터 토크가 이 값을 넘지 않게 고른다"):
      액추에이터 카탈로그 최대 토크 ≤ 기어 최대 입력 → 충족. 넘지만 토크 스위치 설정이 최대 입력 안이면 ⚠ 확인필요
      (토크 스위치로 기어를 보호하는 NOAH 관행 — 에스제이브이 수원 EPC 견적의 MA01 0.75 kW + SBWG-35-1SM. NOAH 확인 중).
      설정 토크가 최대 입력을 넘으면 불가.
    - 설정에서 밸브 쪽 출력(설정 토크 × MA) ≤ 기어 최대 출력 — 넘으면 불가.
    - 작동시간 5초 미만 → 확인필요 (전동 가이드 p.61: 끝점에서 회전 관성이 stop bolt를 때린다).
    - 회전각이 90° ± 5° 밖 → 확인필요 (웜기어 스톱 조정 범위는 IW Mk2 datasheet 기준 — 삼보 확인).
    - IP·방폭 요구가 있는데 기어박스 값이 비었으면 확인필요 (삼보 요청). 모든 조합이 같아 순위에는 쓰지 않는다."""
    row = Row.GEARBOX
    source = "볼트 기어박스.md 선정 포인트·제약 (전동 가이드 p.61, 81, 86; IW Mk2 p.7)"

    def applies(self, ctx):
        return not ctx.drive.is_direct

    def evaluate(self, ctx):
        tag, d, pol = ctx.tag, ctx.drive, ctx.policy
        a, g = d.actuator, d.gearbox
        n = geared_numbers(d, tag, pol)
        if n is None:
            cap = d.capacity(tag.req.mode)
            return self.v(Status.NOT_EVALUABLE, "기어 조합 계산값 미확인", missing=cap.missing)
        gsrc = g.sources.get("torque", "")
        statuses, neutral, msgs, trace, missing = [], [], [], [], []
        gin, gout = g.max_input_nm, g.max_output_nm
        in_vars = (model_var("act_max_torque", a, "max_torque_nm", a.max_torque_nm, "N·m"),
                   TraceVar("gear_max_input", gin, "N·m", "model", f"gearbox_worm|{g.code}|max_input_nm", gsrc))
        full, s_in = n.act_full.nm, n.setting_in.nm
        if full <= gin + EPS:
            statuses.append(Status.OK)
            msgs.append(f"입력 한도: 액추에이터 최대 {_nm(full)} ≤ 기어 최대 입력 {gin:g} N·m")
            trace.append(TraceLine("기어 입력 한도", f"액추에이터 최대 {_nm(full)} ≤ 기어 최대 입력 {gin:g} N·m", "충족",
                                   key="gear_input", vars=in_vars, ok=True))
        elif s_in <= gin + EPS:
            statuses.append(Status.UNVERIFIED)
            msgs.append(f"입력 한도: 액추에이터 최대 {_nm(full)} > 기어 최대 입력 {gin:g} N·m — 토크 스위치 "
                        f"{n.setting_ratio:.0%}({_nm(s_in)} N·m)로 보호 (NOAH 확인)")
            trace.append(TraceLine("기어 입력 한도", f"액추에이터 최대 {_nm(full)} > {gin:g} N·m, 설정 {_nm(s_in)} ≤ {gin:g} N·m",
                                   "토크 스위치로 보호 (확인필요)", key="gear_input", vars=in_vars, ok=True))
        else:
            trace.append(TraceLine("기어 입력 한도", f"설정 {_nm(s_in)} > 기어 최대 입력 {gin:g} N·m", "초과",
                                   key="gear_input", vars=in_vars, ok=False))
            return self.v(Status.FAIL, f"설정 토크 {_nm(s_in)} > 기어 최대 입력 {gin:g} N·m", trace=tuple(trace),
                          data={"gear": n})
        out_ok = n.setting_out.nm <= gout + EPS
        trace.append(TraceLine("설정에서 밸브 쪽 출력", f"{_nm(s_in)} × {g.mech_advantage:g} = {_nm(n.setting_out.nm)} "
                                                   f"{'≤' if out_ok else '>'} 기어 최대 출력 {gout:,.0f} N·m", "", gsrc,
                               key="setting_out",
                               ok=out_ok))
        if not out_ok:
            return self.v(Status.FAIL, f"설정에서 밸브 쪽 출력 {_nm(n.setting_out.nm)} > 기어 최대 출력 {gout:,.0f} N·m",
                          trace=tuple(trace), data={"gear": n})
        if n.op_time_s is not None and n.op_time_s < 5 - EPS:
            statuses.append(Status.UNVERIFIED)
            msgs.append(f"작동시간 {n.op_time_s:.1f}초 < 5초 — 끝점 stop bolt 충격 (전동 가이드 p.61)")
        if abs(tag.valve.angle_deg - 90) > 5 + EPS:
            statuses.append(Status.UNVERIFIED)
            msgs.append(f"회전각 {tag.valve.angle_deg:g}° — 웜기어 스톱은 90° ± 5° (삼보 확인)")
        if tag.req.ip and not g.ip_std:
            neutral.append(Status.UNVERIFIED)
            msgs.append(f"기어박스 IP 미확인 (요구 {tag.req.ip}) — 삼보 확인")
            missing.append(g.missing("ip_std"))
        if tag.req.ex.required:
            neutral.append(Status.UNVERIFIED)
            msgs.append("기어박스 방폭(기계부) 미확인 — 삼보 확인")
        return self.v(worst(statuses + neutral), "; ".join(msgs), trace=tuple(trace), missing=tuple(missing),
                      data={"gear": n}, rank_status=worst(statuses))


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
    MotionCheck(), TorqueThrustCheck(), OpTimeCheck(), MountingCheck(), GearboxCheck(),
    PowerCheck(), EnclosureCheck(), ControlCheck(), FailSafeCheck(),
)
