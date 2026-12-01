"""⑤ 출력 내용 — 결과 시트와 화면이 같은 값·문장을 쓰도록 내용만 만든다. 그리기는 result_sheets(엑셀)와 app(화면)이 한다.

openpyxl을 import하지 않는다(tests/test_structure.py).
"""
from __future__ import annotations

from dataclasses import dataclass, field

from ..domain.pricing import PriceProposal, PriceSummary, config_text
from ..domain.project import Motion
from ..domain.status import Status
from ..domain.verifier import VerifyResult


@dataclass
class ResultRow:
    selection: object          # engine.Selection
    verify: VerifyResult | None
    errors: list[str]


def fmt(x, nd=1):
    return None if x is None else round(x, nd)


def verify_text(v: VerifyResult | None) -> str:
    if v is None:
        return ""
    return "통과" if v.passed and not v.unknown else ("불충족" if not v.passed else "통과(미확인 있음)")


def nearest_rejected(s, n: int):
    """탈락한 후보 가운데 출력 토크가 가장 가까운(최적안보다 작은) n개와 그 첫 불가 사유.
    사용자가 불가 후보를 골랐으면 그 후보 자신은 빼고 센다."""
    best_cap = s.best.data("capacity") if s.best else None
    best_label = s.best.label if s.best else None
    near = [c for c in s.rejected if c.data("capacity") is not None and c.label != best_label
            and (best_cap is None or c.data("capacity").nm <= best_cap.nm)]
    near.sort(key=lambda c: -c.data("capacity").nm)
    return [(c, next((v for v in c.verdicts if v.status is Status.FAIL), None)) for c in near[:n]]


def problems(rr: ResultRow) -> list[str]:
    """'문제·확인 사항' — 입력 오류, 엔진 메모, 최적안의 ⚠·❓·△·❌, 맞는 모델이 없을 때의 탈락 사유와 가장 가까운 후보,
    독립 검증 불충족."""
    s = rr.selection
    b = s.best
    out = list(rr.errors) + list(s.input_errors) + list(s.notes)
    if b:
        out += [f"{v.status.icon} {v.row.item}: {v.message}" for v in b.problems]
    if b is None and not s.input_errors:
        reasons: dict[str, int] = {}
        for c in s.rejected:
            for v in c.verdicts:
                if v.status is Status.FAIL:
                    reasons[v.row.item] = reasons.get(v.row.item, 0) + 1
        out.append("맞는 모델 없음 — 탈락 사유: " + ", ".join(f"{k} {n}개" for k, n in reasons.items()))
        for c, why in nearest_rejected(s, 1):
            out.append(f"가장 가까운 후보 {c.label}: " + (f"{why.row.item} — {why.message}" if why else "불가"))
    if rr.verify is not None and not rr.verify.passed:
        out += [f"❌ 검증 {c.name}: {c.detail}" for c in rr.verify.failed]
    return out


# 선정 시트·화면 결과 표의 열 (양식-2 오른쪽 Actuator 열 + 실제 SF·필요 옵션·ICO 원가·판정·독립 검증)
SELECTION_COLUMNS = [
    "시트", "행", "Tag No", "Type", "판정", "Model", "Gear Box", "Motor Power (kW)", "RPM", "Number of Turn",
    "Operating Time (sec)", "Torque (kg.m)", "OUTPUT SETTING TORQUE (%)", "OUTPUT SETTING TORQUE (kg.m)",
    "설정 시 밸브 쪽 출력 (N·m)", "출력 플랜지", "실제 SF", "필요 옵션", "ICO 원가 (KRW)", "독립 검증", "문제·확인 사항",
    "대안 수",
]


def selection_values(rr: ResultRow) -> list:
    """기어 조합(MA + 웜기어)은 Model = 액추에이터, Gear Box = 기어박스. Torque = 밸브 쪽 출력,
    OUTPUT SETTING TORQUE = 액추에이터 토크 스위치, Number of Turn = 기어 입력 회전수(Turns to Close)."""
    s = rr.selection
    t, b = s.tag, s.best
    d = b.drive if b else None
    a = d.actuator if d else None
    geared = d is not None and not d.is_direct
    mt = t.motion is Motion.MULTI_TURN or geared
    cap = b.data("capacity") if b else None
    ratio = b.data("setting_ratio") if b else None
    setting = b.data("setting_torque") if b else None
    out_at_setting = b.data("setting_out") if b else None
    if geared:
        g = d.gearbox
        turns = g.turns_to_close * t.valve.angle_deg / 90 if g.turns_to_close else None
    else:
        turns = t.valve.turns if mt else None
    return [
        t.sheet, t.line, t.tag, t.valve.kind, str(s.status),
        (a.label if geared else b.label) if b else None, d.gearbox.code if geared else None,
        (a.motor_kw if mt and a else None), (a.rpm if mt and a else None),
        fmt(turns, 2) if turns is not None else None, fmt(b.data("op_time_s")) if b else None,
        fmt(cap.kgm, 2) if cap else None,
        (round(ratio * 100) if ratio is not None else None),
        (fmt(setting.kgm, 2) if setting else None),
        (fmt(out_at_setting.nm, 0) if out_at_setting else None),
        ("/".join(b.drive.output_flanges(t.valve) or ()) if b else None),
        (fmt(b.data("actual_sf"), 2) if b else None),
        (", ".join(b.needs_options) if b else None),
        (b.cost.total if b and b.cost else None),
        verify_text(rr.verify),
        "\n".join(problems(rr)),
        len(s.alternatives),
    ]


# ---------------------------------------------------------------- 가격
# 과거가는 같은 모델·같은 구성(값이 붙는 옵션이 같은 것) 판매만 요약한다 (2026-11-30 사용자 결정 "옵션까지 맞추기")
PRICE_COLUMNS = [
    "시트", "행", "Tag No", "Model", "Q'ty", "ICO 원가 (KRW)", "배수", "제안가 (KRW)", "구성 (값이 붙는 옵션)",
    "같은 구성 최근가 (KRW)", "같은 구성 최근 판매", "같은 고객 같은 구성 최근가 (KRW)",
    "같은 구성 판매 (최저~최고, 중앙값, 건수)", "같은 모델 판매 (같은 구성·다른 구성·구성 모름·기어·밸브)",
    "최종 단가 (KRW)", "금액 (KRW)", "최종/ICO", "마진율", "확인 사항",
]


@dataclass
class PriceSheet:
    """가격 시트의 내용: 합계 객체와 머리말 줄(가격표 버전, 고객 배수, 과거가 출처)."""
    summary: PriceSummary
    header: list[str] = field(default_factory=list)


def _sale_text(s) -> str | None:
    return f"{s.date} {s.customer}".strip() if s else None


def range_text(p: PriceProposal) -> str | None:
    r = p.history_range
    return f"{r[0]:,.0f}~{r[1]:,.0f} (중앙 {p.history_median:,.0f}, {r[2]}건)" if r else None


def counts_text(p: PriceProposal) -> str | None:
    """같은 모델 판매 건수: 같은 구성 · 다른 구성 · 구성 모름 · 기어·밸브·부속."""
    return " · ".join(str(n) for n in p.history_counts) if p.model and p.history else None


def price_values(p: PriceProposal) -> list:
    last, same = p.last_sale, p.same_customer_last
    return [
        p.sheet, p.line, p.tag, p.model, p.qty, p.ico_unit, p.terms.multiplier, p.proposed_unit,
        config_text(p.config) if p.model else None,
        last.unit_price if last else None, _sale_text(last), same.unit_price if same else None, range_text(p),
        counts_text(p),
        p.final_unit, p.amount, (round(p.ratio, 3) if p.ratio is not None else None),
        (round(p.margin, 4) if p.margin is not None else None), "\n".join(p.notes),
    ]


def summary_text(sm: PriceSummary) -> str:
    """합계 한 줄 — 모르는 줄이 있으면 알려진 줄의 합과 모르는 줄 수를 적는다."""
    def money(total, known, missing, what):
        if total is not None:
            return f"{what} {total:,.0f}원"
        return f"{what} 미확인 ({missing}줄 모름, 알려진 줄 합 {known:,.0f}원)"
    parts = [f"{len(sm.priced)}줄 {sm.qty}대",
             money(sm.ico_total, sm.ico_known_total, sm.ico_unknown, "ICO 합계"),
             money(sm.amount_total, sm.amount_known_total, sm.final_missing, "견적 합계")]
    if sm.ratio is not None:
        parts.append(f"최종/ICO {sm.ratio:.3f}, 마진율 {sm.margin:.1%}")
    if sm.unselected:
        parts.append(f"선정 없는 줄 {sm.unselected}개는 합계에서 뺐다")
    return " · ".join(parts)
