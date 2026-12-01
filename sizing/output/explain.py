"""⑤ 산출 근거 — 결과 한 줄이 어떻게 나왔는지 사람이 따라 읽게 정리한다 (화면 탭 3 상세, 결과 워크북 '검증' 시트).

숫자는 도메인(점검)이 낸 값만 쓴다. 여기서는 다시 계산하지 않고, 용어집(이름·기호 식·역할 문장 — 이 파일 한 곳)과 엮는다.
- 변수: 어디서 왔는지로 나눈다 — 입력(밸브 입력의 줄·열) / 설정(일반 설정의 칸) / 모델 값(모델 정보 표의 칸·출처 쪽수)
- 계산 단계: 점검 순서대로 단계·기호 식·대입·결과·판정·역할
- 본품 + 구성: 본품, 기어박스, 구성(전원·외함·제어·fail-safe와 필요한 옵션), ICO 원가 줄 (AX의 item + configuration)
- 왜 이 모델인가: 순위 규칙, 다음 후보와 처음 갈린 값, 바로 아래 크기의 탈락 이유, 엔진 메모
openpyxl을 import하지 않는다(content.py와 같은 내용 층).
"""
from __future__ import annotations

from dataclasses import dataclass

from .. import workbook_schema as W
from ..domain.checklist import ChecklistRow as Row
from ..domain.ranking import RankingPolicy
from ..engine import SizingEngine
from .content import nearest_rejected

ORIGIN_GROUP = {"input": "입력", "setting": "설정", "model": "모델 값"}
GROUPS = ("입력", "설정", "모델 값")

# 변수: 열쇠 → (이름, 역할)
VARS: dict[str, tuple[str, str]] = {
    "valve_torque": ("밸브 토크 T", "밸브가 열고 닫는 데 필요한 토크. 모든 토크 계산의 출발점이다"),
    "sf": ("SF (안전율)", "밸브 토크에 곱하는 여유. 지정됐을 때만 곱한다(비우면 1, 전동 가이드 p.55)"),
    "min_design": ("설계 토크 최솟값", "T × SF가 이보다 작으면 이 값을 쓴다 (NOAH MOV 관행 2 kg·m)"),
    "torque_margin": ("토크 마진 m", "출력이 설계 토크보다 이만큼 여유가 있어야 한다: 기준 = 설계 ÷ (1 − m)"),
    "setting_step": ("설정 토크 단위", "토크 스위치 눈금. 설정 %를 이 단위로 올린다"),
    "act_max_torque": ("액추에이터 최대 토크 Tmax", "그 모델(kW·rpm)이 내는 최대 토크 = 토크 스위치 100%"),
    "modulating_factor": ("비례제어 토크 비율", "MODULATING이면 최대 토크의 이 비율만 출력으로 본다"),
    "mast": ("MAST", "밸브 스템이 견디는 최대 토크. 설정 토크가 이보다 크면 안 된다"),
    "thrust": ("밸브 추력 F", "rising stem 밸브가 요구하는 추력"),
    "max_thrust": ("베이스 최대 추력", "그 플랜지 베이스가 받는 최대 추력"),
    "lift": ("Lift L", "밸브 스템이 움직이는 거리"),
    "pitch": ("Pitch P", "스템 나사 피치"),
    "starts": ("Start n", "나사 줄 수 (리드 = P × n)"),
    "turns": ("회전수 N", "밸브를 끝까지 여닫는 데 필요한 출력축 회전수"),
    "rpm": ("출력 회전수 rpm", "액추에이터 출력축 속도. 작동시간을 정한다"),
    "op_time_catalog": ("카탈로그 작동시간", "part-turn 액추에이터의 90° 작동시간 (그 주파수)"),
    "op_time_req": ("요구 작동시간", "'< N' 상한, 'N' 목표(± 허용범위), 'A~B' 범위"),
    "op_time_margin": ("작동시간 여유", "'< N' 요구를 N × (1 − 여유)까지만 받는다"),
    "op_time_tol": ("작동시간 허용범위", "숫자 하나로 적은 요구를 ± 이 비율로 본다"),
    "valve_flange": ("밸브 플랜지", "밸브 위 장착면 (part-turn ISO 5211, multi-turn ISO 5210)"),
    "act_flanges": ("출력 플랜지", "그 모델(기어 조합이면 기어박스)이 낼 수 있는 플랜지"),
    "stem_size": ("스템 크기", "밸브 스템(축)의 지름·대변"),
    "stem_limit": ("스템 한도", "그 모델의 커플링·보어(기어 조합이면 기어 출력 보어)가 받는 최대 스템"),
    # 기어 조합 (MA + 삼보 웜기어)
    "gear_max_output": ("기어 최대 출력", "기어박스가 밸브에 낼 수 있는 최대 토크 (카탈로그: 안전율 포함). 기어 크기를 정한다"),
    "mech_advantage": ("기계적 이득 MA", "출력 토크 ÷ 입력 토크 (= 기어비 × 효율, 카탈로그 ±10%). 밸브 토크 ÷ MA = 액추에이터가 낼 토크"),
    "gear_max_input": ("기어 최대 입력", "기어박스 입력축이 받는 최대 토크. 액추에이터 토크가 이 안이어야 한다(IW Mk2 p.7)"),
    "turns_to_close": ("Turns to Close", "밸브 90°에 필요한 기어 입력 회전수 (= 기어비 ÷ 4)"),
}

# 단계: 열쇠 → (이름, 기호 식, 역할)
STEPS: dict[str, tuple[str, str, str]] = {
    "design": ("설계 토크", "T × SF", "밸브 토크에 안전율을 곱한다. 출력 설정 토크의 기준이 된다"),
    "need": ("선정 기준", "설계 ÷ (1 − m)", "액추에이터 출력이 이 값 이상이어야 고른다"),
    "capacity": ("출력 토크", "Tmax (× 비례제어 비율) — 기어 조합: min(액추에이터, 기어 최대 입력) × MA",
                 "그 모델(조합)이 밸브에 낼 수 있는 토크. 선정 기준 이상이면 통과"),
    "actual_sf": ("실제 SF", "출력 ÷ T", "고른 모델이 밸브 토크의 몇 배를 내는지 (견적서에 적는 값)"),
    "setting": ("출력 설정 토크", "올림(설계 ÷ Tmax, 단위)", "토크 스위치를 몇 %에 둘지 — 설계 토크를 넘는 가장 작은 눈금"),
    "mast": ("MAST", "설정 토크 ≤ MAST", "밸브 스템을 보호한다"),
    "thrust": ("추력", "F × SF ≤ 최대 추력", "베이스가 밸브 추력을 받을 수 있는지"),
    "turns": ("회전수", "L ÷ (P × n)", "multi-turn 밸브가 끝까지 가는 데 필요한 출력축 회전수"),
    "op_window": ("허용 구간", "요구 × (1 − 여유) 또는 ± 허용범위", "작동시간이 들어가야 하는 범위"),
    "op_time": ("작동시간", "N ÷ rpm × 60 (part-turn 직결은 카탈로그 90° 시간, 기어 조합은 Turns to Close)",
                "허용 구간 안이면 통과"),
    "flange": ("플랜지", "밸브 플랜지 ∈ 출력 플랜지", "맞지 않으면 불가 (볼트 MRC Global (UK) 견적)"),
    "stem": ("스템", "스템 ≤ 한도", "part-turn 직결은 넘어도 bracket으로 풀 수 있어 Deviation, 그 밖은 불가"),
    # 기어 조합 (볼트 기어박스.md part-turn 사이징 순서, 전동 가이드 p.80–81, 86)
    "gear_out": ("기어 최대 출력", "기어 최대 출력 ≥ 선정 기준", "밸브 토크로 기어 크기를 고른다 — 작은 크기부터"),
    "need_in": ("필요 입력 토크", "선정 기준 ÷ MA", "액추에이터가 기어 입력축에 내야 하는 토크"),
    "act_torque": ("액추에이터 토크", "Tmax (× 비례제어 비율) ≥ 필요 입력", "액추에이터가 필요 입력 토크를 내는지"),
    "gear_setting": ("출력 설정 토크", "올림(설계 ÷ MA ÷ Tmax, 단위)", "토크 스위치 눈금 — 밸브 쪽 출력이 설계 토크를 넘는 가장 작은 눈금"),
    "gear_input": ("기어 입력 한도", "Tmax ≤ 기어 최대 입력 (넘으면 설정 토크 ≤ 최대 입력)",
                   "기어박스를 지킨다. 액추에이터가 더 세면 토크 스위치로만 보호된다(확인필요)"),
    "setting_out": ("설정에서 밸브 쪽 출력", "설정 토크 × MA ≤ 기어 최대 출력", "토크 스위치가 끊는 순간에도 기어가 견디는지"),
    "gear_capacity": ("밸브 쪽 최대 출력", "min(액추에이터 토크, 기어 최대 입력) × MA (기어 최대 출력까지)",
                      "이 조합이 밸브에 낼 수 있는 토크. 선정 기준 이상이면 통과"),
    "gear_op_time": ("작동시간", "Turns to Close × 회전각/90 ÷ rpm × 60", "허용 구간 안이면 통과 (기어 입력 회전수 = 기어비 ÷ 4)"),
}

# 순위 규칙 (ranking.py와 같은 순서를 말로)
RULES = {
    "PT": "판정 → 직결 먼저 → ICO 원가가 낮은 쪽 → 토크가 작은 쪽 → 필요 없는 기능(PCU·SCP·방폭형)이 적은 쪽",
    "MT": ("판정 → 필요 없는 기능이 적은 쪽 → 작은 모델 → 작은 kW → 허용 구간 안에서 느린 rpm "
           "(NOAH MOV 관행 — 견적서 양식-2 72개 태그에서 찾은 가설)"),
    "GEAR": ("판정 → 직결 먼저 → 기어 최대 출력이 작은 쪽(밸브 토크로 기어 크기) → 작은 MA 모델 → 작은 kW → 느린 rpm → "
             "긴 작동시간 (볼트 기어박스.md part-turn 순서; 에스제이브이 수원 EPC로 맞추는 가설)"),
}
_STATUS_NAME = {0: "충족", 1: "확인필요", 2: "Clarification", 3: "Deviation", 9: "불가"}


@dataclass(frozen=True)
class ExplainVar:
    group: str                 # 입력 | 설정 | 모델 값
    name: str
    value: str
    where: str
    role: str
    flag: str = ""


@dataclass(frozen=True)
class ExplainStep:
    no: int
    title: str
    formula: str               # 기호 식 (용어집)
    calc: str                  # 숫자를 넣은 식 (점검이 적은 그대로)
    result: str
    verdict: str               # ✅ | ❌ | ""
    role: str
    source: str = ""


@dataclass(frozen=True)
class Explanation:
    headline: str
    variables: tuple[ExplainVar, ...]
    steps: tuple[ExplainStep, ...]
    config: tuple[str, ...]
    why: tuple[str, ...]

    def group(self, name: str) -> list[ExplainVar]:
        return [v for v in self.variables if v.group == name]


# ---------------------------------------------------------------- 어디서 왔는지
def _where(var, tag) -> str:
    if var.origin == "input":
        kind = W.KIND_OF_SHEET.get(tag.sheet)
        header = {k: h for h, k in W.COLUMNS[kind]}.get(var.ref, var.ref) if kind else var.ref
        return f"{tag.sheet} {tag.line}행 · {header}" if kind else header
    if var.origin == "setting":
        label = W.SETTINGS_LABEL.get(var.ref, var.ref)
        return f"일반 설정 · {label}"
    if var.origin == "model":
        parts = var.ref.split("|")
        place = f"{parts[0]}.csv · {parts[1]} · {parts[2]}" if len(parts) == 3 else var.ref
        return place + (f" ({var.source})" if var.source else "")
    return ""


def _value(var) -> str:
    if var.value is None:
        return "미지정" if var.origin == "setting" else "—"
    return var.text()


def _variables(best, tag) -> tuple[ExplainVar, ...]:
    seen, out = set(), []
    for v in best.verdicts:
        for tl in v.trace:
            for var in tl.vars:
                group = ORIGIN_GROUP.get(var.origin)
                ident = (var.key, var.origin, var.ref)
                if group is None or ident in seen:
                    continue
                seen.add(ident)
                name, role = VARS.get(var.key, (var.key, ""))
                out.append(ExplainVar(group, name, _value(var), _where(var, tag), role, var.flag))
    order = {g: i for i, g in enumerate(GROUPS)}
    return tuple(sorted(out, key=lambda x: order[x.group]))


def _steps(best) -> tuple[ExplainStep, ...]:
    out = []
    for v in best.verdicts:
        for tl in v.trace:
            title, formula, role = STEPS.get(tl.key, (tl.label, "", ""))
            verdict = {True: "✅", False: "❌", None: ""}[tl.ok]
            out.append(ExplainStep(len(out) + 1, title, formula, tl.expr, tl.result, verdict, role, tl.source))
    return tuple(out)


# ---------------------------------------------------------------- 본품 + 구성
_CONFIG_ROWS = (Row.POWER, Row.EX, Row.DUTY, Row.FAILSAFE)


def _config(best) -> tuple[str, ...]:
    d = best.drive
    a = d.actuator
    out = [f"본품: {a.label}" + (f" (가격 키 {a.price_key})" if a.price_key not in (a.label, a.code) else "")]
    for part in getattr(d, "parts", ())[1:]:
        out.append(f"기어박스: {part.label}")
    names = {Row.EX: "외함 (IP·방폭·주위온도)"}
    for v in best.verdicts:
        if v.row in _CONFIG_ROWS and v.message:
            out.append(f"{names.get(v.row, v.row.item)}: {v.message}")
    out.append("필요 옵션: " + (", ".join(best.needs_options) or "없음 (기본형)"))
    if best.cost:
        lines = ", ".join(f"{l.item} {'미확인' if l.price is None else f'{l.price:,.0f}'}" for l in best.cost.lines)
        total = f" = {best.cost.total:,.0f}원" if best.cost.total is not None else " (합계 미확인)"
        out.append(f"ICO 원가: {lines}{total}")
    return tuple(out)


# ---------------------------------------------------------------- 왜 이 모델인가
def _fmt_component(name: str, v) -> str:
    if name == "판정":
        return _STATUS_NAME.get(v, str(v))
    if name == "직결 먼저":
        return "직결" if v == 0 else "기어 조합"
    if name == "ICO 원가":
        return "미확인" if v == float("inf") else f"{v:,.0f}원"
    if name == "토크":
        return "미확인" if v == float("inf") else f"{v:,.0f} N·m"
    if name == "kW":
        return f"{v:g} kW"
    if name == "기어 최대 출력":
        return f"{v:,.0f} N·m"
    if name.startswith("작동시간"):
        return f"{abs(v):.1f}초"
    if name.startswith("rpm"):
        return f"{abs(v):g} rpm"
    return str(v)


def _why(sel, best) -> tuple[str, ...]:
    tag = sel.tag
    kind = "MT" if tag.motion.value == "multi-turn" else ("PT" if best.drive.is_direct else "GEAR")
    out = []
    if sel.chosen_by_user:
        out.append("사용자가 고른 모델이다 (결과 탭 [이 모델로] — 프로젝트 파일에 남는다). 1순위로 되돌리면 순위 규칙대로 고른다.")
    out.append(f"순위 규칙: {RULES[kind]}")
    others = [c for c in sel.alternatives if c is not best]
    if others and not sel.chosen_by_user:
        need = SizingEngine.needed_features(tag)
        pol = RankingPolicy()
        for (name, va), (_n, vb) in zip(pol.components(best, need), pol.components(others[0], need)):
            if va != vb:
                out.append(f"다음 후보 {others[0].label}와는 '{name}'에서 갈렸다: "
                           f"{_fmt_component(name, va)} → {_fmt_component(name, vb)}")
                break
    if others:
        out.append(f"조건을 통과한 다른 후보 {len(others)}개는 아래 '후보'·결과 워크북 '대안' 시트에 있다.")
    if kind == "GEAR":
        out += _why_geared(sel, best)
    else:
        for c, why in nearest_rejected(sel, 3):
            out.append(f"더 작은 후보 {c.label}: " + (f"{why.row.item} — {why.message}" if why else "불가"))
    out += [n for n in sel.notes if not n.startswith("사용자 선택")]
    return tuple(out)


def _why_geared(sel, best) -> list[str]:
    """기어 조합: 기어 크기와 액추에이터를 따로 — 한 크기 아래 기어, 같은 기어에서 더 작은 액추에이터 (평가한 탈락 후보에서).
    사용자가 고른 기어가 기준보다 작으면 그렇게 적고, 통과한 후보 가운데 가장 작은 기어를 알린다."""
    g, need = best.drive.gearbox, best.data("need")
    out = []
    if need is None or g.max_output_nm is None:          # 기어 최대 출력이 빈 칸이면 크기 비교를 적지 않는다
        return out
    if g.max_output_nm < need.nm:
        ok = [c for c in sel.alternatives if not c.drive.is_direct and c.drive.gearbox.max_output_nm is not None]
        tip = ""
        if ok:
            c = min(ok, key=lambda c: c.drive.gearbox.max_output_nm)
            tip = (f" 통과한 후보 가운데 가장 작은 기어는 {c.drive.gearbox.code}"
                   f"({c.drive.gearbox.max_output_nm:,.0f} N·m, 예: {c.label})다")
        out.append(f"기어 크기: {g.code} 최대 출력 {g.max_output_nm:,.0f} N·m < 기준 {need.nm:,.0f} N·m — 기어가 작다."
                   + tip)
        return out
    geared = [c for c in sel.rejected if not c.drive.is_direct and c.label != best.label]
    smaller = [c for c in geared if c.drive.gearbox.max_output_nm is not None and c.drive.gearbox.max_output_nm < need.nm]
    if smaller:
        c = max(smaller, key=lambda c: c.drive.gearbox.max_output_nm)
        out.append(f"기어 크기: {g.code} 최대 출력 {g.max_output_nm:,.0f} N·m ≥ 기준 {need.nm:,.0f} N·m. 한 크기 아래 "
                   f"{c.drive.gearbox.code}는 {c.drive.gearbox.max_output_nm:,.0f} N·m라 모자라다")
    same = [c for c in geared if c.drive.gearbox.code == g.code and c.data("capacity") is not None
            and c.data("capacity").nm < need.nm]
    if same:
        c = max(same, key=lambda c: c.data("capacity").nm)
        why = next((v for v in c.verdicts if v.status.name == "FAIL"), None)
        out.append(f"같은 기어에서 토크가 모자란 가장 가까운 액추에이터 {c.drive.actuator.label}: " + (why.message if why else "불가"))
    return out


def build_explanation(sel) -> Explanation | None:
    """최적안(또는 사용자가 고른 모델) 하나의 산출 근거. 선정이 없으면 None."""
    best = sel.best
    if best is None:
        return None
    head = f"{sel.tag.tag} — {best.label} · {sel.status}" + (" · 사용자 선택" if sel.chosen_by_user else "")
    return Explanation(head, _variables(best, sel.tag), _steps(best), _config(best), _why(sel, best))
