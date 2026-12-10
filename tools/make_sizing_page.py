"""멀티턴 사이징을 한 페이지로 — 무엇이 들어가고, 어떤 계산을 거쳐, 무엇이 나오는가 (미팅 전에 읽는 자료).

    python -X utf8 tools/make_sizing_page.py            # docs/MULTITURN_SIZING.html

재료는 셋이고 숫자를 손으로 옮기지 않는다.
- 숫자: 예시 두 줄(`templates/example_batch.xlsx`의 직결 줄 · 베벨기어 줄 — 지어낸 값)을 원본 폴더로 사이징해 받는다 — `collect`.
  화면의 Result 탭이 받는 것과 같은 것이다(계산 근거 · 판정 사유 · 성능 값 · Matched 줄).
- 글: 식(`FORMULAS` — 계산 근거의 이름마다 한 줄) · 판정이 견주는 것(`WARNINGS` — 경고 이름마다 한 줄) · 입력이 쓰이는 곳(`USED`).
  엔진이 이 표에 없는 계산 근거 · 경고 이름을 내거나, 표에 적은 `시트.열` · 입력 이름이 정의에 없으면 멈춘다 — 규칙이 늘면 여기에 한 줄을 더한다.
- 틀: `tools/sizing_page.html` (모양 · 절의 머리 글).

싣지 않는 것: 가격 금액 · 원가 · 고객 배수, 근거 문서의 이름 · 쪽수, 실주문 값. 페이지의 숫자는 만든 날의 원본이다 — 원본 · 규칙을 고치면 다시 만든다
(`tests/test_sizing_page.py`가 틀 · 표와 저장된 페이지를 견준다). 멀티턴만 다룬다 — 예시의 part-turn(웜기어) 줄은 쓰지 않는다.
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing import batch  # noqa: E402
from sizing.domain.evaluation import WARNING_NAMES, Evaluation  # noqa: E402
from sizing.domain.requirement import Requirement  # noqa: E402
from sizing.domain.values import NA, known  # noqa: E402
from sizing.master.schema import WORKBOOKS  # noqa: E402
from sizing.service import SizingSession  # noqa: E402

PAGE = ROOT / "docs" / "MULTITURN_SIZING.html"
TEMPLATE = Path(__file__).with_name("sizing_page.html")
EXAMPLE = ROOT / "templates" / "example_batch.xlsx"
EXAMPLES = (("EXAMPLE-1", "A", "직결"), ("EXAMPLE-3", "B", "베벨기어"))  # (예시 파일의 Valve tag, 페이지의 글자, 조합의 종류)
SHEETS = {s.name: s for s in WORKBOOKS[0].sheets}  # sizing.xlsx — 가격 시트의 값은 싣지 않는다
TOP = 5  # Matched에서 보이는 줄 수
WINDOW = "허용 작동시간"  # 계산 근거에는 없는 줄이다 — Stroke time 판정이 읽는 구간을 요구(Requirement)에서 받아 같은 꼴로 싣는다


# ── 글 — 식 · 판정 · 입력이 쓰이는 곳 ────────────────────────────────

@dataclass(frozen=True)
class Formula:
    """계산 근거 한 줄의 풀이. label = 엔진이 그 줄에 붙이는 이름(TraceLine.label).
    식의 값은 온 곳을 적는다: [in:입력 칸] · [set:Batch settings] · [ms:시트.열|이름] · [calc:계산한 값]."""

    label: str
    part: str       # "req" = 입력만으로 정해지는 값(2절) · "combo" = 조합마다 다른 값(4절)
    formula: str
    note: str = ""  # 언제 나오는 줄인가 · 덧붙임


SEATING = "(1 + [set:Safety factor Seating] %) ÷ (1 + [set:Safety factor Included] %)"
MOTOR, MA = "[ms:ActuatorSpeeds.max_torque_nm|모터 최대 토크]", "[ms:Gearboxes.mech_advantage|MA]"
FORMULAS: tuple[Formula, ...] = (  # 엔진이 계산하는 차례다
    Formula("액추에이터 토크", "combo",
            f"min( {MOTOR}, [ms:Actuators.thrust_max_torque_nm|Thrust 베이스 최대 토크] 또는 [ms:Actuators.key_max_torque_nm|Key 베이스 최대 토크] )",
            "직결 thrust 줄은 Thrust 베이스, 직결 non-thrust 줄과 기어 조합은 Key 베이스입니다. 베이스 값이 빈 칸이면 모터 최대 토크로 보고 Check입니다."),
    Formula("밸브 쪽 정격 (CbRatedTorque)", "combo",
            f"min( min( [calc:액추에이터 토크], [ms:Gearboxes.max_input_torque_nm|기어 최대 입력] ) × {MA}, "
            "[ms:Gearboxes.max_output_torque_nm|기어 최대 출력] )",
            "기어 조합에만 나오는 줄입니다 — 직결은 액추에이터 토크가 그대로 정격(Rated torque)입니다."),
    Formula("요구 토크", "req", f"[in:Valve required torque] × {SEATING}",
            "안전율은 Turn type × Duty의 표에서 읽습니다. 줄에 Safety factor torque 열을 더하면 그 줄은 그 값입니다."),
    Formula("기어 입력 토크", "combo", f"[calc:요구 토크] ÷ {MA}", "기어 조합에만. 기어 최대 입력과 견줍니다(Gearbox)."),
    Formula("토크 스위치 설정 (필요)", "combo", f"[calc:요구 토크] ÷ {MA} ÷ {MOTOR}",
            "요구 토크를 내는 액추에이터 토크와 그 %입니다. ÷ MA는 기어 조합만. 판정하지 않고 보이기만 합니다."),
    Formula("토크 스위치 설정 (상한)", "combo", f"[calc:정격] ÷ {MA} ÷ {MOTOR}", "정격을 내는 액추에이터 토크와 그 %입니다."),
    Formula("모듈레이팅 정격", "combo", "[calc:액추에이터 토크] × [ms:ActuatorRanges.modulating_torque_pct|모듈레이팅 비율] %",
            "Duty가 Modulating인 줄에만."),
    Formula("요구 추력", "req", f"[in:Valve required thrust] × {SEATING}", "추력을 적은 줄에만."),
    Formula("Resultant thrust", "combo", "[in:Valve required thrust] × [calc:정격] ÷ [in:Valve required torque]",
            "토크 스위치를 정격까지 쓸 때 스템에 걸리는 추력입니다."),
    Formula("모듈레이팅 요구 추력", "req",
            "[in:Modulating thrust] × (1 + [set:Safety factor Modulating] %) ÷ (1 + [set:Safety factor Included] %)",
            "Duty가 Modulating이고 Modulating thrust를 적은 줄에만."),
    Formula("스템 리드", "req", "[in:Stem pitch] × [in:Stem starts]"),
    Formula("Turns", "req", "[in:Stroke length] ÷ [calc:스템 리드]", "Turns 칸을 적으면 적은 값을 씁니다."),
    Formula(WINDOW, "req", "[in:Stroke time] × (1 − [set:Time −] %)  …  [in:Stroke time] × (1 + [set:Time +] %)",
            "Stroke time이 빈 줄은 시간으로 거르지 않습니다."),
    Formula("작동시간", "combo", "[calc:Turns] × [ms:Gearboxes.ratio|기어비] ÷ [ms:ActuatorSpeeds.rpm|rpm] × 60", "× 기어비는 베벨기어 조합만."),
    Formula("Linear speed", "combo", "[in:Stroke length] ÷ [calc:작동시간]", "Stroke length를 적은 줄에만."),
    Formula("Thrust compensation base", "combo",
            "[calc:Linear speed] × 60  ↔  [ms:ActuatorRanges.tcb_gate_mm_min|gate 추천 속도] 또는 [ms:ActuatorRanges.tcb_globe_mm_min|globe 추천 속도]",
            "직결 thrust 베이스에만. 줄의 Type이 Gate인지 Globe인지로 고릅니다."),
    Formula("Stall (MAST 비교)", "combo", f"{MOTOR} × {MA} × [ms:ActuatorRanges.stall_factor|stall 배수]",
            "MAST를 적은 줄에만. × MA는 기어 조합만. stall 배수가 빈 칸이면 1.5–2배의 범위로 봅니다."),
)


@dataclass(frozen=True)
class Warning:
    """경고 이름 하나의 풀이 (멀티턴에서)."""

    what: str               # 무엇을 견주나
    quiet: str              # 줄이 나오지 않을 때
    columns: tuple[str, ...] = ()  # 보는 원본 열 (시트.열)


WARNINGS: dict[str, Warning] = {
    "Low torque": Warning(
        "요구 토크 ≤ 정격 토크(Rated torque). Duty가 Modulating이면 모듈레이팅 요구 ≤ 모듈레이팅 정격도 봅니다. 모자라면 Fail.", "",
        ("ActuatorSpeeds.max_torque_nm", "Actuators.thrust_max_torque_nm", "Actuators.key_max_torque_nm", "Gearboxes.mech_advantage",
         "Gearboxes.max_input_torque_nm", "Gearboxes.max_output_torque_nm", "ActuatorRanges.modulating_torque_pct")),
    "Low thrust": Warning(
        "요구 추력 ≤ 추력 한도(Rated thrust) — 직결은 Thrust 베이스, 기어 조합은 베벨기어의 한도. 모자라면 Fail.", "추력을 적지 않은 줄.",
        ("Actuators.thrust_max_kn", "Gearboxes.max_thrust_kn")),
    "Resultant thrust": Warning(
        "Resultant thrust(토크 스위치를 정격까지 쓸 때의 추력)가 추력 한도를 넘으면 Check.", "넘지 않을 때.",
        ("Actuators.thrust_max_kn", "Gearboxes.max_thrust_kn")),
    "Stroke time": Warning(
        "작동시간이 허용 작동시간 안인가. 밖이면 Fail. Stroke time을 적지 않은 줄은 Input missing(시간으로 거르지 않았다).", "",
        ("ActuatorSpeeds.rpm", "Gearboxes.ratio")),
    "Limited turns": Warning(
        "액추에이터가 도는 회전수(Turns × 기어비)가 계열의 최대 회전수를 넘으면 Check.", "넘지 않거나 최대 회전수가 빈 칸일 때.",
        ("ActuatorRanges.max_turns",)),
    "Coupling type": Warning(
        "줄의 Coupling type이 아는 이름인가. 모르는 이름이면 Check(추력을 적은 줄은 thrust로 봅니다).", "Coupling type이 비었거나 아는 이름일 때."),
    "Coupling dimension": Warning(
        "Coupling dimension(스템 지름)이 베이스(직결) 또는 기어의 스템 한도 안인가. 밖이면 Fail, 한도가 빈 칸이면 Check.",
        "Coupling dimension을 적지 않은 줄.",
        ("Actuators.thrust_stem_max_mm", "Actuators.thrust_stem_min_mm", "Actuators.key_bore_max_mm", "Actuators.key_bore_min_mm",
         "Gearboxes.stem_max_mm", "Gearboxes.bore_max_mm")),
    "Adaption": Warning(
        "① 기어 입력이 액추에이터에 붙는가 — 기어 입력 플랜지 = 모델의 플랜지, 기어 입력축이 Key 베이스 보어 안. "
        "② 줄에 Flange를 적었으면 조합의 출력 플랜지와 같은가.", "직결이고 Flange를 적지 않은 줄.",
        ("Gearboxes.input_flange", "Gearboxes.input_shaft_mm", "Actuators.flange", "Actuators.key_bore_max_mm", "Actuators.key_bore_min_mm",
         "Gearboxes.output_flanges")),
    "Flange rating": Warning(
        "밸브 쪽 플랜지의 규격 한도(ISO 5210)와 조합의 출력 — 정격 토크 ≤ 최대 토크, Resultant thrust ≤ 최대 추력. 넘으면 Check이고 떨어뜨리지 않습니다.",
        "플랜지나 그 한도를 모를 때(기어의 출력 플랜지가 빈 칸인 조합 등).",
        ("Flanges.max_torque_nm", "Flanges.max_thrust_kn", "Actuators.flange", "Gearboxes.output_flanges")),
    "Gearbox": Warning(
        "기어 입력 토크(요구 토크 ÷ MA) ≤ 기어 최대 입력. 넘으면 Fail. 액추에이터 토크가 기어 최대 입력보다 크면 Check(토크 스위치 설정).",
        "직결. 기어 조합에서는 넘지 않을 때.", ("Gearboxes.max_input_torque_nm", "Gearboxes.mech_advantage")),
    "Gearbox RPM": Warning(
        "액추에이터 rpm이 기어의 최대 입력 회전수를 넘으면 Check.", "직결. 기어 조합에서는 넘지 않거나 최대 입력 회전수가 빈 칸일 때.",
        ("Gearboxes.max_input_rpm",)),
    "Power supply": Warning(
        "줄의 전원(전압-상-Hz)이 계열의 전원 사양에 있는가. 없으면 Fail, 사양이 빈 칸이면 Check.", "",
        ("ActuatorRanges.phases", "ActuatorRanges.frequencies", "ActuatorRanges.volts_std", "ActuatorRanges.volts_option")),
    "Enclosure": Warning(
        "Enclosure type이 Explosionproof인 줄에서 액추에이터와 기어가 방폭으로 나오는가.", "Watertight인 줄.",
        ("ActuatorRanges.exp", "GearboxRanges.exp")),
    "Starts": Warning(
        "줄의 Starts / hour ≤ 계열의 최대 starts/h.", "Starts / hour를 적지 않은 줄.", ("ActuatorRanges.max_starts_per_hour",)),
    "MAST": Warning(
        "stall 토크(모터 최대 토크 × MA × stall 배수)와 그 토크가 낼 추력이 줄의 MAST 이하인가. 넘으면 Check.", "MAST를 적지 않은 줄.",
        ("ActuatorSpeeds.max_torque_nm", "Gearboxes.mech_advantage", "ActuatorRanges.stall_factor")),
    "Rim pull": Warning(
        "Max rim pull을 정했을 때 핸드휠 림풀과 견줍니다 — 견줄 값이 원본에 아직 없어 늘 Check입니다.", "Max rim pull을 정하지 않았을 때."),
    "Thrust compensation base": Warning(
        "직결 thrust 줄에서 스템 속도(Linear speed × 60, mm/min)가 완충 베이스(TCB) 추천 속도 이상이면 Check.",
        "추천 속도보다 느릴 때 · 기어 조합 · Stroke length를 적지 않은 줄.",
        ("ActuatorRanges.tcb_gate_mm_min", "ActuatorRanges.tcb_globe_mm_min")),
}

USED: dict[str, str] = {  # 입력 칸 · Batch settings → 어디에 쓰이나 (짧게 — 풀이는 2–5절에 있다)
    "valve_tag": "결과물의 줄 이름",
    "quantity": "견적 수량 (사이징에는 쓰지 않음)",
    "valve_type": "⑤ Thrust compensation base (Gate · Globe)",
    "valve_size": "결과물에 그대로",
    "valve_class": "결과물에 그대로",
    "turn_type": "③ 후보의 종류 (Multi = 직결 + 베벨기어 조합)",
    "seating_torque_nm": "② 요구 토크 — 꼭 있어야 하는 칸",
    "seating_thrust_kn": "② 요구 추력 · 적으면 thrust 베이스",
    "mast_torque_nm": "⑤ MAST (stall 토크와 견줌)",
    "mast_thrust_kn": "⑤ MAST (stall 추력과 견줌)",
    "coupling_dimension_mm": "⑤ Coupling dimension",
    "stroke_length_mm": "② Turns · ④ Linear speed",
    "stem_pitch_mm": "② 스템 리드",
    "stem_starts": "② 스템 리드",
    "number_of_turns": "④ 작동시간 (빈 칸이면 ②에서 계산)",
    "stroke_time_s": "② 허용 작동시간 · ⑥ 같은 가격 안의 차례",
    "duty": "Modulating이면 모듈레이팅 정격으로도 판정",
    "phase": "③ 토크표의 행 · ⑤ Power supply",
    "voltage_v": "⑤ Power supply",
    "frequency_hz": "③ 토크표의 행 · ⑤ Power supply",
    "min_starts_per_hour": "⑤ Starts",
    "enclosure_type": "⑤ Enclosure (Explosionproof일 때)",
    "option_cards": "사이징 뒤의 옵션 · Item name",
    "output_flange": "⑤ Adaption · Flange rating (빈 칸 = 아무 플랜지)",
    "stroke_time_tolerance_min_pct": "② 허용 작동시간의 아래쪽",
    "stroke_time_tolerance_max_pct": "② 허용 작동시간의 위쪽",
    "actuator_ranges": "③ 후보를 만들 액추에이터 계열",
    "gearbox_ranges": "③ 후보를 만들 기어 계열 (빈 칸 = 모두)",
    "requires_gearbox": "③ Any = 직결 + 기어 · Yes = 기어만 · No = 직결만",
    "match_torque_only": "Yes = 시간 · 치수 · 플랜지로 떨어뜨리지 않고 Check",
    "allow_adaption": "Yes = 플랜지가 달라도 Check(어댑터)",
    "coupling_type": "thrust · non-thrust (빈 칸 = 추력을 적은 줄은 thrust)",
    "safety": "② 요구 토크 · 요구 추력",
    "units": "입력 · 화면 · 결과물의 단위",
}

SCREENS = {  # 평가 전에 거르는 까닭(엔진의 글) → 풀이
    "붙일 수 없는 조합": "기어 입력이 액추에이터에 맞지 않는다",
    "토크 부족": "정격 토크 < 요구 토크",
    "추력 부족": "기어의 추력 한도 < 요구 추력",
    "작동시간 구간 밖": "작동시간이 허용 작동시간 밖",
}

RANKING = (  # (차례, 풀이)
    ("직결이 먼저", "Requires gearbox가 Any이고 통과한 직결이 있을 때 — 직결로 되면 기어를 쓰지 않는다"),
    ("순위 가격이 낮은 차례", "Rank price = 액추에이터 가격 + 기어박스 가격. 옵션은 들지 않는다"),
    ("가격이 같으면 요구 Stroke time에 가까운 속도", "같은 크기 · 같은 kW의 속도들은 가격이 같다 — 같은 순위(=2)로 보인다"),
    ("그래도 같으면 판정이 가벼운 쪽 → rpm이 낮은 쪽", "가격을 모르는 조합은 뒤에 정격 토크 → kW가 작은 차례로"),
)

LINE_KEYS = {c.key for c in batch.LINE_COLUMNS}                       # 줄에 적으면 Batch settings를 덮는 칸
INPUT_NAMES = {c.label for c in batch.NAMED_COLUMNS}                  # 입력 양식에 적을 수 있는 열의 이름
SETTING_NAMES = {c.label for c, _ in batch.SETTINGS_ROWS} | {f"Safety factor {name}" for name in batch.SAFETY_HEAD[2:]}
TOKEN = re.compile(r"\[(in|set|ms|calc):([^\]|]+)(?:\|([^\]]+))?\]")


def column_refs() -> list[str]:
    """식과 판정의 풀이에 적은 `시트.열` 전부 — 조합이 원본에서 읽는 값의 목록이 여기서 나온다."""
    found = [name for f in FORMULAS for kind, name, _ in TOKEN.findall(f.formula + f.note) if kind == "ms"]
    found += [ref for w in WARNINGS.values() for ref in w.columns]
    return list(dict.fromkeys(found))


def check_words() -> None:
    """표에 적은 이름이 정의에 있는가 — 없으면 멈춘다(틀린 이름을 실은 페이지를 만들지 않는다)."""
    wrong = [ref for ref in column_refs() if ref.partition(".")[0] not in SHEETS or ref.partition(".")[2] not in SHEETS[ref.partition(".")[0]].keys]
    for f in FORMULAS:
        for kind, name, _ in TOKEN.findall(f.formula + f.note):
            if (kind == "in" and name not in INPUT_NAMES) or (kind == "set" and name not in SETTING_NAMES):
                wrong.append(f"{kind}:{name}")
    keys = [c.key for c in batch.TEMPLATE_COLUMNS] + [c.key for c, _ in batch.SETTINGS_ROWS]
    wrong += [f"USED에 없는 칸: {key}" for key in keys if key not in USED]
    if set(WARNINGS) != set(WARNING_NAMES):
        wrong.append(f"WARNINGS와 경고 이름이 다르다: {sorted(set(WARNINGS) ^ set(WARNING_NAMES))}")
    if wrong:
        raise SystemExit(f"tools/make_sizing_page.py의 표에 정의에 없는 이름이 있다: {wrong}")


# ── 숫자 — 예시 두 줄을 사이징해 받는다 ───────────────────────────────

def show(value: Any) -> str:
    """값 → 글자. 빈 칸은 ""(페이지에서 '빈 칸'으로 보인다), N/A는 그대로."""
    if value is NA:
        return str(NA)
    if value is None or value == "" or (isinstance(value, (list, tuple, set, frozenset)) and not value):
        return ""
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (int, float)):
        return f"{value:,.0f}" if float(value).is_integer() else f"{value:,.6f}".rstrip("0").rstrip(".")
    if isinstance(value, (list, tuple, set, frozenset)):
        return ", ".join(show(v) for v in value)
    return str(value)


def _numbers(text: str) -> list[float]:
    return [float(n.replace(",", "")) for n in re.findall(r"\d[\d,]*(?:\.\d+)?", text)]


def _reads(e: Evaluation, req: Requirement, catalog: Any, flanges: tuple[str, ...], standard: str) -> list[dict[str, Any]]:
    """그 조합이 원본에서 읽는 값 — 시트의 행마다 (키, [열, 값]). 열의 목록은 식 · 판정의 풀이에 적은 것이다(column_refs).
    그 조합에 해당 없는 열(직결의 기어 시트 · 쓰지 않는 베이스 · 직결 thrust가 아닌 줄의 TCB 속도)은 뺀다."""
    g, base, wanted = e.gearbox, e.base, set(column_refs())
    of_base = ({"thrust_max_kn": base.max_thrust_kn, "thrust_stem_max_mm": base.max_dim_mm, "thrust_stem_min_mm": base.min_dim_mm,
                "thrust_max_torque_nm": base.max_torque_nm} if base.kind == "thrust" else
               {"key_bore_max_mm": base.max_dim_mm, "key_bore_min_mm": base.min_dim_mm, "key_max_torque_nm": base.max_torque_nm})
    skip = set()
    if g or base.kind != "thrust":
        skip |= {"ActuatorRanges.tcb_gate_mm_min", "ActuatorRanges.tcb_globe_mm_min"}
    if g:
        skip.add("Gearboxes.bore_max_mm" if req.coupling_type == "thrust" else "Gearboxes.stem_max_mm")
    rows = {"ActuatorRanges": [e.model.actuator_range], "Actuators": [e.model], "ActuatorSpeeds": [e.speed],
            "GearboxRanges": [g.gearbox_range] if g else [], "Gearboxes": [g] if g else [],
            "Flanges": [catalog.flanges[(standard, f)] for f in flanges if (standard, f) in catalog.flanges]}
    out = []
    for sheet in SHEETS.values():
        for row in rows.get(sheet.name, []):
            if row is None:
                continue

            def value(key: str) -> Any:
                if sheet.name == "Actuators" and key in of_base:
                    return of_base[key]
                return getattr(row, "name" if (sheet.name, key) == ("Gearboxes", "gearbox") else key)

            cells = [[c.key, show(value(c.key))] for c in sheet.columns
                     if f"{sheet.name}.{c.key}" in wanted - skip and c.key not in sheet.key
                     and (sheet.name != "Actuators" or c.key in of_base)]
            out.append({"sheet": sheet.name, "key": [[key, show(value(key))] for key in sheet.key], "cells": cells})
    return out


def _case(session: SizingSession, line_id: str, mark: str, kind: str) -> dict[str, Any]:
    form = {f["field"]: f for group in session.input_form(line_id) for f in group["fields"]}
    typed, req, res, chosen = session.line_inputs(line_id), session.requirement(line_id), session.results[line_id], session.chosen(line_id)
    if chosen is None or (chosen.gearbox is None) != (kind == "직결"):
        raise SystemExit(f"예시 {mark}({kind})에 맞는 조합이 나오지 않았다: {chosen.label if chosen else 'No match'}")
    detail, catalog, line, s = session.line_detail(line_id), session.catalog, req.line, req.settings

    template = [c.key for c in batch.TEMPLATE_COLUMNS]
    inputs = {key: show(typed.get(key)) if key in LINE_KEYS else ("" if form[key]["computed"] else show(form[key]["value"])) for key in template}
    computed = {key: show(form[key]["value"]) for key in template if key not in LINE_KEYS and form[key]["computed"]}
    added = {key: show(f["value"]) for key, f in form.items()
             if key not in template and show(f["value"]) and (f["kind"] == "valve" or key in typed)}

    window = req.stroke_time_window
    window_line = None if window is None else {
        "label": WINDOW,
        "expr": (f"{show(line.stroke_time_s)} × (1 − {show(s.stroke_time_tolerance_min_pct)}%) … "
                 f"{show(line.stroke_time_s)} × (1 + {show(s.stroke_time_tolerance_max_pct)}%)"),
        "result": f"{window[0]:.1f}–{window[1]:.1f} s"}

    # 후보 수 — 만든 조합 = 모델 × 속도 [× 기어]. 엔진이 센 수(평가한 것 + 거른 것)와 같아야 한다
    models = catalog.models_in(s.actuator_ranges or catalog.default_ranges())
    speeds = sum(len(catalog.speeds_for(m.size, s.phase, s.frequency_hz)) for m in models)
    gears = len(catalog.gearboxes_for(req.required_turn_type, s.gearbox_ranges))
    direct = speeds if req.requires_gearbox != "Yes" else 0
    geared = speeds * gears if req.requires_gearbox != "No" else 0
    evaluated = res.matches + res.rejected
    made = len(evaluated) + sum(res.screened.values())
    if made != direct + geared or sum(1 for e in evaluated if e.gearbox is None) != direct:
        raise SystemExit(f"예시 {mark}: 만든 조합 {made}개가 모델 × 속도 [× 기어] = {direct} + {geared}과 다르다")
    why: dict[str, int] = {}
    for e in res.rejected:
        for name in dict.fromkeys(c.name for c in e.checks if not c.status.selectable):
            why[name] = why.get(name, 0) + 1
    counts = {"models": len(models), "speeds": speeds, "gears": gears, "direct": direct, "geared": geared, "made": made,
              "screened": [[reason, n] for reason, n in res.screened.items()], "evaluated": len(evaluated),
              "rejected": len(res.rejected), "why": sorted(why.items(), key=lambda item: -item[1]), "matched": len(res.matches)}

    # 그림의 숫자 — 요구 · 정격 · 한도를 한 축에. [이름, 온 곳, 값 또는 (아래, 위)]
    standard = "ISO5211" if req.required_turn_type == "Part" else "ISO5210"
    flanges = (s.output_flange,) if s.output_flange else tuple(chosen.combo.offered_flanges or ())
    limits = [(f, catalog.flanges[(standard, f)]) for f in flanges if (standard, f) in catalog.flanges]
    v, g = chosen.values, chosen.gearbox
    torque: list[list[Any]] = [["요구 토크", "calc", req.required_seating_torque_nm], ["정격 (Rated torque)", "calc", v.get("CbRatedTorque")]]
    if g:
        torque.append([f"{g.name} 최대 출력", "ms", g.output_limit])
    torque += [[f"플랜지 {f} 최대 토크", "ms", row.max_torque_nm] for f, row in limits]
    stall = next((_numbers(t.result) for t in chosen.trace if t.label == "Stall (MAST 비교)"), [])
    if stall:
        torque.append(["Stall 토크", "calc", [stall[0], stall[-1]]])
    torque.append(["MAST torque", "in", line.mast_torque_nm])
    thrust: list[list[Any]] = []
    if req.required_seating_thrust_kn:
        thrust = [["요구 추력", "calc", req.required_seating_thrust_kn], ["Resultant thrust", "calc", v.get("ResultantThrustResult")],
                  [f"{g.name if g else 'Thrust 베이스'} 추력 한도 (Rated thrust)", "ms", v.get("CbRatedThrust")]]
        thrust += [[f"플랜지 {f} 최대 추력", "ms", row.max_thrust_kn] for f, row in limits]
    times = sorted({round(t, 1) for e in res.matches if (t := e.values.get("StrokeTimeResult")) is not None})
    pick = v.get("StrokeTimeResult")

    def trim(value: Any) -> Any:
        """그림에 담는 숫자는 소수 넷째 자리까지 (346.9440000000001 같은 꼬리를 담지 않는다)."""
        return [round(x, 4) for x in value] if isinstance(value, list) else round(value, 4)

    axes = {"torque": [[name, origin, trim(value)] for name, origin, value in torque if known(value)],
            "thrust": [[name, origin, trim(value)] for name, origin, value in thrust if known(value)],
            "time": {"window": trim(list(window)) if window else None, "target": line.stroke_time_s,
                     "pick": None if pick is None else trim(pick), "others": times}}

    kept = ("rank", "matching_result", "stroke_time", "torque", "pct_seating", "resultant_thrust", "status")  # 순위 가격은 싣지 않는다
    return {
        "mark": mark, "kind": kind, "tag": show(form["valve_tag"]["value"]), "inputs": inputs, "computed": computed, "added": added,
        "safety": [show(req.seating_safety_factor_pct), show(req.modulating_safety_factor_pct), show(req.included_safety_factor_pct)],
        "window_line": window_line, "counts": counts, "result": detail["matching_result"], "status": detail["status"],
        "reads": _reads(chosen, req, catalog, flanges, standard),
        "trace": detail["trace"], "checks": detail["checks"], "axes": axes,
        "performance": detail["performance"], "matched": [{key: row[key] for key in kept} for row in detail["matched"][:TOP]],
    }


def collect(master: Path, stamp: str) -> dict[str, Any]:
    """예시 두 줄을 그 원본 폴더로 사이징해, 페이지에 실을 것을 글자 · 숫자의 묶음으로 모은다. 프로젝트 파일을 쓰지 않는다."""
    check_words()
    session = SizingSession(master_dir=master, persist=False)
    session.import_batch(EXAMPLE.read_bytes(), EXAMPLE.name)
    blocked = session.match_blocked()
    if blocked:
        raise SystemExit(f"예시를 사이징하지 못했다: {blocked}")
    session.match()
    s, units = session.settings, session.settings.units
    if (units.label("torque"), units.label("force"), units.label("length")) != ("N·m", "kN", "mm"):
        raise SystemExit("예시의 단위가 원본의 단위(N·m · kN · mm)가 아니다 — 페이지는 원본 값을 단위를 바꾸지 않고 싣는다")
    lines = {row["valve_tag"]: row["line_id"] for row in session.batch_rows()}
    settings = {c.key: show(getattr(s, c.key)) for c, _ in batch.SETTINGS_ROWS}
    settings["actuator_ranges"] = settings["actuator_ranges"] or f"{show(session.catalog.default_ranges())} (기본 계열)"
    return {"stamp": stamp, "units": {kind: units.label(kind) for kind in ("torque", "force", "length")}, "settings": settings,
            "cases": [_case(session, lines[tag], mark, kind) for tag, mark, kind in EXAMPLES]}


# ── HTML 조각 ────────────────────────────────────────────────────

def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def blank(text: str) -> str:
    return esc(text) if text else '<span class="blank">빈 칸</span>'


def pill(status: str) -> str:
    return f'<span class="st">{esc(status)}</span>'


def badge(case: dict[str, Any]) -> str:
    return f'<span class="ab">{esc(case["mark"])}</span>{esc(case["kind"])}'


def formula_html(text: str) -> str:
    """식의 글 → HTML. [in:…] · [set:…] · [ms:시트.열|이름] · [calc:…]는 온 곳의 색을 입힌다. 원본 값은 이름만 보인다 — 열은 sources_html이 적는다."""
    out, at = [], 0
    for m in TOKEN.finditer(text):
        kind, name, label = m.groups()
        out.append(esc(text[at:m.start()]))
        if kind == "ms":
            sheet, _, column = name.partition(".")
            out.append(f'<span class="tk ms" title="{esc(name)} — {esc(SHEETS[sheet].column(column).header_label)}">{esc(label or name)}</span>')
        else:
            out.append(f'<span class="tk {kind}">{esc(name)}</span>')
        at = m.end()
    return "".join(out) + esc(text[at:])


def sources_html(text: str) -> str:
    """식에 든 원본 값의 이름 = `시트.열` — 한 줄로."""
    found = dict.fromkeys((label or name, name) for kind, name, label in TOKEN.findall(text) if kind == "ms")
    if not found:
        return ""
    return '<p class="cols">원본: ' + " · ".join(f"{esc(label)} <code>{esc(name)}</code>" for label, name in found) + "</p>"


def table(head: list[str], rows: list[str], widths: tuple[str, ...] = (), dense: bool = False) -> str:
    cols = "".join(f'<col class="{w}">' if w else "<col>" for w in widths)
    return (f'<div class="scroll"><table class="t{" dense" if dense else ""}">{f"<colgroup>{cols}</colgroup>" if cols else ""}'
            f'<thead><tr>{"".join(f"<th>{h}</th>" for h in head)}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>')


def _unit(c: dict[str, Any], col: batch.Col) -> str:
    unit = c["units"].get(col.unit, col.unit)
    return f' <small class="dim">[{esc(unit)}]</small>' if unit else ""


def cases_html(c: dict[str, Any]) -> str:
    """머리의 한눈 보기 — 예시마다 여섯 걸음에 그 걸음의 값 하나씩. 흐름 상자(틀의 .flow)와 같은 여섯 칸에 놓인다."""
    t, f = c["units"]["torque"], c["units"]["force"]
    out = []
    for case in c["cases"]:
        i, n = case["inputs"], case["counts"]
        valve = " ".join(part for part in (i["valve_type"], i["valve_size"], f'Class {i["valve_class"]}' if i["valve_class"] else "") if part)
        turns = f'{case["computed"]["number_of_turns"]} turns (계산)' if "number_of_turns" in case["computed"] else f'{i["number_of_turns"]} turns'
        trace = {line["label"]: line["result"] for line in case["trace"]}
        shown = {row["label"]: row["value"] for panel in case["performance"] if panel["title"] == "Output performance"
                 for row in panel["rows"]}  # 기어 칸의 Rated torque(기어의 한도)와 섞지 않는다
        marks: dict[str, int] = {}
        for check in sorted(case["checks"], key=lambda k: not k["status"].endswith("OK")):
            marks[check["status"]] = marks.get(check["status"], 0) + 1
        window = case["window_line"]["result"] if case["window_line"] else "시간으로 거르지 않음"
        steps = (
            ("in", " · ".join(p for p in (f'{i["seating_torque_nm"]} {t}', f'{i["seating_thrust_kn"]} {f}' if i["seating_thrust_kn"] else "") if p),
             " · ".join(p for p in (turns, f'{i["stroke_time_s"]} s' if i["stroke_time_s"] else "") if p)),
            ("calc", " · ".join(p for p in (trace.get("요구 토크", ""), trace.get("요구 추력", "")) if p), f"허용 작동시간 {window}"),
            ("", f'{n["made"]:,}개 → {n["matched"]:,}개', "만든 조합 → 통과한 조합(Matched)"),
            ("calc", case["result"], " · ".join(f"{name} {shown[key]}" for name, key in (
                ("정격", "Rated torque"), ("", "Stroke time"), ("Resultant thrust", "Resultant thrust")) if shown.get(key, "—") != "—").replace("  ", " ")),
            ("", " · ".join(f"{status} {count}" for status, count in marks.items()), f'판정 {len(case["checks"])}줄 — 떨어뜨리는 판정 없음'),
            ("key", f'Rank {case["matched"][0]["rank"]} · {case["status"]}', "Matching result — 사람이 바꿔 고를 수 있다"),
        )
        cells = "".join(f'<li class="{kind}"><b>{esc(head.strip())}</b><span>{esc(tail.strip())}</span></li>' for kind, head, tail in steps)
        out.append(f'<p class="who">예시 {badge(case)} <span class="dim">— {esc(valve)} ({esc(case["tag"])}, 지어낸 값)</span></p>'
                   f'<ol class="track">{cells}</ol>')
    return "\n".join(out)


def _input_cell(case: dict[str, Any], key: str) -> str:
    if key in case["computed"]:
        return f'<span class="blank">빈 칸</span> → <span class="tk calc">{esc(case["computed"][key])}</span>'
    return blank(case["inputs"].get(key) or case["added"].get(key, ""))


def inputs_html(c: dict[str, Any]) -> str:
    cases = c["cases"]
    named = {col.key: col for col in batch.NAMED_COLUMNS}

    def row(key: str) -> str:
        col = named[key]
        return (f'<tr><th><span class="tk in">{esc(col.label)}</span>{_unit(c, col)}</th>'
                + "".join(f'<td class="v">{_input_cell(case, key)}</td>' for case in cases) + f"<td>{esc(USED.get(key, ''))}</td></tr>")

    head = ["시트 Valves — 밸브 값 16칸", *(f"예시 {badge(case)}" for case in cases), "쓰이는 곳"]
    rows = [row(col.key) for col in batch.TEMPLATE_COLUMNS]
    added = list(dict.fromkeys(key for case in cases for key in case["added"]))
    if added:
        rows.append(f'<tr class="grp"><th colspan="{len(head)}">그 줄에만 더한 열 — 그 줄은 Batch settings 대신 이 값을 씁니다</th></tr>')
        rows += [row(key) for key in added]
    more = [col.label for col in batch.NAMED_COLUMNS if col.key not in {*(k.key for k in batch.TEMPLATE_COLUMNS), *added, "line_id"}
            and col.key not in LINE_KEYS]
    note = (f'<p class="when">이름을 적어 더할 수 있는 밸브 값: {esc(" · ".join(more))}. '
            "Batch settings의 값도 그 줄만 다르면 같은 이름의 열을 더해 적습니다.</p>")

    def setting(name: str, value: str, used: str) -> str:
        return f'<tr><th><span class="tk set">{esc(name)}</span></th><td class="v">{blank(value)}</td><td>{esc(used)}</td></tr>'

    settings = [setting(col.label + (f" [{col.unit}]" if col.unit else ""), c["settings"][col.key], USED[col.key]) for col, _ in batch.SETTINGS_ROWS]
    safety = " · ".join(f"{name} {value}" for name, value in zip(batch.SAFETY_HEAD[2:], cases[0]["safety"], strict=True))
    settings.append(setting(batch.SAFETY_TITLE, safety, USED["safety"]))
    settings.append(setting("Units", " · ".join(c["units"].values()), USED["units"]))
    return (f'<div class="split"><div>{table(head, rows, dense=True)}{note}</div>'
            f'<div>{table(["시트 Settings — Batch settings", "예시의 값 (두 줄 공통)", "쓰이는 곳"], settings, dense=True)}</div></div>')


def formulas_html(c: dict[str, Any], part: str) -> str:
    cases = c["cases"]
    rows = []
    for f in FORMULAS:
        if f.part != part:
            continue
        cells = []
        for case in cases:
            line = case["window_line"] if f.label == WINDOW else next((t for t in case["trace"] if t["label"] == f.label), None)
            cells.append(f'<td class="v">{esc(line["expr"])}<span class="eq">= {esc(line["result"])}</span></td>' if line
                         else '<td class="dim">—</td>')
        note = f'<p class="when">{formula_html(f.note)}</p>' if f.note else ""
        rows.append(f'<tr><th>{esc(f.label)}</th><td class="fx">{formula_html(f.formula)}{note}{sources_html(f.formula + f.note)}</td>'
                    f'{"".join(cells)}</tr>')
    return table(["값", "식 — 값의 색은 온 곳", *(f"예시 {badge(case)}" for case in cases)], rows, ("c-name", "", "c-case", "c-case"))


def _bar(name: str, kind: str, value: Any, top: float, unit: str, sub: bool = False) -> str:
    low, high = value if isinstance(value, list) else (0, value)
    text = f"{show(round(low, 1))}–{show(round(high, 1))}" if isinstance(value, list) else show(round(high, 1))
    style = f"margin-left:{100 * low / top:.2f}%;width:{100 * (high - low) / top:.2f}%" if isinstance(value, list) else f"width:{100 * high / top:.2f}%"
    return (f'<span class="nm{" in2" if sub else ""}">{esc(name)}</span><span class="trk"><i class="{kind}{" range" if isinstance(value, list) else ""}" '
            f'style="{style}" title="{esc(name)}: {esc(text)} {esc(unit)}"></i><em>{esc(text)}{f" {esc(unit)}" if unit else ""}</em></span>')


def candidates_html(c: dict[str, Any]) -> str:
    out = []
    for case in c["cases"]:
        n = case["counts"]
        made = (f'속도 {n["speeds"]:,}줄(모델 {n["models"]}개의 토크표에서 이 줄의 전원에 맞는 행) × 베벨기어 {n["gears"]}개 = 기어 조합 {n["geared"]:,}개'
                if n["geared"] else "기어 조합은 만들지 않습니다(Requires gearbox = No)")
        made += f' · 직결 {n["direct"]:,}개(모델 × 속도)' if n["direct"] else " · 직결은 만들지 않습니다(Requires gearbox = Yes)"
        top = n["made"] * 1.22
        bars = [_bar("만든 조합", "", n["made"], top, "")]
        bars += [_bar(f"− {reason}" + (f" ({SCREENS[reason]})" if reason in SCREENS else ""), "", count, top, "", sub=True)
                 for reason, count in n["screened"]]
        bars.append(_bar("평가한 조합", "", n["evaluated"], top, ""))
        why = " · ".join(f"{name} {count:,}" for name, count in n["why"])
        bars.append(_bar("− Rejected" + (f" ({why})" if why else ""), "", n["rejected"], top, "", sub=True))
        bars.append(_bar("Matched (통과)", "key", n["matched"], top, ""))
        out.append(f'<div class="box"><h4>예시 {badge(case)}</h4><p>{esc(made)}</p>'
                   f'<div class="bars">{"".join(bars)}</div>'
                   '<p class="when">− 는 그 까닭으로 빠진 수입니다. 거르기는 기어 조합에만 하고, Rejected의 까닭은 한 조합에 여럿일 수 있습니다.</p></div>')
    return "\n".join(out)


def _with_unit(value: str, unit: str) -> str:
    """원본 값 + 단위. 빈 칸 · N/A에는 단위를 붙이지 않는다. 기어비의 ':1'은 붙여 쓴다."""
    if not value:
        return "빈 칸"
    if value == str(NA) or not unit:
        return esc(value)
    return f'{esc(value)}{"" if unit.startswith(":") else " "}{esc(unit)}'


def reads_html(c: dict[str, Any]) -> str:
    out = []
    for case in c["cases"]:
        parts = []
        for row in case["reads"]:
            sheet = SHEETS[row["sheet"]]
            key = " · ".join(f"<code>{esc(k)}</code> {esc(v)}" for k, v in row["key"])
            cells = "".join(
                f'<span class="cell{"" if v else " none"}" title="{esc(sheet.column(k).header_label)}"><code>{esc(k)}</code>'
                f'{_with_unit(v, sheet.column(k).unit)}</span>'
                for k, v in row["cells"])
            parts.append(f'<h5>{esc(row["sheet"])} <span class="rowkey">— {key}</span></h5><div class="cells">{cells}</div>')
        out.append(f'<div class="box"><h4>예시 {badge(case)} — {esc(case["result"])}</h4>{"".join(parts)}</div>')
    return "\n".join(out)


def _strip(axis: dict[str, Any]) -> str:
    window, target, pick, others = axis["window"], axis["target"], axis["pick"], axis["others"]
    if pick is None:
        return ""
    top = max([pick, *others, *(window or [])]) * 1.06

    def at(value: float) -> str:
        return f"{100 * value / top:.2f}%"

    parts = ['<span class="line"></span>']
    if window:
        parts.append(f'<span class="band" style="left:{at(window[0])};width:{at(window[1] - window[0])}" '
                     f'title="허용 작동시간 {window[0]:.1f}–{window[1]:.1f} s"></span>')
        parts += [f'<span class="lab bot" style="left:{at(edge)}">{edge:.1f}</span>' for edge in window]
    if target:
        parts.append(f'<span class="tick" style="left:{at(target)}" title="요구 Stroke time {show(target)} s"></span>'
                     f'<span class="lab bot" style="left:{at(target)}">요구 {show(target)}</span>')
    parts += [f'<span class="dot" style="left:{at(t)}" title="Matched의 다른 조합 {t:.1f} s"></span>' for t in others if round(pick, 1) != t]
    parts.append(f'<span class="dot pick" style="left:{at(pick)}" title="고른 조합 {pick:.1f} s"></span>'
                 f'<span class="lab top" style="left:{at(pick)}">{pick:.1f} s</span>')
    return f'<div class="strip">{"".join(parts)}</div>'


def figures_html(c: dict[str, Any]) -> str:
    out = []
    for case in c["cases"]:
        parts = []
        for title, rows, unit in (("토크", case["axes"]["torque"], c["units"]["torque"]), ("추력", case["axes"]["thrust"], c["units"]["force"])):
            if rows:
                top = max(row[2][1] if isinstance(row[2], list) else row[2] for row in rows) * 1.38
                parts.append(f'<h5>{title} — 요구 · 정격 · 한도 ({esc(unit)})</h5><div class="bars">'
                             + "".join(_bar(name, kind, value, top, "") for name, kind, value in rows) + "</div>")
        strip = _strip(case["axes"]["time"])
        if strip:
            parts.append(f"<h5>작동시간 — 허용 구간(띠) · 요구(선) · 고른 조합(큰 점) (s)</h5>{strip}")
        out.append(f'<div class="box"><h4>예시 {badge(case)} — {esc(case["result"])}</h4>{"".join(parts)}</div>')
    return "\n".join(out)


def _columns(refs: tuple[str, ...]) -> str:
    """`시트.열` 목록을 짧게 — 같은 시트가 이어지면 시트 이름은 한 번만 적는다."""
    out, last = [], ""
    for ref in refs:
        sheet, _, column = ref.partition(".")
        out.append(f"<code>{esc(column if sheet == last else ref)}</code>")
        last = sheet
    return " · ".join(out)


def judgement_html(c: dict[str, Any]) -> str:
    cases = c["cases"]
    shown, quiet = [], []
    for name in WARNING_NAMES:
        w = WARNINGS[name]
        found = [[k for k in case["checks"] if k["name"] == name] for case in cases]
        what = f'{esc(w.what)}{f"""<p class="cols">원본: {_columns(w.columns)}</p>""" if w.columns else ""}'
        if any(found):
            cells = "".join("<td>" + "".join(f'<p class="chk">{pill(k["status"])} {esc(k["message"])}</p>' for k in lines) + "</td>" if lines
                            else f'<td class="dim">— 줄 없음{f" ({esc(w.quiet)})" if w.quiet else ""}</td>' for lines in found)
            shown.append(f"<tr><th>{esc(name)}</th><td>{what}</td>{cells}</tr>")
        else:
            quiet.append(f'<tr><th>{esc(name)}</th><td>{what}</td><td class="dim">{esc(w.quiet)}</td></tr>')
    out = f"<h3>두 예시에서 줄이 나온 판정 — {len(shown)}개</h3>\n" + table(
        ["Warning", "무엇을 견주나", *(f"예시 {badge(case)}" for case in cases)], shown, ("c-name", "", "c-case", "c-case"))
    if quiet:
        out += f"\n<h3>두 예시에서는 줄이 나오지 않은 판정 — {len(quiet)}개</h3>\n" + table(
            ["Warning", "무엇을 견주나", "줄이 나오지 않는 때"], quiet, ("c-name", "", "c-wide"), dense=True)
    return out


def ranking_html(c: dict[str, Any]) -> str:
    t, f, cases = c["units"]["torque"], c["units"]["force"], c["cases"]
    steps = "".join(f"<li><b>{i}. {esc(name)}</b><span>{esc(note)}</span></li>" for i, (name, note) in enumerate(RANKING, 1))
    head = ["Rank", "Matching result", "Stroke time (s)", f"Torque ({esc(t)})", "% of Seating", f"Resultant thrust ({esc(f)})", "Status"]
    boxes = []
    for case in cases:
        rows = [f'<tr class="{"pick" if at == 0 else ""}"><td class="v">{esc(m["rank"])}</td><td>{esc(m["matching_result"])}</td>'
                f'<td class="v">{esc(show(m["stroke_time"]))}</td><td class="v">{esc(show(m["torque"]))}</td><td class="v">{esc(show(m["pct_seating"]))}</td>'
                f'<td class="v">{esc(show(m["resultant_thrust"]))}</td><td>{pill(m["status"])}</td></tr>' for at, m in enumerate(case["matched"])]
        boxes.append(f'<div class="box"><h4>예시 {badge(case)} — Matched {case["counts"]["matched"]:,}개의 위쪽 {len(rows)}줄</h4>'
                     f"{table(head, rows, dense=True)}</div>")
    panels = []
    for title in dict.fromkeys(panel["title"] for case in cases for panel in case["performance"]):
        values = [{r["label"]: r["value"] for panel in case["performance"] if panel["title"] == title for r in panel["rows"]} for case in cases]
        rows = [f"<tr><th>{esc(label)}</th>" + "".join(f'<td class="v">{esc(v.get(label, ""))}</td>' for v in values) + "</tr>"
                for label in dict.fromkeys(label for v in values for label in v)]
        panels.append(table([esc(title), *(f"예시 {badge(case)}" for case in cases)], rows, dense=True))
    return (f'<h3>세우는 차례</h3><ol class="steps">{steps}</ol>\n<div class="two">{"".join(boxes)}</div>\n'
            f'<h3>맨 위 조합의 결과 값 — 화면의 Result 탭 (— 는 원본의 값이 빈 칸)</h3>\n<div class="kvs">{"".join(panels)}</div>')


def build(content: dict[str, Any]) -> str:
    """모은 내용 → 페이지. 엔진이 낸 계산 근거 · 경고 이름이 풀이 표에 없으면 멈춘다."""
    check_words()
    labels = {f.label for f in FORMULAS}
    missing = [t["label"] for case in content["cases"] for t in case["trace"] if t["label"] not in labels]
    missing += [k["name"] for case in content["cases"] for k in case["checks"] if k["name"] not in WARNINGS]
    if missing:
        raise SystemExit(f"엔진이 낸 이름이 tools/make_sizing_page.py의 표(FORMULAS · WARNINGS)에 없다: {sorted(set(missing))}")
    foot = (f'{esc(content["stamp"])}의 원본(<code>master</code> 폴더)으로 만들었습니다. 예시는 지어낸 값이고(<code>templates/example_batch.xlsx</code>), '
            "숫자 · 판정 글은 프로그램이 계산한 그대로입니다 — 화면에 같은 예시를 넣고 [Match]를 누르면 같은 값이 나옵니다. "
            "원본의 빈 칸을 채우거나 규칙을 고치면 숫자가 달라지므로 그때 다시 만듭니다. 가격 금액은 싣지 않았습니다.")
    page = TEMPLATE.read_text(encoding="utf-8")
    for mark, value in (("{{stamp}}", esc(content["stamp"])), ("{{cases}}", cases_html(content)), ("{{inputs}}", inputs_html(content)),
                        ("{{requirement}}", formulas_html(content, "req")), ("{{candidates}}", candidates_html(content)),
                        ("{{reads}}", reads_html(content)), ("{{combination}}", formulas_html(content, "combo")),
                        ("{{figures}}", figures_html(content)), ("{{judgement}}", judgement_html(content)),
                        ("{{ranking}}", ranking_html(content)), ("{{foot}}", foot),
                        ("{{state}}", json.dumps(content, ensure_ascii=False).replace("</", "<\\/"))):
        if mark not in page:
            raise SystemExit(f"{TEMPLATE.name}에 {mark} 자리가 없다")
        page = page.replace(mark, value)
    return page


def state_of(page: str) -> dict[str, Any]:
    """만들어진 페이지에 담긴 내용 — 같은 내용으로 다시 만들어 견줄 때 쓴다."""
    return json.loads(re.search(r'<script type="application/json" id="page-state">(.*?)</script>', page, re.S).group(1))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build docs/MULTITURN_SIZING.html — multi-turn sizing on one page, from two example lines.")
    parser.add_argument("--master", type=Path, default=ROOT / "master", help="master data folder (default: master/)")
    parser.add_argument("--out", type=Path, default=PAGE, help="page to write (default: docs/MULTITURN_SIZING.html)")
    args = parser.parse_args(argv)
    page = build(collect(args.master, f"{date.today():%Y-%m-%d}"))
    args.out.write_text(page, encoding="utf-8", newline="\n")
    print(f"{args.out}  ({len(page.encode('utf-8')) / 1e3:.0f} kB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
