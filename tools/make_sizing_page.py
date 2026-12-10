"""멀티턴 사이징 한 페이지 — Input → Sizing(master + Calculation 식) → Result (미팅 전에 읽는 자료).

    python -X utf8 tools/make_sizing_page.py            # docs/MULTITURN_SIZING.html

전하는 말은 하나다: master만 잘 갖춰져 있으면, 밸브 한 줄을 넣는 것으로 계산식이 사이징을 한다.
페이지는 상자 셋이다 — 위에 Input(입력 양식의 칸 + Batch settings), 가운데 Sizing(master의 표 + 계산식 한 줄씩 + 판정 한 줄씩), 아래에 Result.

- 숫자: 예시 한 줄(`templates/example_batch.xlsx`의 직결 줄 — 지어낸 값)을 원본 폴더로 사이징해 받는다(`collect`). 손으로 옮기지 않는다.
- 식: `FORMULAS` — 엔진이 계산 근거에 붙이는 이름마다 한 줄 · `CHECKS` — 경고 이름마다 한 줄(견주는 것). 엔진이 이 표에 없는 이름을 내거나,
  적은 입력 이름 · `시트.열`이 정의에 없으면 멈춘다 — 규칙에 계산 · 경고가 생기면 여기에 한 줄을 더한다.
- 틀: `tools/sizing_page.html`.

싣지 않는 것: 판정의 사유 글 · 후보 수 · 순위 표 · 가격 금액 · 근거 문서의 이름 · 쪽수 · 실주문 값. 원본 · 규칙 · 틀을 고치면 다시 만든다.
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from datetime import date
from pathlib import Path
from typing import Any, NamedTuple

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing import batch  # noqa: E402
from sizing.domain.evaluation import WARNING_NAMES  # noqa: E402
from sizing.domain.status import Status, worst  # noqa: E402
from sizing.domain.values import NA  # noqa: E402
from sizing.master.schema import WORKBOOKS  # noqa: E402
from sizing.service import SizingSession  # noqa: E402

PAGE = ROOT / "docs" / "MULTITURN_SIZING.html"
TEMPLATE = Path(__file__).with_name("sizing_page.html")
EXAMPLE = ROOT / "templates" / "example_batch.xlsx"
TAG = "EXAMPLE-1"  # 예시 파일의 직결 줄 (지어낸 값)
SHEETS = {s.name: s for s in WORKBOOKS[0].sheets}  # sizing.xlsx
WINDOW = "허용 작동시간"  # 계산 근거에는 없는 줄이다 — 요구(Requirement)가 낸 구간을 같은 꼴로 싣는다
RESULT_KEYS = ("Rated torque", "% of Seating (torque)", "Stroke time", "Resultant thrust")  # Result 탭의 Output performance에서 싣는 값


class Formula(NamedTuple):
    """계산식 한 줄 또는 판정 한 줄. label = 엔진이 계산 근거에 붙이는 이름(TraceLine.label) 또는 경고 이름.
    식에서 Input의 값은 [in:입력 칸] · [set:Batch settings], master의 값은 [ms:시트.열|이름]으로 적는다. 나머지는 계산한 값의 이름이다."""

    label: str
    formula: str
    when: str = ""  # 어느 줄 · 조합에만 나오는가 (늘 나오면 "") — 예시에 그 줄이 없을 때 값 자리에 적는다


SAFETY = "(1 + [set:Safety factor Seating] %) ÷ (1 + [set:Safety factor Included] %)"
MOTOR, MA = "[ms:ActuatorSpeeds.max_torque_nm|모터 최대 토크]", "[ms:Gearboxes.mech_advantage|MA]"
STEM = "Stroke length · Stem pitch · Stem starts를 적은 줄에만"
FORMULAS: tuple[Formula, ...] = (  # 읽는 차례 — 입력만으로 정해지는 값이 먼저, 조합마다 다른 값이 뒤
    Formula("요구 토크", f"[in:Valve required torque] × {SAFETY}"),
    Formula("요구 추력", f"[in:Valve required thrust] × {SAFETY}", "추력을 적은 줄에만"),
    Formula("모듈레이팅 요구 추력", "[in:Modulating thrust] × (1 + [set:Safety factor Modulating] %) ÷ (1 + [set:Safety factor Included] %)",
            "Duty가 Modulating인 줄에만"),
    Formula("스템 리드", "[in:Stem pitch] × [in:Stem starts]", STEM),
    Formula("Turns", "[in:Stroke length] ÷ 스템 리드", STEM),
    Formula(WINDOW, "[in:Stroke time] × (1 − [set:Time −] %)  …  [in:Stroke time] × (1 + [set:Time +] %)", "Stroke time을 적은 줄에만"),
    Formula("액추에이터 토크",
            f"min( {MOTOR}, [ms:Actuators.thrust_max_torque_nm|Thrust 베이스 최대 토크] 또는 [ms:Actuators.key_max_torque_nm|Key 베이스 최대 토크] )"),
    Formula("밸브 쪽 정격 (CbRatedTorque)",
            f"min( min( 액추에이터 토크, [ms:Gearboxes.max_input_torque_nm|기어 최대 입력] ) × {MA}, [ms:Gearboxes.max_output_torque_nm|기어 최대 출력] )",
            "기어 조합에만"),
    Formula("모듈레이팅 정격", "액추에이터 토크 × [ms:ActuatorRanges.modulating_torque_pct|모듈레이팅 비율] %", "Duty가 Modulating인 줄에만"),
    Formula("기어 입력 토크", f"요구 토크 ÷ {MA}", "기어 조합에만"),
    Formula("토크 스위치 설정 (필요)", f"요구 토크 ÷ {MA} ÷ {MOTOR}"),
    Formula("토크 스위치 설정 (상한)", f"정격 ÷ {MA} ÷ {MOTOR}"),
    Formula("Resultant thrust", "[in:Valve required thrust] × 정격 ÷ [in:Valve required torque]", "추력을 적은 줄에만"),
    Formula("작동시간", "Turns × [ms:Gearboxes.ratio|기어비] ÷ [ms:ActuatorSpeeds.rpm|rpm] × 60"),
    Formula("Linear speed", "[in:Stroke length] ÷ 작동시간", "Stroke length를 적은 줄에만"),
    Formula("Thrust compensation base",
            "Linear speed × 60  ↔  [ms:ActuatorRanges.tcb_gate_mm_min|gate 추천 속도] 또는 [ms:ActuatorRanges.tcb_globe_mm_min|globe 추천 속도]",
            "직결 thrust 베이스 · Stroke length를 적은 줄에만"),
    Formula("Stall (MAST 비교)", f"{MOTOR} × {MA} × [ms:ActuatorRanges.stall_factor|stall 배수]", "MAST를 적은 줄에만"),
)

LIMIT = "[ms:Actuators.thrust_max_kn|베이스 추력 한도] 또는 [ms:Gearboxes.max_thrust_kn|기어 추력 한도]"
CHECKS: tuple[Formula, ...] = (  # 판정 — 경고 이름마다 한 줄. formula = 견주는 것, when = 어느 때에만 줄이 나오는가
    Formula("Low torque", "요구 토크 ≤ 정격  ·  Duty가 Modulating이면 모듈레이팅 요구 ≤ 모듈레이팅 정격"),
    Formula("Low thrust", f"요구 추력 ≤ {LIMIT}", "추력을 적은 줄에만"),
    Formula("Resultant thrust", f"Resultant thrust ≤ {LIMIT}", "한도를 넘을 때만"),
    Formula("Stroke time", f"작동시간 ∈ {WINDOW}"),
    Formula("Limited turns", "Turns × [ms:Gearboxes.ratio|기어비] ≤ [ms:ActuatorRanges.max_turns|최대 회전수]", "최대 회전수를 넘을 때만"),
    Formula("Coupling type", "[in:Coupling type] = thrust 또는 non-thrust", "모르는 이름을 적었을 때만"),
    Formula("Coupling dimension",
            "[ms:Actuators.thrust_stem_min_mm|베이스 스템 최소] ≤ [in:Coupling dimension] ≤ [ms:Actuators.thrust_stem_max_mm|베이스 스템 최대]  ·  "
            "기어 조합은 ≤ [ms:Gearboxes.stem_max_mm|기어 스템 최대]  ·  non-thrust는 보어 한도",
            "Coupling dimension을 적은 줄에만"),
    Formula("Adaption",
            "[ms:Gearboxes.input_flange|기어 입력 플랜지] = [ms:Actuators.flange|모델 플랜지]  ·  [ms:Gearboxes.input_shaft_mm|기어 입력축] ∈ "
            "[ms:Actuators.key_bore_min_mm|Key 베이스 보어 최소] – [ms:Actuators.key_bore_max_mm|최대]  ·  "
            "[in:Flange] = [ms:Actuators.flange|모델 플랜지] 또는 [ms:Gearboxes.output_flanges|기어 출력 플랜지]",
            "기어 조합 또는 Flange를 적은 줄에만"),
    Formula("Flange rating",
            "정격 ≤ [ms:Flanges.max_torque_nm|플랜지 최대 토크]  ·  Resultant thrust ≤ [ms:Flanges.max_thrust_kn|플랜지 최대 추력]",
            "플랜지와 그 한도를 알 때만"),
    Formula("Gearbox", "기어 입력 토크 ≤ [ms:Gearboxes.max_input_torque_nm|기어 최대 입력]  ·  액추에이터 토크 ≤ [ms:Gearboxes.max_input_torque_nm|기어 최대 입력]",
            "기어 조합에서 넘거나 기어 최대 입력이 빈 칸일 때만"),
    Formula("Gearbox RPM", "[ms:ActuatorSpeeds.rpm|rpm] ≤ [ms:Gearboxes.max_input_rpm|기어 최대 입력 회전수]", "기어 조합에서 넘을 때만"),
    Formula("Power supply",
            "[set:Voltage] - [set:Phase] - [set:Frequency] ∈ [ms:ActuatorRanges.volts_std|표준 전압] · [ms:ActuatorRanges.volts_option|옵션 전압]",
            "Voltage를 적은 줄에만"),
    Formula("Enclosure", "[set:Enclosure type] = Explosionproof → [ms:ActuatorRanges.exp|액추에이터 방폭] · [ms:GearboxRanges.exp|기어 방폭]",
            "Explosionproof인 줄에만"),
    Formula("Starts", "[set:Starts / hour] ≤ [ms:ActuatorRanges.max_starts_per_hour|최대 starts/h]", "Starts / hour를 적은 줄에만"),
    Formula("MAST", "Stall 토크 ≤ [in:MAST torque]  ·  stall 추력 ≤ [in:MAST thrust]", "MAST를 적은 줄에만"),
    Formula("Rim pull", "핸드휠 림풀 ≤ Max rim pull", "Max rim pull을 정했을 때만"),
    Formula("Thrust compensation base",
            "Linear speed × 60 < [ms:ActuatorRanges.tcb_gate_mm_min|gate 추천 속도] 또는 [ms:ActuatorRanges.tcb_globe_mm_min|globe 추천 속도]",
            "직결 thrust 줄에서 추천 속도 이상일 때만"),
)

SAFETY_NAMES = tuple(f"Safety factor {name}" for name in batch.SAFETY_HEAD[2:])  # Seating · Modulating · Included
TOKEN = re.compile(r"\[(in|set|ms):([^\]|]+)(?:\|([^\]]+))?\]")


def check_words() -> None:
    """식 · 판정에 적은 이름이 정의에 있는가, 판정이 경고 이름마다 하나인가 — 아니면 멈춘다(틀린 이름을 실은 페이지를 만들지 않는다)."""
    inputs = {c.label for c in batch.NAMED_COLUMNS}
    settings = {c.label for c, _ in batch.SETTINGS_ROWS} | set(SAFETY_NAMES)
    wrong = []
    for f in (*FORMULAS, *CHECKS):
        for kind, name, _ in TOKEN.findall(f.formula):
            sheet, _, column = name.partition(".")
            if ((kind == "in" and name not in inputs) or (kind == "set" and name not in settings)
                    or (kind == "ms" and (sheet not in SHEETS or column not in SHEETS[sheet].keys))):
                wrong.append(f"{f.label}: {kind}:{name}")
    if len({f.label for f in FORMULAS}) != len(FORMULAS):
        wrong.append("같은 이름의 식이 둘이다")
    if sorted(c.label for c in CHECKS) != sorted(WARNING_NAMES):
        wrong.append(f"판정(CHECKS)과 경고 이름이 다르다: {sorted({c.label for c in CHECKS} ^ set(WARNING_NAMES))}")
    if wrong:
        raise SystemExit(f"tools/make_sizing_page.py의 식 · 판정(FORMULAS · CHECKS)에 정의에 없는 이름이 있다: {wrong}")


def show(value: Any, unit: str = "") -> str:
    """값 → 글자(+ 단위). 빈 칸은 ""이고(페이지에서 '빈 칸'으로 보인다) 0으로 바꾸지 않는다. N/A는 그대로."""
    if value is NA:
        return str(NA)
    if value is None or value == "" or (isinstance(value, (list, tuple, set, frozenset)) and not value):
        return ""
    if isinstance(value, bool):
        text = "Yes" if value else "No"
    elif isinstance(value, (int, float)):
        text = f"{value:,.0f}" if float(value).is_integer() else f"{value:,.6f}".rstrip("0").rstrip(".")
    elif isinstance(value, (list, tuple, set, frozenset)):
        text = ", ".join(show(v) for v in value)
    else:
        text = str(value)
    return f"{text} {unit}" if unit else text


def collect(master: Path, stamp: str) -> dict[str, Any]:
    """예시 한 줄을 그 원본 폴더로 사이징해, 페이지에 실을 것을 글자의 묶음으로 모은다. 프로젝트 파일을 쓰지 않는다."""
    check_words()
    session = SizingSession(master_dir=master, persist=False)
    session.import_batch(EXAMPLE.read_bytes(), EXAMPLE.name)
    blocked = session.match_blocked()
    if blocked:
        raise SystemExit(f"예시를 사이징하지 못했다: {blocked}")
    session.match()
    line_id = next(row["line_id"] for row in session.batch_rows() if row["valve_tag"] == TAG)
    form = {f["field"]: f for group in session.input_form(line_id) for f in group["fields"]}
    typed, req, detail, s = session.line_inputs(line_id), session.requirement(line_id), session.line_detail(line_id), session.settings
    if not detail["trace"]:
        raise SystemExit(f"예시 {TAG}에 맞는 조합이 나오지 않았다: {detail['matching_result']}")
    units = {kind: s.units.label(kind) for kind in ("torque", "force", "length")}
    line_keys = {c.key for c in batch.LINE_COLUMNS}  # 줄에 적으면 Batch settings를 덮는 칸 — 줄에 적은 것만 보인다

    def cell(key: str) -> Any:
        if key in line_keys:
            return typed.get(key)
        return None if form[key]["computed"] else form[key]["value"]  # 계산한 값(Turns)은 입력이 아니다 — 빈 칸으로 보인다

    inputs = [[c.label, show(cell(c.key), units.get(c.unit, c.unit))] for c in batch.TEMPLATE_COLUMNS]
    settings = [[c.label, show(getattr(s, c.key) or (session.catalog.default_ranges() if c.key == "actuator_ranges" else None), c.unit)]
                for c, _ in batch.SETTINGS_ROWS]
    safety = (req.seating_safety_factor_pct, req.modulating_safety_factor_pct, req.included_safety_factor_pct)
    settings += [[name, show(value, "%")] for name, value in zip(SAFETY_NAMES, safety, strict=True)]
    values = {line["label"]: line["result"] for line in detail["trace"]}
    if req.stroke_time_window:
        values[WINDOW] = "{:.1f}–{:.1f} s".format(*req.stroke_time_window)
    by_text = {status.text: status for status in Status}
    checks: dict[str, str] = {}  # 경고 이름 → 이 조합의 결과. 한 판정에 줄이 여럿이면 가장 무거운 것
    for name in dict.fromkeys(k["name"] for k in detail["checks"]):
        checks[name] = worst([by_text[k["status"]] for k in detail["checks"] if k["name"] == name]).text
    shown = {row["label"]: row["value"] for panel in detail["performance"] if panel["title"] == "Output performance" for row in panel["rows"]}
    named = {key: show(form[key]["value"]) for key in ("valve_type", "valve_size", "valve_class")}
    valve = " ".join(part for part in (named["valve_type"], named["valve_size"], f'Class {named["valve_class"]}' if named["valve_class"] else "") if part)
    return {"stamp": stamp, "example": f"{valve} ({TAG}, 지어낸 값)", "inputs": inputs, "settings": settings, "values": values, "checks": checks,
            "result": detail["matching_result"], "status": detail["status"],
            "performance": [[key, "" if shown[key] == "—" else shown[key]] for key in RESULT_KEYS]}


def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def pairs(rows: list[list[str]]) -> str:
    """이름과 값의 줄. 값이 빈 칸이면 '빈 칸'이라고 적는다."""
    return "".join(f'<span class="kv{"" if value else " none"}"><i>{esc(name)}</i><b>{esc(value) if value else "빈 칸"}</b></span>'
                   for name, value in rows)


def formula_html(text: str) -> str:
    """식의 글 → HTML. Input에서 오는 이름과 master에서 오는 이름에 색을 입힌다."""
    out, at = [], 0
    for m in TOKEN.finditer(text):
        kind, name, label = m.groups()
        out.append(f'{esc(text[at:m.start()])}<span class="{"m" if kind == "ms" else "i"}">{esc(label or name)}</span>')
        at = m.end()
    return "".join(out) + esc(text[at:])


def build(content: dict[str, Any]) -> str:
    """모은 내용 → 페이지. 엔진이 낸 계산 근거 · 경고의 이름이 식 · 판정의 표에 없으면 멈춘다."""
    check_words()
    missing = sorted(set(content["values"]) - {f.label for f in FORMULAS}) + sorted(set(content["checks"]) - {c.label for c in CHECKS})
    if missing:
        raise SystemExit(f"엔진이 낸 이름이 tools/make_sizing_page.py의 식 · 판정(FORMULAS · CHECKS)에 없다: {missing}")

    def row(f: Formula, values: dict[str, str], sign: str) -> str:
        """식 · 판정 한 줄 — 이름, 식(견줌), 오른쪽에 예시의 값(결과). 이 예시에 없는 줄은 값 자리에 어느 때 나오는지를 적는다."""
        on = f.label in values
        value = values[f.label] if on else f"— {f.when}" if f.when else "—"
        return (f'<li class="{"on" if on else "off"}"><b>{esc(f.label)}</b><span class="f">{sign}{formula_html(f.formula)}</span>'
                f'<span class="v">{esc(value)}</span></li>')

    formulas = "".join(row(f, content["values"], "= ") for f in FORMULAS)
    checks = "".join(row(c, content["checks"], "") for c in CHECKS)
    page = TEMPLATE.read_text(encoding="utf-8")
    for mark, value in (("{{stamp}}", esc(content["stamp"])), ("{{example}}", esc(content["example"])), ("{{inputs}}", pairs(content["inputs"])),
                        ("{{settings}}", pairs(content["settings"])), ("{{formulas}}", formulas), ("{{checks}}", checks), ("{{result}}", esc(content["result"])),
                        ("{{status}}", esc(content["status"])), ("{{performance}}", pairs(content["performance"])),
                        ("{{state}}", json.dumps(content, ensure_ascii=False).replace("</", "<\\/"))):
        if mark not in page:
            raise SystemExit(f"{TEMPLATE.name}에 {mark} 자리가 없다")
        page = page.replace(mark, value)
    return page


def state_of(page: str) -> dict[str, Any]:
    """만들어진 페이지에 담긴 내용 — 같은 내용으로 다시 만들어 견줄 때 쓴다."""
    return json.loads(re.search(r'<script type="application/json" id="page-state">(.*?)</script>', page, re.S).group(1))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build docs/MULTITURN_SIZING.html — multi-turn sizing on one page: input, sizing, result.")
    parser.add_argument("--master", type=Path, default=ROOT / "master", help="master data folder (default: master/)")
    parser.add_argument("--out", type=Path, default=PAGE, help="page to write (default: docs/MULTITURN_SIZING.html)")
    args = parser.parse_args(argv)
    page = build(collect(args.master, f"{date.today():%Y-%m-%d}"))
    args.out.write_text(page, encoding="utf-8", newline="\n")
    print(f"{args.out}  ({len(page.encode('utf-8')) / 1e3:.0f} kB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
