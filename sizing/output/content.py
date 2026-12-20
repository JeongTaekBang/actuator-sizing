"""데이터시트 · 견적서 · 화면이 같이 쓰는 내용 — 파일 형식을 모른다 (렌더러는 datasheet.py · quotation.py).

SST Batch 표 Output 열(W–BC)의 값을 SST 이름(docs/sst.md)으로 만든다. `output_values`의 값은 안쪽 단위(N·m · kN · mm · kg)이고
(데이터시트 렌더러가 Batch 단위로 바꾼다), 화면 격자 줄(`match_row`)과 견적서 값(`quotation_*`)은 Batch 단위다.
"""

from __future__ import annotations

from collections import Counter
from collections.abc import Mapping
from dataclasses import dataclass
from datetime import date
from typing import Any

from sizing.domain.catalog import fmt
from sizing.domain.configuration import FinalModel, option_title
from sizing.domain.evaluation import CheckName
from sizing.domain.matching import Evaluation
from sizing.domain.pricing import Quote
from sizing.domain.requirement import Requirement, Units, ValveLine
from sizing.domain.status import Status

COUPLING_NAMES = {"thrust": "Thrust Base - Threaded", "non-thrust": "Non-Thrust (Bore and Key)"}
GEAR_COUPLING_NAMES = {"thrust": "Thrust Base - Threaded (gearbox output)", "non-thrust": "Bore and Key (gearbox output)"}
UNIT_TAILS = {"torque": "_nm", "force": "_kn", "length": "_mm"}  # 견적서 이름에서는 떼는 꼬리 — 값을 Batch 단위로 싣는다
NO_MATCH = "No match"
NOT_SIZED = "Not sized"
PRICE_MISSING = "Price not available"
HEADER_FIELDS = ("quote_number", "revision", "customer", "description", "assignee")


@dataclass
class SheetLine:
    """데이터시트 · 화면 한 줄 — 밸브 줄, 그 줄의 요구, 고른 Matching result, Item(옵션 · 원가), 견적(배수 · 제안가)."""

    line: ValveLine
    req: Requirement
    match: Evaluation | None
    final: FinalModel | None
    quote: Quote | None = None
    sized: bool = True  # [Match]를 돌린 줄인가 — 돌리지 않은 줄(SST의 Capture 상태)은 출력이 없다. "No match"와 다르다


def to_unit(value: Any, kind: str, units: Units) -> Any:
    """파일 칸에 쓰는 값 — 토크 · 힘 · 길이 · 무게는 Batch 단위로 바꾼다(Units.show). 소수 셋째 자리까지."""
    if not isinstance(value, (int, float)) or isinstance(value, bool):
        return value
    return round(units.show(kind, value) if kind in ("torque", "force", "length", "mass") else value, 3)


def _float(v: Any) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def output_values(item: SheetLine) -> dict[str, Any]:
    m, req = item.match, item.req
    if m is None:  # 돌렸는데 맞는 것이 없다 → "No match". 돌리지 않았다 → 출력 칸이 빈다(SST Capture, docs/sst.md)
        return {"SizingResultExternal": NO_MATCH} if item.sized else {}
    v = dict(m.values)
    base = m.base
    out: dict[str, Any] = {
        "SizingResultExternal": m.name,
        "ActuatorSpeedRPM": v.get("ActuatorSpeedRPM"),
        "GearboxRatio": v.get("GearboxRatio"),
        "CouplingType": (GEAR_COUPLING_NAMES.get(v.get("CouplingType")) if m.gearbox
                         else COUPLING_NAMES.get(base.kind, base.kind)),
        "CouplingMaxDimension": (_float(v.get("CouplingMaxDimension")) if m.gearbox else _float(base.max_dim_mm)),
        "ActuatorWeight": v.get("ActuatorWeight"),
        "GearboxWeight": v.get("GearboxWeight"),
        "CbWeight": v.get("CbWeight"),
        "CbRatedTorque": v.get("CbRatedTorque"),
        "CbRatedModulatingTorque": v.get("CbRatedModulatingTorque") if req.modulating_duty else None,
        "CbRatedThrust": v.get("CbRatedThrust") if isinstance(v.get("CbRatedThrust"), (int, float)) else None,
        "ResultantThrustResult": v.get("ResultantThrustResult"),
        "CbOutputRPM": v.get("CbOutputRPM"),
        "ActuatorLinearSpeed": v.get("ActuatorLinearSpeed"),
        "StrokeTimeResult": v.get("StrokeTimeResult"),
        "RatedTorqueSafetyFactorResult": v.get("RatedTorqueSafetyFactorResult"),
        "ModulatingTorqueSafetyFactorResult": v.get("ModulatingTorqueSafetyFactorResult"),
        "RatedThrustSafetyFactorResult": v.get("RatedThrustSafetyFactorResult"),
        "Voltage": req.settings.voltage_v,
        "Phase": req.settings.phase,
        "Frequency": req.settings.frequency_hz,
        "ActuatorSizeNameInternal": m.speed.size,
    }
    if item.final and item.final.handwheel:
        out["HandwheelType"] = item.final.handwheel
    return out


def range_name(m: Evaluation) -> str:
    """Range name 칸 — 액추에이터 계열 [/ 기어박스 계열]."""
    return (m.model.range_name or "") + (" / " + (m.gearbox.series or "") if m.gearbox else "")


def match_row(m: Match, units: Units) -> dict[str, Any]:
    """SST 결과 격자 한 줄 (multi-turn 열: docs/sst.md). 토크 · 추력 · 무게는 Batch 단위다.
    matching_result = 보이는 이름(플랜지가 붙는다), key = 그 조합을 고를 때 넘기는 이름(Evaluation.label)."""
    v = m.values

    def shown(kind: str, name: str, digits: int) -> float | None:
        """Batch 단위로 바꿔 반올림한 값 (기어 MA를 곱한 토크가 778.5400000000001처럼 보이지 않게). 숫자가 아니면 빈 칸."""
        f = _float(v.get(name))
        return None if f is None else units.rounded(kind, f, digits)

    def plain(name: str, digits: int) -> float | None:
        """단위가 없는 값을 반올림한다. 실제 0은 0이다 — 빈 칸(값 없음)과 섞지 않는다."""
        f = _float(v.get(name))
        return None if f is None else round(f, digits) if digits else round(f)

    return {
        "rank": m.rank, "warn": "⚠" if m.warnings else "", "status": m.status.text,
        "range": range_name(m), "matching_result": m.name, "key": m.label, "torque": shown("torque", "CbRatedTorque", 1),
        "pct_seating": plain("RatedTorqueSafetyFactorResult", 0),
        "thrust": shown("force", "CbRatedThrust", 3),
        "resultant_thrust": shown("force", "ResultantThrustResult", 1),
        "stroke_time": plain("StrokeTimeResult", 1),
        "output_rpm": plain("CbOutputRPM", 2),
        "actuator_rpm": v.get("ActuatorSpeedRPM"), "gearbox_ratio": v.get("GearboxRatio"),
        "total_weight": shown("mass", "CbWeight", 3), "rank_price": m.rank_price, "kw": fmt(m.speed.motor_kw),
    }


# ── 견적서 (양식 templates/quotation.xlsx의 `{{이름}}`) ──

def _review(item: SheetLine) -> str:
    """고객용 기술 확인 사항. 가격 누락은 별도로 표시하고 내부 원가 · 선정 사유는 싣지 않는다."""
    m = item.match
    if not item.sized:
        return NOT_SIZED
    if not m:
        return NO_MATCH
    issues = list(dict.fromkeys(c.name for c in m.warnings))
    if item.final and item.final.problems:
        issues.append("Configuration")
    if not issues:
        return m.status.english
    # 어댑터 필요와 플랜지 한도 확인이 함께 있어도 한도 경고를 추가 건수에 숨기지 않는다.
    shown = [issues[0]]
    if CheckName.FLANGE_RATING in issues[1:]:
        shown.append(CheckName.FLANGE_RATING)
    extra = len(issues) - len(shown)
    title = "Input missing" if m.status is Status.CLARIFY else "Review"
    return "\n".join([title, *shown]) + (f" +{extra}" if extra else "")


def _supply(req: Requirement) -> str:
    s = req.settings
    voltage = f"{s.voltage_v:g} V" if s.voltage_v is not None else ""
    phase = f"{s.phase} ph" if s.phase else ""
    frequency = f"{s.frequency_hz} Hz" if s.frequency_hz else ""
    return "\n".join(filter(None, (voltage, " / ".join(filter(None, (phase, frequency))))))


def quotation_fields(items: list[SheetLine], units: Units, header: Mapping[str, Any], today: date) -> dict[str, Any]:
    """견적서의 배치 값. models = 실린 액추에이터 크기, unit.* = Batch 단위 이름(표 제목에 적는다)."""
    sizes = sorted({item.match.speed.size for item in items if item.match})
    return {"date": today, **{key: header.get(key) for key in HEADER_FIELDS}, "models": ", ".join(sizes),
            "line_count": len(items), "review_count": sum(_review(item) != Status.OK.english for item in items),
            **{f"unit.{kind}": units.label(kind) for kind in ("torque", "force", "length", "mass")}}


def quotation_lines(items: list[SheetLine], units: Units, kinds: Mapping[str, str]) -> list[dict[str, Any]]:
    """견적서 상세의 줄 값(`{{line.이름}}`) — 줄마다 같은 이름을 갖고, 없는 값은 None이다. 토크 · 힘 · 길이 · 무게는 Batch 단위.

    kinds = 입력 · 출력 열 키 → 값의 종류(torque · force · length · mass …). 이름은 그 키 그대로이고, 밸브 값은 단위 꼬리를 뗀다
    (seating_torque_nm → seating_torque). 밸브 쪽 작동시간과 토크는 직결 · 기어 모두 StrokeTimeResult · CbRatedTorque다.
    따로 나눈 양식의 actuator_stroke_time(직결), gearbox_stroke_time · gearbox_output_torque(기어)도 유지한다.
    계산한 작동시간(이 세 이름)은 화면과 같이 소수 첫째 자리까지다 — 요구 시간(stroke_time_s)은 입력 값 그대로다.
    값은 Quote 그대로다: base_price = 물건 값(액추에이터 + 기어, 양식의 Base Unit Price), unit_price · amount = 옵션까지 합친 제안가 · 금액.
    옵션 값은 `quotation_options`가 따로 싣는다 — 한 양식에 unit_price와 옵션 줄을 같이 쓰면 옵션이 두 번 든다.
    options = 그 줄의 옵션 코드("PCU, EXP"). 원가 · 배수는 싣지 않는다.
    """
    return [_quotation_line(item, units, kinds) for item in items]


def quotation_options(items: list[SheetLine], names: Mapping[str, str | None]) -> list[dict[str, Any]]:
    """1쪽 견적서의 옵션 줄(`{{option.이름}}`) — 옵션마다 한 줄이고, 수량은 그 옵션이 붙은 줄들의 수량 합이다.

    names = 옵션 코드 → 이름(원본 Options). 그 차례로 싣는다. 옵션 값은 Quote 그대로(원가 × 고객 배수)다.
    같은 옵션의 값이 크기에 따라 다르면 값마다 줄을 나누고 설명에 크기를 적는다. 가격을 모르는 옵션도 싣는다 —
    단가는 빈 칸이고 설명 끝에 Price not available이 붙는다. lines = 그 옵션이 붙은 줄 번호("1, 3").
    """
    rows: dict[tuple[str, int | None], dict[str, Any]] = {}
    for item in items:
        if item.match is None or item.quote is None:
            continue
        for code, price in item.quote.option_prices.items():
            row = rows.setdefault((code, price), {"code": code, "unit_price": price, "quantity": 0.0, "lines": [], "sizes": set()})
            row["quantity"] += item.quote.quantity or 0
            row["lines"].append(item.line.line_id)
            row["sizes"].add(item.match.speed.size)
    order = {code: at for at, code in enumerate(names)}
    listed = sorted(rows.values(), key=lambda row: order.get(row["code"], len(order)))  # 같은 옵션 안에서는 먼저 나온 값부터
    prices = Counter(row["code"] for row in listed)
    out = []
    for no, row in enumerate(listed, 1):
        code, name = row["code"], names.get(row["code"])
        remark = PRICE_MISSING if row["unit_price"] is None else None
        words = [option_title(code, name), ", ".join(sorted(row["sizes"])) if prices[code] > 1 else None, remark]
        out.append({"no": no, "code": code, "name": name or code, "description": " · ".join(w for w in words if w),
                    "lines": ", ".join(row["lines"]), "quantity": round(row["quantity"], 3), "unit_price": row["unit_price"],
                    "remark": remark})
    return out


def _line_no(line_id: str) -> int | str:
    """견적서의 줄 번호 — 엑셀의 유효 숫자 15자리를 넘거나 "007" · "²"처럼 숫자로 바꾸면 달라지는 ID는 글로 싣는다."""
    return int(line_id) if len(line_id) <= 15 and line_id.isdecimal() and str(int(line_id)) == line_id else line_id


def _quotation_line(item: SheetLine, units: Units, kinds: Mapping[str, str]) -> dict[str, Any]:
    line, req, m, quote = item.line, item.req, item.match, item.quote
    inputs = vars(line) | req.computed   # 사이징에 쓴 Turns · Stroke time · 안전율(적은 값 또는 다른 데서 온 값)

    def shown(value: Any, kind: str = "") -> Any:
        return to_unit(value, kind, units)

    def setting(name: str) -> tuple[Any, Any]:
        """토크 스위치 설정 한 쌍 — (액추에이터 토크, 모터 최대 토크에 대한 %). 화면과 같은 자리로 적는다."""
        torque, pct = _float(values.get(name)), _float(values.get(f"{name}Percent"))
        return (None if torque is None else units.rounded("torque", torque, 1)), (None if pct is None else round(pct, 1))

    row: dict[str, Any] = {}
    for key, value in inputs.items():
        tail = UNIT_TAILS.get(kinds.get(key, ""))
        row[key[:-len(tail)] if tail and key.endswith(tail) else key] = shown(value, kinds.get(key, ""))
    row["line_id"] = _line_no(line.line_id)
    out = output_values(item)
    row.update({key: shown(out.get(key), kind) for key, kind in kinds.items() if key not in inputs})
    stroke_time = _float(out.get("StrokeTimeResult"))   # 작동시간은 화면(결과 격자)과 같은 자리로 적는다 — 소수 첫째
    row["StrokeTimeResult"] = None if stroke_time is None else round(stroke_time, 1)

    gear = m.gearbox if m else None
    values = m.values if m else {}
    (setting_torque, setting_pct), (setting_max, setting_max_pct) = setting("TorqueSwitchSetting"), setting("TorqueSwitchSettingMax")
    row.update({
        "duty": req.settings.duty,
        "supply": _supply(req),
        "selected_actuator": (m.speed.size + (f" {m.combo.flange_note}" if m.combo.flange_note else "")) if m else None,
        "output_flange": m.output_flange if m else None,
        "review": _review(item),
        "required_seating_torque": shown(req.required_seating_torque_nm, "torque"),
        "required_seating_thrust": shown(req.required_seating_thrust_kn, "force"),
        "item_name": item.final.name if item.final else None,
        "motor_kw": m.speed.motor_kw if m else None,
        "actuator_torque": shown(m.speed.torque, "torque") if m else None,
        "actuator_stroke_time": None if gear else row["StrokeTimeResult"],
        "GearboxName": values.get("GearboxName"),
        "GearboxRatio": row["GearboxRatio"] if gear else None,  # 직결은 SST 값이 1이다 — 견적서의 기어박스 칸은 비운다
        "GearboxMechanicalAdvantage": shown(values.get("GearboxMechanicalAdvantage")),
        "gearbox_type": gear.gear_type.capitalize() if gear else None,
        "gearbox_turns": shown(gear.input_turns(line.turns)) if gear else None,
        "gearbox_max_input": shown(gear.input_limit, "torque") if gear else None,
        "gearbox_max_output": shown(gear.output_limit, "torque") if gear else None,
        "gearbox_stroke_time": row["StrokeTimeResult"] if gear else None,
        "gearbox_output_torque": row["CbRatedTorque"] if gear else None,
        "setting_torque": setting_torque, "setting_torque_pct": setting_pct,          # 양식의 OUTPUT SETTING TORQUE — 필요 설정
        "setting_torque_max": setting_max, "setting_torque_max_pct": setting_max_pct,  # 넘으면 안 되는 설정 상한
        "options": ", ".join(item.final.options) or None if item.final else None,
        "base_price": quote.base_price if quote else None,
        "unit_price": quote.unit_price if quote else None,
        "amount": quote.amount if quote else None,
        "remark": (NOT_SIZED if not item.sized else NO_MATCH if m is None
                   else PRICE_MISSING if quote is None or quote.base_price is None else None),
    })
    return row
