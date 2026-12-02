"""배치 화면의 내용 — Batch 격자 열 · 줄, Matched(대안) 줄, 성능 패널, 판정 · 계산 근거 (화면은 보이기만 한다).

열 이름 · 묶음 머리 · 열 보기 여섯은 SST 배치 화면(docs/sst.md "화면 구조", HAR 2026-12-01)을 따른다. 보기마다 어느 열을
보이는지는 HAR에 없어 우리가 정했다. 라벨은 영어(SST/RQM)이고 판정 사유 · 계산 근거 문장만 한국어다(사용자 결정 2026-12-02).
값은 안쪽 단위(N·m · kN · mm · kg)로 보인다 — 데이터시트만 Batch settings 단위로 쓴다.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sizing.domain.configuration import FinalModel
from sizing.domain.evaluation import Evaluation, LineResult
from sizing.domain.pricing import Quote
from sizing.domain.requirement import Settings, ValveLine
from sizing.domain.status import Status
from sizing.domain.values import NA
from sizing.output.content import SheetLine, match_row, output_values

NOT_SIZED = "Not sized"
NO_MATCH = "No match"
UNKNOWN = "—"  # 빈 칸 = 미확인

# SST 열 보기 여섯 (HAR 2026-12-01)
VIEWS = ("Valve details", "Actuator details", "Actuator options details", "Safety factor details", "Sizing data details",
         "Result details")
V, A, O, S, D, R = VIEWS


def status_text(status: Status) -> str:
    return status.text


@dataclass(frozen=True)
class GridColumn:
    """Batch 격자 열 하나. kind: line · valve(밸브 값 — Batch 표 A–V) · input(줄 입력 — Batch settings를 물려받는다) ·
    result(결과 — SST처럼 회색). editor: None(읽기만) · text · number · choice · list(쉼표로 여럿) · flag.
    views: 이 열을 보이는 열 보기 — 비면 모든 보기."""

    field: str
    header: str
    group: str | None = None
    kind: str = "result"
    editor: str | None = None
    views: tuple[str, ...] = ()

    def shown_in(self, view: str) -> bool:
        return not self.views or view in self.views


def _col(field: str, header: str, group: str | None = None, kind: str = "result", editor: str | None = None,
         views: tuple[str, ...] = ()) -> GridColumn:
    return GridColumn(field, header, group, kind, editor, views)


GRID_COLUMNS: tuple[GridColumn, ...] = (
    _col("line_id", "Line ID", kind="line"),
    _col("status", "Status", kind="line"),
    _col("warnings", "Warnings", kind="line"),
    _col("alternatives", "Alternatives", kind="line"),
    _col("valve_tag", "Valve tag", kind="valve", editor="text"),
    _col("quantity", "Quantity", kind="valve", editor="number", views=(V, R)),
    _col("valve_type", "Type", "Valve", "valve", "text", (V,)),
    _col("valve_size", "Size", "Valve", "valve", "text", (V,)),
    _col("valve_class", "Class", "Valve", "valve", "text", (V,)),
    _col("turn_type", "Turn type", None, "input", "choice", (V, A)),
    _col("duty", "Duty", None, "input", "choice", (V, A)),
    _col("voltage_v", "Voltage (V)", "Power supply", "input", "number", (A,)),
    _col("phase", "Phase", "Power supply", "input", "choice", (A,)),
    _col("frequency_hz", "Frequency (Hz)", "Power supply", "input", "choice", (A,)),
    _col("actuator_ranges", "Ranges", "Available actuators", "input", "list", (A,)),
    _col("requires_gearbox", "Requires gearbox", "Available gearboxes", "input", "choice", (A,)),
    _col("gearbox_ranges", "Ranges", "Available gearboxes", "input", "list", (A,)),
    _col("seating_torque_nm", "Torque (N·m)", "Seating", "valve", "number", (V,)),
    _col("seating_thrust_kn", "Thrust (kN)", "Seating", "valve", "number", (V,)),
    _col("modulating_torque_nm", "Torque (N·m)", "Modulating", "valve", "number", (V,)),
    _col("modulating_thrust_kn", "Thrust (kN)", "Modulating", "valve", "number", (V,)),
    _col("coupling_type", "Type", "Coupling", "valve", "text", (V,)),
    _col("coupling_dimension_mm", "Dimension (mm)", "Coupling", "valve", "number", (V,)),
    _col("output_flange", "Flange", None, "input", "choice", (A,)),
    _col("number_of_turns", "Turns", None, "valve", "number", (V,)),
    _col("stroke_length_mm", "Length (mm)", "Stroke", "valve", "number", (V,)),
    _col("stroke_time_s", "Time (s)", "Stroke", "valve", "number", (V, S)),
    _col("stroke_time_tolerance_min_pct", "Tol. − %", "Stroke", "input", "number", (S,)),
    _col("stroke_time_tolerance_max_pct", "Tol. + %", "Stroke", "input", "number", (S,)),
    _col("min_starts_per_hour", "Starts / hour", None, "input", "number", (A,)),
    _col("option_cards", "Control type", None, "input", "list", (O,)),
    _col("allow_adaption", "Adaption allowed", None, "input", "flag", (O,)),
    _col("enclosure_type", "Enclosure type", None, "input", "choice", (A, O)),
    _col("mast_torque_nm", "Torque (N·m)", "MAST", "valve", "number", (V,)),
    _col("mast_thrust_kn", "Thrust (kN)", "MAST", "valve", "number", (V,)),
    _col("sf_torque_pct", "Torque %", "Safety factors", "valve", "number", (S,)),
    _col("sf_modulating_torque_pct", "Mod. torque %", "Safety factors", "valve", "number", (S,)),
    _col("sf_thrust_pct", "Thrust %", "Safety factors", "valve", "number", (S,)),
    _col("sf_modulating_thrust_pct", "Mod. thrust %", "Safety factors", "valve", "number", (S,)),
    # 결과
    _col("range_name", "Range name"),
    _col("matching_result", "Matching result"),
    _col("alt", "Alt."),
    _col("size_name", "Actuator size name", views=(A, D, R)),
    _col("stroke_time", "Stroke time (s)"),
    _col("output_rpm", "Output RPM", views=(A, D, R)),
    _col("gearbox_ratio", "Ratio", "Gearbox", views=(D, R)),
    _col("gearbox_torque", "Torque (N·m)", "Gearbox", views=(D, R)),
    _col("gearbox_thrust", "Thrust (kN)", "Gearbox", views=(D, R)),
    _col("rated_torque", "Torque (N·m)", "Rated", views=(V, D, R)),
    _col("rated_thrust", "Thrust (kN)", "Rated", views=(V, D, R)),
    _col("rated_mod_torque", "Mod. torque (N·m)", "Rated", views=(D, R)),
    _col("pct_seating", "% Seating torque", "Calculated safety factors", views=(S, D, R)),
    _col("pct_modulating", "% Modulating torque", "Calculated safety factors", views=(S, R)),
    _col("pct_thrust", "% Seating thrust", "Calculated safety factors", views=(S, R)),
    _col("max_starts", "Max starts per hour", views=(A, D, R)),
    _col("flange_name", "Flange name", views=(D, R)),
    _col("resultant_thrust", "Resultant thrust (kN)", views=(V, D, R)),
    _col("actuator_weight", "Actuator (kg)", "Weight", views=(D, R)),
    _col("gearbox_weight", "Gearbox (kg)", "Weight", views=(D, R)),
    _col("total_weight", "Total (kg)", "Weight", views=(D, R)),
    _col("coupling", "Coupling", "Couplings", views=(O, R)),
    _col("coupling_max", "Max dim (mm)", "Couplings", views=(O, R)),
    _col("power_supply", "Power supply", "Power supplies", views=(O, R)),
    _col("handwheel", "Type", "Actuator handwheels", views=(O, R)),
    _col("handwheel_ratio", "Ratio", "Actuator handwheels", views=(O, R)),
    _col("item_name", "Item name", views=(O, R)),
    _col("price", "Price (KRW)", views=(R,)),
)

MATCHED_COLUMNS = (("rank", "Rank"), ("warn", "⚠"), ("status", "Status"), ("range", "Range name"),
                   ("matching_result", "Matching result"), ("torque", "Torque (N·m)"), ("pct_seating", "% of Seating"),
                   ("max_starts", "Max starts/h"), ("thrust", "Thrust (kN)"), ("resultant_thrust", "Resultant thrust (kN)"),
                   ("stroke_time", "Stroke time (s)"), ("output_rpm", "Output RPM"), ("actuator_rpm", "Actuator RPM"),
                   ("gearbox_ratio", "Gearbox ratio"), ("total_weight", "Total weight (kg)"), ("rank_price", "Rank price (KRW)"))


def _round(v: Any, digits: int = 1) -> Any:
    """격자 칸 값 — 숫자는 반올림, N/A(해당 없음)는 글자로 (격자는 JSON만 받는다)."""
    if v is NA:
        return str(NA)
    return round(v, digits) if isinstance(v, (int, float)) and not isinstance(v, bool) else v


def _join(items: tuple[str, ...] | list[str]) -> str:
    return ", ".join(items)


def batch_row(line: ValveLine, settings: Settings, inputs: dict[str, Any], res: LineResult | None, item: SheetLine | None,
              quote: Quote | None, status: str, alternative: bool, default_ranges: tuple[str, ...]) -> dict[str, Any]:
    """Batch 격자 한 줄 — 밸브 값 + 그 줄의 설정(물려받은 값 또는 덮어쓴 값) + 결과. `_overridden` = 덮어쓴 칸(굵게)."""
    row: dict[str, Any] = {k: _round(v, 3) for k, v in line.__dict__.items()}
    s = settings
    row.update({
        "status": status, "_overridden": sorted(inputs),
        "turn_type": s.turn_type, "duty": s.duty, "voltage_v": s.voltage_v, "phase": s.phase, "frequency_hz": s.frequency_hz,
        "actuator_ranges": _join(s.actuator_ranges or default_ranges), "requires_gearbox": s.requires_gearbox,
        "gearbox_ranges": _join(s.gearbox_ranges) or "All", "output_flange": s.output_flange or "",
        "stroke_time_tolerance_min_pct": _round(s.stroke_time_tolerance_min_pct, 2),
        "stroke_time_tolerance_max_pct": _round(s.stroke_time_tolerance_max_pct, 2),
        "min_starts_per_hour": s.min_starts_per_hour, "option_cards": _join(s.option_cards),
        "allow_adaption": s.allow_adaption, "enclosure_type": s.enclosure_type,
    })
    if res is not None:
        m = item.match if item else None
        issues = len(res.input_issues) + (len(m.warnings) if m else 0)
        row.update({"warnings": f"⚠ {issues}" if issues else "", "alternatives": len(res.matches)})
    if item is None or item.match is None:
        return row
    m, out, v = item.match, output_values(item), item.match.values
    hw = _handwheel(m, item.final)
    row.update({
        "range_name": match_row(m)["range"], "matching_result": m.label, "alt": "✓" if alternative else "",
        "size_name": m.speed.size, "stroke_time": _round(v.get("StrokeTimeResult")), "output_rpm": _round(v.get("CbOutputRPM"), 2),
        "gearbox_ratio": v.get("GearboxRatio"), "gearbox_torque": _round(v.get("GearboxRatedTorque")),
        "gearbox_thrust": _round(v.get("GearboxRatedThrust")), "rated_torque": _round(out.get("CbRatedTorque")),
        "rated_thrust": _round(out.get("CbRatedThrust")), "rated_mod_torque": _round(out.get("CbRatedModulatingTorque")),
        "pct_seating": _round(v.get("RatedTorqueSafetyFactorResult"), 0),
        "pct_modulating": _round(v.get("ModulatingTorqueSafetyFactorResult"), 0),
        "pct_thrust": _round(v.get("RatedThrustSafetyFactorResult"), 0), "max_starts": _round(m.model.max_starts_per_hour),
        "flange_name": v.get("Flange"), "resultant_thrust": _round(v.get("ResultantThrustResult")),
        "actuator_weight": v.get("ActuatorWeight"), "gearbox_weight": v.get("GearboxWeight"), "total_weight": v.get("CbWeight"),
        "coupling": out.get("CouplingType"), "coupling_max": out.get("CouplingMaxDimension"),
        "power_supply": v.get("PowerSupplyName"), "handwheel": hw.hw_type.title() if hw else None,
        "handwheel_ratio": hw.ratio if hw else None, "item_name": item.final.name if item.final else None,
        "price": quote.unit_price if quote else None,
    })
    return row


def _handwheel(m: Evaluation, final: FinalModel | None):
    """고른 핸들 — 고르지 않았으면 그 크기의 표준 핸들."""
    wanted = final.handwheel if final else None
    for h in m.model.handwheels:
        if (wanted and h.hw_type == wanted) or (not wanted and h.standard):
            return h
    return None


def _shown(v: Any, unit: str = "", digits: int = 1) -> str:
    if v is None or v == "":
        return UNKNOWN
    if isinstance(v, float):
        v = f"{v:,.{digits}f}".rstrip("0").rstrip(".") if digits else f"{v:,.0f}"
    return f"{v} {unit}".strip()


def performance(item: SheetLine) -> list[dict[str, Any]]:
    """SST 성능 패널 넷 — Output performance · Coupling · Actuator performance · Gearbox performance. 빈 값은 — (미확인)."""
    m, req, final = item.match, item.req, item.final
    if m is None:
        return []
    v, out, s = m.values, output_values(item), req.settings
    hw = _handwheel(m, final)
    base = m.base
    panels = [
        {"title": "Output performance", "rows": [
            ("Matching result", m.label), ("Stroke time", _shown(v.get("StrokeTimeResult"), "s")),
            ("Rated torque", _shown(out.get("CbRatedTorque"), "N·m")), ("Rated thrust", _shown(out.get("CbRatedThrust"), "kN")),
            ("Resultant thrust", _shown(v.get("ResultantThrustResult"), "kN")),
            ("% of Seating (torque)", _shown(v.get("RatedTorqueSafetyFactorResult"), "%", 0)),
            ("% of Modulating (torque)", _shown(v.get("ModulatingTorqueSafetyFactorResult"), "%", 0)),
            ("% of Seating (thrust)", _shown(v.get("RatedThrustSafetyFactorResult"), "%", 0)),
            ("Flange", _shown(v.get("Flange"))), ("Weight", _shown(v.get("CbWeight"), "kg"))]},
        {"title": "Coupling", "rows": [
            ("Coupling", _shown(out.get("CouplingType"))),
            ("Type", _shown(v.get("CouplingType") if m.gearbox else base.kind)),
            ("Max dim", _shown(out.get("CouplingMaxDimension"), "mm")),
            ("Min dim", _shown(None if m.gearbox else base.dim_min, "mm"))]},
        {"title": "Actuator performance", "rows": [
            ("Voltage", _shown(s.voltage_v, "V", 0)), ("Phase", _shown(s.phase)), ("Frequency", _shown(s.frequency_hz, "Hz")),
            ("Motor", _shown(m.speed.motor_kw, "kW", 2)), ("Actuator RPM", _shown(v.get("ActuatorSpeedRPM"))),
            ("Handwheel type", _shown(hw.hw_type.title() if hw else None)), ("Handwheel ratio", _shown(hw.ratio if hw else None)),
            ("Max starts per hour", _shown(m.model.max_starts_per_hour)), ("Enclosure", _shown(s.enclosure_type)),
            ("Actuator weight", _shown(v.get("ActuatorWeight"), "kg"))]},
    ]
    if m.gearbox:
        panels.append({"title": "Gearbox performance", "rows": [
            ("Gearbox", _shown(v.get("GearboxName"))), ("Ratio", _shown(v.get("GearboxRatio"))),
            ("Mechanical advantage", _shown(v.get("GearboxMechanicalAdvantage"))),
            ("Rated torque", _shown(v.get("GearboxRatedTorque"), "N·m")),
            ("Rated thrust", _shown(v.get("GearboxRatedThrust"), "kN")), ("Weight", _shown(v.get("GearboxWeight"), "kg"))]})
    else:
        panels.append({"title": "Gearbox performance", "rows": [("Gearbox", "None — direct drive")]})
    return [{"title": p["title"], "rows": [{"label": k, "value": val} for k, val in p["rows"]]} for p in panels]


def match_rows(res: LineResult | None) -> list[dict[str, Any]]:
    """Matched — 그 줄의 대안(통과 조합), 순위 가격 순 · 동순위 "=n"."""
    if not res:
        return []
    return [{**match_row(m), "status": status_text(m.status), "max_starts": _round(m.model.max_starts_per_hour)} for m in res.matches]


def rejected_rows(res: LineResult | None, limit: int = 10) -> list[dict[str, Any]]:
    if not res:
        return []
    rows = []
    for m in res.rejected[:limit]:
        reasons = [c.message for c in m.checks if not c.status.selectable]
        rows.append({"matching_result": m.label, "status": status_text(m.status), "reasons": "; ".join(reasons)})
    return rows


def detail(m: Evaluation | None, res: LineResult | None) -> dict[str, Any]:
    """고른 Matching result의 Warnings(RQM 이름 + 한국어 사유) · 계산 근거."""
    if not m:
        return {"input_issues": res.input_issues if res else []}
    return {
        "matching_result": m.label, "status": status_text(m.status),
        "checks": [{"name": c.name, "status": status_text(c.status), "message": c.message, "source": c.source or ""}
                   for c in m.checks],
        "trace": [{"label": t.label, "expr": t.expr, "result": t.result, "source": t.source or ""} for t in m.trace],
        "values": m.values, "input_issues": res.input_issues if res else [],
    }

