"""데이터시트·화면이 같이 쓰는 내용 — 파일 형식을 모른다 (렌더러는 datasheet.py).

SST Batch 표 Output 열(W–BC)의 값을 SST 이름(docs/sst.md)으로 만든다. `output_values`의 값은 안쪽 단위(N·m · kN · mm · kg)이고
(데이터시트 렌더러가 Batch 단위로 바꾼다), 화면 격자 줄(`match_row`)은 Batch 단위다.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sizing.domain.catalog import fmt
from sizing.domain.configuration import FinalModel
from sizing.domain.matching import Match
from sizing.domain.pricing import Quote
from sizing.domain.requirement import Requirement, Units, ValveLine

COUPLING_NAMES = {"thrust": "Thrust Base - Threaded", "non-thrust": "Non-Thrust (Bore and Key)"}
GEAR_COUPLING_NAMES = {"thrust": "Thrust Base - Threaded (gearbox output)", "non-thrust": "Bore and Key (gearbox output)"}


@dataclass
class SheetLine:
    """데이터시트 · 화면 한 줄 — 밸브 줄, 그 줄의 요구, 고른 Matching result, Item(옵션 · 원가), 견적(배수 · 제안가)."""

    line: ValveLine
    req: Requirement
    match: Match | None
    final: FinalModel | None
    quote: Quote | None = None


def _float(v: Any) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def output_values(item: SheetLine) -> dict[str, Any]:
    m, req = item.match, item.req
    if m is None:
        return {"SizingResultExternal": "No match"}
    v = dict(m.values)
    base = m.base
    out: dict[str, Any] = {
        "SizingResultExternal": m.label,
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


def range_name(m: Match) -> str:
    """Range name 칸 — 액추에이터 계열 [/ 기어박스 계열]."""
    return (m.model.range_name or "") + (" / " + (m.gearbox.series or "") if m.gearbox else "")


def match_row(m: Match, units: Units) -> dict[str, Any]:
    """SST 결과 격자 한 줄 (multi-turn 열: docs/sst.md). 토크 · 추력 · 무게는 Batch 단위다."""
    v = m.values

    def shown(kind: str, name: str, digits: int) -> float | None:
        """Batch 단위로 바꿔 반올림한 값 (기어 MA를 곱한 토크가 778.5400000000001처럼 보이지 않게). 숫자가 아니면 빈 칸."""
        f = _float(v.get(name))
        return None if f is None else units.rounded(kind, f, digits)

    return {
        "rank": m.rank, "warn": "⚠" if m.warnings else "", "status": m.status.text,
        "range": range_name(m), "matching_result": m.label, "torque": shown("torque", "CbRatedTorque", 1),
        "pct_seating": round(v["RatedTorqueSafetyFactorResult"]) if v.get("RatedTorqueSafetyFactorResult") else None,
        "thrust": shown("force", "CbRatedThrust", 3),
        "resultant_thrust": shown("force", "ResultantThrustResult", 1) if v.get("ResultantThrustResult") else None,
        "stroke_time": round(v["StrokeTimeResult"], 1) if v.get("StrokeTimeResult") else None,
        "output_rpm": round(v["CbOutputRPM"], 2) if v.get("CbOutputRPM") else None,
        "actuator_rpm": v.get("ActuatorSpeedRPM"), "gearbox_ratio": v.get("GearboxRatio"),
        "total_weight": shown("mass", "CbWeight", 3), "rank_price": m.rank_price, "kw": fmt(m.speed.motor_kw),
    }
