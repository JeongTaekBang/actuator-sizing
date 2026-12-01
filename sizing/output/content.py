"""데이터시트·화면이 같이 쓰는 내용 — 파일 형식을 모른다 (렌더러는 datasheet.py).

SST Batch 표 Output 열(W–BC)의 값을 SST 이름(docs/sst.md)으로 만든다. 값은 안쪽 단위(N·m · kN · mm · kg)다.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from sizing.domain.catalog import fmt
from sizing.domain.configuration import FinalModel
from sizing.domain.matching import Match
from sizing.domain.requirement import Requirement, ValveLine

COUPLING_NAMES = {"thrust": "Thrust Base - Threaded", "non-thrust": "Non-Thrust (Bore and Key)"}
GEAR_COUPLING_NAMES = {"thrust": "Thrust Base - Threaded (기어 출력)", "non-thrust": "Bore and Key (기어 출력)"}


@dataclass
class SheetLine:
    line: ValveLine
    req: Requirement
    match: Match | None
    final: FinalModel | None


def _float(v: Any) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def _shown(v: Any) -> float | None:
    """화면 격자에 보이는 값 — 소수 한 자리 (기어 MA를 곱한 토크가 778.5400000000001처럼 보이지 않게)."""
    f = _float(v)
    return None if f is None else round(f, 1)


def output_values(item: SheetLine) -> dict[str, Any]:
    m, req = item.match, item.req
    if m is None:
        return {"SizingResultExternal": "No match"}
    v = dict(m.values)
    cp = m.coupling
    out: dict[str, Any] = {
        "SizingResultExternal": m.label,
        "ActuatorSpeedRPM": v.get("ActuatorSpeedRPM"),
        "GearboxRatio": v.get("GearboxRatio"),
        "CouplingType": (GEAR_COUPLING_NAMES.get(v.get("CouplingType")) if m.gearbox
                         else COUPLING_NAMES.get(cp.coupling_type, cp.coupling_type) if cp else None),
        "CouplingMaxDimension": (_float(v.get("CouplingMaxDimension")) if m.gearbox else _float(cp.max_dim_mm) if cp else None),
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


def summary_row(item: SheetLine) -> dict[str, Any]:
    """3단계 요약 격자 한 줄."""
    m = item.match
    return {
        "line_id": item.line.line_id, "valve_tag": item.line.valve_tag, "quantity": item.line.quantity,
        "status": str(m.status) if m else "❌ 맞는 조합 없음",
        "matching_result": m.label if m else "", "rank": m.rank if m else "",
        "rated_torque": _shown(m.values.get("CbRatedTorque")) if m else None,
        "pct_seating": round(m.values["RatedTorqueSafetyFactorResult"]) if m and m.values.get("RatedTorqueSafetyFactorResult") else None,
        "stroke_time": round(m.values["StrokeTimeResult"], 1) if m and m.values.get("StrokeTimeResult") else None,
        "final_model": item.final.name if item.final else "",
        "price": item.final.cost.total if item.final else None,
    }


def match_row(m: Match) -> dict[str, Any]:
    """SST 결과 격자 한 줄 (multi-turn 열: docs/sst.md)."""
    v = m.values
    return {
        "rank": m.rank, "warn": "⚠" if m.warnings else "", "status": str(m.status),
        "range": "Noah " + m.speed.size[:2] + (" / " + (m.gearbox.series or "") if m.gearbox else ""),
        "matching_result": m.label, "torque": _shown(v.get("CbRatedTorque")),
        "pct_seating": round(v["RatedTorqueSafetyFactorResult"]) if v.get("RatedTorqueSafetyFactorResult") else None,
        "thrust": v.get("CbRatedThrust") if isinstance(v.get("CbRatedThrust"), (int, float)) else None,
        "resultant_thrust": round(v["ResultantThrustResult"], 1) if v.get("ResultantThrustResult") else None,
        "stroke_time": round(v["StrokeTimeResult"], 1) if v.get("StrokeTimeResult") else None,
        "output_rpm": round(v["CbOutputRPM"], 2) if v.get("CbOutputRPM") else None,
        "actuator_rpm": v.get("ActuatorSpeedRPM"), "gearbox_ratio": v.get("GearboxRatio"),
        "total_weight": v.get("CbWeight"), "rank_price": m.rank_price, "kw": fmt(m.speed.motor_kw),
    }
