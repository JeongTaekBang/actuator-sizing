"""인수 시험 세 묶음의 입력 — 원본 실주문을 NOAH 조건 그대로 Requirement로 옮긴다 (양식-2 · SJV · SABIYA).

인수 시험(tests/test_form2.py · test_sjv.py · test_sabiya.py)과 엔진 스냅숏(tools/engine_snapshot.py)이 같은 입력을 쓴다.
실주문은 시험 자료다 — 사이징 입력 · 원본 값 · 규칙 근거로 쓰지 않는다(CLAUDE.md).
"""

from __future__ import annotations

import csv
import re
from pathlib import Path

from sizing.domain.requirement import Requirement, Settings, ValveLine
from sizing.domain.units import KGF_N

FIXTURES = Path(__file__).parent / "fixtures"
SJV_ORIGINAL_MIN_PCT = (120 - 10) / 120 * 100   # "10~120"
SJV_CHANGED_MIN_PCT = (120 - 40) / 120 * 100    # "40~120"


def rows(name: str) -> list[dict]:
    """tests/fixtures/<name>.csv (form2_ma · sjv_worm · sabiya_ma)."""
    with open(FIXTURES / f"{name}.csv", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _turns(r: dict) -> float:
    return float(r["lift_mm"]) / (float(r["pitch_mm"]) * float(r["start"]))


# ── 양식-2 (MA 직결 72대) ──
def form2_settings(base: Settings) -> Settings:
    """380 V 3상 60 Hz. 요구 시간 "< N": 0 … N × 0.9 → Time −% = 100, Time +% = −10."""
    return base.with_(voltage_v=380.0, frequency_hz="60", stroke_time_tolerance_min_pct=100.0, stroke_time_tolerance_max_pct=-10.0)


def form2_line(r: dict) -> ValveLine:
    """토크 × 1.5 ÷ 0.9(10% 마진) → SF 66.67%, 추력 × 1.5 → 50%, rising stem, turns = lift ÷ (pitch × start)."""
    from tools.extract_form2_fixture import parse_time
    _, hi = parse_time(r["required_time"])
    return ValveLine(line_id=r["ser_no"], seating_torque_nm=float(r["torque_kgm"]) * KGF_N,
                     seating_thrust_kn=float(r["thrust_kgf"]) * KGF_N / 1000, coupling_type="thrust",
                     coupling_dimension_mm=float(r["stem_dia_mm"]), number_of_turns=_turns(r), stroke_time_s=hi,
                     sf_torque_pct=(1.5 / 0.9 - 1) * 100, sf_thrust_pct=50.0)


def form2_noah(r: dict) -> str:
    return f"{r['noah_model']} {float(r['noah_kw']):g}kW {float(r['noah_rpm']):g}rpm"


# ── SJV (MA + 삼보 웜기어 15대) ──
def sjv_settings(base: Settings, min_pct: float = SJV_ORIGINAL_MIN_PCT, duty: str = "Isolating") -> Settings:
    """440 V 3상 60 Hz, Part-turn, 기어 계열 SBWG, "Torque X1"(SF 0), 요구 시간 120 s, Time +% = 0."""
    return base.with_(turn_type="Part", duty=duty, voltage_v=440.0, phase="3", frequency_hz="60", gearbox_ranges=("SBWG",),
                      stroke_time_tolerance_min_pct=min_pct, stroke_time_tolerance_max_pct=0.0, safety={})


def sjv_line(r: dict) -> ValveLine:
    return ValveLine(line_id=r["tag"], valve_tag=r["tag"], seating_torque_nm=float(r["torque_nm"]), stroke_time_s=120.0,
                     sf_torque_pct=0.0)


def sjv_noah(r: dict) -> str:
    return f"{r['noah_model']} {float(r['noah_kw']):g}kW {float(r['noah_rpm']):g}rpm / {r['noah_gearbox']}"


# ── SABIYA (직결 41 · 베벨 5, 46줄) ──
def sabiya_requirement(base: Settings, r: dict, line_gearbox: bool = True) -> Requirement:
    """415 V 3상 50 Hz, SF 토크 · 추력 50%, 작동시간 "하한 ~ 상한" → 요구 = 상한, Time −% = (상한 − 하한) ÷ 상한.
    NOAH가 베벨을 쓴 줄은 Requires gearbox = Yes(줄 값), 나머지는 Any."""
    lo, hi = (float(x) for x in re.findall(r"[\d.]+", r["required_time"]))
    settings = base.with_(voltage_v=415.0, phase="3", frequency_hz="50", stroke_time_tolerance_min_pct=(hi - lo) / hi * 100,
                          stroke_time_tolerance_max_pct=0.0, requires_gearbox="Any")
    line = ValveLine(line_id=r["ser_no"], valve_tag=r["tag"], seating_torque_nm=float(r["torque_kgm"]) * KGF_N,
                     seating_thrust_kn=float(r["thrust_kgf"]) * KGF_N / 1000, coupling_type="thrust",
                     coupling_dimension_mm=float(r["stem_dia_mm"]), number_of_turns=_turns(r), stroke_time_s=hi,
                     sf_torque_pct=50.0, sf_thrust_pct=50.0,
                     requires_gearbox="Yes" if line_gearbox and r["noah_gearbox"] else None)
    return Requirement(line, settings)


def sabiya_noah(r: dict) -> str:
    return f"{r['noah_model']} {float(r['noah_kw']):g}kW {float(r['noah_rpm']):g}rpm" + (f" / {r['noah_gearbox']}" if r["noah_gearbox"] else "")


def cases(base: Settings) -> dict[str, list[tuple[dict, Requirement]]]:
    """세 묶음의 (원본 행, 요구) — 엔진 스냅숏이 쓴다."""
    f2 = form2_settings(base)
    sjv = sjv_settings(base)
    return {
        "form2": [(r, Requirement(form2_line(r), f2)) for r in rows("form2_ma")],
        "sjv": [(r, Requirement(sjv_line(r), sjv)) for r in rows("sjv_worm")],
        "sabiya": [(r, sabiya_requirement(base, r)) for r in rows("sabiya_ma")],
    }
