"""인수 시험 — 삼신 SABIYA2 MOV(NOAH 수주 L252016, 2025-11-05) 46줄을 NOAH 조건으로 다시 골라 NOAH 선정과 비교한다.

자료: tests/fixtures/sabiya_ma.csv (tools/extract_sabiya_fixture.py가 NOAH ACTUATOR SELECTION DATA SHEET에서 뽑았다).
베벨 5줄(SB-V2HM 4 · SB-V3M 1)과 직결 41줄이다. NOAH 조건을 설정으로 옮긴 것:
- AC 415 V 3상 50 Hz, rising stem(thrust), 스템 지름 = 커플링 치수, turns = lift ÷ (pitch × start)
- 토크·추력 × 1.5 (NOAH 표 'X1.5' 열) → SF 50%. "토크 추가 마진 적용 안함" → 10% 마진은 넣지 않는다.
- 작동시간 "10 ~ 120" · "15 ~ 25" → 요구 시간 = 상한, Time −% = (상한 − 하한) ÷ 상한, Time +% = 0
- Requires gearbox: NOAH가 베벨을 쓴 5줄은 줄 값 Yes(밸브·고객 사양으로 본다), 나머지는 Any(직결이 되면 직결 먼저).

같은 가격(동순위) 안의 속도는 엔진이 요구 시간(상한)에 가장 가까운 것을 앞에 둔다. NOAH는 줄마다 더 빠른 속도를 골랐다
(표의 '인치당 5초' 열 = ISG p.84 "12 inch per minute"를 목표로 두어도 맞지 않는다). 그래서 품명이 같은 줄과,
NOAH 선정이 엔진의 1순위 가격 묶음 안에 있는 줄을 따로 센다.

이 숫자와 다른 줄 목록은 엔진 규칙이나 원본 값이 바뀌면 같이 바뀐다. 바뀌면 이유를 확인하고 이 시험과 docs/DESIGN.md를 같이 고친다.
"""

import csv
import re
from pathlib import Path

import pytest

from sizing.domain.matching import Matcher
from sizing.domain.requirement import Requirement, ValveLine
from sizing.domain.units import KGF_N
from sizing.service import SizingSession

FIXTURE = Path(__file__).parent / "fixtures" / "sabiya_ma.csv"

# NOAH와 다른 줄: (NOAH 선정, 엔진 1순위) — 같은 가격 안에서 속도만 다른 13줄은 빼고 적는다 (확인필요 — NOAH 기술에 물을 것)
EXPECTED_DIFF = {
    # 베벨 줄: 엔진이 더 싼 조합을 고른다. NOAH 조합도 통과한다(순위 8 · 12 · =2)
    **{n: ("MA03 2.2kW 60rpm / SB-V2HM", "MA02 2.2kW 82.5rpm / SB-V35M") for n in ("1", "3")},
    "7": ("MA03 2.2kW 60rpm / SB-V2HM", "MA02 2.2kW 82.5rpm / SB-V3M"),
    "18": ("MA02 2.2kW 60rpm / SB-V3M", "MA02 1.5kW 60rpm / SB-V3M"),
    # NOAH 선정이 규칙에 걸린다: 5번은 베이스 추력 160 < 213.6 kN, 인칭 4줄은 13.8 s < 15 s (직결로는 15 s가 안 돼 베벨로 늦춘다)
    "5": ("MA03 3.7kW 16rpm", "MA04(F25) 5.5kW 16rpm"),
    **{n: ("MA01 0.75kW 16rpm", "MA01 0.2kW 35.5rpm / SB-V1M") for n in ("11", "12", "13", "21")},
    # 엔진은 느린 속도에서 작은 모터(0.4 kW)로 맞춘다. NOAH는 빠른 속도를 위해 0.75 kW를 골랐다
    **{n: ("MA01 0.75kW 35.5rpm", "MA01 0.4kW 16rpm") for n in ("35", "37", "39")},
    "40": ("MA01 0.75kW 20.5rpm", "MA01 0.4kW 16rpm"),
}
NOAH_FAILS = {"5": "Low thrust", "11": "Stroke time", "12": "Stroke time", "13": "Stroke time", "21": "Stroke time"}


def _rows() -> list[dict]:
    with open(FIXTURE, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _noah(r: dict) -> str:
    return f"{r['noah_model']} {float(r['noah_kw']):g}kW {float(r['noah_rpm']):g}rpm" + (f" / {r['noah_gearbox']}" if r["noah_gearbox"] else "")


def _req(s: SizingSession, r: dict, line_gearbox: bool = True) -> Requirement:
    lo, hi = (float(x) for x in re.findall(r"[\d.]+", r["required_time"]))
    settings = s.settings.with_(voltage_v=415.0, phase="3", frequency_hz="50", stroke_time_tolerance_min_pct=(hi - lo) / hi * 100,
                                stroke_time_tolerance_max_pct=0.0, requires_gearbox="Any")
    line = ValveLine(line_id=r["ser_no"], valve_tag=r["tag"], seating_torque_nm=float(r["torque_kgm"]) * KGF_N,
                     seating_thrust_kn=float(r["thrust_kgf"]) * KGF_N / 1000, coupling_type="thrust",
                     coupling_dimension_mm=float(r["stem_dia_mm"]),
                     number_of_turns=float(r["lift_mm"]) / (float(r["pitch_mm"]) * float(r["start"])),
                     stroke_time_s=hi, sf_torque_pct=50.0, sf_thrust_pct=50.0,
                     requires_gearbox="Yes" if line_gearbox and r["noah_gearbox"] else None)
    return Requirement(line, settings)


@pytest.fixture(scope="module")
def session() -> SizingSession:
    return SizingSession()


@pytest.fixture(scope="module")
def results(session: SizingSession) -> dict[str, dict]:
    matcher = Matcher(session.catalog, session._price_of)
    out = {}
    for r in _rows():
        res = matcher.match(_req(session, r))
        noah = _noah(r)
        mine = next((m for m in res.matches if m.label == noah), None)
        best = res.best
        out[r["ser_no"]] = {
            "noah": noah, "ours": best.label if best else "없음",
            "same_tier": mine is not None and best is not None and mine.rank_price == best.rank_price
                         and (mine.gearbox is None) == (best.gearbox is None),
            "noah_fail": {c.name for m in res.rejected if m.label == noah for c in m.checks if not c.status.selectable},
        }
    return out


def test_fixture_has_46_lines_and_5_bevel() -> None:
    rows = _rows()
    assert len(rows) == 46
    assert sorted((r["ser_no"], r["noah_gearbox"]) for r in rows if r["noah_gearbox"]) == [
        ("1", "SB-V2HM"), ("18", "SB-V3M"), ("19", "SB-V2HM"), ("3", "SB-V2HM"), ("7", "SB-V2HM")]


def test_bevel_final_time_matches_noah_sheet() -> None:
    """작동시간 = turns × 비 ÷ rpm × 60 이 NOAH 표 'Final Operating Time'과 같다 (ISG p.81)."""
    for r in _rows():
        if r["noah_gearbox"]:
            turns = float(r["lift_mm"]) / (float(r["pitch_mm"]) * float(r["start"]))
            assert turns * float(r["noah_ratio"]) / float(r["noah_rpm"]) * 60 == pytest.approx(float(r["noah_final_time_s"]))


def test_20_same_and_33_in_first_price_tier(results) -> None:
    assert sum(v["noah"] == v["ours"] for v in results.values()) == 20
    assert sum(v["same_tier"] for v in results.values()) == 33        # NOAH 선정이 엔진 1순위와 같은 가격 (속도만 다르다)


def test_differences_are_the_known_ones(results) -> None:
    diff = {k: (v["noah"], v["ours"]) for k, v in results.items() if v["noah"] != v["ours"] and not v["same_tier"]}
    assert diff == EXPECTED_DIFF


def test_noah_picks_fail_only_known_rules(results) -> None:
    fails = {k: v["noah_fail"] for k, v in results.items() if v["noah_fail"]}
    assert fails == {k: {name} for k, name in NOAH_FAILS.items()}


def test_noah_bevel_line_matches_exactly(results) -> None:
    """12" 2500# P-GATE (2,016 N·m · 366 kN × 1.5, 28 turns): MA03 3.7 kW 60 rpm + SB-V2HM, 112 s — NOAH와 같다."""
    assert results["19"]["ours"] == results["19"]["noah"] == "MA03 3.7kW 60rpm / SB-V2HM"


def test_without_line_yes_bevel_lines_go_direct(session: SizingSession) -> None:
    """줄 값을 비우면(Any) 직결이 되는 한 직결이 먼저다 — NOAH 베벨 5줄은 MA04 직결이 1순위가 된다 (ISG p.84)."""
    matcher = Matcher(session.catalog, session._price_of)
    picks = {r["ser_no"]: matcher.match(_req(session, r, line_gearbox=False)).best for r in _rows() if r["noah_gearbox"]}
    assert {k: (m.gearbox is None, m.speed.size) for k, m in picks.items()} == {k: (True, "MA04") for k in picks}
