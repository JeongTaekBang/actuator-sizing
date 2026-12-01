"""인수 시험 — NOAH 견적서 양식-2(NOAH 25-2633)의 MA 직결 72대를 NOAH 조건으로 다시 골라 NOAH 선정과 비교한다.

자료: tests/fixtures/form2_ma.csv (tools/extract_form2_fixture.py가 원본에서 뽑았다. 가격·고객 정보는 없다).
NOAH 조건을 1단계 설정으로 옮긴 것:
- 토크: × 1.5 ÷ 0.9 (양식 머리 "10% 마진 토크") → Required % = 66.67
- 추력: × 1.5 → 추력 SF 50%
- 요구 시간 "< N": 0 … N × 0.9 → Time −% = 100, Time +% = −10 (NOAH는 상한의 90% 안에서 골랐다)
- 380 V 3상 60 Hz, rising stem(Thrust 베이스), 스템 지름 = 커플링 치수, turns = lift ÷ (pitch × start)

이 숫자와 다른 줄 목록은 엔진 규칙이 바뀌면 같이 바뀐다. 바뀌면 이유를 확인하고 이 시험과 docs/DESIGN.md를 같이 고친다.
"""

import csv
from pathlib import Path

import pytest

from sizing.domain.matching import Matcher
from sizing.domain.requirement import Requirement, ValveLine
from sizing.domain.units import KGF_N
from sizing.service import SizingSession
from tools.extract_form2_fixture import parse_time

FIXTURE = Path(__file__).parent / "fixtures" / "form2_ma.csv"

# NOAH와 다른 줄과 이유 (확인필요 — NOAH 기술에 물을 것)
EXPECTED_DIFF = {
    **{n: ("MA03 5.5kW 100rpm", "MA03 3.7kW 100rpm") for n in ("41", "42", "43")},   # 3.7 kW도 토크를 맞춘다 — NOAH 여유 규칙?
    **{n: ("MA05 22kW 72.5rpm", "MA06 22kW 72.5rpm") for n in ("44", "45", "46", "47", "48", "49")},  # MA05 베이스 추력 670 < 677 kN
}


def _rows() -> list[dict]:
    with open(FIXTURE, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


@pytest.fixture(scope="module")
def picks() -> dict[str, tuple[str, str]]:
    s = SizingSession()
    settings = s.settings.with_(voltage_v=380.0, frequency_hz="60", stroke_time_tolerance_min_pct=100.0,
                                stroke_time_tolerance_max_pct=-10.0)
    matcher = Matcher(s.catalog, s._price_of)
    out = {}
    for r in _rows():
        _, hi = parse_time(r["required_time"])
        line = ValveLine(line_id=r["ser_no"], seating_torque_nm=float(r["torque_kgm"]) * KGF_N,
                         seating_thrust_kn=float(r["thrust_kgf"]) * KGF_N / 1000, coupling_type="thrust",
                         coupling_dimension_mm=float(r["stem_dia_mm"]),
                         number_of_turns=float(r["lift_mm"]) / (float(r["pitch_mm"]) * float(r["start"])),
                         stroke_time_s=hi, sf_torque_pct=(1.5 / 0.9 - 1) * 100, sf_thrust_pct=50.0)
        best = matcher.match(Requirement(line, settings)).best
        noah = f"{r['noah_model']} {float(r['noah_kw']):g}kW {float(r['noah_rpm']):g}rpm"
        out[r["ser_no"]] = (noah, best.label if best else "없음")
    return out


def test_fixture_has_72_tags() -> None:
    assert len(_rows()) == 72


def test_63_of_72_match_noah(picks) -> None:
    same = [k for k, (noah, ours) in picks.items() if noah == ours]
    assert len(same) == 63


def test_differences_are_the_known_ones(picks) -> None:
    diff = {k: v for k, v in picks.items() if v[0] != v[1]}
    assert diff == EXPECTED_DIFF
