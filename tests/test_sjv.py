"""인수 시험 — 에스제이브이 수원 EPC 버터플라이 15대(MA + 삼보 웜기어)를 NOAH 조건으로 다시 골라 NOAH 선정과 비교한다.

자료: tests/fixtures/sjv_worm.csv (tools/extract_sjv_fixture.py가 원본 `발주 정리_1125`에서 뽑았다. 가격은 없다).
NOAH 조건을 1단계 설정으로 옮긴 것:
- 440 V 3상 60 Hz, Part-turn, 기어 계열 SBWG, "Torque X1" → Required % = 0
- 요구 시간 "10~120"(기존) → 120 s, Time −% = 91.67, Time +% = 0. "40~120"(변경)은 Time −% = 66.67
- NOAH는 MODULATING·INCHING 줄도 ON-OFF 줄과 같은 조합을 골랐다 → 비교는 Isolating으로 하고,
  Modulating으로 돌린 결과(MA 카탈로그 p.4 50% 규칙)는 따로 본다.

엔진이 NOAH와 다른 이유 (확인필요 — NOAH 기술에 물을 것, docs/DESIGN.md "3단계"):
1. 가격 우선(SST). NOAH는 원본 'OUTPUT SETTING TORQUE (%)' 45–75 %로 큰 모터를 골랐다. 엔진은 요구를 맞추는 가장 싼 조합을 고른다.
2. MA01 베이스 최대 토크 138 N·m(MA-KR-2025 p.9, Non-Thrust). FCV-26001/2는 기어 입력 6060 ÷ 40.6 = 149.3 N·m가 필요하다.
   NOAH는 Rev G 최대 180 N·m로 봤다. 엔진에서는 138 × 40.6 = 5,603 < 6,060 N·m인데, 이 한도는 뜻이 확인필요라
   (DESIGN 확인할 것 7) ❌가 아니라 ⚠로 둔다 — NOAH 조합도 엔진 1순위(같은 기어에 작은 모터)도 ⚠다 (리뷰 반영 2026-12-02).
이 목록은 엔진 규칙이나 원본 값이 바뀌면 같이 바뀐다. 바뀌면 이유를 확인하고 이 시험과 docs/DESIGN.md를 같이 고친다.
"""

import csv
from pathlib import Path

import pytest

from sizing.domain.matching import Match, Matcher
from sizing.domain.requirement import Requirement, ValveLine
from sizing.domain.status import Status
from sizing.service import SizingSession

FIXTURE = Path(__file__).parent / "fixtures" / "sjv_worm.csv"
ORIGINAL_MIN_PCT = (120 - 10) / 120 * 100   # "10~120"
CHANGED_MIN_PCT = (120 - 40) / 120 * 100    # "40~120"

MA01_SB35 = "MA01 0.75kW 19rpm / SBWG-35-1SM"
EXPECTED_DIFF = {
    # 1. 가격 우선: 같은 기어에 작은 모터 (MA01 0.4 kW도 베이스 한도 138 N·m에 걸려 밸브 쪽 정격이 0.75 kW와 같다)
    #    FCV-26001/2는 2.의 베이스 한도 때문에 둘 다 ⚠다
    **{t: (MA01_SB35, "MA01 0.4kW 19rpm / SBWG-35-1SM")
       for t in ("HV-10504", "HV-10514", "FV-10516", "FCV-10554", "HV-10556", "FCV-10557", "HV-26012", "FCV-26001", "FCV-26002")},
    "HV-10511": ("MA02 1.5kW 24.5rpm / SBWG-55-1SM", "MA02 0.75kW 24.5rpm / SBWG-55-1SM"),  # 333 × 57.4 = 19,114 ≥ 19,075
    # 1. 가격 우선: 모터 + 기어 합이 더 싸다 (31.6 s, NOAH 조합은 69.5 s)
    **{t: ("MA01 0.2kW 19rpm / SBWG-01-1SM", "MA01 0.4kW 19rpm / SBWG-00M") for t in ("FCV-26014", "FCV-26013")},
}


def _rows() -> list[dict]:
    with open(FIXTURE, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def _noah(r: dict) -> str:
    return f"{r['noah_model']} {float(r['noah_kw']):g}kW {float(r['noah_rpm']):g}rpm / {r['noah_gearbox']}"


@pytest.fixture(scope="module")
def session() -> SizingSession:
    return SizingSession()


def _req(s: SizingSession, r: dict, min_pct: float = ORIGINAL_MIN_PCT, duty: str = "Isolating") -> Requirement:
    settings = s.settings.with_(turn_type="Part", duty=duty, voltage_v=440.0, phase="3", frequency_hz="60",
                                gearbox_ranges=("SBWG",), stroke_time_tolerance_min_pct=min_pct,
                                stroke_time_tolerance_max_pct=0.0, safety={})
    line = ValveLine(line_id=r["tag"], valve_tag=r["tag"], seating_torque_nm=float(r["torque_nm"]), stroke_time_s=120.0,
                     sf_torque_pct=0.0)
    return Requirement(line, settings)


def _noah_match(s: SizingSession, r: dict, req: Requirement) -> Match:
    """NOAH가 고른 조합을 엔진으로 평가한다 (미리 거르기를 건너뛴다)."""
    cat = s.catalog
    speed = next(sp for sp in cat.speeds_for(r["noah_model"], "3", "60")
                 if sp.motor_kw == float(r["noah_kw"]) and sp.rpm == float(r["noah_rpm"]))
    coupling = cat.couplings_for(r["noah_model"], "non-thrust")[0]
    return Matcher(cat, s._price_of).evaluate(Match(speed, coupling, cat.gearboxes[r["noah_gearbox"]]), req)


@pytest.fixture(scope="module")
def picks(session) -> dict[str, tuple[str, str]]:
    matcher = Matcher(session.catalog, session._price_of)
    out = {}
    for r in _rows():
        best = matcher.match(_req(session, r)).best
        out[r["tag"]] = (_noah(r), best.label if best else "없음")
    return out


def test_fixture_has_15_valves() -> None:
    assert len(_rows()) == 15


def test_3_of_15_match_noah(picks) -> None:
    assert sorted(k for k, (noah, ours) in picks.items() if noah == ours) == ["HV-10808", "HV-10818", "HV-10828"]


def test_differences_are_the_known_ones(picks) -> None:
    assert {k: v for k, v in picks.items() if v[0] != v[1]} == EXPECTED_DIFF


def test_stroke_time_formula_matches_noah_sheet(session) -> None:
    """작동시간 = Turns to close ÷ rpm × 60 (ISG p.80–81) — 원본 'Final Operating Time'과 같다."""
    for r in _rows():
        m = _noah_match(session, r, _req(session, r))
        assert m.values["StrokeTimeResult"] == pytest.approx(float(r["noah_time_s"]))


def test_noah_picks_pass_and_base_limit_is_check(session) -> None:
    """NOAH 조합은 엔진에서도 모두 통과한다(⚠ 미확인 조합). FCV-26001/2는 베이스 한도(뜻 확인필요)로 깎으면 모자라 ⚠다."""
    capped = {}
    for r in _rows():
        m = _noah_match(session, r, _req(session, r))
        assert m.status is Status.CHECK  # Combinations가 비어 입력 플랜지·축 미확인
        if any(c.name == "Low torque" and c.status is Status.CHECK and "베이스" in c.message for c in m.checks):
            capped[r["tag"]] = round(m.values["CbRatedTorque"], 1)
    assert capped == {"FCV-26001": 5602.8, "FCV-26002": 5602.8}  # 138 × 40.6 < 6,060 ≤ 모터 최대로 6,100


def test_modulating_rule_rejects_noah_modulating_picks(session) -> None:
    """MA 카탈로그 p.4: 비례제어는 최대 토크의 50% 미만 — NOAH는 MODULATING 줄에 이 규칙을 쓰지 않았다."""
    out = {}
    for r in _rows():
        if r["mode"] != "MODULATING":
            continue
        m = _noah_match(session, r, _req(session, r, duty="Modulating"))
        out[r["tag"]] = (m.status.selectable, round(m.values["CbRatedModulatingTorque"]))
    assert out == {"FCV-10554": (False, 2801), "FCV-10557": (False, 2801), "FCV-26014": (False, 1042),
                   "FCV-26013": (False, 1042), "FCV-26001": (False, 2801), "FCV-26002": (False, 2801)}


def test_changed_time_window_excludes_noah_sbwg_0m(session) -> None:
    """변경 요구 40~120 s면 NOAH의 MA01 0.2 kW + SBWG-0M(28.4 s)은 구간 밖이다 → 엔진은 SBWG-00-1SM(63.2 s)."""
    matcher = Matcher(session.catalog, session._price_of)
    for r in _rows():
        if r["noah_gearbox"] != "SBWG-0M":
            continue
        req = _req(session, r, CHANGED_MIN_PCT)
        assert _noah_match(session, r, req).status is Status.FAIL
        best = matcher.match(req).best
        assert best.label == "MA01 0.2kW 19rpm / SBWG-00-1SM"
        assert best.values["StrokeTimeResult"] == pytest.approx(20 / 19 * 60)
