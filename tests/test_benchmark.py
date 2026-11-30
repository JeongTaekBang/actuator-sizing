"""벤치마크 기준값 — 숫자와 다른 줄 목록을 고정한다. 바뀌면 이유를 확인하고 이 값과 docs/PROGRESS.md를 같이 고친다.

NOAH와 다른 줄은 도구 규칙을 그대로 두고 NOAH에 묻기로 했다(2026-11-30):
- 행 54–56: 도구 MA03 3.7 kW(기준보다 0.1% 여유) / NOAH 5.5 kW — 최소 여유 규칙이 있는가
- 행 57–62: NOAH MA05는 설계 추력 677 kN > F35 670 kN(1.04% 초과) → 도구는 MA06
- 행 14: 설정 65.06%를 NOAH는 65%로 적었다 (올림 규칙 70%)
"""
import pytest

from tests.benchmark.bench import run_ma72, run_part_turn

FORM2_ROWS_MODEL_DIFF = [54, 55, 56, 57, 58, 59, 60, 61, 62]


@pytest.fixture(scope="module")
def ma_strict(repo):
    return run_ma72(repo, tol=0.0)


@pytest.fixture(scope="module")
def ma_tol1(repo):
    return run_ma72(repo, tol=0.01)


def test_ma72_strict(ma_strict):
    m = ma_strict
    assert (m.total, m.verify_pass, m.model_match, m.setting_match) == (72, 72, 63, 68)
    assert m.diff_rows == FORM2_ROWS_MODEL_DIFF
    assert m.setting_diff_rows == [14]


def test_ma72_tolerance_1pct(ma_tol1):
    m = ma_tol1
    assert (m.total, m.verify_pass, m.model_match, m.setting_match) == (72, 72, 62, 68)
    assert m.diff_rows == [14] + FORM2_ROWS_MODEL_DIFF      # 행 14가 0.08% 모자란 MA02 0.75 kW로 바뀐다


def _mismatch(cases):
    return [c.case.split(" (")[0] for c in cases if not c.match]


def test_part_turn_strict(repo):
    cases = run_part_turn(repo, tol=0.0)
    assert sum(c.match for c in cases) == 6 and len(cases) == 10
    assert _mismatch(cases) == ["Flomatic 8in 460V", "Flomatic 8in 110V", "Flomatic 20in 110V", "Flomatic 8in 24VDC"]


def test_part_turn_tolerance_1pct(repo):
    cases = run_part_turn(repo, tol=0.01)
    assert sum(c.match for c in cases) == 8
    # 남는 둘은 NA038이 ✅이고 NA028이 ⚠(허용오차 안)이라 판정 수준이 먼저 갈린다
    assert _mismatch(cases) == ["Flomatic 8in 110V", "Flomatic 8in 24VDC"]
