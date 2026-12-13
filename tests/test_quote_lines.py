"""실견적 한 건을 엔진과 비교한다 — SJV 수원 EPC 견적(1R)의 버터플라이 15줄, 모두 MA + 웜 조합. 예제는 시험에서만 쓴다.

원본은 tests/fixtures/master_backdata(MA01–06 토크표 · 삼보 기어 52종 · 가격을 넣은 고정본)다 — 사람이 master/를 고쳐도
이 숫자는 움직이지 않는다. 조건은 E2(같은 견적의 HV-10808)와 같다: Part-turn · 440 V 3상 60 Hz · 기어 계열 SBWG · Torque ×1 ·
작동시간 "10 ~ 120 s". 견적은 MODE(ON/OFF · INCHING · MODULATING)로 토크를 가르지 않아 모두 Isolating으로 넣는다.

세는 것 둘 — 완전성의 잣대다. 규칙을 이 숫자에 맞추지 않는다. 규칙 · 고정본이 바뀌어 숫자가 달라지면 여기서 보인다.
- 실제 선정이 엔진의 Matched 안에 있다: 15 / 15 (엔진이 실제 선정을 버리지 않는다)
- 엔진 1순위 = 실제 선정: 3 / 15. 나머지 12줄은 엔진이 더 싼 조합을 먼저 고른다 — 같은 기어에 한두 단계 작은 모터
  (견적은 큰 모터를 고르고 토크 설정을 50–80 %로 낮췄다), 1,152 N·m 두 줄은 다른 기어.
"""

import pytest

from sizing.service import ENV_MASTER, SizingSession
from tests.conftest import BACKDATA_MASTER, batch_bytes
from tests.test_examples import E2_SETTINGS

MA01_075_35 = "MA01 0.75kW 19rpm / SBWG-35-1SM"
MA02_15_55 = "MA02 1.5kW 24.5rpm / SBWG-55-1SM"
MA01_02_0 = "MA01 0.2kW 19rpm / SBWG-0M"
MA01_02_01 = "MA01 0.2kW 19rpm / SBWG-01-1SM"

LINES = (  # Valve tag · DN · 토크 N·m · 실제 선정
    ("HV-10504", 600, 4808, MA01_075_35), ("HV-10511", 1100, 19075, MA02_15_55), ("HV-10514", 600, 4808, MA01_075_35),
    ("FV-10516", 600, 4808, MA01_075_35), ("FCV-10554", 600, 4808, MA01_075_35), ("HV-10556", 600, 4808, MA01_075_35),
    ("FCV-10557", 600, 4808, MA01_075_35), ("HV-10808", 300, 540, MA01_02_0), ("HV-10818", 300, 540, MA01_02_0),
    ("HV-10828", 300, 540, MA01_02_0), ("HV-26012", 600, 4808, MA01_075_35), ("FCV-26014", 350, 1152, MA01_02_01),
    ("FCV-26013", 350, 1152, MA01_02_01), ("FCV-26001", 650, 6060, MA01_075_35), ("FCV-26002", 650, 6060, MA01_075_35),
)
ENGINE_FIRST = {  # 토크 N·m → 엔진 1순위 ("10 ~ 120 s")
    540: MA01_02_0,
    1152: "MA01 0.4kW 19rpm / SBWG-00M",
    4808: "MA01 0.4kW 19rpm / SBWG-35-1SM",
    6060: "MA01 0.4kW 19rpm / SBWG-35-1SM",
    19075: "MA02 0.75kW 24.5rpm / SBWG-55-1SM",
}
IDS = [str(i) for i in range(1, len(LINES) + 1)]


@pytest.fixture
def backdata_master(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv(ENV_MASTER, str(BACKDATA_MASTER))


def sized(shortest_s: float) -> SizingSession:
    """15줄을 한 배치로 — 작동시간 구간 shortest_s … 120 s."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(**{**E2_SETTINGS, "stroke_time_tolerance_min_pct": (120 - shortest_s) / 120 * 100}))
    cells = [{"A": i, "B": tag, "C": 1, "D": "BUTTERFLY", "E": f"DN{dn}", "F": "150#", "I": torque, "Q": 120, "S": 0}
             for i, (tag, dn, torque, _) in enumerate(LINES, start=1)]
    assert s.import_batch(batch_bytes(cells), "quote.xlsx") == []
    assert s.match()
    return s


def test_actual_selections_are_matched_and_three_rank_first(backdata_master: None) -> None:
    s = sized(10)
    first = [s.chosen(i).label for i in IDS]
    assert first == [ENGINE_FIRST[torque] for _, _, torque, _ in LINES]
    in_matched = [actual in [m.label for m in s.results[i].matches] for i, (*_, actual) in zip(IDS, LINES)]
    assert sum(in_matched) == 15                                                        # 엔진이 실제 선정을 버리지 않는다
    assert [tag for (tag, *_, actual), label in zip(LINES, first) if label == actual] == ["HV-10808", "HV-10818", "HV-10828"]
    cheaper = s.chosen("1")                                                             # 4,808 N·m: 같은 기어, 한 단계 작은 모터
    assert cheaper.rank_price == 1883000 + 401010 * 1.2
    assert cheaper.values["CbRatedTorque"] == pytest.approx(138 * 40.6)                 # min(모터 150, Key 베이스 138) × MA = 5,603 ≥ 4,808


def test_the_revised_window_leaves_out_the_three_small_lines(backdata_master: None) -> None:
    """견적 1R의 "변경 40 ~ 120 s"로 넣으면 540 N·m 세 줄의 실제 선정(9 ÷ 19 × 60 = 28.4 s)은 구간 밖이다.
    엔진은 스퍼 한 단이 더 있는 기어를 고른다(20 ÷ 19 × 60 = 63.2 s)."""
    s = sized(40)
    for i in ("8", "9", "10"):
        assert s.chosen(i).label == "MA01 0.2kW 19rpm / SBWG-00-1SM"
        assert MA01_02_0 not in [m.label for m in s.results[i].matches]
    assert s.chosen("8").values["StrokeTimeResult"] == pytest.approx(20 / 19 * 60)
