"""SizingSession 끝까지 — 실제 원본(master/)으로 0→5단계를 돈다."""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from sizing.service import STEPS, SizingSession
from tests.conftest import GATE, batch_bytes


def test_six_steps_in_rqm_order() -> None:
    assert [title for _, title in STEPS] == [
        "데이터", "기본 설정", "밸브 데이터", "계산 · 깡통 모델", "구성 · 최종 모델", "데이터시트",
    ]


def test_master_needs_accept_once_then_auto_check() -> None:
    s = SizingSession()
    assert [w["state"] for w in s.master_status()] == ["⚠", "⚠"], "처음에는 불러온 기록이 없다"
    assert [st.enabled for st in s.steps()] == [True, False, False, False, False, False]
    s.accept_master()
    again = SizingSession()
    assert [w["state"] for w in again.master_status()] == ["✓", "✓"]
    assert [st.enabled for st in again.steps()][:2] == [True, True]


@pytest.fixture
def ready() -> SizingSession:
    s = SizingSession()
    s.accept_master()
    s.apply_settings(s.settings.with_(voltage_v=380.0, frequency_hz="60"))
    return s


def test_gate_valve_end_to_end(ready: SizingSession) -> None:
    issues = ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert issues == []
    line = ready.project.lines[0]
    assert line.seating_torque_nm == 500 and line.seating_thrust_kn == 100 and line.number_of_turns == 30
    ready.run()
    best = ready.chosen("1")
    # 요구 500 × 1.2 = 600 N·m, 추력 120 kN, 30 turns · 60초 ±50% → 20–60 rpm(60 Hz)
    # MA03 2.2 kW 34 rpm: 766 N·m(베이스 833 아래) · 52.9초 · 3,147,000원 — 같은 가격 안에서 요구 시간에 가장 가깝다
    assert best.label == "MA03 2.2kW 34rpm"
    assert best.rank == "=1" and best.rank_price == 3147000
    assert best.values["StrokeTimeResult"] == pytest.approx(30 / 34 * 60)
    assert best.values["ResultantThrustResult"] == pytest.approx(100 * 766 / 500)
    assert [st.done for st in ready.steps()][:4] == [True, True, True, True]


def test_choose_configure_and_datasheet(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102", "I": 120, "K": None, "M": None}]), "two.xlsx")
    ready.run()
    ready.choose("1", "MA03 2.2kW 43rpm")
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm"
    ready.set_options("1", {"PCU", "MECH-IND"})
    final = ready.final("1")
    assert final.name == "MA03/2.2kW/43RPM/MODULATING/MECH-IND"
    assert final.cost.total == 3147000 + 200000 + 350000
    prop = ready.proposal("1")
    assert prop["multiplier"] == 1.25 and prop["proposal"] == round((3147000 + 200000 + 350000) * 1.25)

    wb = load_workbook(BytesIO(ready.datasheet()))
    ws = wb["Table"]
    assert ws["A6"].value == "Line ID" and ws["W6"].value == "Matching result"
    assert ws["W7"].value == "MA03 2.2kW 43rpm" and ws["AL7"].value == 616
    assert ws["B8"].value == "GV-102" and ws["W8"].value                       # 둘째 줄(추력 없음 → non-thrust)도 채운다
    assert "내부용" in wb["구성·가격"]["A1"].value


def test_project_file_round_trip(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.run()
    ready.choose("1", "MA03 2.2kW 43rpm")
    path = ready.save()
    from sizing.project import Project
    again = SizingSession(project=Project.load(path))
    again.run()
    assert again.chosen("1").label == "MA03 2.2kW 43rpm"
    assert again.settings.voltage_v == 380.0
