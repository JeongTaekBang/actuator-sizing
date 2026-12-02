"""SizingSession 끝까지 — 실제 원본(master/)으로 0→5단계를 돈다."""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from sizing.domain.units import KGF_N
from sizing.service import STEPS, SizingSession
from tests.conftest import GATE, batch_bytes


def test_six_steps_in_rqm_order() -> None:
    assert [title for _, title in STEPS] == [
        "데이터", "기본 설정", "밸브 데이터", "계산 · 깡통 모델", "구성 · 최종 모델", "데이터시트",
    ]


def test_master_needs_accept_once_then_auto_check() -> None:
    s = SizingSession()
    assert [w["workbook"] for w in s.master_status()] == ["sizing.xlsx", "configuration.xlsx", "prices.xlsx"]
    assert [w["state"] for w in s.master_status()] == ["⚠", "⚠", "⚠"], "처음에는 불러온 기록이 없다"
    assert [st.enabled for st in s.steps()] == [True, False, False, False, False, False]
    s.accept_master()
    again = SizingSession()
    assert [w["state"] for w in again.master_status()] == ["✓", "✓", "✓"]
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


def test_rank_price_is_sizing_items_only(ready: SizingSession) -> None:
    """순위 가격 = 액추에이터(크기 × kW) + 기어 — 사이징 물건만이다(사용자 결정 2026-12-02, "분칠"). 옵션은 구성 단계에서
    붙는다: Modulating → PCU, 500–600 V → HV600 (구성 원본 OptionRules). 옵션 가격이 없어도(HV600) 순위는 가격 순으로 돈다.
    최종 원가 · 견적에는 옵션이 들어가고, 가격이 없는 옵션이 있으면 견적은 미확인이다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.apply_settings(ready.settings.with_(duty="Modulating"))
    ready.run()
    best = ready.chosen("1")
    assert best.rank_price == ready.prices.actuator(best.speed.size, best.speed.motor_kw).price_krw
    assert ready.selected_options("1") == {"PCU"} and ready.final("1").name.split("/")[3] == "MODULATING"
    assert ready.final("1").cost.total == best.rank_price + 200000                       # 최종 원가에는 PCU가 붙는다
    ready.apply_settings(ready.settings.with_(duty="Isolating", voltage_v=500.0))
    ready.run()
    hv = ready.chosen("1")
    assert hv.rank_price == ready.prices.actuator(hv.speed.size, hv.speed.motor_kw).price_krw   # 미확인이 아니다
    assert "HV600" in ready.selected_options("1")
    quote = ready.quote("1")
    assert quote.cost.total is None and quote.unit_price is None and "HV600" in quote.cost.missing    # HV600 가격 행이 없다


def test_run_discards_results_when_inputs_change_meanwhile(ready: SizingSession) -> None:
    """계산(스레드)하는 동안 설정이 바뀌면 섞인 결과를 들여놓지 않는다. 다시 누르면 새 설정으로 계산한다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    original = ready._price_of

    def meddle(m):  # 다른 탭에서 1단계를 바꾼 것처럼
        ready.apply_settings(ready.settings.with_(voltage_v=415.0, frequency_hz="50"))
        return original(m)

    ready._price_of = meddle
    assert ready.run() is False and ready.results == {}
    ready._price_of = original
    assert ready.run() is True and ready.chosen("1").values["PowerSupplyName"] == "415-3-50"


def test_choosing_another_combination_needs_reconfirming(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.run()
    ready.mark_done("configure")
    ready.mark_done("datasheet")
    ready.choose("1", "MA03 2.2kW 43rpm")
    steps = ready.steps()
    assert not steps[4].done and not steps[5].done                                    # 고른 조합이 바뀌면 구성 확정을 다시 한다
    ready.apply_settings(ready.settings)
    assert all(not st.done for st in ready.steps() if not st.enabled)                # 잠긴 단계는 ✓로 보이지 않는다


def test_part_turn_worm_end_to_end(ready: SizingSession) -> None:
    """MA + 삼보 웜기어 (SJV HV-10504: 버터플라이 4,808 N·m, 10~120 s, 440 V) — 깡통 모델 · 최종 품명 · 원가 · 데이터시트."""
    ready.apply_settings(ready.settings.with_(turn_type="Part", voltage_v=440.0, stroke_time_tolerance_min_pct=(120 - 10) / 120 * 100,
                                              stroke_time_tolerance_max_pct=0.0))
    ready.import_batch(batch_bytes([{"A": 1, "B": "HV-10504", "C": 1, "D": "Butterfly", "I": 4808, "Q": 120, "S": 0}]), "sjv.xlsx")
    ready.run()
    best = ready.chosen("1")
    assert best.label == "MA01 0.4kW 19rpm / SBWG-35-1SM"
    assert best.values["CbRatedTorque"] == pytest.approx(138 * 40.6)            # 베이스 한도 138 N·m × MA 40.6
    final = ready.final("1")
    assert final.name == "MA01/0.4kW/19RPM/ON-OFF/SBWG-35-1SM"
    assert final.cost.total == 1883000 + round(401010 * 1.2)                    # 기어 = 원가 × 1.2
    ws = load_workbook(BytesIO(ready.datasheet()))["Table"]
    assert ws["W7"].value == "MA01 0.4kW 19rpm / SBWG-35-1SM"
    assert (ws["X7"].value, ws["Y7"].value, ws["AA7"].value, ws["AB7"].value) == (19, 131.7, "Bore and Key (기어 출력)", 80)
    assert ws["AL7"].value == pytest.approx(5602.8) and ws["AS7"].value == pytest.approx(32.9 / 19 * 60, abs=1e-3)


def test_multi_turn_bevel_end_to_end(ready: SizingSession) -> None:
    """MA + 삼보 베벨기어 (SABIYA 11LBA80AA132: 12" 2500# P-GATE, 137.13 kg·m · 24,900 kgf × 1.5, 28 turns, 10~120 s, 415 V 50 Hz).

    Any(기본값)면 직결(MA04 11 kW)이 먼저다. 이 줄만 Requires gearbox = Yes로 두면 NOAH와 같은 MA03 3.7 kW 60 rpm + SB-V2HM이
    1순위다 (tests/test_sabiya.py).
    """
    ready.apply_settings(ready.settings.with_(voltage_v=415.0, frequency_hz="50", stroke_time_tolerance_min_pct=(120 - 10) / 120 * 100,
                                              stroke_time_tolerance_max_pct=0.0))
    torque, thrust = 137.13333333333333 * KGF_N, 24900.4 * KGF_N / 1000
    ready.import_batch(batch_bytes([{"A": 1, "B": "11LBA80AA132", "C": 2, "D": "P-GATE", "I": torque, "K": thrust,
                                     "M": "Thrust Base - Threaded", "N": 58, "O": 28, "Q": 120, "S": 50, "U": 50}]), "sabiya.xlsx")
    ready.run()
    assert ready.chosen("1").gearbox is None                                    # Any → 직결이 되면 직결이 먼저
    ready.set_requires_gearbox("1", "Yes")
    assert ready.results == {}                                                   # 줄 요구가 바뀌면 다시 계산한다
    ready.run()
    best = ready.chosen("1")
    assert best.label == "MA03 3.7kW 60rpm / SB-V2HM"
    v = best.values
    assert v["CbRatedTorque"] == pytest.approx(750 * 3.8)                       # 모터 750 N·m (≤ 기어 입력 763.2) × MA 3.8
    assert v["StrokeTimeResult"] == pytest.approx(28 * 4 / 60 * 60)            # 밸브 turns × 비 ÷ rpm × 60 = 112 s
    assert v["CbOutputRPM"] == pytest.approx(15) and v["CbRatedThrust"] == 1080  # 추력은 기어가 받는다
    assert v["ResultantThrustResult"] == pytest.approx(thrust * 2850 / torque)
    final = ready.final("1")
    assert final.name == "MA03/3.7kW/60RPM/ON-OFF/SB-V2HM"
    assert final.cost.total == 3397000 + round(714260 * 1.2)                    # 기어 = 원가 × 1.2
    ws = load_workbook(BytesIO(ready.datasheet()))["Table"]
    assert (ws["W7"].value, ws["X7"].value, ws["Y7"].value) == ("MA03 3.7kW 60rpm / SB-V2HM", 60, 4)
    assert (ws["AA7"].value, ws["AB7"].value) == ("Thrust Base - Threaded (기어 출력)", 65)   # TW (나사 스템 최대)
    assert (ws["AL7"].value, ws["AN7"].value, ws["AQ7"].value, ws["AS7"].value) == (2850, 1080, 15, 112)
    assert ws["AP7"].value == pytest.approx(thrust * 2850 / torque, abs=1e-3)


def test_requires_gearbox_per_line_survives_reopen(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")
    ready.set_requires_gearbox("2", "Yes")
    ready.set_requires_gearbox("1", "엉뚱한 값")                                   # Any · Yes · No가 아니면 비운다
    ready.save()
    again = SizingSession.resume()
    assert [ln.requires_gearbox for ln in again.project.lines] == [None, "Yes"]
    assert again.requirement("1").requires_gearbox == "Any" and again.requirement("2").requires_gearbox == "Yes"


def test_ms_range_is_a_frame_without_values() -> None:
    """5단계 (사용자 결정 2026-12-02): MS는 계열 틀만 있고 값은 NOAH 최신 표를 받은 뒤 넣는다. 기본 계열은 MA만이다."""
    s = SizingSession()
    assert "MS" in s.catalog.ranges and not s.catalog.models_in(["MS"])
    assert [r for r, _ in s.ranges_without_values()] == ["MS"]
    assert s.settings.actuator_ranges == ("MA",)


def test_configure_confirmation_survives_reopen(ready: SizingSession) -> None:
    """4단계 구성 확정은 프로젝트에 남는다 — 새로 고침(resume)에도 5단계가 열려 있고, 줄을 다시 가져오면 풀린다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.run()
    ready.mark_done("configure")
    ready.save()
    again = SizingSession.resume()
    assert [st.enabled for st in again.steps()] == [True] * 6
    again.import_batch(batch_bytes([GATE]), "gate.xlsx")
    again.run()
    assert [st.done for st in again.steps()][4] is False


def test_shared_session_is_one_per_app_home(app_home, tmp_path, monkeypatch) -> None:
    """화면은 창마다 resume(다시 계산)하지 않고 앱 홈 하나에 세션 하나를 쓴다."""
    first = SizingSession.shared()
    assert SizingSession.shared() is first
    monkeypatch.setenv("ACTUATOR_SIZING_HOME", str(tmp_path / "other"))
    assert SizingSession.shared() is not first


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


# ── P6: 구성 층 · 가격 조립 · 서비스 창구 · 자동 저장 ──
def test_service_saves_the_project_on_every_change(app_home) -> None:
    """화면은 저장을 부르지 않는다 — 프로젝트가 바뀔 때마다 서비스가 저장한다(자동 저장)."""
    from sizing.project import Project
    s = SizingSession()
    s.new_project("자동 저장 시험")
    path = s.project.path
    assert path is not None and path.exists()
    s.apply_settings(s.settings.with_(voltage_v=415.0, frequency_hz="50"))
    assert Project.load(path).settings.voltage_v == 415.0
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert [ln.line_id for ln in Project.load(path).lines] == ["1"]


def test_unchanged_project_is_not_rewritten(app_home) -> None:
    """내용이 같으면 다시 쓰지 않는다 — 자동 저장이 잦아도 파일을 덜 건드린다."""
    s = SizingSession()
    s.new_project("같은 내용")
    path = s.project.path
    stamp = path.stat().st_mtime_ns
    s.save()
    s.apply_settings(s.settings)                                                      # 설정은 같고 settings_applied만 바뀐다
    changed = path.stat().st_mtime_ns
    s.save()
    assert changed != stamp and path.stat().st_mtime_ns == changed


def test_settings_form_round_trip() -> None:
    """1단계 폼 ↔ Settings 바꾸기는 서비스가 한다 — 화면은 묶기만 한다. 폼을 그대로 적용하면 설정이 그대로다."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(voltage_v=440.0, option_cards=("CPT",), output_flange="F10"), {"quote_number": "Q-1"}, "고객A")
    form, sf = s.settings_form()
    assert (form["voltage_v"], form["option_cards"], form["quote_number"], form["customer"]) == (440.0, ["CPT"], "Q-1", "고객A")
    before = s.settings
    s.apply_settings_form(form, sf)
    assert s.settings == before and s.project.customer == "고객A"
    choices = s.settings_choices()
    assert 380.0 in choices["voltages"] and "CPT" in choices["option_cards"] and "F25" in choices["flanges"]


def test_quote_is_cost_times_multiplier_times_quantity(ready: SizingSession) -> None:
    """견적 = 최종 원가(액추에이터 + 옵션 + 기어, PriceBook.cost 한 곳) × 고객 배수 → 원 단위, × 수량 = 금액."""
    ready.import_batch(batch_bytes([{**GATE, "C": 3}]), "three.xlsx")
    ready.run()
    q = ready.quote("1")
    assert q.quantity == 3 and q.multiplier == 1.25
    assert q.unit_price == round(q.cost.total * 1.25) and q.amount == q.unit_price * 3
    assert ready.proposal("1")["amount"] == q.amount
