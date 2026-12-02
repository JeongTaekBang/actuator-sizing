"""SizingSession 끝까지 — 시험 원본(검증한 예제, tests/fixtures/master)으로 돈다. 줄은 중립 게이트 밸브(GATE)다.
실주문 줄(양식-2 · SJV · SABIYA)은 tests/test_examples.py에만 있다."""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from sizing.domain.pricing import Bom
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
    # 요구 500 × 1.2 = 600 N·m, 추력 120 kN, 30 turns · 60초 ±50% → 30–90 s (60 Hz)
    # MA03 2.2 kW 43 rpm: 616 N·m · 41.9초 · 3,147,000원 — MA02는 600 N·m이 안 된다
    assert best.label == "MA03 2.2kW 43rpm"
    assert best.rank == "1" and best.rank_price == 3147000
    assert best.values["StrokeTimeResult"] == pytest.approx(30 / 43 * 60)
    assert best.values["ResultantThrustResult"] == pytest.approx(100 * 616 / 500)
    assert [st.done for st in ready.steps()][:4] == [True, True, True, True]


def test_choose_configure_and_datasheet(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102", "I": 120, "K": None, "M": None}]), "two.xlsx")
    ready.run()
    ready.choose("1", "MA03 2.2kW 43rpm")
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm"
    ready.set_options("1", {"PCU"})
    final = ready.final("1")
    assert final.name == "MA03/2.2kW/43RPM/MODULATING"
    assert final.cost.total == 3147000 + 200000
    prop = ready.proposal("1")
    assert prop["multiplier"] == 1.25 and prop["proposal"] == round((3147000 + 200000) * 1.25)

    wb = load_workbook(BytesIO(ready.datasheet()))
    ws = wb["Table"]
    assert ws["A6"].value == "Line ID" and ws["W6"].value == "Matching result"
    assert ws["W7"].value == "MA03 2.2kW 43rpm" and ws["AL7"].value == 616
    assert ws["B8"].value == "GV-102" and ws["W8"].value                       # 둘째 줄(추력 없음 → non-thrust)도 채운다
    assert "내부용" in wb["구성·가격"]["A1"].value


def test_rank_price_is_sizing_items_only(ready: SizingSession) -> None:
    """순위 가격 = 액추에이터(크기 × kW) + 기어 — 사이징 물건만이다(사용자 결정 2026-12-02). 옵션은 Product options에서
    붙는다: Modulating → PCU, 500–600 V → HV600 (OptionRules). 옵션 가격이 없어도(HV600) 순위는 가격 순으로 돈다.
    Item 원가 · 견적에는 옵션이 들어가고, 가격이 없는 옵션이 있으면 견적은 미확인이다."""
    def sizing_items(e) -> float:
        return ready.prices.cost(Bom(e.speed.size, e.speed.motor_kw, e.gearbox.name if e.gearbox else None)).total

    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.apply_settings(ready.settings.with_(duty="Modulating"))
    ready.run()
    best = ready.chosen("1")
    assert best.rank_price == sizing_items(best)
    assert ready.selected_options("1") == {"PCU"} and ready.final("1").name.split("/")[3] == "MODULATING"
    assert ready.final("1").cost.total == best.rank_price + 200000                       # 최종 원가에는 PCU가 붙는다
    ready.apply_settings(ready.settings.with_(duty="Isolating", voltage_v=500.0))
    ready.run()
    hv = ready.chosen("1")
    assert hv.rank_price == sizing_items(hv)                                              # 미확인이 아니다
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


def test_select_an_alternative(ready: SizingSession) -> None:
    """Matched에서 고른 대안이 그 줄의 Matching result가 된다 — 1순위가 아니면 Alt.. 대안이 바뀌면 Product options는
    기본으로 돌아간다. 이미 고른 것을 다시 고르면 아무것도 바뀌지 않고, 그 줄의 Matched에 없는 이름은 고르지 않는다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm" and not ready.is_alternative("1")
    ready.set_options("1", {"PCU"})
    ready.mark_done("configure")
    ready.select("1", "MA03 2.2kW 43rpm")
    assert ready.selected_options("1") == {"PCU"} and ready.steps()[4].done
    ready.select("1", "MA03 3.7kW 43rpm")
    assert ready.chosen("1").label == "MA03 3.7kW 43rpm" and ready.is_alternative("1")
    assert ready.selected_options("1") == set() and not ready.steps()[4].done          # Isolating · 380 V → 기본 옵션 없음
    with pytest.raises(ValueError, match="Matched 결과에 없다"):
        ready.select("1", "MA99 9kW 1rpm")


def test_line_inputs_inherit_batch_settings_and_survive_reopen(ready: SizingSession) -> None:
    """입력도 상속이다: 줄은 Batch settings를 물려받고 덮어쓴 칸(SST a_* 줄 속성)만 다르다. 덮어쓴 칸은 프로젝트에 남는다."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")
    ready.set_input("2", "requires_gearbox", "Yes")
    ready.set_input("2", "voltage_v", "415")                                          # 글자도 숫자로 읽는다
    ready.set_input("2", "frequency_hz", 50)
    ready.set_input("1", "voltage_v", 380)                                            # Batch settings와 같다 → 덮어쓰지 않는다
    assert ready.line_inputs("1") == {}
    assert ready.line_inputs("2") == {"requires_gearbox": "Yes", "voltage_v": 415.0, "frequency_hz": "50"}
    for name, value in (("requires_gearbox", "엉뚱한 값"), ("voltage_v", "4백"), ("valve_tag", "X")):
        with pytest.raises(ValueError):
            ready.set_input("1", name, value)
    ready.set_input("2", "requires_gearbox", None)                                    # 비우면 다시 물려받는다
    again = SizingSession.resume()
    assert again.line_inputs("2") == {"voltage_v": 415.0, "frequency_hz": "50"}
    assert again.requirement("1").settings.voltage_v == 380.0 and again.requirement("2").requires_gearbox == "Any"
    assert again.chosen("2").values["PowerSupplyName"] == "415-3-50"                    # 열 때 다시 계산한다


def test_match_and_reset_selected_lines(ready: SizingSession) -> None:
    """[Match] · [Reset]은 고른 줄에(없으면 모든 줄에) 한다. 줄을 고치면 그 줄의 결과만 지운다 — 다른 줄은 그대로다."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")
    assert [ready.line_status(i) for i in ("1", "2")] == ["Not sized", "Not sized"]
    assert ready.match(["2"]) and list(ready.results) == ["2"]
    assert ready.match() and [ready.line_status(i) for i in ("1", "2")] == ["⚠ Check", "⚠ Check"]
    ready.set_input("2", "voltage_v", 415.0)
    ready.set_input("2", "frequency_hz", "50")
    assert [ready.line_status(i) for i in ("1", "2")] == ["⚠ Check", "Not sized"]
    ready.match(["2"])
    ready.select("2", "MA03 3.7kW 60rpm")
    ready.reset(["2"])                                                                # 덮어쓴 칸 · 결과 · 고른 대안을 지운다
    assert ready.line_inputs("2") == {} and ready.line_status("2") == "Not sized" and "2" not in ready.project.choices
    assert ready.line_status("1") == "⚠ Check"
    ready.update_line("1", "valve_tag", "GV-101A")                                    # 사이징에 들지 않는 칸 → 결과 그대로
    assert ready.line_status("1") == "⚠ Check"
    ready.update_line("1", "seating_torque_nm", "650")
    assert ready.project.lines[0].seating_torque_nm == 650.0 and ready.line_status("1") == "Not sized"
    with pytest.raises(ValueError, match="숫자로 읽을 수 없다"):
        ready.update_line("1", "seating_torque_nm", "육백")
    with pytest.raises(ValueError, match="Line ID"):
        ready.update_line("1", "line_id", "7")
    with pytest.raises(KeyError):
        ready.match(["9"])


def test_add_and_delete_lines(ready: SizingSession) -> None:
    """[+ Line]은 빈 줄을 더하고(Batch settings를 물려받는다), [Delete]는 고른 줄과 그 줄의 입력 · 결과를 지운다."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")
    ready.set_input("2", "duty", "Modulating")
    assert ready.add_line() == "3" and ready.settings_for("3") == ready.settings
    for key, value in (("seating_torque_nm", 300), ("number_of_turns", 20), ("stroke_time_s", 40)):
        ready.update_line("3", key, value)
    ready.delete_lines(["2"])
    assert [ln.line_id for ln in ready.project.lines] == ["1", "3"] and "2" not in ready.project.inputs
    ready.delete_lines([])                                                            # 고른 줄이 없으면 지우지 않는다
    assert len(ready.project.lines) == 2
    assert ready.match() and ready.chosen("3") is not None
    assert ready.add_line() == "4"


def test_saved_alternative_missing_after_match_goes_back_to_first(ready: SizingSession) -> None:
    """다시 Match한 줄의 고른 대안이 새 결과에 없으면 1순위로 돌리고 알린다 — 말없이 다른 조합이 되지 않게."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    ready.select("1", "MA03 3.7kW 43rpm")
    ready.set_options("1", {"PCU"})
    ready.set_input("1", "voltage_v", 415.0)
    ready.set_input("1", "frequency_hz", "50")                                        # 50 Hz에는 43 rpm이 없다
    ready.match()
    assert ready.chosen("1").label == "MA03 3.7kW 46rpm" and not ready.is_alternative("1")
    assert "1" not in ready.project.choices and "1" not in ready.project.options
    assert ready.notices == ["Line 1: 고른 대안 MA03 3.7kW 43rpm이 새 결과에 없어 1순위로 돌렸다"]


def test_match_is_blocked_until_the_master_is_loaded_and_the_file_is_clean() -> None:
    """[Match]는 원본을 불러오기 전(Data Admin)과 가져온 Batch 파일에 고칠 것이 있을 때 막힌다 — 이유를 돌려준다."""
    s = SizingSession()
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert "Data Admin" in s.match_blocked()
    with pytest.raises(RuntimeError, match="Data Admin"):
        s.match()
    s.accept_master()
    assert s.match_blocked() is None and s.match()
    s.import_batch(batch_bytes([{**GATE, "I": None}]), "blank.xlsx")                   # Valve required torque 빈 칸
    assert "Batch 파일" in s.match_blocked()


def test_import_takes_file_units_and_the_form_keeps_created(ready: SizingSession) -> None:
    """Batch 파일의 단위 칸이 Batch settings 단위가 된다(데이터시트도 그 단위). 설정 폼을 적용해도 파일의 Created는 남는다."""
    wb = load_workbook(BytesIO(batch_bytes([{**GATE, "I": 50}])))
    ws = wb["Table"]
    ws["W2"], ws["N3"] = "kgf.m", "2026-12-01"
    buf = BytesIO()
    wb.save(buf)
    ready.import_batch(buf.getvalue(), "kgf.xlsx")
    assert ready.settings.units.torque == "kgf.m" and ready.project.lines[0].seating_torque_nm == pytest.approx(50 * 9.8)
    ready.apply_settings_form(*ready.settings_form())
    assert ready.project.header["created"] == "2026-12-01" and ready.settings.units.torque == "kgf.m"


def test_old_project_file_moves_requires_gearbox_into_line_inputs(app_home) -> None:
    """옛 프로젝트 파일(v1)은 줄의 Requires gearbox를 줄 값으로 들었다 — 열면 줄 입력이 된다."""
    import json

    from sizing.project import Project, projects_dir
    old = Project(name="옛 파일").to_json() | {"version": 1}
    old["lines"] = [{"line_id": "1", "seating_torque_nm": 500.0, "requires_gearbox": "Yes"}, {"line_id": "2", "requires_gearbox": None}]
    del old["inputs"]
    path = projects_dir() / "old.json"
    path.write_text(json.dumps(old, ensure_ascii=False), encoding="utf-8")
    s = SizingSession(project=Project.load(path))
    assert s.line_inputs("1") == {"requires_gearbox": "Yes"} and s.line_inputs("2") == {}
    assert s.requirement("1").requires_gearbox == "Yes"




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


# ── Product options · 가격 조립 · 자동 저장 ──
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


def test_unchanged_project_is_not_rewritten(app_home, monkeypatch) -> None:
    """내용이 같으면 다시 쓰지 않는다 — 자동 저장이 잦아도 파일을 덜 건드린다. 쓰기는 바꿔치기(os.replace) 횟수로 센다
    (파일 시각은 Windows에서 ~15 ms 단위라 빨리 두 번 쓰면 같은 값이다)."""
    import sizing.project as project_module
    s = SizingSession()
    s.new_project("같은 내용")
    writes = []
    real_replace = project_module.os.replace
    monkeypatch.setattr(project_module.os, "replace", lambda a, b: (writes.append(b), real_replace(a, b)))
    s.save()
    assert writes == []                                                               # 같은 내용 → 쓰지 않는다
    s.apply_settings(s.settings)                                                      # 설정은 같고 settings_applied만 바뀐다
    assert len(writes) == 1
    s.save()
    assert len(writes) == 1


def test_settings_form_round_trip() -> None:
    """1단계 폼 ↔ Settings 바꾸기는 서비스가 한다 — 화면은 묶기만 한다. 폼을 그대로 적용하면 설정이 그대로다."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(voltage_v=440.0, option_cards=("PCU",), output_flange="F10"), {"quote_number": "Q-1"}, "고객A")
    form, sf = s.settings_form()
    assert (form["voltage_v"], form["option_cards"], form["quote_number"], form["customer"]) == (440.0, ["PCU"], "Q-1", "고객A")
    before = s.settings
    s.apply_settings_form(form, sf)
    assert s.settings == before.with_(actuator_ranges=s.catalog.default_ranges()) and s.project.customer == "고객A"
    assert form["actuator_ranges"] == ["MA"]                                          # 비워 둔 계열은 원본의 기본 선택(MA)으로 보인다
    choices = s.settings_choices()
    assert 380.0 in choices["voltages"] and "PCU" in choices["option_cards"] and "F14" in choices["flanges"]


def test_quote_is_cost_times_multiplier_times_quantity(ready: SizingSession) -> None:
    """견적 = 최종 원가(액추에이터 + 옵션 + 기어, PriceBook.cost 한 곳) × 고객 배수 → 원 단위, × 수량 = 금액."""
    ready.import_batch(batch_bytes([{**GATE, "C": 3}]), "three.xlsx")
    ready.run()
    q = ready.quote("1")
    assert q.quantity == 3 and q.multiplier == 1.25
    assert q.unit_price == round(q.cost.total * 1.25) and q.amount == q.unit_price * 3
    assert ready.proposal("1")["amount"] == q.amount
