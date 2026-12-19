"""SizingSession 끝까지 — 시험 원본(검증한 예제, tests/fixtures/master)으로 돈다. 줄은 중립 게이트 밸브(GATE)다.
실주문 줄(양식-2 · SJV · SABIYA)은 tests/test_examples.py에만 있다."""

import threading
import time
from dataclasses import replace
from io import BytesIO
from types import SimpleNamespace

import pytest
from openpyxl import load_workbook

from sizing.batch import INPUT_COLUMNS, LINE_COLUMNS, NAMED_COLUMNS, STEM_COLUMNS
from sizing.domain.configuration import OptionCatalog
from sizing.domain.evaluation import WARNING_NAMES
from sizing.domain.pricing import Bom
from sizing.domain.requirement import LINE_INPUTS, TURN_TYPES, InputError, Units
from sizing.output.content import match_row, output_values
from sizing.project import VERSION, Project
from sizing.service import TURNS, VIEWS, SizingSession, views
from tests.conftest import GATE, batch_bytes, valves_bytes


def test_master_is_ready_as_soon_as_it_reads_without_errors() -> None:
    """원본은 읽을 때마다 전부 점검한다 — 오류가 없으면 바로 쓴다(따로 불러오기가 없다)."""
    s = SizingSession()
    assert [(w["workbook"], w["state"]) for w in s.master_status()] == [("sizing.xlsx", "✓"), ("prices.xlsx", "✓")]
    assert [w["about"] for w in s.master_status()] == ["", "Price list: NOAH 가격 BACK DATA · 2024-02-15 · KRW"]
    blanks = {(c["sheet"], c["column"]): c for c in s.blank_cells()}                    # 빈 칸(미확인)은 시트 · 열별로
    assert blanks[("ActuatorSizes", "weight_kg")]["count"] == 3 and blanks[("ActuatorSizes", "weight_kg")]["keys"] == "MA01, MA02, MA03"
    uses = [c["use"] for c in s.blank_cells()]                                          # 판정에 쓰는 열 → 보이기만 하는 열 → 읽지 않는 열
    assert uses == sorted(uses, key=["rule", "display", "none"].index) and set(uses) == {"rule", "display", "none"}
    assert {c["use"]: c["used_for"] for c in s.blank_cells()} == {"rule": "Sizing", "display": "Display only", "none": "Not read"}
    assert blanks[("ActuatorSizes", "weight_kg")]["use"] == "display"
    assert s.data_ready and s.data_state == "✓" and s.match_blocked() is None


@pytest.fixture
def ready() -> SizingSession:
    s = SizingSession()
    s.apply_settings(s.settings.with_(voltage_v=380.0, frequency_hz="60"))
    return s


def test_gate_valve_end_to_end(ready: SizingSession) -> None:
    issues = ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert issues == []
    line = ready.project.lines[0]
    assert line.seating_torque_nm == 500 and line.seating_thrust_kn == 100 and line.number_of_turns == 30
    ready.match()
    best = ready.chosen("1")
    # 요구 500 × 1.2 = 600 N·m, 추력 120 kN, 30 turns · 60초 ±50% → 30–90 s (60 Hz)
    # MA03 2.2 kW 43 rpm: 616 N·m · 41.9초 · 3,147,000원 — MA02는 600 N·m이 안 된다
    assert best.label == "MA03 2.2kW 43rpm"
    assert best.rank == "1" and best.rank_price == 3147000
    assert best.values["StrokeTimeResult"] == pytest.approx(30 / 43 * 60)
    assert best.values["ResultantThrustResult"] == pytest.approx(100 * 616 / 500)
    assert ready.line_status("1") == "⚠ Check"


def test_choose_configure_and_datasheet(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102", "I": 120, "K": None, "M": None}]), "two.xlsx")
    ready.match()
    ready.select("1", "MA03 2.2kW 43rpm")
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm"
    ready.set_options("1", {"PCU"})
    final = ready.final("1")
    assert final.name == "MA03/F16/2.2kW/43RPM/MODULATING"
    assert final.cost.total == 3147000 + 200000
    prop = ready.proposal("1")
    assert prop["multiplier"] == 1.25 and prop["proposal"] == round((3147000 + 200000) * 1.25)

    wb = load_workbook(BytesIO(ready.datasheet()))
    ws = wb["Table"]
    assert ws["A6"].value == "Line ID" and ws["W6"].value == "Matching result"
    assert ws["W7"].value == "MA03 F16 2.2kW 43rpm" and ws["AL7"].value == 616
    assert ws["B8"].value == "GV-102" and ws["W8"].value                       # 둘째 줄(추력 없음 → non-thrust)도 채운다
    internal = wb["Item & price"]
    assert internal["A1"].value.startswith("Internal — do not send")
    assert [c.value for c in internal[3]][:5] == ["Line ID", "Valve tag", "Status", "Matching result", "Item name"]
    assert (internal["E4"].value, internal["I4"].value, internal["J4"].value) == \
        ("MA03/F16/2.2kW/43RPM/MODULATING", 1.25, round((3147000 + 200000) * 1.25))   # Item name · 배수 · 제안가


def test_rank_price_is_sizing_items_only(ready: SizingSession) -> None:
    """순위 가격 = 액추에이터(크기 × kW) + 기어 — 사이징 물건만이다(사용자 결정 2026-12-02). 옵션은 Product options에서
    붙는다: Modulating → PCU, 500–600 V → HV600 (Options.added_when). 옵션 가격이 없어도(HV600) 순위는 가격 순으로 돈다.
    Item 원가 · 견적에는 옵션이 들어가고, 가격이 없는 옵션이 있으면 견적은 미확인이다."""
    def sizing_items(e) -> float:
        return ready.prices.cost(Bom(e.speed.size, e.speed.motor_kw, e.gearbox.name if e.gearbox else None)).total

    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.apply_settings(ready.settings.with_(duty="Modulating"))
    ready.match()
    best = ready.chosen("1")
    assert best.rank_price == sizing_items(best)
    assert ready.selected_options("1") == {"PCU"} and "MODULATING" in ready.final("1").name.split("/")
    assert ready.final("1").cost.total == best.rank_price + 200000                       # 최종 원가에는 PCU가 붙는다
    ready.apply_settings(ready.settings.with_(duty="Isolating", voltage_v=500.0))
    ready.match()
    hv = ready.chosen("1")
    assert hv.rank_price == sizing_items(hv)                                              # 미확인이 아니다
    assert "HV600" in ready.selected_options("1")
    quote = ready.quote("1")
    assert quote.cost.total is None and quote.unit_price is None and "HV600" in quote.cost.missing    # HV600 가격 행 없음


def test_run_discards_results_when_inputs_change_meanwhile(ready: SizingSession) -> None:
    """계산(스레드)하는 동안 설정이 바뀌면 섞인 결과를 들여놓지 않는다. 다시 누르면 새 설정으로 계산한다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    original = ready._price_of

    def meddle(m):  # 다른 탭에서 Batch settings를 바꾼 것처럼
        ready.apply_settings(ready.settings.with_(voltage_v=415.0, frequency_hz="50"))
        return original(m)

    ready._price_of = meddle
    assert ready.match() is False and ready.results == {}
    ready._price_of = original
    assert ready.match() is True and ready.chosen("1").values["PowerSupplyName"] == "415-3-50"


def test_select_an_alternative(ready: SizingSession) -> None:
    """Matched에서 고른 대안이 그 줄의 Matching result가 된다 — 1순위가 아니면 Alt.. 대안이 바뀌면 Product options는
    기본으로 돌아간다. 이미 고른 것을 다시 고르면 아무것도 바뀌지 않고, 그 줄의 Matched에 없는 이름은 고르지 않는다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm" and not ready.is_alternative("1")
    ready.set_options("1", {"PCU"})
    ready.select("1", "MA03 2.2kW 43rpm")
    assert ready.selected_options("1") == {"PCU"}
    ready.select("1", "MA03 3.7kW 43rpm")
    assert ready.chosen("1").label == "MA03 3.7kW 43rpm" and ready.is_alternative("1")
    assert ready.selected_options("1") == set()                                       # Isolating · 380 V → 기본 옵션 없음
    with pytest.raises(ValueError, match="Matched 결과에 없음"):
        ready.select("1", "MA99 9kW 1rpm")


def test_automatic_options_follow_the_line_after_a_person_changed_the_options(ready: SizingSession) -> None:
    """줄에는 사람이 더한 것 · 뺀 것만 적어 둔다 — 자동 옵션(요구가 붙이는 것)은 늘 지금의 요구로 다시 계산한다.
    옵션을 한 번 누른 뒤에 Duty를 Modulating으로 바꿔도 PCU가 붙고, 자동 옵션을 빼면 Problems에 적힌다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    ready.set_options("1", {"EXP"})                                                   # 사람이 EXP를 더했다
    assert ready.project.options["1"] == {"add": ["EXP"], "remove": []}
    ready.set_input("1", "duty", "Modulating")
    ready.match()
    assert ready.selected_options("1") == {"EXP", "PCU"}                              # 나중에 바꾼 Duty의 PCU가 붙는다
    assert not any("빠져 있다" in p for p in ready.final("1").problems)
    ready.set_options("1", {"EXP"})                                                   # 자동으로 붙은 PCU를 뺐다
    assert ready.project.options["1"] == {"add": ["EXP"], "remove": ["PCU"]}
    assert "PCU: 이 줄의 요구(Duty Modulating)로 추가되는 옵션이 빠져 있음" in ready.final("1").problems
    ready.set_options("1", {"PCU"})                                                   # 자동 옵션과 같아지면 적어 둘 것이 없다
    assert "1" not in ready.project.options and ready.selected_options("1") == {"PCU"}


def test_apply_to_all_carries_what_was_added_or_removed_not_the_whole_list(ready: SizingSession) -> None:
    """[Apply to all]은 그 줄에서 사람이 더한 것 · 뺀 것을 옮긴다 — 다른 줄의 요구가 붙인 옵션(PCU)을 지우지 않는다."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}, {**GATE, "A": 3, "B": "GV-103"}]), "three.xlsx")
    ready.set_input("2", "duty", "Modulating")
    ready.match(["1", "2"])                                                           # 줄 3은 Match하지 않았다
    assert ready.selected_options("1") == set() and ready.selected_options("2") == {"PCU"}
    ready.set_options("1", {"EXP"})
    ready.apply_options_to_all("1")
    assert ready.selected_options("1") == {"EXP"} and ready.selected_options("2") == {"EXP", "PCU"}
    assert "3" not in ready.project.options                                           # Matching result가 없는 줄은 그대로


def test_option_lists_of_an_older_batch_file_are_used_as_they_are(ready: SizingSession) -> None:
    """v2 배치 파일의 옵션은 고른 옵션 전체 목록이다 — 그 목록 그대로 열리고, 옵션을 다시 고르면 더한 것 · 뺀 것으로 적힌다."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")
    old = {**ready.project.to_json(), "version": 2, "options": {"1": ["EXP"], "2": ["PCU"]}}
    s = SizingSession(project=Project.from_json(old), persist=False)
    s.match()
    assert s.selected_options("1") == {"EXP"} and s.final("1").options == ("EXP",)
    s.set_options("1", {"EXP", "PCU"})
    assert s.project.options == {"1": {"add": ["EXP", "PCU"], "remove": []}, "2": ["PCU"]}
    s.apply_options_to_all("2")                                                       # 옛 목록도 더한 것 · 뺀 것으로 옮긴다
    assert s.project.options == {"1": {"add": ["PCU"], "remove": []}, "2": {"add": ["PCU"], "remove": []}}
    assert Project.from_json(s.project.to_json()).options == s.project.options        # 새 꼴은 지금 판으로 저장 · 다시 열린다
    with pytest.raises(ValueError, match="상위 버전"):                                  # 옛 도구는 더 새 판의 파일을 열지 않는다
        assert s.project.to_json()["version"] == VERSION and Project.from_json({**s.project.to_json(), "version": VERSION + 1})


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


def test_a_setting_cell_is_read_the_same_way_from_the_grid_the_form_and_excel(ready: SizingSession) -> None:
    """설정 한 칸의 검증은 한 곳이다(setting_input) — 목록은 쉼표 · |, 계열 칸의 All = 빈 목록, 참 · 거짓은 Yes · No,
    고를 값은 대소문자를 가리지 않는다. 고를 수 없는 값은 말없이 기본값이 되지 않는다."""
    from sizing.domain.requirement import InputError, setting_input
    assert setting_input("gearbox_ranges", "SBWG | SB-V, SB-VH") == ["SBWG", "SB-V", "SB-VH"]
    assert setting_input("gearbox_ranges", "all") == [] and setting_input("actuator_ranges", ["MA"]) == ["MA"]
    assert [setting_input("allow_adaption", v) for v in (True, "Yes", "no", 1.0, "FALSE")] == [True, True, False, True, False]
    assert (setting_input("frequency_hz", 60.0), setting_input("duty", "modulating"), setting_input("voltage_v", "1,000")) ==         ("60", "Modulating", 1000.0)
    for name, value in (("phase", 2), ("frequency_hz", 55), ("allow_adaption", "maybe"), ("voltage_v", True),
                        ("coupling_type", "flange"), ("max_rim_pull_n", 5)):
        with pytest.raises(InputError):
            setting_input(name, value)
    ready.import_batch(batch_bytes([GATE]), "one.xlsx")
    with pytest.raises(InputError, match="줄마다 덮어쓸 수 있는 항목이 아님"):
        ready.set_input("1", "coupling_type", "thrust")                               # 배치 공통으로만 정한다
    ready.edit_cell("1", "gearbox_ranges", "All")                                     # Batch settings와 같다(모든 기어 계열)
    assert ready.line_inputs("1") == {}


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
    with pytest.raises(ValueError, match="숫자 아님"):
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
    assert ready.notices == ["Line 1: 선택한 대안(MA03 3.7kW 43rpm)이 새 결과에 없어 1순위로 되돌림"]


GEARED = {**GATE, "I": 2000, "K": 300, "Q": 120}   # Requires gearbox Yes → MA03 2.2kW 72.5rpm / SB-V4M (출력 플랜지 F35 · F30 · F25)


def geared(ready: SizingSession) -> SizingSession:
    ready.import_batch(batch_bytes([GEARED]), "gear.xlsx")
    ready.set_input("1", "requires_gearbox", "Yes")
    ready.match()
    return ready


def test_the_flange_of_a_gear_combination_is_changed_in_product_options(ready: SizingSession) -> None:
    """기어가 내는 출력 플랜지가 둘 이상이면 엔진이 기본을 하나 정하고(한도 안의 가장 작은 것), Product options의 Flange에서 다른 것으로
    바꾼다(사용자 결정 2026-12-15). 바꾸면 그 줄의 Matching result가 그 플랜지로 다시 평가한 것이 된다 — 이름 · 품명 · Flange 값 ·
    Flange rating · 경고 수 · 데이터시트가 따라온다. 순위 · Alt.는 그대로다. 기본을 고르면 저장하지 않는다."""
    s = geared(ready)
    m = s.chosen("1")
    assert (m.label, m.name, m.rank) == ("MA03 2.2kW 72.5rpm / SB-V4M", "MA03 F16 2.2kW 72.5rpm / SB-V4M F35", "1")
    assert s.final("1").name == "MA03/F16/2.2kW/72.5RPM/ON-OFF/SB-V4M/F35" and s.batch_rows()[0]["warnings"] == "⚠ 1"
    o = s.product_options("1")
    assert (o["flanges"], o["flange"], o["flange_fixed"]) == ({"F35": "F35 (default)", "F30": "F30 ⚠", "F25": "F25 ⚠"}, "F35", False)
    assert o["flange_notes"] == [
        {"text": "F35: 정격 2531 ≤ 한도 5000 N·m · Resultant thrust 379.6 ≤ 한도 700 kN (ISO 5210)", "warn": False},
        {"text": "F30: 정격 2531 > 한도 2500 ≥ 요구 2400.0 N·m · 요구 추력 360.0 > 한도 325 kN (ISO 5210)", "warn": True},
        {"text": "F25: 요구 2400.0 > 한도 1200 N·m · 요구 추력 360.0 > 한도 200 kN (ISO 5210)", "warn": True}]
    d = s.line_detail("1")
    assert {r["label"]: r["value"] for r in d["performance"][0]["rows"]}["Flange"] == "F35 — 다른 플랜지: F30 · F25"
    assert [(c["status"], c["message"]) for c in d["checks"] if c["name"] == "Flange rating"] == [   # 쓰지 않을 플랜지의 줄은 나오지 않는다
        ("✅ OK", "F35: 정격 2531 ≤ 한도 5000 N·m · Resultant thrust 379.6 ≤ 한도 700 kN (ISO 5210)")]

    s.set_flange("1", "F30")
    m = s.chosen("1")
    assert (m.label, m.name, m.rank) == ("MA03 2.2kW 72.5rpm / SB-V4M", "MA03 F16 2.2kW 72.5rpm / SB-V4M F30", "1")
    assert not s.is_alternative("1") and s.project.flanges == {"1": "F30"}
    assert s.final("1").name == "MA03/F16/2.2kW/72.5RPM/ON-OFF/SB-V4M/F30"
    d, row = s.line_detail("1"), s.batch_rows()[0]
    assert [(c["status"], c["message"]) for c in d["checks"] if c["name"] == "Flange rating"] == [
        ("⚠ Check", "F30: 정격 2531 > 한도 2500 ≥ 요구 2400.0 N·m · 요구 추력 360.0 > 한도 325 kN (ISO 5210) — 밸브메이커에 밸브 플랜지 확인 필요")]
    assert (row["matching_result"], row["flange_name"], row["warnings"]) == ("MA03 F16 2.2kW 72.5rpm / SB-V4M F30", "F30", "⚠ 2")
    assert {r["label"]: r["value"] for r in d["performance"][0]["rows"]}["Flange"] == "F30 — 다른 플랜지: F35 · F25"
    assert d["options"]["flange"] == "F30" and d["matched"][0]["matching_result"].endswith("SB-V4M F35")   # 대안 표는 기본 플랜지다
    table = load_workbook(BytesIO(s.datasheet()))["Table"]
    assert table["W7"].value == "MA03 F16 2.2kW 72.5rpm / SB-V4M F30" and s.result_lines()[0]["matching_result"] == table["W7"].value

    s.set_flange("1", "F35")                                                              # 기본으로 — 저장하지 않는다
    assert s.project.flanges == {} and s.chosen("1").name.endswith("SB-V4M F35") and s.batch_rows()[0]["warnings"] == "⚠ 1"
    with pytest.raises(ValueError, match="선택할 수 있는 플랜지가 아님"):
        s.set_flange("1", "F99")


def test_a_flange_whose_limit_is_not_known_is_marked_and_warns_when_picked(ready: SizingSession) -> None:
    """규격 한도를 모르는 플랜지(F20 — `Flanges`에 행이 없다)는 고를 수 있지만 선택지에 ⚠가 붙고, 고르면 Flange rating이 ⚠다 —
    비교하지 못한 플랜지가 경고 없이 나가지 않는다(2026-12-19). 기본으로는 고르지 않는다."""
    s = geared(ready)
    s.update_line("1", "seating_torque_nm", 500)                                          # 1순위가 SB-V2HM이 된다 — F25 · F20
    s.match()
    assert s.chosen("1").name == "MA01 F10 0.75kW 56rpm / SB-V2HM F25"
    o = s.product_options("1")
    assert o["flanges"] == {"F25": "F25 (default) ⚠", "F20": "F20 ⚠"}
    assert o["flange_notes"][1] == {"text": "F20: 규격 한도 미확인 (ISO 5210)", "warn": True}
    s.set_flange("1", "F20")
    m, d = s.chosen("1"), s.line_detail("1")
    assert (m.name, m.status.english) == ("MA01 F10 0.75kW 56rpm / SB-V2HM F20", "Check")
    assert [(c["status"], c["message"]) for c in d["checks"] if c["name"] == "Flange rating"] == [
        ("⚠ Check", "F20: 규격 한도 미확인 (ISO 5210) — 플랜지 한도 확인 필요")]
    assert "Flange rating" in [c.name for c in m.warnings] and s.batch_rows()[0]["flange_name"] == "F20"


def test_the_picked_flange_goes_back_to_the_default_with_another_combination_or_a_new_result(ready: SizingSession) -> None:
    """고른 플랜지는 고른 조합의 것이다(SST Product options처럼) — 다른 대안을 고르면 기본으로 돌아간다. 다시 Match해 그 조합이 그 플랜지를
    내지 않게 되거나 줄의 Flange가 플랜지를 정하면 지우고 알린다. 같은 조합으로 다시 나오면 그대로다. 배치 파일에 남아 다시 열어도 그대로다."""
    s = geared(ready)
    s.set_flange("1", "F30")
    again = SizingSession(project=Project.load(s.project.path))                           # 저장 → 다시 열기
    again.match()
    assert again.project.flanges == {"1": "F30"} and again.chosen("1").name == "MA03 F16 2.2kW 72.5rpm / SB-V4M F30"
    s.match()                                                                             # 같은 조합으로 다시 나왔다
    assert s.project.flanges == {"1": "F30"} and s.notices == []
    s.update_line("1", "seating_torque_nm", 500)                                          # 1순위가 SB-V2HM이 된다 — F25 · F20뿐이다
    s.match()
    assert s.chosen("1").gearbox.name == "SB-V2HM" and s.project.flanges == {}
    assert s.notices == ["Line 1: 선택한 플랜지(F30)를 기본으로 되돌림 — SB-V2HM에 없는 플랜지"]
    s.notices.clear()
    s.update_line("1", "seating_torque_nm", 2000)
    s.match()
    s.set_flange("1", "F30")
    other = s.results["1"].matches[1].label
    s.select("1", other)                                                                  # 다른 조합 → 기본 플랜지
    assert s.project.flanges == {} and s.chosen("1").label == other
    s.select("1", "MA03 2.2kW 72.5rpm / SB-V4M")
    s.set_flange("1", "F30")
    s.set_input("1", "output_flange", "F35")                                              # 줄에 Flange를 적었다 — 그 플랜지로 정해진다
    s.match()
    o = s.product_options("1")
    assert (o["flanges"], o["flange"], o["flange_fixed"]) == ({}, "F35", True) and s.project.flanges == {}
    assert s.notices == ["Line 1: 선택한 플랜지(F30)를 기본으로 되돌림 — 줄의 Flange가 플랜지를 결정"]
    with pytest.raises(ValueError, match="선택할 수 있는 플랜지가 아님"):
        s.set_flange("1", "F30")


def test_a_stored_handwheel_does_not_ride_on_to_a_model_that_lacks_it(ready: SizingSession) -> None:
    """핸들은 고른 모델의 것이다 — 다시 Match해서 1순위 모델이 바뀌면 새 모델에 없는 핸들은 지우고 알린다. 말없이 그 모델에 없는
    핸들이 데이터시트에 찍히지 않는다. 배치 파일에 남아 있던 값도 최종 모델이 싣지 않고 Problems에 적는다."""
    ready.import_batch(batch_bytes([{**GATE, "I": 300}]), "gate.xlsx")
    ready.match()
    assert ready.chosen("1").model.size == "MA02"                                       # 사이드(표준) · 탑 핸들이 있다
    ready.set_handwheel("1", "top")
    assert ready.final("1").handwheel == "top" and ready.product_options("1")["handwheel"] == "top"
    ready.match()                                                                     # 같은 모델로 다시 나오면 그대로다
    assert ready.project.handwheels == {"1": "top"} and ready.notices == []
    ready.update_line("1", "seating_torque_nm", 500)                                  # → MA03: 사이드 핸들뿐이다
    ready.match()
    assert ready.chosen("1").model.size == "MA03" and ready.project.handwheels == {}
    assert ready.notices == ["Line 1: 선택한 핸드휠(top)은 MA03에 없어 표준 핸드휠로 되돌림"]
    assert ready.final("1").handwheel is None and ready.product_options("1")["handwheel"] == "side"
    assert "HandwheelType" not in output_values(ready.sheet_line("1"))                # 데이터시트 AG열은 빈 칸이다
    ready.project.handwheels["1"] = "top"                                             # 옛 배치 파일에 남아 있던 값
    final = ready.final("1")
    assert final.handwheel is None and final.problems[-1] == "Handwheel top: MA03에 없는 핸드휠 — 포함하지 않음"
    assert ready.product_options("1")["handwheel"] == "side"


def test_a_control_type_card_that_left_the_master_is_a_problem_not_a_silent_drop(ready: SizingSession) -> None:
    """배치에 저장된 Control type 카드가 원본 Options에서 사라지면 옵션은 붙지 않는다 — 말없이 빠지지 않고 Problems에 적힌다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.project.settings = ready.settings.with_(option_cards=("PCU", "GONE"))       # 저장한 뒤에 원본에서 GONE이 사라졌다
    ready.match()
    final = ready.final("1")
    assert final.options == ("PCU",)
    assert "GONE: Control type으로 선택한 옵션이 마스터 데이터 Options에 없음 — 추가하지 못함" in final.problems


def test_applying_settings_that_did_not_change_keeps_the_results(ready: SizingSession) -> None:
    """Batch settings [Apply] — 설정이 그대로면(머리말만 바뀌었으면) 결과를 지우지 않는다. 설정이 바뀌면 모든 줄을 지운다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    ready.apply_settings(ready.settings, {"customer": "고객A", "quote_number": "Q-7"})
    assert ready.line_status("1") == "⚠ Check" and ready.project.customer == "고객A"
    form, sf = ready.settings_form()
    ready.apply_settings_form(form, sf)                                               # 폼이 보인 기본 선택 계열이 배치에 적힌다
    assert ready.settings.actuator_ranges == ("MA",) and ready.line_status("1") == "Not sized"
    ready.match()
    ready.apply_settings_form(*ready.settings_form())                                 # 아무것도 고치지 않고 [Apply]
    assert ready.line_status("1") == "⚠ Check"
    ready.apply_settings(ready.settings.with_(voltage_v=415.0))
    assert ready.line_status("1") == "Not sized"


def test_a_batch_that_cannot_be_recomputed_still_opens(ready: SizingSession, monkeypatch) -> None:
    """저장된 배치를 다시 계산하다 깨져도 앱은 뜬다 — 줄은 Not sized로 남고 까닭을 알린다(화면은 처음 뜰 때 이 길을 지난다)."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")

    def broken(self, line_ids=None, wait=False):
        raise RuntimeError("boom")

    monkeypatch.setattr(SizingSession, "match", broken)
    again = SizingSession.resume()
    assert [ln.line_id for ln in again.project.lines] == ["1"] and again.line_status("1") == "Not sized"
    assert again.notices == ["저장된 결과를 다시 계산하지 못함 (RuntimeError: boom) — 줄은 Not sized로 표시"]


def test_a_new_batch_that_cannot_be_saved_leaves_the_open_batch(ready: SizingSession, monkeypatch) -> None:
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    before = ready.project

    def refused(self, folder=None):
        raise PermissionError("locked")

    monkeypatch.setattr(Project, "save", refused)
    with pytest.raises(PermissionError):
        ready.new_project("다음 배치")
    assert ready.project is before and [ln.line_id for ln in ready.project.lines] == ["1"]


def test_match_is_blocked_while_the_master_changed_on_disk_or_the_batch_file_has_errors(tmp_path) -> None:
    """[Match]는 읽은 뒤 원본 파일이 바뀌었을 때(다시 읽기 전)와 가져온 Batch 파일에 고칠 것이 있을 때 막힌다 — 이유를 돌려준다."""
    import os
    import shutil

    from tests.conftest import EXAMPLE_MASTER
    target = shutil.copytree(EXAMPLE_MASTER, tmp_path / "master")
    s = SizingSession(master_dir=target)
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert s.match_blocked() is None and s.match()
    stat = (target / "sizing.xlsx").stat()
    os.utime(target / "sizing.xlsx", ns=(stat.st_atime_ns, stat.st_mtime_ns + 5_000_000_000))    # 엑셀에서 저장했다
    assert s.data_state == "⚠" and "sizing.xlsx" in s.match_blocked() and "Reload" in s.match_blocked()
    with pytest.raises(RuntimeError, match="Reload"):
        s.match()
    s.reload_master()
    assert s.data_state == "✓" and s.results == {} and s.match()                                  # 다시 읽으면 결과를 버리고 풀린다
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
    assert ready.batch_rows()[0]["seating_torque_nm"] == 50                              # 격자는 파일에 적힌 단위 그대로 보인다
    ready.apply_settings_form(*ready.settings_form())
    assert ready.project.header["created"] == "2026-12-01" and ready.settings.units.torque == "kgf.m"


def test_a_kgfm_batch_is_shown_and_entered_in_kgfm(ready: SizingSession) -> None:
    """Batch 단위가 kgf·m · kgf이면 격자 머리 · 값 · Matched · 성능 패널 · 사유 글이 그 단위다. 격자 칸도 그 단위로 받는다.
    저장과 계산은 안쪽 단위(N·m · kN)라 Matching result · 순위는 N·m 배치와 같다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    nm, nm_sheet = ready.chosen("1"), load_workbook(BytesIO(ready.datasheet()))["Table"]
    ready.apply_settings(ready.settings.with_(units=Units(torque="kgf.m", force="kgf")))   # 값은 그대로, 보이는 단위만 바뀐다
    assert ready.project.lines[0].seating_torque_nm == 500 and ready.results == {}
    heads = {c["field"]: c["header"] for c in ready.grid_columns("All")}
    assert (heads["seating_torque_nm"], heads["seating_thrust_kn"], heads["rated_torque"], heads["stroke_length_mm"]) ==         ("Torque (kgf·m)", "Thrust (kgf)", "Torque (kgf·m)", "Length (mm)")
    assert dict(ready.matched_columns())["torque"] == "Torque (kgf·m)"
    ready.match()
    best, row, d = ready.chosen("1"), ready.batch_rows()[0], ready.line_detail("1")
    assert (best.label, best.rank, best.status, best.values["CbRatedTorque"]) == (nm.label, nm.rank, nm.status, 616)
    assert (row["seating_torque_nm"], row["seating_thrust_kn"], row["rated_torque"], row["rated_thrust"]) ==         (51.0204, 10204.1, 62.86, 16327.0)
    assert d["matched"][0]["torque"] == 62.86
    output = {r["label"]: r["value"] for r in d["performance"][0]["rows"]}
    assert (output["Rated torque"], output["Rated thrust"]) == ("62.86 kgf·m", "16,327 kgf")
    assert output["Torque switch setting (min)"] == "61.22 kgf·m · 97.4 %"               # 600 N·m — 토크는 Batch 단위, %는 그대로
    said = [c["message"] for c in d["checks"]] + [t["result"] for t in d["trace"]]
    assert "62.9 ≥ 61.22 kgf·m" in said and "베이스 16326.5 ≥ 12245 kgf" in said
    assert not any("N·m" in text or "kN" in text for text in said)
    sheet = load_workbook(BytesIO(ready.datasheet()))["Table"]                             # 데이터시트: Batch 단위 값, 같은 결과
    assert (sheet["W2"].value, sheet["I7"].value, sheet["W7"].value) == ("kgf.m", 51.02, nm_sheet["W7"].value)
    ready.edit_cell("1", "seating_torque_nm", 10)                                          # 10 kgf·m = 98 N·m
    ready.edit_cell("1", "seating_thrust_kn", 1000)                                        # 1000 kgf = 9.8 kN
    ready.edit_cell("1", "number_of_turns", 25)                                            # 단위 없는 칸은 그대로
    line = ready.project.lines[0]
    assert (line.seating_torque_nm, line.seating_thrust_kn, line.number_of_turns) == (pytest.approx(98.0), pytest.approx(9.8), 25)
    assert ready.batch_rows()[0]["seating_torque_nm"] == 10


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




def test_shared_session_is_one_per_app_home(app_home, tmp_path, monkeypatch) -> None:
    """화면은 창마다 resume(다시 계산)하지 않고 앱 홈 하나에 세션 하나를 쓴다."""
    first = SizingSession.shared()
    assert SizingSession.shared() is first
    monkeypatch.setenv("ACTUATOR_SIZING_HOME", str(tmp_path / "other"))
    assert SizingSession.shared() is not first


def test_project_file_round_trip(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    ready.select("1", "MA03 3.7kW 43rpm")                                             # 대안을 골랐다
    path = ready.save()
    from sizing.project import Project
    again = SizingSession(project=Project.load(path))
    again.match()
    assert again.chosen("1").label == "MA03 3.7kW 43rpm" and again.is_alternative("1")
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
    s.apply_settings(s.settings)                                                      # 같은 설정 → 쓰지 않는다
    assert writes == []
    s.apply_settings(s.settings.with_(voltage_v=415.0))
    assert len(writes) == 1
    s.save()
    assert len(writes) == 1


def test_clearing_the_customer_in_batch_settings_clears_it(ready: SizingSession) -> None:
    """고객은 머리말 한 곳이다 — 폼에서 지우면 화면 · 가격(고객 배수) · 견적서가 모두 고객 없음으로 간다."""
    ready.apply_settings(ready.settings, {"customer": "고객A"})
    form, sf = ready.settings_form()
    assert form["customer"] == "고객A" and ready.project.customer == "고객A"
    form["customer"] = ""
    ready.apply_settings_form(form, sf)
    assert ready.project.customer is None and ready.settings_form()[0]["customer"] == ""


def test_the_safety_factor_table_lists_every_turn_type() -> None:
    assert set(TURNS) == set(TURN_TYPES) and len(TURNS) == len(TURN_TYPES)


def test_settings_form_round_trip() -> None:
    """Batch settings 폼 ↔ Settings 바꾸기는 서비스가 한다 — 화면은 묶기만 한다. 폼을 그대로 적용하면 설정이 그대로다."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(voltage_v=440.0, option_cards=("PCU",), output_flange="F10"), {"quote_number": "Q-1", "customer": "고객A"})
    form, sf = s.settings_form()
    assert (form["voltage_v"], form["option_cards"], form["quote_number"], form["customer"]) == (440.0, ["PCU"], "Q-1", "고객A")
    before = s.settings
    s.apply_settings_form(form, sf)
    assert s.settings == before.with_(actuator_ranges=s.catalog.default_ranges()) and s.project.customer == "고객A"
    assert form["actuator_ranges"] == ["MA"]                                          # 비워 둔 계열은 원본의 기본 선택(MA)으로 보인다
    choices = s.settings_choices()
    assert 380.0 in choices["voltages"] and "PCU" in choices["option_cards"] and "F14" in choices["flanges"]


def test_the_settings_form_shows_and_takes_the_rim_pull_in_the_batch_unit() -> None:
    """Max. rim pull 칸은 Batch 림풀 단위를 따른다(저장은 N). 숫자를 고치지 않았으면 저장된 값이 그대로다 — 반올림해 보인 값을
    다시 읽어 값이 흔들리지 않고, 단위만 바꾸면 같은 힘을 새 단위로 보인다."""
    s = SizingSession()
    s.apply_settings(s.settings.with_(units=Units(rim_pull="kgf"), max_rim_pull_n=400.0))
    form, sf = s.settings_form()
    assert form["max_rim_pull"] == 40.8163 and "max_rim_pull_n" not in form            # 400 N = 40.8163 kgf
    s.apply_settings_form(form, sf)
    assert s.settings.max_rim_pull_n == 400.0
    s.apply_settings_form({**form, "max_rim_pull": 50}, sf)
    assert s.settings.max_rim_pull_n == pytest.approx(490.0)                           # 50 kgf
    form, sf = s.settings_form()
    s.apply_settings_form({**form, "u_rim": "N"}, sf)                                  # 단위만 바꿨다 — 같은 힘이다
    assert s.settings.max_rim_pull_n == pytest.approx(490.0) and s.settings_form()[0]["max_rim_pull"] == 490.0
    s.apply_settings_form({**s.settings_form()[0], "max_rim_pull": None}, sf)
    assert s.settings.max_rim_pull_n is None
    with pytest.raises(InputError, match=r"Max. rim pull \(kgf\): 0 이상"):
        s.apply_settings_form({**s.settings_form()[0], "u_rim": "kgf", "max_rim_pull": -5}, sf)
    assert s.settings_choices()["units"] == {"length": ["mm", "in"], "mass": ["kg", "lb"], "force": ["kN", "kgf", "lbf"],
                                             "rim_pull": ["N", "kgf", "lbf"], "torque": ["Nm", "kgf.m", "lbf.ft"]}


def test_only_one_match_runs_at_a_time(ready: SizingSession, monkeypatch) -> None:
    """[Match]는 한 번에 하나만 돈다 — 도는 중에 또 부르면 RuntimeError이고, 도는 중인지는 `matching`으로 안다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    seen = []

    def price(m):
        if not seen:
            seen.append(ready.matching)
            with pytest.raises(RuntimeError, match="Match 실행 중"):
                ready.match()
        return None

    monkeypatch.setattr(ready, "_price_of", price)
    assert ready.matching is False and ready.match() is True
    assert seen == [True] and ready.matching is False and ready.line_status("1") != "Not sized"
    monkeypatch.setattr(ready, "requirement", lambda line_id: 1 / 0)                  # 계산이 깨져도 잠금은 풀린다
    with pytest.raises(ZeroDivisionError):
        ready.match()
    assert ready.matching is False


def test_opening_a_batch_waits_for_a_running_match(ready: SizingSession, monkeypatch) -> None:
    """Match가 도는 중에 배치를 열면(Home의 [Open]을 두 번 눌러도 같다) 다시 계산은 그 Match가 끝나기를 기다린다 —
    "Match 실행 중"을 실패로 받아 모든 줄을 Not sized로 두고 "다시 계산하지 못함"을 알리지 않는다.
    도는 Match는 배치가 바뀐 것을 줄마다 보고 일찍 멈춘다(그 결과는 들여놓지 않는다)."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "gate.xlsx")
    path = str(ready.project.path)
    ready.new_project("다른 배치")                                                      # 연 배치와 다른 배치여야 다시 읽는다
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "other.xlsx")
    original, started, go, priced = ready._price_of, threading.Event(), threading.Event(), []

    def slow(m):
        priced.append(threading.current_thread().name)
        started.set()
        go.wait(5)
        return original(m)

    monkeypatch.setattr(ready, "_price_of", slow)
    outcome = {}
    running = threading.Thread(target=lambda: outcome.update(match=ready.match()), name="match")   # 화면의 [Match]
    running.start()
    assert started.wait(5) and ready.matching
    opening = threading.Thread(target=ready.open_project, args=(path,), name="open")
    opening.start()
    time.sleep(0.3)                                                                    # 여는 쪽이 도는 Match를 만난다
    go.set()
    running.join(10)
    opening.join(10)
    assert not running.is_alive() and not opening.is_alive() and not ready.matching
    assert outcome == {"match": False}                                                 # 옛 배치의 결과는 버린다
    assert ready.notices == [] and [ready.line_status(i) for i in ("1", "2")] == ["⚠ Check", "⚠ Check"]
    assert "match" in priced and priced.count("match") < priced.count("open")          # 버려질 계산은 첫 줄에서 멈췄다


def test_import_errors_leave_with_the_last_line(ready: SizingSession) -> None:
    """가져온 파일의 오류는 줄이 남아 있는 동안 [Match]를 막는다(엑셀을 고쳐 다시 가져온다). 줄을 모두 지우면 그 파일의
    오류 · 알림 · 파일 이름도 지운다 — 이제 없는 줄의 오류가 손으로 넣는 새 줄을 막지 않는다."""
    ready.import_batch(batch_bytes([{**GATE, "C": None}, {**GATE, "A": 2, "I": None}]), "bad.xlsx")
    p = ready.project
    assert ready.match_blocked() and p.batch_errors and p.batch_issues and p.batch_file == "bad.xlsx"
    ready.delete_lines(["2"])
    assert ready.match_blocked() and p.batch_errors                                    # 줄이 남아 있다 — 그대로 막는다
    ready.delete_lines(["1"])
    assert (p.batch_errors, p.batch_issues, p.batch_file) == ([], [], None) and ready.match_blocked() is None
    line_id = ready.add_line()
    ready.edit_cell(line_id, "seating_torque_nm", 500)
    assert ready.match() is True
    assert Project.load(p.path).batch_errors == []                                     # 저장된 배치에도 남지 않는다


def test_the_settings_form_refuses_a_blank_tolerance_and_negative_numbers() -> None:
    """Batch settings 폼의 숫자 칸도 같은 검증을 지난다 — 빈 Tol. %가 0 %가 되거나 음수 안전율이 요구를 음수로 만들지 않는다."""
    s = SizingSession()
    before = s.settings
    for change, where in (({"tol_min": None}, "Tol. − %: 빈 칸"), ({"tol_max": ""}, "Tol. + %: 빈 칸"),
                          ({"voltage_v": -380}, "Voltage (V): 0보다 커야 함"), ({"min_starts_per_hour": -1}, "Starts / hour: 0 이상"),
                          ({"max_rim_pull": -5}, "Max. rim pull (N): 0 이상")):
        form, sf = s.settings_form()
        with pytest.raises(InputError) as err:
            s.apply_settings_form({**form, **change}, sf)
        assert str(err.value).startswith(where)
    form, sf = s.settings_form()
    sf[("Multi", "Isolating")]["seating"] = -20
    with pytest.raises(InputError, match="Safety factor Multi · Isolating seating: 0 이상"):
        s.apply_settings_form(form, sf)
    assert s.settings == before
    form, sf = s.settings_form()
    s.apply_settings_form({**form, "tol_max": -10, "voltage_v": None}, sf)             # 음수 Time +% · 빈 전압은 쓰는 값이다
    assert (s.settings.stroke_time_tolerance_max_pct, s.settings.voltage_v) == (-10.0, None)


def test_quote_is_cost_times_multiplier_times_quantity(ready: SizingSession) -> None:
    """견적 = 최종 원가(액추에이터 + 옵션 + 기어, PriceBook.cost 한 곳) × 고객 배수 → 원 단위, × 수량 = 금액."""
    ready.import_batch(batch_bytes([{**GATE, "C": 3}]), "three.xlsx")
    ready.match()
    q = ready.quote("1")
    assert q.quantity == 3 and q.multiplier == 1.25
    assert q.unit_price == round(q.cost.total * 1.25) and q.amount == q.unit_price * 3
    assert ready.proposal("1")["amount"] == q.amount


# ── Batch 격자 · 아래 패널 (화면이 그대로 그린다) ──
def test_a_real_zero_in_a_result_row_is_not_shown_as_blank() -> None:
    """0 = 실제 0, 빈 칸 = 값 없음 — 결과 줄에서 둘을 섞지 않는다."""
    values = {"RatedTorqueSafetyFactorResult": 0, "ResultantThrustResult": 0.0, "StrokeTimeResult": 0, "CbOutputRPM": 0,
              "CbRatedTorque": 0, "CbRatedThrust": None}
    m = SimpleNamespace(values=values, rank="1", warnings=[], status=SimpleNamespace(text="OK"), label="X", name="X F10", rank_price=None,
                        model=SimpleNamespace(range_name="MA"), gearbox=None, speed=SimpleNamespace(motor_kw=0.2))
    row = match_row(m, Units())
    assert [row[k] for k in ("pct_seating", "resultant_thrust", "stroke_time", "output_rpm", "torque", "thrust")] == [0, 0, 0, 0, 0, None]
    assert (row["matching_result"], row["key"]) == ("X F10", "X")                         # 보이는 이름과 고를 때 넘기는 이름


def test_grid_columns_follow_the_four_views(ready: SizingSession) -> None:
    """열 보기 넷: Input(밸브 값 + 줄 설정) · Result(결과) · Warnings(경고 이름마다 한 열) · All. 줄 열(Line ID · Status · Warnings ·
    Alternatives)과 Valve tag · Matching result는 모든 보기에서 왼쪽에 고정된다. 묶음 머리는 SST HeaderText 이름이다."""
    assert VIEWS == ("Input", "Result", "Warnings", "All")
    kinds = {}
    for view in VIEWS:
        cols = ready.grid_columns(view)
        assert [c["field"] for c in cols if c["pinned"]] == ["line_id", "status", "warnings", "alternatives", "valve_tag",
                                                              "matching_result"]
        kinds[view] = {c["kind"] for c in cols if not c["pinned"]}
    assert kinds == {"Input": {"valve", "input"}, "Result": {"result"}, "Warnings": {"warning"},
                     "All": {"valve", "input", "result", "warning"}}
    warnings = [c for c in ready.grid_columns("Warnings") if not c["pinned"]]
    assert [c["header"] for c in warnings] == ["Input", *WARNING_NAMES] and not any(c["editor"] or c["group"] for c in warnings)
    assert [c["field"] for c in warnings][:2] == ["w_input", "w_low_torque"] and warnings[-1]["field"] == "w_thrust_compensation_base"
    cols = {c["field"]: c for c in ready.grid_columns("Input")}
    assert (cols["seating_torque_nm"]["group"], cols["seating_torque_nm"]["header"], cols["seating_torque_nm"]["name"]) == \
        ("Seating", "Torque (N·m)", "Seating torque (N·m)")
    assert cols["voltage_v"]["group"] == "Power supply" and cols["voltage_v"]["kind"] == "input"
    assert cols["requires_gearbox"]["choices"] == ["Any", "Yes", "No"] and "F14" in cols["output_flange"]["choices"]
    with pytest.raises(ValueError):
        ready.grid_columns("Everything")


def test_the_grid_the_form_and_the_excel_file_have_the_same_cells() -> None:
    """고칠 수 있는 격자 열 = 입력 폼의 칸 = 입력 엑셀이 이름으로 읽는 열(밸브 값 + 스템 + 줄 설정 — `NAMED_COLUMNS`). 줄 설정은 엑셀과 같은 순서다."""
    editable = [c.field for c in views.GRID_COLUMNS if c.editor]
    form = [name for _, fields in views.FORM for name in fields]
    assert sorted(form) == sorted(editable) and len(set(form)) == len(form)
    excel = [c.key for c in INPUT_COLUMNS if c.key and c.key != "line_id"] + [c.key for c in LINE_COLUMNS + STEM_COLUMNS]
    assert sorted(editable) == sorted(excel) == sorted(c.key for c in NAMED_COLUMNS if c.key != "line_id")
    assert tuple(c.field for c in views.GRID_COLUMNS if c.kind == "input") == LINE_INPUTS


def test_input_form_has_the_grid_cells_and_tells_inherited_from_overridden(ready: SizingSession) -> None:
    """고른 줄의 입력 폼 — 격자와 같은 값. 줄 설정 칸은 물려받았는지 덮어썼는지 알린다. 여럿 고르는 칸은 목록으로 준다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.edit_cell("1", "voltage_v", 415)
    groups = ready.input_form("1")
    assert [g["title"] for g in groups] == ["Valve", "Torque & thrust", "Stroke", "Duty & power supply", "Selection", "Safety factors"]
    cells = {f["field"]: f for g in groups for f in g["fields"]}
    torque = cells["seating_torque_nm"]
    assert (torque["label"], torque["value"], torque["kind"], torque["editor"]) == ("Seating torque (N·m)", 500.0, "valve", "number")
    assert (cells["voltage_v"]["value"], cells["voltage_v"]["overridden"]) == (415.0, True)
    duty = cells["duty"]
    assert (duty["value"], duty["overridden"], duty["choices"]) == ("Isolating", False, ["Isolating", "Modulating"])
    assert cells["actuator_ranges"]["value"] == ["MA"] and cells["gearbox_ranges"]["value"] == []
    assert "PCU" in cells["option_cards"]["choices"] and cells["match_torque_only"]["value"] is False


def test_the_turns_cell_shows_the_turns_computed_from_the_stem(ready: SizingSession) -> None:
    """Turns를 적지 않고 Stroke length · Stem pitch · Stem starts를 넣으면 Turns 칸이 계산값을 보인다(_computed — 흐리게).
    Turns를 적으면 그 값이 먼저다. 스템 칸은 사이징에 드는 값이라 고치면 그 줄의 결과가 지워진다."""
    ready.import_batch(batch_bytes([{**GATE, "O": None, "P": 420}]), "gate.xlsx")
    assert ready.batch_rows()[0]["_computed"] == [] and ready.batch_rows()[0]["number_of_turns"] is None
    ready.edit_cell("1", "stem_pitch_mm", 7)
    ready.edit_cell("1", "stem_starts", 2)
    row = ready.batch_rows()[0]
    assert (row["number_of_turns"], row["stem_pitch_mm"], row["stem_starts"], row["_computed"]) == (30.0, 7.0, 2.0, ["number_of_turns"])
    cells = {f["field"]: f for g in ready.input_form("1") for f in g["fields"]}
    assert (cells["number_of_turns"]["value"], cells["number_of_turns"]["computed"]) == (30.0, True)
    assert (cells["stem_pitch_mm"]["label"], cells["stem_starts"]["label"]) == ("Stem pitch (mm)", "Stem starts")
    assert not cells["stem_pitch_mm"]["computed"] and ready.project.lines[0].number_of_turns is None   # 계산값을 적은 값으로 바꾸지 않는다
    ready.match()
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm" and ready.chosen("1").values["StrokeTimeResult"] == pytest.approx(30 / 43 * 60)
    ws = load_workbook(BytesIO(ready.datasheet()))["Table"]
    assert (ws["O7"].value, ws["P7"].value) == (30, 420)                    # 데이터시트: 사이징에 쓴 Turns와 Lift(Stroke length)
    ready.edit_cell("1", "stem_starts", 1)                                  # 60 turns — 결과를 다시 내야 한다
    assert ready.line_status("1") == "Not sized" and ready.batch_rows()[0]["number_of_turns"] == 60.0
    ready.edit_cell("1", "number_of_turns", 45)
    row = ready.batch_rows()[0]
    assert (row["number_of_turns"], row["_computed"]) == (45.0, [])


def test_a_safety_factor_from_batch_settings_is_shown_greyed_and_written_to_the_datasheet(ready: SizingSession) -> None:
    """줄에 적지 않은 안전율은 Batch settings 안전율 표의 값으로 사이징한다 — 격자 · 폼은 그 값을 흐리게 보이고(_computed),
    데이터시트 S–V열(Requested safety factors)에 그 값이 적힌다. 그 데이터시트를 다시 읽으면 같은 요구 토크가 나온다.
    쓰지 않은 값(Isolating 줄의 Modulating 안전율)은 적지 않는다."""
    valve = {"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}
    ready.import_batch(valves_bytes([valve, {**valve, "Safety factor torque": 0}], safety={("Multi", "Isolating"): (50, 40)}), "sf.xlsx")
    first, second = ready.batch_rows()
    assert (first["sf_torque_pct"], first["sf_thrust_pct"], first["sf_modulating_torque_pct"]) == (50, 50, None)
    assert first["_computed"] == ["sf_thrust_pct", "sf_torque_pct"]
    assert (second["sf_torque_pct"], second["_computed"]) == (0, ["sf_thrust_pct"])           # 줄에 적은 0이 표의 값보다 먼저다
    cells = {f["field"]: f for g in ready.input_form("1") for f in g["fields"]}
    assert (cells["sf_torque_pct"]["value"], cells["sf_torque_pct"]["computed"]) == (50, True)
    assert ready.project.lines[0].sf_torque_pct is None                                       # 표의 값을 줄에 적은 값으로 바꾸지 않는다
    ready.match()
    sheet = ready.datasheet()
    wb = load_workbook(BytesIO(sheet))
    assert wb.sheetnames == ["Table", "Item & price"]   # Included를 쓰지 않은 기존 양식
    ws = wb["Table"]
    assert [[ws[f"{c}{r}"].value for c in "STUV"] for r in (7, 8)] == [[50, None, 50, None], [0, None, 50, None]]
    again = SizingSession(persist=False)
    assert again.settings.safety == {} and again.import_batch(sheet, "datasheet.xlsx") == []
    assert [again.requirement(i).required_seating_torque_nm for i in ("1", "2")] == [375, 250]


def test_the_datasheet_preserves_included_without_changing_the_sst_columns(ready: SizingSession) -> None:
    valve = {"Valve required torque": 250, "Quantity": 1, "Turns": 12, "Stroke time": 30}
    assert ready.import_batch(valves_bytes([valve], safety={("Multi", "Isolating"): (50, None, "10%")}), "sf.xlsx") == []
    assert ready.match()
    torque = ready.requirement("1").required_seating_torque_nm
    assert torque == pytest.approx(250 * 1.5 / 1.1)
    sheet = ready.datasheet()
    ws = load_workbook(BytesIO(sheet))["Table"]
    assert (ws.max_column, ws["I7"].value, ws["S7"].value) == (55, 250, 50)

    for _ in range(2):   # 매번 새 배치에서 다시 계산한다 — Included를 잃거나 두 번 빼지 않는다
        again = SizingSession(persist=False)
        assert again.import_batch(sheet, "datasheet.xlsx") == []
        assert again.settings.safety_for("Multi", "Isolating").included_pct == 10
        assert again.match()
        assert again.requirement("1").required_seating_torque_nm == torque
        assert again.chosen("1").label == ready.chosen("1").label
        sheet = again.datasheet()


@pytest.mark.parametrize("included", [0, 10])
def test_included_alone_does_not_pick_up_safety_factors_from_another_batch(ready: SizingSession, included: int) -> None:
    pair = ("Multi", "Modulating")
    valve = {**GATE, "J": 160, "L": 50, "S": None, "U": None}
    content = batch_bytes([valve], settings={"Duty": "Modulating"}, safety={pair: (None, None, included)})
    assert ready.import_batch(content, "only-included.xlsx") == []
    sheet = ready.datasheet()
    assert ready.import_batch(batch_bytes([GATE], safety={pair: (50, 20, 30)}), "other.xlsx") == []
    assert ready.import_batch(sheet, "datasheet.xlsx") == []
    req = ready.requirement("1")
    assert req.included_safety_factor_pct == included
    assert req.required_seating_torque_nm == pytest.approx(500 / (1 + included / 100))
    assert req.required_modulating_torque_nm == pytest.approx(160 / (1 + included / 100))


def test_included_keeps_the_precision_of_the_valve_values_and_safety_factors(ready: SizingSession) -> None:
    """단위를 바꾸거나 네 자리 이상 소수를 쓴 경우에도 재계산에는 표시용으로 반올림한 값이 들어가지 않는다."""
    valve = {**GATE, "S": 34.12345, "K": 152.02349}
    assert ready.import_batch(batch_bytes([valve], safety={("Multi", "Isolating"): (25, None, 10.56789)}), "sf.xlsx") == []
    ready.apply_settings(ready.settings.with_(units=Units(torque="kgf.m")))
    again = SizingSession(persist=False)
    assert again.import_batch(ready.datasheet(), "datasheet.xlsx") == []
    before, after = ready.requirement("1"), again.requirement("1")
    assert after.required_seating_torque_nm == pytest.approx(before.required_seating_torque_nm, rel=1e-12)
    assert after.required_seating_thrust_kn == pytest.approx(before.required_seating_thrust_kn, rel=1e-12)


def test_included_follows_the_line_id_and_its_turn_type_and_duty(ready: SizingSession) -> None:
    """다른 Turn type · Duty와 줄에 적은 0이 섞여 있다. Match 전에도, Table의 줄 순서를 바꿔도 같은 값을 쓴다."""
    valve = {**GATE, "S": None, "U": None, "J": 160, "L": 50}
    rows = [{**valve, "A": "A"}, {**valve, "A": "007", "BH": "Part", "BI": "Isolating", "S": 0},
            {**valve, "A": "M", "BI": "Isolating"}]
    safety = {("Multi", "Modulating"): (35, 15, 12.34567), ("Part", "Isolating"): (40, None, 20),
              ("Multi", "Isolating"): (50, None, 0)}
    assert ready.import_batch(batch_bytes(rows, settings={"Duty": "Modulating"}, safety=safety), "mixed.xlsx") == []
    wb = load_workbook(BytesIO(ready.datasheet()))
    ws = wb["Table"]
    assert ws.max_column == 55
    for a, b in zip(ws[7], ws[8]):
        a.value, b.value = b.value, a.value
    buf = BytesIO()
    wb.save(buf)

    again = SizingSession(persist=False)
    assert again.import_batch(batch_bytes([GATE], safety={("Multi", "Isolating"): (10, None, 25)}), "other.xlsx") == []
    assert again.import_batch(buf.getvalue(), "sorted.xlsx") == []
    assert again.settings.duty == "Modulating"
    for line_id, included in (("A", 12.34567), ("007", 20), ("M", 0)):
        first, second = ready.requirement(line_id), again.requirement(line_id)
        assert again.line_inputs(line_id) == ready.line_inputs(line_id)
        assert second.included_safety_factor_pct == included
        assert second.required_seating_torque_nm == first.required_seating_torque_nm
        assert second.required_seating_thrust_kn == first.required_seating_thrust_kn
        if first.modulating_duty:
            assert second.required_modulating_torque_nm == first.required_modulating_torque_nm
            assert second.required_modulating_thrust_kn == first.required_modulating_thrust_kn


def test_linear_speed_and_the_thrust_compensation_base_reach_the_card_the_warnings_and_the_datasheet(ready: SizingSession) -> None:
    """Stroke length(Lift)가 있으면 Linear speed가 카드 · 데이터시트 AR열에 나온다. 스템 속도가 gate 추천 600 mm/min 이상이면
    Thrust compensation base ⚠가 Warnings에 든다(데이터시트 Table은 SST 양식이라 판정 줄을 싣지 않는다).
    Coupling 카드의 Thrust compensation base 칸은 비교한 값을 늘 보인다 — 느린 줄도(판정 줄은 없다), 비교할 값이 없으면 —, 기어 조합은 N/A.
    Type은 그 판정에 드는 칸이라 고치면 결과가 지워진다(Valve tag는 아니다)."""
    ready.import_batch(batch_bytes([{**GATE, "P": 500}, {**GATE, "A": 2, "B": "GV-102", "P": 400}, {**GATE, "A": 3, "B": "GV-103"},
                                    {**GATE, "A": 4, "B": "GV-104", "P": 500, "BU": "Yes"}]), "lift.xlsx")
    ready.match()
    d = ready.line_detail("1")                                                           # MA03 2.2kW 43rpm · 30 turns → 41.9 s
    output = {r["label"]: r["value"] for r in d["performance"][0]["rows"]}
    assert output["Linear speed"] == "11.94 mm/sec"                                      # 500 ÷ 41.86 → 717 mm/min
    assert ({c["name"]: c["message"] for c in d["checks"]}["Thrust compensation base"]
            == "스템 속도 717 mm/min ≥ Gate 추천 600 mm/min — 완충 베이스(TCB) 적용 확인 필요")
    slow, none, geared = ready.line_detail("2"), ready.line_detail("3"), ready.line_detail("4")
    assert "Thrust compensation base" not in {c["name"] for c in slow["checks"]}         # 573 mm/min < 600

    def card(detail: dict) -> str:
        return {r["label"]: r["value"] for r in detail["performance"][1]["rows"]}["Thrust compensation base"]

    assert (card(d), card(slow), card(none)) == ("⚠ Check — 717 ≥ 600 mm/min", "573 < 600 mm/min", "—")
    assert {t["label"]: t["result"] for t in slow["trace"]}["Thrust compensation base"] == "573 < 600 mm/min"
    assert " / " in geared["matched"][0]["matching_result"] and card(geared) == "N/A"   # 추력을 기어박스가 받는다
    assert {r["label"]: r["value"] for r in none["performance"][0]["rows"]}["Linear speed"] == "—"   # Stroke length가 없다
    ws = load_workbook(BytesIO(ready.datasheet()))["Table"]
    assert ((ws["AR6"].value, ws["P7"].value, ws["AR7"].value, ws["AR8"].value, ws["AR9"].value)
            == ("Linear speed [mm/sec]", 500, 11.944, 9.556, None))
    ready.edit_cell("2", "valve_tag", "GV-102A")
    assert ready.line_status("2") != "Not sized"                                         # 사이징에 들지 않는 칸
    ready.edit_cell("2", "valve_type", "Globe")                                          # globe 추천 300 mm/min — 판정이 달라진다
    assert ready.line_status("2") == "Not sized"
    ready.match(["2"])
    assert "Thrust compensation base" in {c["name"] for c in ready.line_detail("2")["checks"]}


def test_mast_from_the_input_form_reaches_the_warnings_the_calculation_and_the_datasheet(ready: SizingSession) -> None:
    """입력 양식의 MAST torque · MAST thrust 칸 — 적으면 stall과 비교한 MAST 줄이 Warnings에 든다(stall이 MAST 안이면 ✅, 넘으면 ⚠).
    MAST는 조합을 떨어뜨리지도 순위를 바꾸지도 않는다 — 세 줄의 Matching result가 같다. 계산 근거에 stall 줄이 남는다.
    비워 둔 줄은 비교하지 않는다(판정 줄도 stall 줄도 없다). 데이터시트 G · H열에는 적은 값이 되적힌다."""
    row = {"Valve tag": "GV-101", "Quantity": 2, "Type": "Gate", "Size": "8in", "Valve required torque": 500,
           "Valve required thrust": 100, "Coupling dimension": 40, "Turns": 30, "Stroke time": 60}
    rows = [{**row, "MAST torque": 2000, "MAST thrust": 400}, {**row, "Valve tag": "GV-102", "MAST torque": 900, "MAST thrust": 150},
            {**row, "Valve tag": "GV-103"}]
    assert ready.import_batch(valves_bytes(rows), "mast.xlsx") == []
    ready.match()
    within, over, blank = (ready.line_detail(i) for i in "123")

    def mast(detail: dict) -> list[tuple[str, str]]:
        return [(c["status"], c["message"]) for c in detail["checks"] if c["name"] == "MAST"]

    assert mast(within) == [("✅ OK", "stall 최대 1080.0 ≤ MAST 2000 N·m"), ("✅ OK", "stall 최대 216.0 ≤ MAST 400 kN")]
    assert mast(over) == [                                # 토크: MAST가 1.5–2배 띠 안이다 · 추력: 1.5배로도 넘는다
        ("⚠ Check", "stall 810.0–1080.0 N·m (1.5–2배, Noah MA 배수 미확인) · 2배이면 MAST 900 N·m 초과 "
                    "— 토크 스위치 설정과 밸브메이커 확인 (확인필요)"),
        ("⚠ Check", "stall 162.0–216.0 kN (1.5–2배, Noah MA 배수 미확인) > MAST 150 kN — 토크 스위치 설정과 밸브메이커 확인 (확인필요)")]
    assert mast(blank) == []
    assert {d["matching_result"] for d in (within, over, blank)} == {"MA02 F14 2.2kW 43rpm"}
    stall = [{t["label"]: t["result"] for t in d["trace"]}.get("Stall (MAST 비교)") for d in (within, over, blank)]
    assert stall == ["810–1080 N·m", "810–1080 N·m", None]
    ws = load_workbook(BytesIO(ready.datasheet()))["Table"]
    assert (ws["G6"].value, ws["H6"].value) == ("MAST torque [Nm]", "MAST thrust [kN]")
    assert [(ws[f"G{r}"].value, ws[f"H{r}"].value) for r in (7, 8, 9)] == [(2000, 400), (900, 150), (None, None)]


def test_the_warnings_view_shows_every_line_against_every_warning_name(ready: SizingSession) -> None:
    """Warnings 보기 — 줄 × 경고 이름. 칸 = 고른 조합의 판정 아이콘(같은 이름이 둘이면 나쁜 쪽), 그 줄에서 비교하지 않은 이름은 칸이 없다.
    `_why` = 사유 글(Result 탭 Warnings 표의 Reason 그대로 — 이름이 같은 판정은 줄을 바꿔 모두), `_warned` = 충족이 아닌 칸.
    입력에서 빠진 것은 Input 열이다. 맞는 조합이 없는 줄 · Match 전의 줄은 경고 칸이 없다. 경고 이름마다 그 경고가 있는 줄 수를 센다."""
    row = {"Valve tag": "GV-101", "Quantity": 2, "Type": "Gate", "Size": "8in", "Valve required torque": 500,
           "Valve required thrust": 100, "Coupling dimension": 40, "Turns": 30, "Stroke time": 60}
    rows = [{**row, "MAST torque": 2000, "MAST thrust": 400}, {**row, "Valve tag": "GV-102", "MAST torque": 900, "MAST thrust": 150},
            {**row, "Valve tag": "GV-103", "Turns": None}, {**row, "Valve tag": "GV-104", "Valve required torque": 900000},
            {**row, "Valve tag": "GV-105"}]
    assert ready.import_batch(valves_bytes(rows), "warnings.xlsx") == []
    ready.match(["1", "2", "3", "4"])
    within, over, no_turns, no_match, not_sized = ready.batch_rows()

    def cells(r: dict) -> dict:
        return {k: v for k, v in r.items() if k.startswith("w_")}

    assert cells(within) == {"w_low_torque": "✅", "w_low_thrust": "✅", "w_stroke_time": "✅", "w_coupling_dimension": "⚠",
                             "w_flange_rating": "⚠", "w_power_supply": "✅", "w_mast": "✅"}
    assert within["_warned"] == ["w_coupling_dimension", "w_flange_rating"]
    assert within["_why"]["w_low_thrust"] == "베이스 125 ≥ 100.0 kN"                      # 추력 한도 = thrust 베이스의 정격
    assert within["_why"]["w_flange_rating"] == ("F14: 요구 500.0 > 한도 400 N·m · Resultant thrust 108.0 > 한도 100 ≥ 요구 추력 100.0 kN "
                                                 "(ISO 5210) — 밸브메이커에 밸브 플랜지 확인 필요")   # 토크 · 추력을 한 줄에
    assert within["_why"]["w_mast"] == "stall 최대 1080.0 ≤ MAST 2000 N·m\nstall 최대 216.0 ≤ MAST 400 kN"   # 토크 · 추력 두 줄
    assert cells(over)["w_mast"] == "⚠" and over["_warned"] == ["w_coupling_dimension", "w_flange_rating", "w_mast"]
    assert over["_why"]["w_mast"].split("\n") == [c["message"] for c in ready.line_detail("2")["checks"] if c["name"] == "MAST"]
    assert (cells(no_turns)["w_input"], cells(no_turns)["w_stroke_time"]) == ("⚠", "❓") and "w_mast" not in cells(no_turns)
    assert no_turns["_why"]["w_input"] == "Turns 없음 — 작동시간 계산 불가"
    assert (no_match["status"], cells(no_match), no_match["_warned"]) == ("No match", {}, [])
    assert (not_sized["status"], cells(not_sized)) == ("Not sized", {}) and "_warned" not in not_sized
    fields = {c["field"] for c in ready.grid_columns("Warnings")}
    assert all(set(cells(r)) <= fields and bool(r.get("warnings")) == bool(r.get("_warned")) for r in ready.batch_rows())
    assert ready.warning_counts() == [{"name": "Input", "count": 1},
                                      {"name": "Stroke time", "count": 1}, {"name": "Coupling dimension", "count": 3},
                                      {"name": "Flange rating", "count": 3}, {"name": "MAST", "count": 1}]
    assert ready.warning_counts([]) == []


def test_grid_export_writes_the_view_on_screen_to_excel(ready: SizingSession) -> None:
    """[Export] — 격자를 엑셀로. 시트 = 보기 이름, 열 = 그 보기의 열에서 숨긴 열을 뺀 것(왼쪽 고정 열은 늘 실린다), 줄 = 모든 줄(Match 전의
    줄도). 칸 값은 화면의 칸 그대로이고 글은 글로 실린다("="로 시작하는 태그). 열 머리에 자동 필터, 고정 열 · 머리는 틀 고정.
    경고 칸은 아이콘 — 충족이 아니면 노란 바탕. 사유 글(화면의 툴팁)은 둘째 시트에 (줄, 경고 이름)마다 한 행이다."""
    row = {"Valve tag": "GV-101", "Quantity": 2, "Type": "Gate", "Size": "8in", "Valve required torque": 500,
           "Valve required thrust": 100, "Coupling dimension": 40, "Turns": 30, "Stroke time": 60}
    assert ready.import_batch(valves_bytes([{**row, "MAST torque": 900, "MAST thrust": 150}, {**row, "Valve tag": "GV-102"}]), "e.xlsx") == []
    ready.edit_cell("1", "valve_tag", "=GV-101")
    ready.match(["1"])
    wb = load_workbook(BytesIO(ready.grid_export("Warnings", {"w_gearbox", "valve_tag"})))
    assert wb.sheetnames == ["Warnings", "Warning reasons"]
    ws, columns, (sized, unsized) = wb["Warnings"], ready.grid_columns("Warnings"), ready.batch_rows()
    shown = [c for c in columns if c["field"] != "w_gearbox"]                       # Valve tag는 고정 열이라 숨겨지지 않는다
    at = {c["field"]: j for j, c in enumerate(shown, start=1)}
    assert [c.value for c in ws[1]] == [c["header"] for c in shown] and "Gearbox" not in [c.value for c in ws[1]]
    assert [c.value for c in ws[2]] == [sized.get(c["field"]) for c in shown]      # 묶음이 없는 보기 — 머리가 한 행
    tag = ws.cell(row=2, column=at["valve_tag"])
    assert (tag.value, tag.data_type) == ("=GV-101", "s")
    last = ws.cell(row=3, column=len(shown)).coordinate
    assert (ws.freeze_panes, ws.auto_filter.ref) == ("G2", f"A1:{last}")
    mast, thrust = ws.cell(row=2, column=at["w_mast"]), ws.cell(row=2, column=at["w_low_thrust"])
    assert (mast.value, mast.fill.fgColor.rgb, mast.alignment.horizontal) == ("⚠", "00FFECB3", "center")
    assert (thrust.value, thrust.fill.fill_type) == ("✅", None)
    assert ws.cell(row=3, column=at["status"]).value == "Not sized"                # Match 전의 줄 — 경고 칸은 비어 있다
    assert [ws.cell(row=3, column=at[c["field"]]).value for c in shown if c["kind"] == "warning"] == [None] * 17

    reasons = [[c.value for c in r] for r in wb["Warning reasons"]]
    assert reasons[0] == ["Line ID", "Valve tag", "Matching result", "Warning", "Status", "Reason"]
    assert {r[0] for r in reasons[1:]} == {"1"} and [r[3] for r in reasons[1:]] == [
        c["header"] for c in shown if c["kind"] == "warning" and c["field"] in sized["_why"]]
    assert reasons[1][:3] == ["1", "=GV-101", sized["matching_result"]]
    said = next(r for r in reasons if r[3] == "MAST")
    assert said[4] == "⚠" and said[5].split("\n") == [c["message"] for c in ready.line_detail("1")["checks"] if c["name"] == "MAST"]

    ready.reset(["1"])
    ready.edit_cell("1", "voltage_v", 415)                                           # 덮어쓴 칸은 굵게 (화면과 같다)
    wb = load_workbook(BytesIO(ready.grid_export("Input")))
    ws, shown = wb["Input"], ready.grid_columns("Input")
    at = {c["field"]: j for j, c in enumerate(shown, start=1)}
    assert wb.sheetnames == ["Input"]                                                # 경고 열이 없는 보기 — 사유 시트 없음
    assert [c.value for c in ws[2]] == [c["header"] for c in shown] and "Torque (N·m)" in [c.value for c in ws[2]]
    valve = ws.cell(row=1, column=at["valve_type"])                                  # 묶음 머리는 1행 — 같은 묶음은 합친 칸
    assert valve.value == "Valve" and f"{valve.coordinate}:{ws.cell(row=1, column=at['valve_class']).coordinate}" in [
        str(m) for m in ws.merged_cells.ranges]
    assert ws.cell(row=1, column=at["line_id"]).value is None and ws.freeze_panes == "G3" and ws.auto_filter.ref.startswith("A2:")
    assert (ws.cell(row=3, column=at["voltage_v"]).value, ws.cell(row=3, column=at["voltage_v"]).font.b) == (415, True)
    assert not ws.cell(row=4, column=at["voltage_v"]).font.b
    with pytest.raises(ValueError, match="열 보기가 아님"):
        ready.grid_export("Everything")


def test_duplicate_line_copies_values_and_overrides_but_not_results(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.edit_cell("1", "voltage_v", 415)
    ready.match()
    assert ready.duplicate_line("1") == "2"
    one, two = ready.project.lines
    assert replace(two, line_id="1") == one and ready.line_inputs("2") == {"voltage_v": 415.0}
    assert ready.line_status("1") == "⚠ Check" and ready.line_status("2") == "Not sized"   # 결과는 베끼지 않는다
    ready.edit_cell("2", "voltage_v", 440)
    assert ready.line_inputs("1") == {"voltage_v": 415.0}                                   # 두 줄은 따로다


def test_status_counts_and_the_defaults_summary(ready: SizingSession) -> None:
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "I": 50000}]), "two.xlsx")
    assert ready.status_counts() == [{"status": "Not sized", "count": 2, "tone": "grey"}]
    ready.match()
    assert [(c["status"], c["count"], c["tone"]) for c in ready.status_counts()] == [("⚠ Check", 1, "warning"),
                                                                                     ("No match", 1, "negative")]
    assert ready.defaults_summary() == "Multi · Isolating · 3ph 380 V 60 Hz · Watertight · Time −50 / +50 % · Gearbox Any · N·m · kN · mm"


def test_batch_rows_show_inherited_and_overridden_inputs_and_results(ready: SizingSession) -> None:
    """격자 칸 = 줄 값 ?? Batch settings. 덮어쓴 칸은 _overridden에 든다(굵게). 결과 열은 Match 뒤에 찬다."""
    ready.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")
    ready.edit_cell("2", "voltage_v", 415)
    ready.edit_cell("2", "frequency_hz", "50")
    ready.edit_cell("2", "valve_tag", "GV-102A")
    one, two = ready.batch_rows()
    assert (one["voltage_v"], two["voltage_v"]) == (380.0, 415.0) and one["_overridden"] == []
    assert two["_overridden"] == ["frequency_hz", "voltage_v"] and two["valve_tag"] == "GV-102A"
    assert one["status"] == "Not sized" and "matching_result" not in one and one["gearbox_ranges"] == "All"
    ready.match()
    one, two = ready.batch_rows()
    assert (one["matching_result"], one["alt"], one["status"], one["flange_name"]) == ("MA03 F16 2.2kW 43rpm", "", "⚠ Check", "F16")
    assert two["power_supply"] == "415-3-50" and two["alternatives"] >= 1 and two["warnings"].startswith("⚠")
    assert one["item_name"] == "MA03/F16/2.2kW/43RPM/ON-OFF" and one["price"] == round(3147000 * 1.25)


def test_edit_cell_routes_valve_values_and_line_inputs(ready: SizingSession) -> None:
    """격자 칸 하나 = 밸브 값(update_line) 또는 줄 입력(set_input). 원본에 없는 계열 · 옵션 이름은 받지 않는다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.apply_settings(ready.settings.with_(gearbox_ranges=("SBWG",)))
    ready.edit_cell("1", "gearbox_ranges", "All")                                     # 'All' = 모든 기어 계열 (덮어쓰기 [])
    assert ready.line_inputs("1") == {"gearbox_ranges": []} and ready.settings_for("1").gearbox_ranges == ()
    ready.edit_cell("1", "gearbox_ranges", "SB-V, SBWG")
    assert ready.line_inputs("1")["gearbox_ranges"] == ["SB-V", "SBWG"]
    ready.edit_cell("1", "seating_torque_nm", 450)
    assert ready.project.lines[0].seating_torque_nm == 450.0
    for field, value in (("actuator_ranges", "XX"), ("option_cards", "NOPE"), ("output_flange", "F99")):
        with pytest.raises(ValueError, match="마스터 데이터에 없음"):
            ready.edit_cell("1", field, value)


def test_the_flange_input_takes_a_gear_output_flange(ready: SizingSession) -> None:
    """Flange 칸에서 고르는 이름 = 직결 모델의 플랜지 + 기어의 출력 플랜지. 기어에만 있는 이름(F12 · F07)도 받고, 그 플랜지를 내는
    기어 조합이 나온다 — 모델의 플랜지만 받으면 웜기어 줄에 밸브 플랜지를 적을 때 '원본에 없다'로 Match가 막힌다."""
    flanges = ready.settings_choices()["flanges"]
    assert "F12" not in {m.flange for m in ready.catalog.models} and {"F07", "F12", "F14"} <= set(flanges)
    part = {"A": 1, "B": "BV-201", "C": 1, "D": "Butterfly", "I": 540, "Q": 60, "S": 50, "U": 50, "BH": "Part", "BP": "F12"}
    assert ready.import_batch(batch_bytes([part]), "worm.xlsx") == []                 # 입력 엑셀의 Flange 열
    ready.match()
    best = ready.chosen("1")
    assert best.gearbox.name == "SBWG-00M" and "F12 = SBWG-00M 플랜지" in [c.message for c in best.checks]
    ready.edit_cell("1", "output_flange", "F07")                                      # 격자 칸도 같은 목록을 본다
    assert ready.settings_for("1").output_flange == "F07"


def test_line_detail_has_the_sst_panels_and_ours(ready: SizingSession) -> None:
    """고른 줄의 아래 패널: Matched · 성능 패널 넷 · Warnings · 계산 근거 · Configuration(Product options: 핸들 · 플랜지 · 커플링 ·
    전원 + Options) · Item name과 Price. Match 전에는 Not sized다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    assert ready.line_detail("1")["sized"] is False
    ready.match()
    d = ready.line_detail("1")
    assert d["status"] == "⚠ Check" and (d["matched"][0]["matching_result"], d["matched"][0]["key"]) == ("MA03 F16 2.2kW 43rpm", "MA03 2.2kW 43rpm")
    assert [p["title"] for p in d["performance"]] == ["Output performance", "Coupling", "Actuator performance",
                                                      "Gearbox performance"]
    output = {r["label"]: r["value"] for r in d["performance"][0]["rows"]}
    assert output["Rated torque"] == "616 N·m" and output["Matching result"] == "MA03 F16 2.2kW 43rpm" and output["Flange"] == "F16"
    assert (output["Torque switch setting (min)"], output["Torque switch setting (max)"]) == ("600 N·m · 97.4 %", "616 N·m · 100 %")
    o = d["options"]
    assert o["power_supply"] == "380-3-60" and o["coupling"] == "Thrust Base - Threaded" and "PCU" in [c["code"] for c in o["options"]]
    assert (o["flanges"], o["flange"], o["flange_fixed"], o["flange_notes"]) == ({}, "F16", False, [])   # 직결 — 플랜지는 모델의 것 하나다
    assert d["item"]["name"] == "MA03/F16/2.2kW/43RPM/ON-OFF" and d["item"]["multiplier"] == 1.25
    assert {c["name"] for c in d["checks"]} >= {"Low torque", "Stroke time"} and d["trace"]


def test_options_come_by_group_with_the_words_the_screen_shows(ready: SizingSession) -> None:
    """Configuration의 Options — 묶음 차례(control · signal · fieldbus · … — 스키마의 차례)로, 묶음 안에서는 원본의 차례로 나온다.
    묶음이 빈 옵션은 맨 뒤 "—"다. 보이는 글은 `코드 — 이름`이고, 이름이 없거나 코드와 같으면 코드만이다 — Control type 목록도 같다."""
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    rows = [{"option": "PAINT", "group": "coating", "name": "SPECIAL PAINT", "available_for": "MA"},
            {"option": "HART", "group": "fieldbus", "name": "HART", "available_for": "MA"},
            {"option": "X1", "available_for": "MA"},
            {"option": "CPT", "group": "signal", "name": "INCHING (CPT)", "available_for": "MA"},
            {"option": "MODBUS", "group": "fieldbus", "available_for": "MA"},
            {"option": "PCU", "group": "control", "name": "비례제어 (PCU)", "available_for": "MA"}]
    ready.master.options = OptionCatalog({"Options": rows})
    assert [(c["group"], c["title"]) for c in ready.product_options("1")["options"]] == [
        ("Control", "PCU — 비례제어 (PCU)"), ("Signal", "CPT — INCHING (CPT)"), ("Fieldbus", "HART"), ("Fieldbus", "MODBUS"),
        ("Coating", "PAINT — SPECIAL PAINT"), ("—", "X1")]
    assert ready.settings_choices()["option_cards"] == {"HART": "HART", "CPT": "CPT — INCHING (CPT)", "MODBUS": "MODBUS",
                                                        "PCU": "PCU — 비례제어 (PCU)"}   # 묶음이 control · signal · fieldbus인 것
    ready.set_options("1", {"CPT", "HART"})                                           # 표기가 없는 옵션은 제어 표기 뒤에 코드로 붙는다
    assert ready.final("1").name == "MA03/F16/2.2kW/43RPM/ON-OFF/CPT/HART"


def test_home_lists_batches(ready: SizingSession) -> None:
    """Home — 최근 배치 목록(이름 · 줄 수 · Batch reference number). 지금 연 배치를 가린다."""
    ready.apply_settings(ready.settings, {"quote_number": "Q-7"})
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    rows = ready.batches()
    assert rows[0]["current"] and rows[0]["lines"] == 1 and rows[0]["quote_number"] == "Q-7"


def test_deleting_a_batch_keeps_the_open_one_and_deleting_the_open_one_leaves_an_empty_batch() -> None:
    ready = SizingSession()
    ready.new_project("다른 배치")
    other = ready.project.path
    ready.new_project("지금 배치")
    ready.import_batch(batch_bytes([GATE]), "gate.xlsx")
    ready.match()
    ready.delete_batch(str(other))                                    # 다른 배치를 지운다 — 지금 배치와 결과는 그대로
    assert [b["name"] for b in ready.batches()] == ["지금 배치"] and ready.chosen("1") is not None
    current = ready.project.path
    ready.delete_batch(str(current))                                  # 열려 있는 배치를 지운다 — 빈 새 배치가 된다
    assert ready.batches() == [] and ready.project.lines == [] and ready.project.path is None and ready.results == {}
    assert not current.exists() and (current.parent / "_deleted" / current.name).exists()
    with pytest.raises(ValueError):
        ready.delete_batch(str(current))                              # 이미 없는 파일 — 아무것도 바뀌지 않는다


def test_the_stroke_time_cell_shows_the_default_time_from_the_valve_size(ready: SizingSession) -> None:
    """Stroke time을 적지 않고 Size를 단위와 함께 적은 줄 — Stroke time 칸이 밸브 크기로 낸 기본 시간을 보인다(_computed — 흐리게).
    데이터시트 Q열에도 사이징에 쓴 그 시간이 실린다. Size는 이제 사이징에 드는 칸이라 고치면 그 줄의 결과가 지워진다.
    Stroke time을 적으면 그 값이 먼저다."""
    ready.import_batch(batch_bytes([{**GATE, "E": "DN300", "Q": None}]), "gate.xlsx")
    row = ready.batch_rows()[0]
    assert (row["stroke_time_s"], row["_computed"]) == (60.0, ["stroke_time_s"]) and ready.project.lines[0].stroke_time_s is None
    cells = {f["field"]: f for g in ready.input_form("1") for f in g["fields"]}
    assert (cells["stroke_time_s"]["value"], cells["stroke_time_s"]["computed"]) == (60.0, True)
    ready.match()                                                           # 12 in × 5 s = 60 s → 적은 60 s와 같은 결과다
    assert ready.chosen("1").label == "MA03 2.2kW 43rpm" and ready.line_status("1") != "Not sized"
    assert load_workbook(BytesIO(ready.datasheet()))["Table"]["Q7"].value == 60
    ready.edit_cell("1", "valve_size", "8in")                               # 40 s — 결과를 다시 내야 한다
    assert ready.line_status("1") == "Not sized" and ready.batch_rows()[0]["stroke_time_s"] == 40.0
    ready.edit_cell("1", "valve_size", "200")                               # 단위가 없다 — 기본 시간을 내지 않는다
    assert (ready.batch_rows()[0]["stroke_time_s"], ready.batch_rows()[0]["_computed"]) == (None, [])
    ready.edit_cell("1", "stroke_time_s", 45)
    row = ready.batch_rows()[0]
    assert (row["stroke_time_s"], row["_computed"]) == (45.0, [])
