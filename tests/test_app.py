"""화면 시험 — 브라우저 없이 NiceGUI user_simulation으로 돈다. Batch 화면(줄 목록 + 탭)을 본다:
앱바 · 경로, 배치 머리, 도구 줄 하나, Batch defaults 요약, 개수 칩 · 열 보기 셋, Batch 격자(겹친 머리 · 덮어쓴 칸 굵게),
고른 줄의 탭 넷(Input 폼 · Result · Alternatives · Options & price), 빈 화면 카드, 그리고 Batch settings · Data Admin."""

import asyncio
import runpy
import sys
import time
from io import BytesIO
from pathlib import Path

import pytest
from nicegui import ui
from openpyxl import load_workbook
from nicegui.testing import user_simulation

from app.layout import root
from sizing.domain.requirement import Units
from sizing.project import projects_dir
from sizing.service import VIEWS, SizingSession
from tests.conftest import GATE, batch_bytes

ROOT = Path(__file__).resolve().parents[1]

pytestmark = pytest.mark.anyio


def prepared(lines: list[dict] = (GATE,)) -> SizingSession:
    """화면이 쓰는 세션(앱 홈에 하나)을 미리 채운다 — 원본을 불러오고 Batch 엑셀을 가져온다."""
    s = SizingSession.shared()
    assert s.import_batch(batch_bytes(list(lines)), "gate.xlsx") == []
    return s


async def redrawn() -> None:
    """화면이 다시 그려지기를 기다린다 — NiceGUI의 refresh는 이벤트 루프의 다음 차례에 돈다."""
    await asyncio.sleep(0.05)


def headers(defs: list[dict]) -> list[str]:
    """열 정의의 머리 — 묶음 머리와 그 아래 열 머리를 모두."""
    out = []
    for d in defs:
        out.append(d["headerName"])
        out += headers(d.get("children", []))
    return out


@pytest.mark.parametrize(("args", "show"), [([], True), (["--no-browser"], False)])
def test_run_app_opens_browser_unless_preview(args: list[str], show: bool, monkeypatch: pytest.MonkeyPatch) -> None:
    """run_app.bat(= main.py)은 서버가 뜨면 브라우저를 연다(README "실행"). 내장 미리보기(.claude/launch.json)만 --no-browser로 끈다."""
    runs: list[dict] = []
    monkeypatch.setattr(ui, "run", lambda *_, **kwargs: runs.append(kwargs))
    monkeypatch.setattr(sys, "argv", ["main.py", *args])
    runpy.run_path(str(ROOT / "main.py"), run_name="__main__")
    assert [kwargs["show"] for kwargs in runs] == [show]


async def test_home_lists_batches_and_new_batch_opens_the_batch_screen() -> None:
    async with user_simulation(root) as user:
        await user.open("/")
        for text in ("Sizing & Selection", "Home", "Batches", "Data ✓"):
            await user.should_see(text)
        user.find(marker="new-batch").click()
        user.find(kind=ui.input).type("고객A Q-1")
        user.find(marker="create").click()
        await user.should_see("Batch 고객A Q-1")
        await user.open("/")
        await user.should_see("고객A Q-1  (open)")


async def test_home_lists_every_batch_and_marks_the_ones_it_cannot_read() -> None:
    """Home은 배치를 전부 보인다(최근 10개만이 아니다). 읽을 수 없는 파일은 까닭과 함께 보이고 [Open]이 없다 — 지울 수는 있다."""
    s = SizingSession.shared()
    for i in range(12):
        s.new_project(f"배치 {i:02d}")
    (projects_dir() / "깨진.json").write_text("{", encoding="utf-8")
    async with user_simulation(root) as user:
        await user.open("/")
        for i in range(12):
            await user.should_see(marker=f"open 배치 {i:02d}")
        await user.should_see("읽을 수 없음")
        await user.should_not_see(marker="open 깨진")
        await user.should_see(marker="delete 깨진")


async def test_home_deletes_a_batch_after_confirming() -> None:
    s = SizingSession.shared()
    s.new_project("지울 배치")
    s.new_project("남길 배치")
    async with user_simulation(root) as user:
        await user.open("/")
        user.find(marker="delete 지울 배치").click()
        await user.should_see("Delete batch")
        assert len(s.batches()) == 2                                                      # 확인하기 전에는 지우지 않는다
        user.find(marker="confirm Delete").click()
        for _ in range(40):                                                               # 파일을 옮기는 일은 스레드에서 돈다
            if len(s.batches()) == 1:
                break
            await asyncio.sleep(0.05)
        await redrawn()
        assert [b["name"] for b in s.batches()] == ["남길 배치"] and s.project.name == "남길 배치"
        await user.should_not_see(marker="delete 지울 배치")
        await user.should_see("남길 배치  (open)")


async def test_batch_screen_is_one_toolbar_a_line_grid_and_the_line_tabs() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        for text in ("Sizing & Selection", "Home", "Batch reference number: —", "Import Excel", "+ Line", "Duplicate", "Delete",
                     "Reset", "Match", "Datasheet", "Batch defaults", "Multi · Isolating · 3ph 380 V 60 Hz", "Lines 1",
                     "Not sized 1", "Columns", "Line 1", "GV-101", "Input", "Result", "Alternatives", "Options & price",
                     "Torque & thrust", "Seating torque (N·m)", "Not sized — [Match]"):
            await user.should_see(text)
        assert list(user.find(marker="views").elements.pop().options) == list(VIEWS)
        assert user.find(marker="line-tabs").elements.pop().value == "Input"
        grid = user.find(marker="batch-grid").elements.pop()
        heads = headers(grid.options["columnDefs"])
        assert {"Line ID", "Status", "Warnings", "Alternatives", "Valve tag", "Matching result", "Valve", "Seating", "Modulating",
                "MAST", "Coupling", "Stroke", "Power supply", "Available actuators"} <= set(heads) and "Rated" not in heads
        row = grid.options["rowData"][0]
        assert (row["line_id"], row["status"], row["voltage_v"], row["_current"]) == ("1", "Not sized", 380.0, True)


async def test_an_empty_batch_offers_two_ways_to_start() -> None:
    s = SizingSession.shared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        for text in ("Enter lines here", "Input template", "Batch defaults"):
            await user.should_see(text)
        await user.should_not_see(marker="batch-grid")
        user.find(marker="empty-import").click()
        await user.should_see("or a file path on this PC")                                # 가져오기 창
        user.find(marker="empty-add").click()                                             # 여기서 입력
        assert [ln.line_id for ln in s.project.lines] == ["1"]
        await user.should_see("Seating torque (N·m)")
        await user.should_not_see("Enter lines here")
        assert user.find(marker="batch-grid").elements.pop().options["rowData"][0]["line_id"] == "1"


async def test_match_fills_the_grid_and_the_line_tabs() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        for text in ("Matched — ", "Product options", "Actuator handwheel", "Coupling", "Power supply", "Actuator performance",
                     "Gearbox performance", "Warnings", "Item & price (internal)", "Calculation", "MA03/2.2kW/43RPM/ON-OFF",
                     "⚠ Check 1", "Alternatives ("):
            await user.should_see(text)
        for text in ("Source", "Inside Sales Guide"):                                     # 화면에 출처 · 문서 이름이 없다
            await user.should_not_see(text)
        assert user.find(marker="line-tabs").elements.pop().value == "Result"            # Match 뒤에는 결과 탭을 보인다
        grid = user.find(marker="batch-grid").elements.pop()
        assert grid.options["rowData"][0]["matching_result"] == "MA03 2.2kW 43rpm"
        user.find(marker="matched-grid").trigger("cellClicked", {"data": {"matching_result": "MA03 3.7kW 43rpm"}})
        await user.should_see("MA03 3.7kW 43rpm  (Alt.)")                               # 대안을 고르면 Alt.
        assert grid.options["rowData"][0]["alt"] == "✓"


async def test_match_pressed_twice_runs_once(monkeypatch: pytest.MonkeyPatch) -> None:
    """[Match]를 잇달아 두 번 눌러도 한 번만 돈다. 끝난 뒤에는 다시 돈다."""
    s = prepared()
    real, calls = s.match, []

    def slow(ids=None) -> bool:
        calls.append(ids)
        time.sleep(0.2)
        return real(ids)

    async def matched(times: int) -> None:
        for _ in range(100):
            if user.notify.messages.count("Matched 1 line(s)") == times:
                return
            await asyncio.sleep(0.05)

    monkeypatch.setattr(s, "match", slow)
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        user.find(marker="match").click()                                                 # 도는 중에 또 눌렀다
        await matched(1)
        await redrawn()
        assert len(calls) == 1 and user.notify.messages.count("Matched 1 line(s)") == 1
        user.find(marker="match").click()
        await matched(2)
        assert len(calls) == 2


async def test_an_error_no_handler_expected_is_shown_on_the_screen(monkeypatch: pytest.MonkeyPatch) -> None:
    """처리기가 잡지 않는 오류도 화면에 알린다 — 눌렀는데 아무 일도 없는 것처럼 보이지 않는다. 비동기 처리기([Match])도 같다."""
    s = prepared()

    def broken(*_) -> None:
        raise TypeError("boom")

    monkeypatch.setattr(s, "add_line", broken)
    monkeypatch.setattr(s, "match", broken)
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="add-line").click()
        assert user.notify.contains("처리하지 못했다 (TypeError): boom")
        user.find(marker="match").click()
        for _ in range(100):
            if len(user.notify.messages) == 2:
                break
            await asyncio.sleep(0.05)
        assert user.notify.messages == ["처리하지 못했다 (TypeError): boom"] * 2
        monkeypatch.undo()                                                                # 오류 뒤에도 [Match]는 다시 눌린다
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)


async def test_the_datasheet_button_downloads_the_sized_batch() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        user.find(marker="datasheet").click()
        response = await user.download.next()
        sheet = load_workbook(BytesIO(response.content))["Table"]
        assert (sheet["W6"].value, sheet["W7"].value) == ("Matching result", "MA03 2.2kW 43rpm")


async def test_the_quotation_button_downloads_the_quote_once_the_batch_is_sized() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="quotation").click()
        await user.should_see("사이징된 줄이 없다")                                        # Match 전에는 까닭을 알린다
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        user.find(marker="quotation").click()
        response = await user.download.next()
        wb = load_workbook(BytesIO(response.content))
        assert wb.sheetnames == ["Quotation", "Detail"]
        assert (wb["Detail"]["B15"].value, wb["Detail"]["T15"].value) == ("GV-101", "MA03")


async def test_the_datasheet_and_quotation_buttons_tell_which_lines_were_not_matched() -> None:
    """고친 줄(Not sized)이 섞여 있으면 데이터시트는 알리고 내려주고, 견적서는 그 줄을 알리며 막는다."""
    s = prepared([GATE, {**GATE, "A": 2, "B": "GV-102"}])
    s.match()
    s.edit_cell("2", "seating_torque_nm", 450)
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="datasheet").click()
        response = await user.download.next()
        assert user.notify.contains("Match를 돌리지 않은 줄(Line 2)")
        assert load_workbook(BytesIO(response.content))["Table"]["W8"].value is None
        user.find(marker="quotation").click()
        await user.should_see("Match를 돌리지 않은 줄이 있다 (Line 2)")


async def test_grid_cell_overrides_batch_defaults_and_bad_values_are_refused() -> None:
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        cells = user.find(marker="batch-grid")
        cells.trigger("cellValueChanged", {"data": {"line_id": "1"}, "colId": "voltage_v", "newValue": 415})
        assert s.line_inputs("1") == {"voltage_v": 415.0}
        grid = cells.elements.pop()
        assert grid.options["rowData"][0]["_overridden"] == ["voltage_v"]                  # 굵게 보이는 칸
        await redrawn()
        assert "override-field" in user.find(marker="field voltage_v").elements.pop().classes   # 폼도 같이 바뀐다
        columns = {c.get("field"): c for d in grid.options["columnDefs"] for c in d.get("children", [d])}
        assert "override-cell" in columns["turn_type"]["cellClassRules"]                  # 줄 설정 열
        assert "cellClassRules" not in columns["seating_torque_nm"]                        # 밸브 값 열은 물려받지 않는다
        user.find(marker="batch-grid").trigger("cellValueChanged",
                                               {"data": {"line_id": "1"}, "colId": "requires_gearbox", "newValue": "Maybe"})
        assert user.notify.contains("requires_gearbox")                                     # 고를 수 없는 값은 받지 않고 알린다
        assert s.line_inputs("1") == {"voltage_v": 415.0}


async def test_the_input_tab_edits_the_line_and_shows_inherited_cells() -> None:
    """Input 탭의 칸 = 격자 칸. 고치면 격자도 바뀐다. 줄 설정은 물려받은 값이 흐리게, 덮어쓰면 굵게, 비우면 다시 물려받는다."""
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="field seating_torque_nm").trigger("blur", "450")                # 칸을 떠날 때 그 칸의 글자를 넣는다
        assert s.project.lines[0].seating_torque_nm == 450.0
        assert user.find(marker="field seating_torque_nm").elements.pop().value == 450.0
        user.find(marker="field valve_tag").trigger("keydown.enter", "GV-101A")           # Enter도 넣는다
        assert s.project.lines[0].valve_tag == "GV-101A"
        user.find(marker="field number_of_turns").trigger("blur", "many")                 # 읽을 수 없는 값은 받지 않고 알린다
        assert user.notify.contains("number_of_turns") and s.project.lines[0].number_of_turns == 30
        grid = user.find(marker="batch-grid").elements.pop()
        assert grid.options["rowData"][0]["seating_torque_nm"] == 450.0
        duty = user.find(marker="field duty").elements.pop()
        assert "inherited-field" in duty.classes
        duty.value = "Modulating"
        assert s.line_inputs("1") == {"duty": "Modulating"} and grid.options["rowData"][0]["duty"] == "Modulating"
        assert "override-field" in duty.classes and "inherited-field" not in duty.classes
        duty.value = None                                                                 # 비우면 Batch defaults를 다시 물려받는다
        assert s.line_inputs("1") == {} and duty.value == "Isolating" and "inherited-field" in duty.classes
        ranges = user.find(marker="field gearbox_ranges").elements.pop()
        ranges.value = ["SBWG"]
        assert s.line_inputs("1") == {"gearbox_ranges": ["SBWG"]}


async def test_a_kgfm_batch_shows_and_takes_kgfm_on_the_screen() -> None:
    s = prepared()
    s.apply_settings(s.settings.with_(units=Units(torque="kgf.m", force="kgf")))
    async with user_simulation(root) as user:
        await user.open("/batch")
        for text in ("Seating torque (kgf·m)", "Seating thrust (kgf)", "kgf·m · kgf · mm"):
            await user.should_see(text)
        grid = user.find(marker="batch-grid").elements.pop()
        assert "Torque (kgf·m)" in headers(grid.options["columnDefs"])
        assert user.find(marker="field seating_torque_nm").elements.pop().value == 51.0204
        user.find(marker="field seating_torque_nm").trigger("blur", "10")
        assert s.project.lines[0].seating_torque_nm == pytest.approx(98.0)                # 10 kgf·m = 98 N·m


async def test_column_views_switch_the_grid_columns() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        grid = user.find(marker="batch-grid").elements.pop()
        assert "Seating" in headers(grid.options["columnDefs"])
        user.find(marker="views").elements.pop().value = "Result"
        heads = headers(grid.options["columnDefs"])
        assert {"Valve tag", "Matching result", "Item name", "Price (KRW)", "Weight", "Calculated safety factors"} <= set(heads)
        assert "Seating" not in heads
        user.find(marker="views").elements.pop().value = "All"
        assert {"Seating", "Rated"} <= set(headers(grid.options["columnDefs"]))


async def test_add_duplicate_reset_and_delete_lines() -> None:
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="add-line").click()
        assert [ln.line_id for ln in s.project.lines] == ["1", "2"]
        await user.should_see("Line 2")                                                   # 새 줄을 본다
        s.set_input("1", "voltage_v", 415.0)
        user.find(marker="reset").click()
        user.find(marker="confirm Reset").click()                                         # 체크한 줄이 없으면 모든 줄
        assert s.line_inputs("1") == {}
        s.set_input("1", "voltage_v", 440.0)
        user.find(marker="batch-grid").trigger("cellClicked", {"data": {"line_id": "1"}})  # 1번 줄을 본다
        user.find(marker="duplicate").click()                                             # 체크한 줄이 없으면 보고 있는 줄
        assert [ln.line_id for ln in s.project.lines] == ["1", "2", "3"]
        assert s.project.lines[2].valve_tag == "GV-101" and s.line_inputs("3") == {"voltage_v": 440.0}
        user.find(marker="batch-grid").trigger("rowSelected", {"data": {"line_id": "2"}, "selected": True})
        user.find(marker="delete").click()
        user.find(marker="confirm Delete").click()
        assert [ln.line_id for ln in s.project.lines] == ["1", "3"]


async def test_batch_settings_dialog_applies_to_all_lines() -> None:
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="batch-settings").click()
        for text in ("Default values (RQM General)", "Safety factors (%)", "Available actuators · gearboxes", "Units"):
            await user.should_see(text)
        user.find(marker="apply-settings").click()
        assert user.notify.contains("Batch settings applied")
        assert s.settings.actuator_ranges == ("MA",)                                      # 폼이 원본의 기본 선택 계열을 보였다


async def test_batch_settings_dialog_keeps_a_voltage_outside_the_list_and_refuses_a_blank_tolerance() -> None:
    """저장된 전압이 고른 계열의 전압 목록에 없어도 [Apply]가 지우지 않는다. 빈 Tol. %는 대화창을 닫지 않고 알린다."""
    s = prepared()
    s.apply_settings(s.settings.with_(voltage_v=690.0))
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="batch-settings").click()
        await user.should_see("Safety factors (%)")
        user.find(marker="apply-settings").click()
        assert user.notify.contains("Batch settings applied") and s.settings.voltage_v == 690.0
        user.find(marker="batch-settings").click()
        await user.should_see("Safety factors (%)")
        tolerances = [e for e in user.find(kind=ui.number).elements if e.props.get("label") == "Tol. − %"]
        assert len(tolerances) == 1                                                       # 대화창은 하나다 — 닫은 대화창의 칸이 남지 않는다
        tolerances[0].value = None
        user.find(marker="apply-settings").click()
        assert user.notify.contains("Tol. − %: 비어 있다") and s.settings.stroke_time_tolerance_min_pct == 50.0


async def test_data_admin_shows_the_master_and_reloads_it() -> None:
    async with user_simulation(root) as user:
        await user.open("/admin")
        for text in ("Data Admin", "sizing.xlsx — Sizing data — actuators, gearboxes, options", "prices.xlsx — Prices (internal)",
                     "Price list: NOAH 가격 BACK DATA · 2024-02-15 · KRW", "Blank cells (unknown)", "Data ✓"):
            await user.should_see(text)
        await user.should_not_see("configuration.xlsx")
        await user.should_not_see("Load")                                                 # 따로 불러오는 단계가 없다
        user.find(marker="reload").click()
        assert user.notify.contains("Reloaded")
        await user.should_see("Data ✓")


async def test_aggrid_and_download_work_here() -> None:
    """이 env(Python 3.13, 한글 경로)에서 격자와 내려받기가 도는지 본다."""

    def page() -> None:
        ui.aggrid({"columnDefs": [{"field": "모델"}], "rowData": [{"모델": "MA01 0.4kW 19rpm"}]})
        ui.button("받기", on_click=lambda: ui.download.content(b"ok", "데이터시트.xlsx"))

    async with user_simulation(page) as user:
        await user.open("/")
        grid = user.find(ui.aggrid).elements.pop()
        assert grid.options["rowData"][0]["모델"] == "MA01 0.4kW 19rpm"
        user.find("받기").click()
        response = await user.download.next()
        assert response.content == b"ok"
