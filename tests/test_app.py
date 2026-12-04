"""화면 시험 — 브라우저 없이 NiceGUI user_simulation으로 돈다. SST 배치 화면 구조(docs/sst.md "화면 구조")를 본다:
앱바 · 경로, 배치 머리, 열 보기 여섯, [+ Line] [Delete] [Reset] [Match], Batch 격자(겹친 머리 · 덮어쓴 칸 굵게),
고른 줄의 Matched · Product options · 성능 패널 넷, 그리고 Batch settings · Data Admin."""

import runpy
import sys
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.testing import user_simulation

from app.layout import root
from sizing.service import VIEWS, SizingSession
from tests.conftest import GATE, batch_bytes

ROOT = Path(__file__).resolve().parents[1]

pytestmark = pytest.mark.anyio


def prepared(lines: list[dict] = (GATE,)) -> SizingSession:
    """화면이 쓰는 세션(앱 홈에 하나)을 미리 채운다 — 원본을 불러오고 Batch 엑셀을 가져온다."""
    s = SizingSession.shared()
    assert s.import_batch(batch_bytes(list(lines)), "gate.xlsx") == []
    return s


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


async def test_batch_screen_has_the_sst_structure() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        for text in ("Sizing & Selection", "Home", "Batch reference number:", "Assignee:", "Units — Length mm",
                     "Batch settings", "Import Excel", "Datasheet", "Columns", "+ Line", "Delete", "Reset", "Match",
                     "Lines 1 — Not sized 1", "Not sized — [Match]"):
            await user.should_see(text)
        assert list(user.find(ui.toggle).elements.pop().options) == list(VIEWS)
        grid = user.find(marker="batch-grid").elements.pop()
        heads = headers(grid.options["columnDefs"])
        assert {"Line ID", "Status", "Warnings", "Alternatives", "Valve", "Seating", "Modulating", "Coupling", "Stroke",
                "MAST", "Range name", "Matching result", "Alt.", "Rated", "Resultant thrust (kN)"} <= set(heads)
        row = grid.options["rowData"][0]
        assert (row["line_id"], row["status"], row["voltage_v"]) == ("1", "Not sized", 380.0)


async def test_match_fills_the_grid_and_the_line_panels() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        for text in ("Matched — ", "Product options", "Actuator handwheel", "Coupling", "Power supply", "Actuator performance",
                     "Gearbox performance", "Warnings", "Item & price (internal)", "Calculation", "MA03/2.2kW/43RPM/ON-OFF",
                     "Lines 1 — ⚠ Check 1"):
            await user.should_see(text)
        grid = user.find(marker="batch-grid").elements.pop()
        assert grid.options["rowData"][0]["matching_result"] == "MA03 2.2kW 43rpm"
        user.find(marker="matched-grid").trigger("cellClicked", {"data": {"matching_result": "MA03 3.7kW 43rpm"}})
        await user.should_see("Matching result: MA03 3.7kW 43rpm  (Alt.)")              # 대안을 고르면 Alt.
        assert grid.options["rowData"][0]["alt"] == "✓"


async def test_grid_cell_overrides_batch_settings_and_bad_values_are_refused() -> None:
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        cells = user.find(marker="batch-grid")
        cells.trigger("cellValueChanged", {"data": {"line_id": "1"}, "colId": "voltage_v", "newValue": 415})
        assert s.line_inputs("1") == {"voltage_v": 415.0}
        grid = cells.elements.pop()
        assert grid.options["rowData"][0]["_overridden"] == ["voltage_v"]                  # 굵게 보이는 칸
        columns = {c.get("field"): c for d in grid.options["columnDefs"] for c in d.get("children", [d])}
        assert "override-cell" in columns["turn_type"]["cellClassRules"]                  # 줄 입력 열(Valve details의 Turn type)
        assert "cellClassRules" not in columns["seating_torque_nm"]                          # 밸브 값 열은 물려받지 않는다
        user.find(marker="batch-grid").trigger("cellValueChanged",
                                               {"data": {"line_id": "1"}, "colId": "requires_gearbox", "newValue": "Maybe"})
        assert user.notify.contains("requires_gearbox")                                     # 고를 수 없는 값은 받지 않고 알린다
        assert s.line_inputs("1") == {"voltage_v": 415.0}


async def test_column_views_switch_the_grid_columns() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        grid = user.find(marker="batch-grid").elements.pop()
        assert "Seating" in headers(grid.options["columnDefs"])
        user.find(ui.toggle).elements.pop().value = "Result details"
        heads = headers(grid.options["columnDefs"])
        assert {"Item name", "Price (KRW)", "Weight", "Calculated safety factors"} <= set(heads) and "Seating" not in heads


async def test_add_reset_and_delete_lines() -> None:
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="add-line").click()
        assert [ln.line_id for ln in s.project.lines] == ["1", "2"]
        s.set_input("1", "voltage_v", 415.0)
        user.find(marker="reset").click()
        user.find(marker="confirm Reset").click()                                         # 고른 줄이 없으면 모든 줄
        assert s.line_inputs("1") == {}
        user.find(marker="batch-grid").trigger("rowSelected", {"data": {"line_id": "2"}, "selected": True})
        user.find(marker="delete").click()
        user.find(marker="confirm Delete").click()
        assert [ln.line_id for ln in s.project.lines] == ["1"]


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


async def test_data_admin_shows_the_master_and_reloads_it() -> None:
    async with user_simulation(root) as user:
        await user.open("/admin")
        for text in ("Data Admin", "sizing.xlsx — Sizing data — actuators and gearboxes", "configuration.xlsx — Product options",
                     "prices.xlsx — Prices (internal)", "Blank cells (unknown)", "Data ✓"):
            await user.should_see(text)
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
