"""화면 시험 — 브라우저 없이 NiceGUI user_simulation으로 돈다. Batch 화면(줄 목록 + 탭)을 본다:
앱바 · 경로, 배치 머리, 도구 줄 하나, Batch defaults 요약, 개수 칩 · 열 보기 넷(Warnings 보기 = 줄 × 경고 이름), Batch 격자(겹친 머리 · 덮어쓴 칸 굵게),
고른 줄의 탭 다섯(Input 폼 · Result · Alternatives · Configuration · Price), 빈 화면 카드, 그리고 Batch settings · Data Admin."""

import asyncio
import runpy
import shutil
import sys
import time
from io import BytesIO
from pathlib import Path

import pytest
from nicegui import ui
from openpyxl import load_workbook
from nicegui.testing import user_simulation

from app.batch import GRID_MAX, GRID_MIN, grid_height
from app.layout import root
from app.line_panel import TABS
from sizing.domain.requirement import Units
from sizing.project import projects_dir
from sizing.service import ENV_MASTER, VIEWS, SizingSession
from tests.conftest import EXAMPLE_MASTER, GATE, batch_bytes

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


async def test_open_runs_once_and_asks_the_session_which_batch_is_open(monkeypatch: pytest.MonkeyPatch) -> None:
    """Home의 [Open] — 여는 중에 또 눌러도 한 번만 연다. 무엇이 열려 있는지는 누를 때 세션이 본다: 목록을 그린 뒤 다른 창에서
    배치를 바꿨으면, "(open)"으로 그려진 줄의 [Open]도 그 배치를 연다(그리지 않으면 다른 배치의 화면으로 간다).
    여는 동안 누른 버튼이 도는 표시를 보인다 — 큰 배치는 다시 계산에 10초 넘게 걸려, 표시가 없으면 눌리지 않은 것처럼 보인다."""
    s = SizingSession.shared()
    s.new_project("배치 B")
    other = str(s.project.path)
    s.new_project("배치 A")
    real, calls = s.open_project, []

    def slow(path: str) -> None:
        calls.append(path)
        time.sleep(0.2)
        real(path)

    monkeypatch.setattr(s, "open_project", slow)
    async with user_simulation(root) as user:
        await user.open("/")
        await user.should_see("배치 A  (open)")
        real(other)                                                                       # 다른 창에서 배치 B를 열었다
        user.find(marker="open 배치 A").click()
        user.find(marker="open 배치 A").click()                                           # 여는 중에 또 눌렀다
        await asyncio.sleep(0.05)
        assert "loading" in user.find(marker="open 배치 A").elements.pop().props
        await user.should_see("Batch 배치 A", retries=50)
        assert len(calls) == 1 and s.project.name == "배치 A"
        assert not any("처리하지 못함" in m for m in user.notify.messages), user.notify.messages


async def test_the_batch_page_follows_the_batch_another_window_opened(monkeypatch: pytest.MonkeyPatch) -> None:
    """세션은 앱에 하나다 — 다른 창에서 다른 배치를 열면 이 창의 Batch 화면도 그 배치를 다시 그리고 알린다. 옛 배치를 보인 채
    칸을 고치면 그 값이 지금 배치의 같은 Line ID 줄에 들어가 저장된다(화면은 Line ID만 넘긴다)."""
    from app import batch
    monkeypatch.setattr(batch, "FOLLOW_SECONDS", 0.05)
    s = SizingSession.shared()
    s.new_project("배치 B")
    s.import_batch(batch_bytes([{**GATE, "B": "B-VALVE"}]), "b.xlsx")
    other = str(s.project.path)
    s.new_project("배치 A")
    s.import_batch(batch_bytes([GATE]), "a.xlsx")
    async with user_simulation(root) as user:
        await user.open("/batch")
        await user.should_see("Batch 배치 A")
        assert user.find(marker="batch-grid").elements.pop().options["rowData"][0]["valve_tag"] == "GV-101"
        s.open_project(other)                                                             # 다른 창에서 배치 B를 열었다
        await user.should_see("Batch 배치 B", retries=50)
        await user.should_not_see("Batch 배치 A")
        row = user.find(marker="batch-grid").elements.pop().options["rowData"][0]
        assert (row["valve_tag"], row["status"]) == ("B-VALVE", "⚠ Check")                # 열면서 다시 계산한 결과까지
        assert user.notify.messages == ["다른 창에서 배치 변경됨 — 현재 배치 표시"]
        await asyncio.sleep(0.2)
        assert len(user.notify.messages) == 1                                             # 한 번만 알린다


@pytest.mark.parametrize("action", ["timer", "grid", "input", "settings"])
async def test_a_unit_change_in_another_window_refreshes_both_editors(action, monkeypatch: pytest.MonkeyPatch) -> None:
    """주기적으로 다시 그리기 전이라도 N·m으로 보인 칸의 값을 kgf·m으로 저장하거나 옛 설정을 덮어쓰지 않는다."""
    from app import batch
    monkeypatch.setattr(batch, "FOLLOW_SECONDS", 0.05 if action == "timer" else 60)
    s = prepared()
    edit = {"data": {"line_id": "1"}, "colId": "seating_torque_nm", "newValue": 100}
    async with user_simulation(root) as user:
        await user.open("/batch")
        await user.should_see("Seating torque (N·m)")
        if action == "settings":
            user.find(marker="batch-settings").click()
        s.apply_settings(s.settings.with_(units=Units(torque="kgf.m")))
        before = s.project.path.read_bytes()
        if action == "grid":
            user.find(marker="batch-grid").trigger("cellValueChanged", edit)
        elif action == "input":
            user.find(marker="field seating_torque_nm").trigger("blur", "100")
        elif action == "settings":
            user.find(marker="apply-settings").click()
        await user.should_see("Seating torque (kgf·m)", retries=50)
        assert s.project.path.read_bytes() == before
        assert "Torque (kgf·m)" in headers(user.find(marker="batch-grid").elements.pop().options["columnDefs"])
        user.find(marker="batch-grid").trigger("cellValueChanged", edit)
        assert s.project.lines[0].seating_torque_nm == pytest.approx(980)


@pytest.mark.parametrize("action", ["Delete", "Reset"])
async def test_an_open_confirmation_does_not_change_another_batch(action, monkeypatch: pytest.MonkeyPatch) -> None:
    """창을 연 뒤 세션이 바뀌었다. 타이머가 돌기 전의 확인도 같은 Line ID를 가진 새 배치를 고치지 않는다."""
    from app import batch
    monkeypatch.setattr(batch, "FOLLOW_SECONDS", 60)
    s = SizingSession.shared()
    s.new_project("B")
    s.import_batch(batch_bytes([{**GATE, "B": "B-VALVE", "BK": 440}]), "b.xlsx")
    other = s.project.path
    s.new_project("A")
    s.import_batch(batch_bytes([GATE]), "a.xlsx")
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker=action.lower()).click()
        await user.should_see(marker=f"confirm {action}")
        s.open_project(str(other))
        before = other.read_bytes()
        user.find(marker=f"confirm {action}").click()
        await user.should_see("Batch B")
        assert other.read_bytes() == before
        assert s.project.lines[0].valve_tag == "B-VALVE" and s.line_inputs("1") == {"voltage_v": 440.0}


async def test_upload_finishing_after_a_redraw_cannot_replace_the_current_lines(monkeypatch: pytest.MonkeyPatch) -> None:
    """파일을 읽는 동안 다른 창에서 같은 배치에 새 줄을 가져왔고, 타이머가 이미 그 줄을 그렸다."""
    from app import batch
    monkeypatch.setattr(batch, "FOLLOW_SECONDS", 0.05)
    s = prepared()
    started, resume = asyncio.Event(), asyncio.Event()

    class Pending(ui.upload.SmallFileUpload):
        async def read(self) -> bytes:
            started.set()
            await resume.wait()
            return await super().read()

    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="import").click()
        upload = user.find(ui.upload).elements.pop()
        await upload.handle_uploads([Pending("old.xlsx", "application/octet-stream", batch_bytes([GATE]))])
        await asyncio.wait_for(started.wait(), timeout=2)
        s.import_batch(batch_bytes([{**GATE, "B": "NEW"}]), "new.xlsx")
        await user.should_see("Imported: new.xlsx", retries=50)
        resume.set()
        await redrawn()
        assert s.project.batch_file == "new.xlsx" and s.project.lines[0].valve_tag == "NEW"


async def test_match_reconciling_an_old_choice_is_not_an_edit_from_another_window() -> None:
    s = prepared()
    s.match()
    s.select("1", "MA03 3.7kW 43rpm")
    s.set_input("1", "voltage_v", 415.0)
    s.set_input("1", "frequency_hz", "50")
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        assert user.notify.contains("새 결과에 없어 1순위로 되돌림")
        assert not user.notify.contains("다른 창")


async def test_batch_screen_is_one_toolbar_a_line_grid_and_the_line_tabs() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        for text in ("Sizing & Selection", "Home", "Batch reference number: —", "Import Excel", "+ Line", "Duplicate", "Delete",
                     "Reset", "Match", "Datasheet", "Batch defaults", "Multi · Isolating · 3ph 380 V 60 Hz", "Lines 1",
                     "Not sized 1", "Columns", "Line 1", "GV-101", "Input", "Result", "Alternatives", "Configuration", "Price",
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
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        for text in ("Matched — ", "Product options", "Actuator handwheel", "Coupling", "Power supply", "Actuator performance",
                     "Gearbox performance", "Warnings", "Item name", "Options", "Price (internal)", "Missing prices", "Calculation",
                     "MA03/F16/2.2kW/43RPM/ON-OFF",
                     "⚠ Check 1", "Alternatives ("):
            await user.should_see(text)
        for text in ("Source", "Inside Sales Guide"):                                     # 화면에 출처 · 문서 이름이 없다
            await user.should_not_see(text)
        assert user.find(marker="line-tabs").elements.pop().value == "Result"            # Match 뒤에는 결과 탭을 보인다
        grid = user.find(marker="batch-grid").elements.pop()
        assert grid.options["rowData"][0]["matching_result"] == "MA03 F16 2.2kW 43rpm"
        assert user.find(marker="calculation").elements.pop().value is True              # Calculation은 펼쳐져 있다 (접을 수 있다)
        row = next(r for r in user.find(marker="matched-grid").elements.pop().options["rowData"] if r["key"] == "MA03 3.7kW 43rpm")
        assert row["matching_result"] == "MA03 F16 3.7kW 43rpm"                           # 보이는 이름에는 플랜지가 붙고, 고를 때는 key를 넘긴다
        user.find(marker="matched-grid").trigger("cellClicked", {"data": row})
        await user.should_see("밸브 선정 검토")
        assert s.project.choices == {}
        compared = user.find(marker="review-compare").elements.pop()                       # 비교표의 값 이름은 격자 · Result 탭과 같다
        names = {e.text for e in compared.descendants() if isinstance(e, ui.label)}
        assert {"Matching result", "Rated torque", "Rated thrust", "Resultant thrust", "Stroke time"} <= names
        assert not {"조합", "정격 토크", "정격 추력", "결과 추력", "작동시간"} & names
        await user.should_see("Rated torque +")                                           # 현재 선정과의 차이
        user.find(marker="review-confirm").click()
        await user.should_see("→ MA03 F16 3.7kW 43rpm")
        await user.should_see("Rated torque 616 →")                                       # 변경 확인창
        await user.should_see("Stroke time 41.9 → 41.9 s")
        user.find(marker="review-cancel").click()
        assert s.project.choices == {} and grid.options["rowData"][0]["alt"] != "✓"
        user.find(marker="review-confirm").click()
        user.find(marker="review-reason").type("납기")
        user.find(marker="review-apply").click()
        await redrawn()
        assert s.project.choices == {"1": row["key"]}
        await user.should_see("납기")
        await user.should_see("MA03 F16 3.7kW 43rpm  (Alt.)")                           # 대안을 고르면 Alt.
        assert grid.options["rowData"][0]["alt"] == "✓"
        await user.should_not_see(marker="flange-select")                                # 직결 — 고를 플랜지가 없다
        user.find(marker="review-undo").click()
        await redrawn()
        assert s.project.choices == {}
        assert grid.options["rowData"][0]["matching_result"] == "MA03 F16 2.2kW 43rpm"
        await user.should_not_see(marker="review-undo")


async def test_review_filters_lines_and_returns_to_the_right_configuration() -> None:
    s = prepared([GATE, {**GATE, "A": 2, "B": "GV-102", "I": 300}])
    s.match()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="views").elements.pop().value = "Warnings"
        await redrawn()
        user.find(marker="warning-Flange rating").trigger("click", {})
        await user.should_see("밸브 선정 검토")
        assert user.find(marker="review-filter").elements.pop().value == "Flange rating"
        await user.should_see(marker="review-row-2")
        await user.should_not_see(marker="review-row-1")
        user.find(marker="review-확인 필요").click()
        await redrawn()
        await user.should_see(marker="review-row-1")
        user.find(marker="review-next").click()
        await redrawn()
        assert "active" in user.find(marker="review-row-1").elements.pop().classes
        user.find(marker="review-checklist").click()
        await user.should_see("기술 · 입력 확인 2줄")
        user.find(marker="check-2").click()
        await redrawn()
        user.find(marker="review-config").click()
        await redrawn()
        assert user.find(marker="line-tabs").elements.pop().value == "Configuration"
        grid = user.find(marker="batch-grid").elements.pop()
        assert [r["line_id"] for r in grid.options["rowData"] if r["_current"]] == ["2"]
        assert not s.project.choices


async def test_review_search_preview_and_compatible_option_switch() -> None:
    s = prepared()
    s.match()
    s.set_options("1", {"EXP"})
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="status-⚠ Check").trigger("click", {})
        await user.should_see(marker="review-search")
        user.find(marker="review-search").click()
        user.find(marker="review-query").type("MA03 56rpm")
        grid = user.find(marker="review-results").elements.pop()
        assert [c["headerName"] for c in grid.options["columnDefs"]] == ["순위", "Matching result", "Stroke time (s)", "판정"]
        assert grid.options["rowData"] and all("56rpm" in r["name"] for r in grid.options["rowData"])
        candidate = grid.options["rowData"][-1]
        user.find(marker="review-results").trigger("cellClicked", {"data": candidate})
        await redrawn()
        user.find(marker="review-confirm").click()
        await user.should_see("→ " + candidate["name"])
        await user.should_see("옵션　EXP → EXP")
        user.find(marker="review-keep").click()
        await user.should_see("옵션　EXP → 없음")
        assert not s.project.choices and s.selected_options("1") == {"EXP"}
        user.find(marker="review-apply").click()
        await redrawn()
        assert s.project.choices == {"1": candidate["key"]} and not s.selected_options("1")
        user.find(marker="review-undo").click()
        await redrawn()
        assert not s.project.choices and s.selected_options("1") == {"EXP"}


async def test_review_cannot_overwrite_another_windows_changes() -> None:
    s = prepared()
    s.match()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="review").click()
        user.find(marker="review-confirm").click()
        s.set_options("1", {"EXP"})
        user.find(marker="review-apply").click()
        assert not s.project.choices and s.selected_options("1") == {"EXP"}
        assert any("배치 변경" in note for note in user.notify.messages)


async def test_review_keeps_the_confirmation_after_a_failed_save_and_applies_on_the_next_try(monkeypatch: pytest.MonkeyPatch) -> None:
    """저장에 실패하면 변경 전 그대로다 — 다른 창의 변경으로 알리지 않고, 열어 둔 확인창에서 다시 적용할 수 있다
    (전에는 변경 번호만 올라가 "다른 창에서 배치 변경됨"이 뒤따랐고 검토를 다시 열어야 했다)."""
    from app import batch
    monkeypatch.setattr(batch, "FOLLOW_SECONDS", 0.05)
    s = prepared()
    s.match()

    def fail() -> None:
        raise PermissionError("배치 파일이 열려 있음")

    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="review").click()
        user.find(marker="review-confirm").click()
        with monkeypatch.context() as broken:
            broken.setattr(s.project, "save", fail)
            user.find(marker="review-apply").click()
            await asyncio.sleep(0.3)                                                      # 다른 창의 변경을 보는 타이머가 여러 번 돈다
        assert not s.project.choices
        assert user.notify.messages == ["배치 저장 실패 — 변경 전 상태 유지 · 배치 파일이 열려 있음"]
        user.find(marker="review-apply").click()
        await redrawn()
        assert s.project.choices and len(user.notify.messages) == 1


async def test_review_of_unsized_lines_shows_the_input_and_the_existing_quotation_block() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="review").click()
        await user.should_see("선정할 후보 없음")
        await user.should_not_see(marker="review-confirm")
        user.find(marker="review-checklist").click()
        await user.should_see("견적서 생성 불가")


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


async def test_leaving_the_batch_page_while_match_runs_is_quiet_and_coming_back_waits_for_it(monkeypatch: pytest.MonkeyPatch) -> None:
    """Match가 도는 중에 다른 화면으로 가도 오류 알림이 뜨지 않는다 — 결과는 세션에 남는다. 도는 중에 돌아오면 [Match]는 눌리지 않고
    (한 번만 돈다), 끝나면 결과가 그려진다."""
    from sizing.service import session_match
    s = prepared()
    real, calls = session_match.Matcher.match, []

    def slow(self, req):
        calls.append(req.line.line_id)
        time.sleep(0.6)
        return real(self, req)

    monkeypatch.setattr(session_match.Matcher, "match", slow)
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await asyncio.sleep(0.1)
        assert s.matching
        user.navigate.to("/")                                                             # 도는 중에 Home으로
        await user.should_see("Batches")
        user.navigate.to("/batch")                                                        # 아직 도는 중에 돌아왔다
        await user.should_see("Batch defaults")
        assert s.matching and "loading" in user.find(marker="match").elements.pop().props
        user.find(marker="match").click()                                                 # 눌러도 또 돌지 않는다
        await user.should_see("Output performance", retries=100)                          # 끝나면 결과를 그린다
        assert calls == ["1"] and not s.matching
        assert "loading" not in user.find(marker="match").elements.pop().props
        assert not any("처리하지 못했다" in m or "이미 돌고" in m for m in user.notify.messages), user.notify.messages
        user.find(marker="match").click()                                                 # 끝난 뒤에는 다시 돈다
        for _ in range(100):
            if len(calls) == 2 and not s.matching:
                break
            await asyncio.sleep(0.05)
        assert len(calls) == 2


async def test_notices_made_while_opening_a_batch_are_shown_when_the_batch_page_opens() -> None:
    """배치를 열면서 생긴 알림(고른 대안 · 핸들을 돌렸다, 다시 계산하지 못했다)은 Batch 화면을 열자마자 한 번 보인다 —
    다음 [Match]까지 묻혀 있지 않는다. 여러 줄이어도 알림은 하나다."""
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/")
        s.notices += ["Line 1: 고른 대안 A가 새 결과에 없어 1순위로 되돌림", "Line 2: 선택한 핸드휠(top)은 MA03에 없어 표준 핸드휠로 되돌림"]
        user.navigate.to("/batch")
        await user.should_see("Batch defaults")
        assert user.notify.messages == ["Line 1: 고른 대안 A가 새 결과에 없어 1순위로 되돌림\nLine 2: 선택한 핸드휠(top)은 MA03에 없어 표준 핸드휠로 되돌림"]
        assert s.notices == []


async def test_a_blocked_match_redraws_the_band_and_the_data_chip_together(monkeypatch: pytest.MonkeyPatch) -> None:
    """화면을 연 뒤에 마스터 데이터 파일이 변경됨 — [Match]를 누르면 까닭을 알리고, "Match is blocked" 띠와 앱바의 Data 칩이 같이 바뀐다."""
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        await user.should_see("Data ✓")
        await user.should_not_see("Match is blocked")
        monkeypatch.setattr(s.master, "changed_files", lambda: ["sizing.xlsx"])
        user.find(marker="match").click()
        await user.should_see("Match is blocked — 마스터 데이터 파일이 변경됨 (sizing.xlsx)", retries=100)
        await user.should_see("Data ⚠")
        assert user.notify.contains("마스터 데이터 파일이 변경됨 (sizing.xlsx)")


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
        assert user.notify.contains("처리하지 못함 (TypeError): boom")
        user.find(marker="match").click()
        for _ in range(100):
            if len(user.notify.messages) == 2:
                break
            await asyncio.sleep(0.05)
        assert user.notify.messages == ["처리하지 못함 (TypeError): boom"] * 2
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
        assert (sheet["W6"].value, sheet["W7"].value) == ("Matching result", "MA03 F16 2.2kW 43rpm")


async def test_the_quotation_button_downloads_the_quote_once_the_batch_is_sized() -> None:
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="quotation").click()
        await user.should_see("사이징된 줄 없음")                                        # Match 전에는 까닭을 알린다
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        user.find(marker="quotation").click()
        response = await user.download.next()
        wb = load_workbook(BytesIO(response.content))
        assert wb.sheetnames == ["Quotation", "Detail"]
        assert (wb["Detail"]["B15"].value, wb["Detail"]["T15"].value) == ("GV-101", "MA03")


async def test_the_quotation_button_tells_every_line_without_a_price_in_one_notice() -> None:
    """단가 없이 실리는 줄이 여럿이어도 [Quotation]의 알림은 하나다(앞의 다섯 줄 + 남은 개수) — 줄마다 하나씩 화면을 덮지 않는다."""
    s = prepared([{**GATE, "A": i, "B": f"GV-{i}", "I": 50000 if i > 1 else 500} for i in range(1, 9)])   # 2–8번 줄은 No match
    s.match()
    assert len(s.quotation_notes()) == 7
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="quotation").click()
        await user.download.next()
        assert len(user.notify.messages) == 1
        said = user.notify.messages[0].split("\n")
        assert said[0] == "Line 2 GV-2: No match — 단가 없이 포함됨" and said[-1] == "… and 2 more" and len(said) == 6


async def test_the_datasheet_and_quotation_buttons_tell_which_lines_were_not_matched() -> None:
    """고친 줄(Not sized)이 섞여 있으면 데이터시트는 알리고 내려주고, 견적서는 그 줄을 알리며 막는다."""
    s = prepared([GATE, {**GATE, "A": 2, "B": "GV-102"}])
    s.match()
    s.edit_cell("2", "seating_torque_nm", 450)
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="datasheet").click()
        response = await user.download.next()
        assert user.notify.contains("Match를 실행하지 않은 줄(Line 2)")
        assert load_workbook(BytesIO(response.content))["Table"]["W8"].value is None
        user.find(marker="quotation").click()
        await user.should_see("Match를 실행하지 않은 줄 있음 (Line 2)")


async def test_the_turns_cell_shows_the_turns_computed_from_the_stem_greyed() -> None:
    """Turns를 적지 않고 Stroke length · Stem pitch · Stem starts를 넣은 줄 — 격자(_computed)와 폼의 Turns 칸이 계산값을 흐리게 보인다.
    Turns를 적으면 그 값이 보통 글씨로 보인다."""
    s = prepared([{**GATE, "O": None, "P": 420, "BX": 7, "BY": 2}])
    async with user_simulation(root) as user:
        await user.open("/batch")
        row = user.find(marker="batch-grid").elements.pop().options["rowData"][0]
        assert (row["number_of_turns"], row["_computed"]) == (30.0, ["number_of_turns"])
        turns = user.find(marker="field number_of_turns").elements.pop()
        assert "inherited-field" in turns.classes and turns.value == "30"
        assert "inherited-field" not in user.find(marker="field stem_pitch_mm").elements.pop().classes
        user.find(marker="batch-grid").trigger("cellValueChanged", {"data": {"line_id": "1"}, "colId": "number_of_turns", "newValue": 45})
        await redrawn()
        turns = user.find(marker="field number_of_turns").elements.pop()
        assert s.project.lines[0].number_of_turns == 45.0 and "inherited-field" not in turns.classes and turns.value == "45"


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
        assert list(columns["seating_torque_nm"]["cellClassRules"]) == ["computed-cell"]   # 밸브 값 열은 물려받지 않는다 — 계산해 보인 값만 흐리게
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
        assert user.find(marker="field seating_torque_nm").elements.pop().value == "450"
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
        ranges.value = []                                                                 # 모두 지우면 빈 목록으로 덮어쓰지 않고 다시 물려받는다
        assert s.line_inputs("1") == {} and "inherited-field" in ranges.classes


async def test_a_number_field_hands_over_what_was_typed_and_never_clears_a_value_silently() -> None:
    """Input 탭의 숫자 칸은 글자 칸이다 — 친 글자가 그대로 서비스의 검증에 간다. 브라우저의 숫자 칸(type=number)은 읽지 못한 글자를
    빈 칸으로 넘겨 저장된 값을 알림 없이 지웠고, "1,5"는 15가 되었다. 읽을 수 없는 글자는 알리고 값은 그대로다."""
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        torque = user.find(marker="field seating_torque_nm").elements.pop()
        await user.should_not_see(kind=ui.number)                                         # 화면에 숫자 칸(type=number)이 없다
        assert isinstance(torque, ui.input)
        assert torque.value == "500" and torque.props["inputmode"] == "decimal"
        for typed in ("2e", "1,5", "5 0 0"):
            user.find(marker="field seating_torque_nm").trigger("blur", typed)
            assert user.notify.contains(f"seating_torque_nm: 숫자 아님 ({typed!r})")
            assert s.project.lines[0].seating_torque_nm == 500.0 and torque.value == "500"   # 값도 칸도 그대로다
        user.find(marker="field seating_torque_nm").trigger("blur", "1,250.5")            # 천 단위 쉼표는 읽는다
        assert s.project.lines[0].seating_torque_nm == 1250.5 and torque.value == "1250.5"
        before = len(user.notify.messages)
        user.find(marker="field seating_torque_nm").trigger("blur", "1250.5")             # 고치지 않고 떠났다 — 아무 일도 없다
        assert len(user.notify.messages) == before
        user.find(marker="field seating_torque_nm").trigger("blur", "")                   # 비우면 지운다(스스로 비운 것이다)
        assert s.project.lines[0].seating_torque_nm is None and torque.value == ""


async def test_a_kgfm_batch_shows_and_takes_kgfm_on_the_screen() -> None:
    s = prepared()
    s.apply_settings(s.settings.with_(units=Units(torque="kgf.m", force="kgf")))
    async with user_simulation(root) as user:
        await user.open("/batch")
        for text in ("Seating torque (kgf·m)", "Seating thrust (kgf)", "kgf·m · kgf · mm"):
            await user.should_see(text)
        grid = user.find(marker="batch-grid").elements.pop()
        assert "Torque (kgf·m)" in headers(grid.options["columnDefs"])
        assert user.find(marker="field seating_torque_nm").elements.pop().value == "51.0204"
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
        assert {"Seating", "Rated", "Low torque"} <= set(headers(grid.options["columnDefs"]))


async def test_the_warnings_view_lists_the_warning_names_and_counts_the_lines() -> None:
    """Warnings 보기 — 고정 열 옆에 경고 이름마다 한 열(좁은 열 · 사유 글 툴팁 · 정렬)이 서고, Match 뒤에는 경고 이름별 줄 수 칩이 보인다.
    경고 열이 없는 보기(Input)에서는 그 칩이 없다."""
    prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        grid = user.find(marker="batch-grid").elements.pop()
        user.find(marker="views").elements.pop().value = "Warnings"
        defs = {d["headerName"]: d for d in grid.options["columnDefs"]}
        assert {"Valve tag", "Matching result", "Input", "Low torque", "MAST", "Thrust compensation base"} <= set(defs)
        assert "Seating" not in defs and "Rated" not in defs
        mast = defs["MAST"]
        assert (mast["field"], mast["sortable"], mast["cellClass"]) == ("w_mast", True, "warning-cell")
        assert "w_mast" in mast["cellClassRules"]["warning-found"] and "_why" in mast[":tooltipValueGetter"]
        await user.should_not_see("Lines with")                                           # Match 전 — 셀 것이 없다
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        await redrawn()
        row = grid.options["rowData"][0]
        assert (row["w_low_thrust"], row["w_coupling_dimension"]) == ("✅", "⚠") and "w_coupling_dimension" in row["_warned"]
        for text in ("Lines with", "Coupling dimension 1"):
            await user.should_see(text)
        user.find(marker="views").elements.pop().value = "Input"
        await redrawn()
        await user.should_not_see("Lines with")


async def test_export_downloads_the_view_on_screen(monkeypatch: pytest.MonkeyPatch) -> None:
    """[Export] — 지금 보는 열 보기의 표를 엑셀로 내려받는다: 파일 이름에 보기 이름, [Columns]에서 숨긴 열은 빠진다."""
    s = prepared()
    s.match()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="views").elements.pop().value = "Warnings"
        user.find(marker="columns").click()
        user.find("Gearbox RPM").click()                                                  # 그 열을 숨긴다
        got: list[tuple[bytes, str]] = []
        monkeypatch.setattr(ui.download, "content", lambda content, filename: got.append((content, filename)))
        user.find(marker="export").click()
        await redrawn()
        (content, filename), = got
        assert filename == f"{s.project.slug}_warnings.xlsx"
        wb = load_workbook(BytesIO(content))
        heads = [c.value for c in wb["Warnings"][1]]
        assert wb.sheetnames == ["Warnings", "Warning reasons"] and "Gearbox" in heads and "Gearbox RPM" not in heads
        assert wb["Warnings"]["F2"].value == "MA03 F16 2.2kW 43rpm"


async def test_expand_covers_the_window_with_the_grid_and_collapse_brings_it_back() -> None:
    """[Expand] — 격자 묶음(칩 줄 + 격자)에 `grid-expanded`가 붙어 창 전체를 덮는다(높이는 CSS). 단추는 [Collapse]가 되고, 누르거나
    Esc를 누르면 돌아온다. 격자 요소는 그대로다 — 새로 만들지 않아 스크롤 · 체크한 줄 · 정렬이 남는다. 다시 그려져도 펼친 채다.
    격자는 높이를 정하는 상자(grid-box) 안에 있고, 펼친 높이는 CSS가 그 상자에 준다."""
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        area, grid = user.find(marker="grid-area").elements.pop(), user.find(marker="batch-grid").elements.pop()
        box = user.find(marker="grid-box").elements.pop()
        assert "grid-expanded" not in area.classes and grid.parent_slot.parent is box and box.parent_slot.parent is area
        user.find(marker="expand").click()
        await user.should_see("Collapse")
        assert "grid-expanded" in area.classes and user.find(marker="batch-grid").elements.pop() is grid
        user.find(marker="expand").click()
        await user.should_see("Expand")
        assert "grid-expanded" not in area.classes
        user.find(marker="expand").click()
        user.find(marker="grid-area").trigger("keydown.escape")                           # Esc
        await user.should_see("Expand")
        assert "grid-expanded" not in area.classes
        user.find(marker="expand").click()
        s.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "B": "GV-102"}]), "two.xlsx")  # 배치가 통째로 바뀌어 다시 그린다
        await user.should_see("Lines 2", retries=50)
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        await user.should_see("Collapse")


async def test_a_cell_is_edited_on_one_click_and_the_grid_is_not_rebuilt_when_lines_change(monkeypatch: pytest.MonkeyPatch) -> None:
    """칸을 한 번 누르면 입력한다(singleClickEdit). 다른 줄의 칸을 눌러 보는 줄이 바뀌어도 격자 요소에는 갱신을 보내지 않는다 —
    NiceGUI는 격자 요소가 바뀌면(props · style) 격자를 새로 만들어 방금 연 편집기 · 스크롤 · 체크한 줄을 잃는다. 줄 값은
    setGridOption으로만 넣는다. 열 보기를 바꾸면(열이 달라진다) 새로 만든다."""
    s = prepared([GATE, {**GATE, "A": 2, "B": "GV-102"}])
    async with user_simulation(root) as user:
        await user.open("/batch")
        grid = user.find(marker="batch-grid").elements.pop()
        assert grid.options["singleClickEdit"] is True and grid.options["stopEditingWhenCellsLoseFocus"] is True
        updates: list[int] = []
        monkeypatch.setattr(grid, "update", lambda: updates.append(1))
        user.find(marker="batch-grid").trigger("cellClicked", {"data": {"line_id": "2"}})  # 다른 줄의 칸을 눌렀다
        await user.should_see("Line 2")
        assert [r["_current"] for r in grid.options["rowData"]] == [False, True] and updates == []
        user.find(marker="batch-grid").trigger("cellValueChanged", {"data": {"line_id": "2"}, "colId": "valve_tag", "newValue": "GV-102A"})
        await redrawn()
        assert s.project.lines[1].valve_tag == "GV-102A" and grid.options["rowData"][1]["valve_tag"] == "GV-102A" and updates == []
        user.find(marker="add-line").click()                                              # 줄 수가 바뀌어도 격자는 그대로다
        await user.should_see("Line 3")
        assert len(grid.options["rowData"]) == 3 and updates == [] and user.find(marker="batch-grid").elements.pop() is grid
        user.find(marker="views").elements.pop().set_value(VIEWS[1])                      # 열 보기 — 열이 달라져 새로 만든다
        await redrawn()
        assert updates != []


async def test_the_border_under_the_grid_is_dragged_and_the_height_is_kept() -> None:
    """격자와 아래 카드 사이의 손잡이 줄을 끌어 격자 높이를 바꾼다. 끄는 동안은 브라우저가 상자 높이만 바꾸고, 놓으면 그 높이를
    알려 온다 — 서버가 기억해 Match · 줄 수가 바뀌어도 그 높이다. 끌기 전에는 줄 수로 정한다. 높이는 상자의 것이라 격자는 그대로다."""
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        box, grid = user.find(marker="grid-box").elements.pop(), user.find(marker="batch-grid").elements.pop()
        handle = user.find(marker="grid-handle").elements.pop()
        assert box.style["height"] == f"{grid_height(1)}px" and "height" not in grid.style
        assert [slot_child for slot_child in box.parent_slot.children].index(handle) == box.parent_slot.children.index(box) + 1   # 상자 바로 아래
        user.find(marker="add-line").click()
        user.find(marker="add-line").click()
        user.find(marker="add-line").click()
        await user.should_see("Line 4")
        assert box.style["height"] == f"{grid_height(4)}px" != f"{grid_height(1)}px"       # 끌기 전 — 줄 수로 정한다
        user.find(marker="grid-handle").trigger("pointerdown", {"height": 300})           # 끌어 놓았다 (브라우저가 높이를 알린다)
        assert box.style["height"] == "300px"
        user.find(marker="add-line").click()
        await user.should_see("Line 5")
        assert box.style["height"] == "300px"                                             # 줄 수가 바뀌어도 그대로다
        s.import_batch(batch_bytes([GATE]), "gate.xlsx")                                  # 배치가 통째로 바뀌어 다시 그려도 그대로다
        await user.should_see("Lines 1", retries=50)
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        assert user.find(marker="grid-box").elements.pop().style["height"] == "300px"
        user.find(marker="grid-handle").trigger("pointerdown", {"height": 10})            # 너무 작게 · 크게는 범위 안으로
        assert user.find(marker="grid-box").elements.pop().style["height"] == f"{GRID_MIN}px"
        user.find(marker="grid-handle").trigger("pointerdown", {"height": 99999})
        assert user.find(marker="grid-box").elements.pop().style["height"] == f"{GRID_MAX}px"
        user.find(marker="grid-handle").trigger("pointerdown", {})                        # 높이가 없는 알림은 흘려보낸다
        assert user.find(marker="grid-box").elements.pop().style["height"] == f"{GRID_MAX}px"


async def test_configuration_opens_with_no_default_when_every_thrust_limit_is_blank(tmp_path, monkeypatch) -> None:
    """모든 후보의 추력 한도가 비면 드롭다운은 미선택이다. 후보 목록 전체를 선택값으로 넘기지 않는다."""
    folder = shutil.copytree(EXAMPLE_MASTER, tmp_path / "master")
    book = load_workbook(folder / "sizing.xlsx")
    for row in book["Flanges"].iter_rows(min_row=3):
        if row[0].value == "ISO5210" and row[1].value in ("F35", "F30", "F25"):
            row[3].value = None
    book.save(folder / "sizing.xlsx")
    monkeypatch.setenv(ENV_MASTER, str(folder))
    s = prepared([{**GATE, "I": 2000, "K": 300, "Q": 120, "BU": "Yes"}])
    assert s.match()
    async with user_simulation(root) as user:
        await user.open("/batch")
        await user.should_see(marker="flange-select")
        select = user.find(marker="flange-select").elements.pop()
        assert select.value is None and select.options == {f: f"{f} ⚠" for f in ("F35", "F30", "F25")}
        await user.should_see("미선택 — 후보: F35 · F30 · F25")
        select.set_value("F30")
        await user.should_see("F30 — 다른 플랜지: F35 · F25")
        assert s.chosen("1").output_flange == "F30"
        assert any("추력 한도 미확인" in c.message for c in s.chosen("1").warnings)


async def test_the_flange_of_a_gear_combination_is_picked_in_configuration() -> None:
    """Configuration의 Product options에 Flange 드롭다운이 있다 — 기어가 내는 출력 플랜지가 둘 이상일 때. 고르면 그 줄의
    Matching result · 품명 · 줄 판정이 그 플랜지의 것으로 바뀐다. 플랜지마다 규격과 비교한 글이 아래에 보인다."""
    s = prepared([{**GATE, "I": 2000, "K": 300, "Q": 120}])                               # Requires gearbox Yes → SB-V4M (F35 · F30 · F25)
    s.set_input("1", "requires_gearbox", "Yes")
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        select = user.find(marker="flange-select").elements.pop()
        assert select.value == "F35" and select.options == {"F35": "F35 (default)", "F30": "F30 ⚠", "F25": "F25 ⚠"}
        grid = user.find(marker="batch-grid").elements.pop()
        assert grid.options["rowData"][0]["warnings"] == "⚠ 1"
        for text in ("MA03 F16 2.2kW 72.5rpm / SB-V4M F35", "MA03/F16/2.2kW/72.5RPM/ON-OFF/SB-V4M/F35", "F35 — 다른 플랜지: F30 · F25",
                     "F30: 정격 2531 > 한도 2500 ≥ 요구 2400.0 N·m · 요구 추력 360.0 > 한도 325 kN (ISO 5210)"):
            await user.should_see(text)
        select.set_value("F30")
        await user.should_see("MA03/F16/2.2kW/72.5RPM/ON-OFF/SB-V4M/F30")
        for text in ("MA03 F16 2.2kW 72.5rpm / SB-V4M F30", "F30 — 다른 플랜지: F35 · F25"):
            await user.should_see(text)
        assert s.project.flanges == {"1": "F30"} and user.find(marker="flange-select").elements.pop().value == "F30"
        row = grid.options["rowData"][0]
        assert (row["matching_result"], row["warnings"]) == ("MA03 F16 2.2kW 72.5rpm / SB-V4M F30", "⚠ 2")


async def test_configuration_lists_the_options_by_group_and_price_shows_what_is_missing() -> None:
    """고른 줄의 구성과 가격은 탭이 다르다(사용자 결정 2026-12-15). Configuration = 무엇을 만드는가 — Item name · Product options ·
    Options(묶음 머리 아래 체크). Price = 얼마인가 — 원가 줄과 여섯 값. 가격 행이 없는 옵션을 고르면 품명에 붙고,
    Price의 Cost · Price · Amount가 비며 Missing prices에 그 옵션이 나온다."""
    s = prepared()

    def price_values() -> dict[str, str]:
        cells = [cell.text for cell in user.find(marker="price-values").elements.pop().default_slot.children]
        return dict(zip(cells[::2], cells[1::2]))

    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        assert TABS == ("Input", "Result", "Alternatives", "Configuration", "Price")
        groups = sorted(user.find(marker="option-group").elements, key=lambda e: e.id)
        assert [g.text for g in groups] == ["Control", "Enclosure", "Power"]             # 원본 Options의 묶음 — 묶음 차례
        assert user.find(marker="option PCU").elements.pop().text == "PCU — 비례제어 (PCU)"
        assert user.find(marker="item-name").elements.pop().text == "MA03/F16/2.2kW/43RPM/ON-OFF"
        before = price_values()
        assert list(before) == ["Cost", "Missing prices", "Multiplier", "Price", "Quantity", "Amount"]
        assert (before["Missing prices"], before["Multiplier"], before["Quantity"]) == ("—", "× 1.25 (default (*))", "2")
        assert all(before[name].endswith(" KRW") for name in ("Cost", "Price", "Amount"))
        user.find(marker="option HV600").click()                                          # 가격 행이 없는 옵션
        await redrawn()
        assert s.selected_options("1") == {"HV600"}
        assert user.find(marker="item-name").elements.pop().text == "MA03/F16/2.2kW/43RPM/ON-OFF/HV600"
        after = price_values()
        assert (after["Cost"], after["Missing prices"], after["Price"], after["Amount"]) == ("—", "HV600", "—", "—")


async def test_what_the_configuration_cannot_carry_is_shown_under_the_item_name() -> None:
    """구성 문제(쓸 수 없는 옵션 · 빠진 기본 옵션 …)는 Configuration의 Item name 아래에 보인다 — 줄의 요구가 붙인 옵션을 빼면 적힌다."""
    s = prepared()
    s.set_input("1", "duty", "Modulating")
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="match").click()
        await user.should_see("Output performance", retries=100)
        assert user.find(marker="option PCU").elements.pop().value is True                # Duty Modulating이 붙인 옵션
        assert "MODULATING" in user.find(marker="item-name").elements.pop().text.split("/")
        user.find(marker="option PCU").click()
        await redrawn()
        assert s.selected_options("1") == set()
        assert "ON-OFF" in user.find(marker="item-name").elements.pop().text.split("/")
        await user.should_see("PCU: 이 줄의 요구(Duty Modulating)로 추가되는 옵션이 빠져 있음")


async def test_add_duplicate_reset_and_delete_lines() -> None:
    s = prepared()
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="add-line").click()
        assert [ln.line_id for ln in s.project.lines] == ["1", "2"]
        await user.should_see("Line 2")                                                   # 새 줄을 본다
        user.find(marker="batch-grid").trigger("cellValueChanged", {"data": {"line_id": "1"}, "colId": "voltage_v", "newValue": 415})
        assert s.line_inputs("1") == {"voltage_v": 415.0}
        user.find(marker="reset").click()
        user.find(marker="confirm Reset").click()                                         # 체크한 줄이 없으면 모든 줄
        assert s.line_inputs("1") == {}
        user.find(marker="batch-grid").trigger("cellValueChanged", {"data": {"line_id": "1"}, "colId": "voltage_v", "newValue": 440})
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
        assert user.notify.contains("Batch settings applied — press Match again")
        assert s.settings.actuator_ranges == ("MA",)                                      # 폼이 원본의 기본 선택 계열을 보였다
        s.match()
        user.find(marker="batch-settings").click()
        await user.should_see("Safety factors (%)")
        user.find(marker="apply-settings").click()                                        # 고친 것이 없다 — 결과가 그대로다
        assert user.notify.messages[-1] == "Batch settings applied" and s.line_status("1") == "⚠ Check"


async def test_batch_settings_dialog_keeps_a_stored_unit_or_flange_that_is_not_in_the_list() -> None:
    """저장된 단위 이름(엑셀에서 온 kgm) · 플랜지가 고를 거리에 없어도 그대로 보이고 [Apply]가 지우지 않는다 — 고르는 칸이 목록에
    없는 값을 비워 빈 단위가 저장되면 그 배치는 값을 고칠 수도, 다시 계산할 수도 없었다. 림풀 칸은 Batch 림풀 단위로 보인다."""
    s = prepared()
    s.apply_settings(s.settings.with_(units=Units(torque="kgm", rim_pull="kgf"), output_flange="F99", max_rim_pull_n=400.0))
    async with user_simulation(root) as user:
        await user.open("/batch")
        user.find(marker="batch-settings").click()
        await user.should_see("Safety factors (%)")
        selects = {e.props.get("label"): e for e in user.find(kind=ui.select).elements}
        assert selects["Torque"].value == "kgm" and selects["Torque"].options == ["Nm", "kgf.m", "lbf.ft", "kgm"]
        assert selects["Flange (비우면 All)"].value == "F99" and selects["Length"].options == ["mm", "in"]
        rim = [e for e in user.find(kind=ui.number).elements if (e.props.get("label") or "").startswith("Max. rim pull")]
        assert [(e.props["label"], e.value) for e in rim] == [("Max. rim pull (kgf)", 40.8163)]
        user.find(marker="apply-settings").click()
        assert user.notify.contains("Batch settings applied")
        assert (s.settings.units.torque, s.settings.output_flange, s.settings.max_rim_pull_n) == ("kgm", "F99", 400.0)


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
        assert user.notify.contains("Tol. − %: 빈 칸") and s.settings.stroke_time_tolerance_min_pct == 50.0


async def test_data_admin_shows_the_master_and_reloads_it() -> None:
    async with user_simulation(root) as user:
        await user.open("/admin")
        for text in ("Data Admin", "sizing.xlsx — Sizing data — actuators, gearboxes, options", "prices.xlsx — Prices (internal)",
                     "Price list: NOAH 가격 BACK DATA · 2024-02-15 · KRW",
                     "Blank cells (unknown) — Sizing 36 · Display only 12 · Not read 20", "Data ✓"):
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
