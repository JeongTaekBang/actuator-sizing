"""화면 연기 시험 — 브라우저 없이 NiceGUI user_simulation으로 돈다."""

import runpy
import sys
from pathlib import Path

import pytest
from nicegui import ui
from nicegui.testing import user_simulation

from app.shell import root

ROOT = Path(__file__).resolve().parents[1]

pytestmark = pytest.mark.anyio


@pytest.mark.parametrize(("args", "show"), [([], True), (["--no-browser"], False)])
def test_run_app_opens_browser_unless_preview(args: list[str], show: bool, monkeypatch: pytest.MonkeyPatch) -> None:
    """run_app.bat(= main.py)은 서버가 뜨면 브라우저를 연다(README "실행"). 내장 미리보기(.claude/launch.json)만 --no-browser로 끈다."""
    runs: list[dict] = []
    monkeypatch.setattr(ui, "run", lambda *_, **kwargs: runs.append(kwargs))
    monkeypatch.setattr(sys, "argv", ["main.py", *args])
    runpy.run_path(str(ROOT / "main.py"), run_name="__main__")
    assert [kwargs["show"] for kwargs in runs] == [show]


async def test_shell_lists_six_steps_and_data_cards() -> None:
    async with user_simulation(root) as user:
        await user.open("/")
        for title in ("데이터", "기본 설정", "밸브 데이터", "계산 · 깡통 모델", "구성 · 최종 모델", "데이터시트"):
            await user.should_see(title)
        await user.should_see("sizing.xlsx — 사이징 원본 — 액추에이터 · 기어박스 (NOAH · 삼보가 채운다)")
        await user.should_see("configuration.xlsx — 구성 (분칠) — 사이징 뒤 붙이는 옵션 · 규칙 · 배제")
        await user.should_see("prices.xlsx — 가격 — 사이징 물건의 이름(키)으로")
        await user.should_see("아직 불러오지 않았다 — 내용을 보고 [불러오기]를 누른다")


async def test_locked_step_says_why() -> None:
    async with user_simulation(root) as user:
        await user.open("/results")
        await user.should_see("앞 단계를 마쳐야 열린다.")


async def test_accept_opens_settings() -> None:
    async with user_simulation(root) as user:
        await user.open("/")
        user.find(kind=ui.button, content="불러오기").click()
        assert user.notify.contains("불러왔다 — 다음 실행 때 원본이 같으면 자동으로 ✓")
        await user.should_see("✓  0  데이터")
        await user.open("/settings")
        await user.should_see("새 줄 기본값 (RQM Default values)")
        await user.should_see("Safety factors (%) — 지정된 경우에만 넣는다 (Inside Sales Guide p.54–55)")


async def test_aggrid_and_download_work_here() -> None:
    """이 env(Python 3.13, 한글 경로)에서 결과 격자와 내려받기가 도는지 본다."""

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
