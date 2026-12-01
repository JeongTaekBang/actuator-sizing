"""화면 연기 시험 — 브라우저 없이 NiceGUI user_simulation으로 돈다."""

import pytest
from nicegui import ui
from nicegui.testing import user_simulation

from app.shell import root

pytestmark = pytest.mark.anyio


async def test_shell_lists_six_steps() -> None:
    async with user_simulation(root) as user:
        await user.open("/")
        for title in ("데이터", "기본 설정", "밸브 데이터", "계산 · 깡통 모델", "구성 · 최종 모델", "데이터시트"):
            await user.should_see(title)


async def test_locked_step_says_why() -> None:
    async with user_simulation(root) as user:
        await user.open("/results")
        await user.should_see("앞 단계를 마쳐야 열린다.")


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
