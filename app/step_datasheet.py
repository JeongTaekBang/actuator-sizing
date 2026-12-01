"""5 데이터시트 — SST Batch 표(58열, Input + Output) + 내부용 `구성·가격` 시트를 내려받는다."""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import SizingSession


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    def download() -> None:
        ui.download.content(session.datasheet(), f"{session.project.slug}_datasheet.xlsx")
        session.mark_done("datasheet")
        refresh_steps()

    ui.label("SST 데이터시트와 같은 표(시트 Table)다. Output 열(W–BC)에 깡통 모델의 성능을 채운다. "
             "`구성·가격` 시트에는 원가가 들어 있어 고객에게 보내지 않는다.").classes("text-body2")
    ui.button("데이터시트 받기", icon="download", on_click=download).classes("q-mt-md")
