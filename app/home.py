"""Home — 배치(프로젝트) 목록. SST Home처럼 배치를 고르면 Batch 화면으로 간다. 새 배치는 이름만 받는다."""

from __future__ import annotations

from nicegui import run, ui

from app.parts import crumbs
from sizing.service import SizingSession

HEADS = (("name", "Batch", "col-3"), ("quote_number", "Batch reference number", "col-2"), ("customer", "Customer", "col-2"),
         ("lines", "Lines", "col-1"), ("updated", "Last modified", "col-2"))


def page(session: SizingSession) -> None:
    crumbs("Home")

    def new_batch() -> None:
        with ui.dialog() as dialog, ui.card().classes("w-96"):
            ui.label("New batch").classes("text-h6")
            name = ui.input("Batch name (예: 고객 · 견적번호)").classes("w-full")

            def create() -> None:
                session.new_project(name.value or "")
                dialog.close()
                ui.navigate.to("/batch")

            with ui.row().classes("w-full justify-end"):
                ui.button("Cancel", on_click=dialog.close).props("flat no-caps")
                ui.button("Create", on_click=create).props("no-caps").mark("create")
        dialog.open()

    async def open_batch(path: str, current: bool) -> None:
        if not current:
            try:
                await run.io_bound(session.open_project, path)
            except Exception as err:  # noqa: BLE001 — 깨진 · 다른 형식 파일: 지금 배치는 그대로 두고 알린다
                ui.notify(f"열지 못했다: {err}", type="negative", multi_line=True)
                return
        ui.navigate.to("/batch")

    with ui.row().classes("items-center w-full q-mt-sm"):
        ui.label("Batches").classes("text-h6")
        ui.space()
        ui.button("New batch", icon="add", on_click=new_batch).props("no-caps").mark("new-batch")

    rows = session.batches()
    if not rows:
        ui.label("배치가 아직 없다 — [New batch]로 시작한다.").classes("text-grey-7")
        return
    with ui.card().classes("w-full q-pa-none"):
        with ui.row().classes("w-full q-px-md q-py-sm text-weight-medium text-grey-8 no-wrap"):
            for _, head, width in HEADS:
                ui.label(head).classes(width)
            ui.label("").classes("col")
        for b in rows:
            ui.separator()
            with ui.row().classes("w-full items-center q-px-md q-py-xs no-wrap"):
                for key, _, width in HEADS:
                    text = "" if b.get(key) is None else str(b[key])
                    label = ui.label(text + ("  (open)" if key == "name" and b["current"] else "")).classes(width)
                    if key == "name":
                        label.classes("text-weight-medium")
                with ui.row().classes("col justify-end items-center"):
                    if b["problem"]:
                        ui.label(b["problem"]).classes("text-negative text-caption")
                    else:
                        ui.button("Open", on_click=lambda _, p=b["path"], c=b["current"]: open_batch(p, c))\
                            .props("flat dense no-caps color=teal-9").mark(f"open {b['name']}")
