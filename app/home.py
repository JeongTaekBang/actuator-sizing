"""Home — 배치(프로젝트) 목록. SST Home처럼 배치를 고르면 Batch 화면으로 간다. 새 배치는 이름만 받는다.
배치를 지우면 파일은 없어지지 않고 프로젝트 폴더의 `_deleted`로 간다(열 수 없는 파일도 지울 수 있다)."""

from __future__ import annotations

from typing import Any

from nicegui import run, ui

from app.parts import crumbs, reopened
from sizing.service import SizingSession

HEADS = (("name", "Batch", "col-3"), ("quote_number", "Batch reference number", "col-2"), ("customer", "Customer", "col-2"),
         ("lines", "Lines", "col-1"), ("updated", "Last modified", "col-2"))


def page(session: SizingSession) -> None:
    crumbs("Home")
    popup = ui.dialog()  # 이 페이지의 대화창 하나 — 열 때마다 내용을 새로 채운다

    def new_batch() -> None:
        with reopened(popup) as dialog, ui.card().classes("w-96"):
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

    async def delete_batch(b: dict[str, Any]) -> None:
        try:
            await run.io_bound(session.delete_batch, b["path"])
        except Exception as err:  # noqa: BLE001 — 잠긴 파일 · 이미 없는 파일: 목록은 그대로 두고 알린다
            ui.notify(f"지우지 못했다: {err}", type="negative", multi_line=True)
            return
        batch_list.refresh()
        ui.notify(f"Deleted batch {b['name']}")

    def confirm_delete(b: dict[str, Any]) -> None:
        with reopened(popup) as dialog, ui.card().classes("w-96"):
            ui.label("Delete batch").classes("text-h6")
            ui.label(b["name"] + ("" if b["lines"] is None else f" — {b['lines']} line(s)")).classes("text-weight-medium")
            ui.label("The batch leaves this list. Its file is moved to the _deleted folder, not erased.").classes("text-grey-7")

            async def delete() -> None:
                dialog.close()
                await delete_batch(b)

            with ui.row().classes("w-full justify-end"):
                ui.button("Cancel", on_click=dialog.close).props("flat no-caps")
                ui.button("Delete", on_click=delete).props("no-caps color=negative").mark("confirm Delete")
        dialog.open()

    with ui.row().classes("items-center w-full q-mt-sm"):
        ui.label("Batches").classes("text-h6")
        ui.space()
        ui.button("New batch", icon="add", on_click=new_batch).props("no-caps").mark("new-batch")

    @ui.refreshable
    def batch_list() -> None:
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
                    with ui.row().classes("col justify-end items-center no-wrap"):
                        if b["problem"]:
                            ui.label(b["problem"]).classes("text-negative text-caption")
                        else:
                            ui.button("Open", on_click=lambda _, p=b["path"], c=b["current"]: open_batch(p, c))\
                                .props("flat dense no-caps color=teal-9").mark(f"open {b['name']}")
                        ui.button("Delete", icon="delete", on_click=lambda _, b=b: confirm_delete(b))\
                            .props("flat dense no-caps color=grey-7").mark(f"delete {b['name']}")

    batch_list()
