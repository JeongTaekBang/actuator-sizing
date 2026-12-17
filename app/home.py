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

    opening = {"busy": False}

    async def open_batch(path: str, button: ui.button) -> None:
        """[Open] — 여는 중에 또 눌러도 한 번만 연다(다시 계산이 몇 초 걸릴 수 있다). 이미 열린 배치인지는 세션이 본다:
        이 목록은 그린 때의 것이라, 그 뒤 다른 창에서 배치를 바꿨을 수 있다.
        여는 동안 누른 버튼이 도는 표시를 보인다([Match]와 같은 표시) — 큰 배치는 10초 넘게 걸려, 없으면 눌리지 않은 것처럼 보인다.
        열리면 화면이 바뀌므로 표시는 열지 못했을 때만 지운다."""
        if opening["busy"]:
            return
        opening["busy"] = True
        button.props(add="loading")
        try:
            await run.io_bound(session.open_project, path)
        except Exception as err:  # noqa: BLE001 — 깨진 · 다른 형식 파일: 지금 배치는 그대로 두고 알린다
            button.props(remove="loading")
            ui.notify(f"열지 못함: {err}", type="negative", multi_line=True)
            return
        finally:
            opening["busy"] = False
        ui.navigate.to("/batch")

    async def delete_batch(b: dict[str, Any]) -> None:
        try:
            await run.io_bound(session.delete_batch, b["path"])
        except Exception as err:  # noqa: BLE001 — 잠긴 파일 · 이미 없는 파일: 목록은 그대로 두고 알린다
            ui.notify(f"삭제하지 못함: {err}", type="negative", multi_line=True)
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
            ui.label("배치 없음 — [New batch]로 시작").classes("text-grey-7")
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
                            ui.button("Open", on_click=lambda e, p=b["path"]: open_batch(p, e.sender))\
                                .props("flat dense no-caps color=teal-9").mark(f"open {b['name']}")
                        ui.button("Delete", icon="delete", on_click=lambda _, b=b: confirm_delete(b))\
                            .props("flat dense no-caps color=grey-7").mark(f"delete {b['name']}")

    batch_list()
