"""Data Admin — 원본 엑셀(사이징 · 가격)의 상태를 파일마다 보인다: ✓ · ⚠ 읽은 뒤 바뀜 · ✗ 오류, 시트별 행 수,
점검 오류 · 경고, 빈 칸(시트 · 열별). 엑셀을 고친 뒤 [Reload]로 다시 읽는다 — 읽을 때마다 전부 점검한다.
"""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from app.parts import crumbs, table
from sizing.service import SizingSession

ICON = {"✓": "check_circle", "⚠": "warning", "✗": "error"}
COLOR = {"✓": "positive", "⚠": "warning", "✗": "negative"}


def page(session: SizingSession, refresh_chrome: Callable[[], None]) -> None:
    crumbs("Home", "Data Admin")

    @ui.refreshable
    def cards() -> None:
        for wb in session.master_status():
            with ui.card().classes("w-full q-mb-md"):
                with ui.row().classes("items-center"):
                    ui.icon(ICON[wb["state"]], color=COLOR[wb["state"]], size="md")
                    ui.label(f"{wb['workbook']} — {wb['title']}").classes("text-h6")
                ui.label(wb["path"]).classes("text-caption text-grey-7")
                if wb["about"]:
                    ui.label(wb["about"]).classes("text-caption")
                if wb["changed"]:
                    ui.label("File changed since it was read — Reload").classes("text-caption text-warning")
                for err in wb["errors"][:20]:
                    ui.label(err).classes("text-negative text-caption")
                if len(wb["errors"]) > 20:
                    ui.label(f"… {len(wb['errors']) - 20} more errors").classes("text-negative text-caption")
                if wb["warnings"]:
                    with ui.expansion(f"Warnings ({len(wb['warnings'])})", icon="report").classes("w-full"):
                        for w in wb["warnings"][:300]:
                            ui.label(w).classes("text-caption text-warning")
                if wb["sheets"]:
                    table((("name", "Sheet"), ("rows", "Rows")), wb["sheets"], "name")
        blanks = session.blank_cells()
        if blanks:
            with ui.card().classes("w-full q-mb-md"):
                by_use: dict[str, int] = {}
                for c in blanks:
                    by_use[c["used_for"]] = by_use.get(c["used_for"], 0) + c["count"]
                split = " · ".join(f"{name} {n}" for name, n in by_use.items())
                with ui.expansion(f"Blank cells (unknown) — {split}", icon="help_outline").classes("w-full"):
                    table((("used_for", "Used for"), ("sheet", "Sheet"), ("column", "Column"), ("count", "Blank"),
                           ("keys", "Rows (first few)")), blanks)

    def reload() -> None:
        session.reload_master()
        cards.refresh()
        refresh_chrome()
        ui.notify("Reloaded", type="positive" if session.data_ready else "negative")

    with ui.row().classes("items-center q-my-sm"):
        ui.button("Reload", icon="refresh", on_click=reload).props("no-caps").mark("reload")\
            .tooltip("Read the master Excel files again and check them")
    cards()
