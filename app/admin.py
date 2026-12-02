"""Data Admin — SST Data Admin처럼 원본 엑셀 셋(사이징 · Product options · 가격)을 시트마다 보인다: ✓ · ⚠ 바뀜 · ✗ 오류,
지난번과 달라진 행, 점검 경고, 채울 빈 칸. 엑셀을 고친 뒤 [Reload] → 바뀐 것을 보고 [Load].

점검(sizing/master/checks.py): 끊긴 참조 · 잘못된 Overrides는 오류(불러오기를 막는다), 값 규칙 · 가격 참조는 경고.
"""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from app.parts import crumbs, table
from sizing.service import SizingSession

ICON = {"✓": "check_circle", "⚠": "warning", "✗": "error"}
COLOR = {"✓": "positive", "⚠": "warning", "✗": "negative"}
SINCE = {"same": "Same", "changed": "Changed", "new": "New"}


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
                if wb.get("accepted_at"):
                    ui.label(f"Loaded {wb['accepted_at']} · sha256 {wb.get('sha256', '')}").classes("text-caption")
                elif wb["state"] != "✗":
                    ui.label("Not loaded yet — 내용을 보고 [Load]를 누른다").classes("text-caption text-warning")
                for err in wb["errors"][:20]:
                    ui.label(err).classes("text-negative text-caption")
                if len(wb["errors"]) > 20:
                    ui.label(f"… 오류 {len(wb['errors']) - 20}건 더").classes("text-negative text-caption")
                if wb.get("warnings"):
                    with ui.expansion(f"Check warnings ({len(wb['warnings'])}) — [Load]를 막지 않는다", icon="report").classes("w-full"):
                        for w in wb["warnings"][:300]:
                            ui.label(w).classes("text-caption text-warning")
                if wb["sheets"]:
                    rows = [{"card": s["card"], "sheet": s["name"], "rows": s["rows"], "since": SINCE[s["state"]],
                             "new": s["New"], "modified": s["Modified"], "deleted": s["Deleted"]} for s in wb["sheets"]]
                    table((("card", "Card"), ("sheet", "Sheet"), ("rows", "Rows"), ("since", "Since last load"), ("new", "New"),
                           ("modified", "Modified"), ("deleted", "Deleted")), rows, "sheet")
                    changes = [dict(c, sheet=s["name"]) for s in wb["sheets"] for c in s["changes"]]
                    if changes:
                        with ui.expansion(f"Changes ({len(changes)})").classes("w-full"):
                            table((("sheet", "Sheet"), ("kind", "Kind"), ("key", "Key"), ("cells", "Changed cells")), changes[:500])
        groups = session.blank_cells()
        if groups:
            with ui.card().classes("w-full q-mb-md"):
                ui.label("Blank cells (unknown) — by provider").classes("text-h6")
                ui.label("빈 칸 = 미확인이다. 사람이 채우고 쓰면서 검증한다. N/A(해당 없음)와 키 · source · note 열은 세지 않는다.")\
                    .classes("text-caption text-grey-7")
                for g in groups:
                    with ui.expansion(f"{g['provider']} — {g['count']}").classes("w-full"):
                        table((("sheet", "Sheet"), ("column", "Column"), ("count", "Blank"), ("keys", "Rows (first few)")), g["cells"])

    def reload() -> None:
        session.reload_master()
        cards.refresh()
        refresh_chrome()

    def load() -> None:
        try:
            session.accept_master()
        except ValueError as err:
            ui.notify(str(err), type="negative", multi_line=True)
            return
        ui.notify("Loaded — 다음 실행 때 원본이 같으면 자동으로 ✓", type="positive")
        reload()

    ui.label("원본(source of truth)은 저장소 master 폴더의 엑셀 셋이다 — Sizing data(액추에이터 · 기어박스, 계열 → 크기 → 모델) · "
             "Product options · Prices. 엑셀에서 고친 뒤 [Reload] → 바뀐 칸을 보고 [Load].").classes("text-body2 q-my-sm")
    with ui.row():
        ui.button("Reload", icon="refresh", on_click=reload).props("outline no-caps").mark("reload")
        ui.button("Load", icon="done_all", on_click=load).props("no-caps").mark("load")
    cards()
