"""0 데이터 — SST Data Admin처럼 원본 엑셀 세 개(사이징 · 구성 · 가격)를 시트마다 보인다: ✓ · ⚠ 바뀜 · ✗ 오류, 변경 기록.

원본 구조가 바뀌었으면(v1 → v2) 옛 승인본을 새 구조로 옮겨 비교한 결과를 맨 위에 보인다 — 값 변경 0칸이면 구조만 바뀐 것이다.

점검(sizing/master/checks.py): 끊긴 참조는 오류(불러오기를 막는다), 값 규칙 · 가격 참조는 경고, 빈 칸은 채울 곳별로 센다.
"""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import SizingSession

ICON = {"✓": "check_circle", "⚠": "warning", "✗": "error"}
COLOR = {"✓": "positive", "⚠": "warning", "✗": "negative"}
STATE_KO = {"same": "같음", "changed": "바뀜", "new": "처음"}


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    @ui.refreshable
    def cards() -> None:
        for wb in session.master_status():
            with ui.card().classes("w-full q-mb-md"):
                with ui.row().classes("items-center"):
                    ui.icon(ICON[wb["state"]], color=COLOR[wb["state"]], size="md")
                    ui.label(f"{wb['workbook']} — {wb['title']}").classes("text-h6")
                ui.label(wb["path"]).classes("text-caption text-grey-7")
                if wb.get("layout_from"):
                    moved = (f"구조 v{wb['layout_from']}→v{wb['layout']} · 값 변경 {wb['changed_cells']}칸"
                             + (f" · 행 추가 · 삭제 {wb['changed_rows']}개" if wb["changed_rows"] else ""))
                    ui.label(moved).classes("text-subtitle2 text-warning")
                    ui.label("지난번 불러온 원본(v1)을 새 구조로 옮겨 지금 파일과 칸마다 비교했다. "
                             "아래 변경 기록을 보고 [불러오기]를 한 번 누른다.").classes("text-caption")
                if wb.get("accepted_at"):
                    ui.label(f"불러온 때 {wb['accepted_at']} · sha256 {wb.get('sha256', '')}").classes("text-caption")
                elif wb["state"] != "✗" and not wb.get("layout_from"):
                    ui.label("아직 불러오지 않았다 — 내용을 보고 [불러오기]를 누른다").classes("text-caption text-warning")
                for err in wb["errors"][:20]:
                    ui.label(err).classes("text-negative text-caption")
                if len(wb["errors"]) > 20:
                    ui.label(f"… 오류 {len(wb['errors']) - 20}건 더").classes("text-negative text-caption")
                if wb.get("warnings"):
                    with ui.expansion(f"점검 경고 {len(wb['warnings'])}건 — 불러오기는 막지 않는다", icon="report").classes("w-full"):
                        for w in wb["warnings"][:300]:
                            ui.label(w).classes("text-caption text-warning")
                if wb["sheets"]:
                    rows = [{"card": s["card"], "sheet": s["name"], "rows": s["rows"], "state": STATE_KO[s["state"]],
                             "new": s["New"], "modified": s["Modified"], "deleted": s["Deleted"]} for s in wb["sheets"]]
                    cols = [{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                            (("card", "묶음"), ("sheet", "시트"), ("rows", "행"), ("state", "지난번과"), ("new", "New"),
                             ("modified", "Modified"), ("deleted", "Deleted"))]
                    ui.table(columns=cols, rows=rows, row_key="sheet").props("dense flat").classes("w-full")
                    changes = [dict(c, sheet=s["name"]) for s in wb["sheets"] for c in s["changes"]]
                    if changes:
                        with ui.expansion(f"변경 기록 {len(changes)}건").classes("w-full"):
                            ccols = [{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                                     (("sheet", "시트"), ("kind", "종류"), ("key", "키"), ("cells", "바뀐 칸"))]
                            ui.table(columns=ccols, rows=changes[:500]).props("dense flat").classes("w-full")
        groups = session.blank_cells()
        if groups:
            with ui.card().classes("w-full q-mb-md"):
                ui.label("채울 빈 칸 (미확인) — 채울 곳별").classes("text-h6")
                ui.label("빈 칸 = 미확인이다. N/A(해당 없음)와 키 · 출처 · 설명 열은 세지 않는다. "
                         "확인 요청은 docs/requests에 있다.").classes("text-caption text-grey-7")
                bcols = [{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                         (("sheet", "시트"), ("column", "열"), ("count", "빈 칸"), ("keys", "행 (앞 몇 개)"))]
                for g in groups:
                    with ui.expansion(f"{g['provider']} — {g['count']}칸").classes("w-full"):
                        ui.table(columns=bcols, rows=g["cells"]).props("dense flat").classes("w-full")

    def reload() -> None:
        session.reload_master()
        cards.refresh()
        refresh_steps()

    def accept() -> None:
        try:
            session.accept_master()
        except ValueError as err:
            ui.notify(str(err), type="negative")
            return
        ui.notify("불러왔다 — 다음 실행 때 원본이 같으면 자동으로 ✓", type="positive")
        reload()

    ui.label("원본(source of truth)은 저장소 master 폴더의 엑셀 세 개다 — 사이징(액추에이터 · 기어박스) · 구성(옵션) · 가격. "
             "엑셀에서 고친 뒤 [다시 읽기] → 바뀐 칸을 보고 [불러오기].")\
        .classes("text-body2 q-mb-sm")
    with ui.row():
        ui.button("다시 읽기", icon="refresh", on_click=reload).props("outline")
        ui.button("불러오기", icon="done_all", on_click=accept)
        ui.button("다음: 기본 설정", icon="arrow_forward", on_click=lambda: ui.navigate.to("/settings")).props("flat")
    cards()
