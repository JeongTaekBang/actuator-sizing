"""Batch — SST 배치 화면 (docs/sst.md "화면 구조", HAR 2026-12-01).

배치 머리(Batch reference number · Assignee · Customer · Units) → [Batch settings] [Import Excel] [Datasheet] →
열 보기 여섯 · [Columns] · [+ Line] [Delete] [Reset] [Match] → Batch 격자(줄 = 입력 열 + 결과 열, 결과는 회색) →
고른 줄의 Matched(대안) · Product options · 성능 패널 넷, 그리고 우리가 더한 Warnings · Calculation · Item & price.
줄 입력은 Batch settings를 물려받고 덮어쓴 칸은 굵게 보인다. [Match] · [Reset]은 고른 줄에(없으면 모든 줄에) 한다.
화면은 서비스가 준 열 · 줄 · 패널을 그리기만 한다.
"""

from __future__ import annotations

from collections import Counter
from typing import Any

from nicegui import events, run, ui

from app import settings_dialog
from app.parts import crumbs, krw, table
from sizing.service import MATCHED_COLUMNS, VIEWS, SizingSession

EDITORS = {"number": "agNumberCellEditor", "choice": "agSelectCellEditor", "text": "agTextCellEditor", "list": "agTextCellEditor"}
DATA_TYPES = {"number": "number", "choice": "text", "text": "text", "list": "text", "flag": "boolean"}
PINNED = ("line_id", "status", "warnings", "alternatives", "valve_tag")
AVAILABLE = {"Y": "", "N": " (not available)"}


def column_defs(columns: list[dict[str, Any]], hidden: set[str]) -> list[dict[str, Any]]:
    """서비스가 준 열 → AG Grid 열 정의. 이어지는 같은 묶음(SST HeaderText)은 겹친 머리 하나로 묶는다."""
    defs: list[dict[str, Any]] = []
    for c in columns:
        d: dict[str, Any] = {"field": c["field"], "headerName": c["header"], "hide": c["field"] in hidden, "resizable": True,
                             "cellDataType": DATA_TYPES.get(c["editor"] or "", False)}
        if c["field"] in PINNED:
            d["pinned"] = "left"
        if c["kind"] == "result":
            d["cellClass"] = "result-cell"
        if c["kind"] == "input":  # 덮어쓴 칸은 굵게 — 물려받은 값은 보통 글씨
            d["cellClassRules"] = {"override-cell": f"data && data._overridden && data._overridden.indexOf('{c['field']}') >= 0"}
        if c["editor"]:
            d["editable"] = True
            if c["editor"] in EDITORS:
                d["cellEditor"] = EDITORS[c["editor"]]
            if c["editor"] == "choice":
                d["cellEditorParams"] = {"values": c["choices"]}
        group = c["group"]
        if group and defs and "children" in defs[-1] and defs[-1]["headerName"] == group:
            defs[-1]["children"].append(d)
        elif group:
            defs.append({"headerName": group, "children": [d]})
        else:
            defs.append(d)
    return defs


def grid_height(lines: int) -> int:
    return min(560, 96 + 32 * max(lines, 3))


def page(session: SizingSession) -> None:
    ids = [ln.line_id for ln in session.project.lines]
    state: dict[str, Any] = {"view": VIEWS[0], "line": ids[0] if ids else None, "selected": set(), "hidden": set(), "rows": []}
    crumbs("Home", "Batch")

    # ── 배치 머리 ──
    @ui.refreshable
    def header() -> None:
        p, u = session.project, session.settings.units
        h = p.header
        with ui.row().classes("items-baseline w-full q-gutter-x-lg q-mt-xs"):
            ui.label(f"Batch {p.name}").classes("text-h6")
            ui.label(f"Batch reference number: {h.get('quote_number') or '—'}").classes("text-body2")
            ui.label(f"Assignee: {h.get('assignee') or '—'}").classes("text-body2")
            ui.label(f"Customer: {h.get('customer') or p.customer or '—'}").classes("text-body2")
            ui.space()
            ui.label(f"Units — Length {u.length} · Mass {u.mass} · Force {u.force} · Rim pull {u.rim_pull} · Torque {u.torque}")\
                .classes("text-caption text-grey-7")

    @ui.refreshable
    def notes() -> None:
        p = session.project
        blocked = session.match_blocked()
        if blocked:
            ui.label(f"Match is blocked — {blocked}").classes("text-negative text-body2")
        for err in p.batch_errors:
            ui.label(err).classes("text-negative text-caption")
        for issue in p.batch_issues:
            ui.label(issue).classes("text-warning text-caption")
        counts = Counter(r["status"] for r in state["rows"])
        summary = " · ".join(f"{k} {v}" for k, v in sorted(counts.items()))
        source = f" — imported {p.batch_file}" if p.batch_file else ""
        ui.label(f"Lines {len(state['rows'])}" + (f" — {summary}" if summary else "") + source).classes("text-caption text-grey-8")

    header()

    # ── 격자 ──
    def refresh_rows() -> None:
        """줄 값만 바꿔 넣는다(setGridOption) — 스크롤 · 고른 줄이 그대로다. 높이는 줄 수가 바뀔 때만 바꾼다:
        요소를 고치면(style · update) NiceGUI가 격자를 새로 만들어 스크롤 · 고른 줄 · 편집 중인 칸을 잃는다."""
        state["rows"] = session.batch_rows()
        grid.options["rowData"] = state["rows"]
        height = grid_height(len(state["rows"]))
        if height != state["height"]:
            state["height"] = height
            state["selected"].clear()
            grid.style(f"height: {height}px")
        else:
            grid.run_grid_method("setGridOption", "rowData", state["rows"])
        notes.refresh()

    def rebuild_grid() -> None:
        grid.options["columnDefs"] = column_defs(session.grid_columns(state["view"]), state["hidden"])
        grid.options["rowData"] = state["rows"]
        state["selected"].clear()
        grid.update()

    def refresh_all() -> None:
        header.refresh()
        refresh_rows()
        details.refresh()

    def on_edit(e: events.GenericEventArguments) -> None:
        line_id, field, value = e.args["data"]["line_id"], e.args["colId"], e.args["newValue"]
        try:
            session.edit_cell(line_id, field, value)
        except (ValueError, KeyError) as err:
            ui.notify(str(err), type="negative", multi_line=True)
        refresh_rows()
        if state["line"] == line_id:
            details.refresh()

    def on_row_selected(e: events.GenericEventArguments) -> None:
        line_id = (e.args.get("data") or {}).get("line_id")
        if line_id is not None:
            (state["selected"].add if e.args.get("selected") else state["selected"].discard)(line_id)

    def on_cell_clicked(e: events.GenericEventArguments) -> None:
        line_id = (e.args.get("data") or {}).get("line_id")
        if line_id is not None and line_id != state["line"]:
            show_line(line_id)

    def show_line(line_id: str) -> None:
        state["line"] = line_id
        details.refresh()

    def chosen_lines() -> list[str]:
        present = {ln.line_id for ln in session.project.lines}
        return sorted(state["selected"] & present, key=[ln.line_id for ln in session.project.lines].index)

    # ── 버튼 ──
    async def match() -> None:
        ids = chosen_lines()
        try:
            committed = await run.io_bound(session.match, ids or None)
        except (RuntimeError, KeyError) as err:
            ui.notify(str(err), type="negative", multi_line=True)
            return
        if not committed:
            ui.notify("Match 하는 동안 입력 · 설정 · 원본이 바뀌어 결과를 버렸다 — [Match]를 다시 누른다", type="warning")
            return
        for notice in session.notices:
            ui.notify(notice, type="warning", multi_line=True)
        session.notices = []
        refresh_all()
        ui.notify(f"Matched {len(ids) or len(session.project.lines)} line(s)", type="positive")

    def confirm(title: str, text: str, action) -> None:
        with ui.dialog() as dialog, ui.card():
            ui.label(title).classes("text-h6")
            ui.label(text)
            with ui.row().classes("w-full justify-end"):
                ui.button("Cancel", on_click=dialog.close).props("flat no-caps")
                ui.button(title, on_click=lambda: (dialog.close(), action())).props("no-caps").mark(f"confirm {title}")
        dialog.open()

    def reset() -> None:
        ids = chosen_lines()
        n = len(ids) or len(session.project.lines)

        def do() -> None:
            session.reset(ids or None)
            refresh_all()
            ui.notify(f"Reset {n} line(s) to Batch settings")

        confirm("Reset", f"Reset all values to defaults and clear outputs — {'selected' if ids else 'all'} {n} line(s)?", do)

    def delete() -> None:
        ids = chosen_lines()
        if not ids:
            ui.notify("지울 줄을 격자 왼쪽 칸에서 고른다", type="warning")
            return

        def do() -> None:
            session.delete_lines(ids)
            state["selected"].clear()
            refresh_all()

        confirm("Delete", f"Delete line(s) {', '.join(ids)}?", do)

    def add_line() -> None:
        state["line"] = session.add_line()
        refresh_all()

    def after_settings() -> None:
        refresh_all()

    def imported(issues: list[str], dialog: ui.dialog) -> None:
        dialog.close()
        ids = [ln.line_id for ln in session.project.lines]
        state["line"] = ids[0] if ids else None
        state["selected"].clear()
        refresh_all()
        errors = len(session.project.batch_errors)
        ui.notify(f"{len(ids)} line(s) imported" + (f" — {errors} to fix in Excel (Match is blocked)" if errors else
                                                     (f", {len(issues)} note(s)" if issues else "")),
                  type="negative" if errors else "positive")

    def import_dialog() -> None:
        with ui.dialog() as dialog, ui.card().classes("w-[42rem]"):
            ui.label("Import Excel").classes("text-h6")
            ui.label("SST Batch 데이터시트(시트 Table, 6행 머리글, 7행부터 줄)를 가져온다. 지금 줄을 바꾸고, 줄 입력 · 고른 대안 · "
                     "Product options도 지운다. 파일의 단위 칸이 Batch settings 단위가 된다.").classes("text-caption text-grey-8")

            async def upload(e: events.UploadEventArguments) -> None:
                try:
                    issues = session.import_batch(await e.file.read(), e.file.name)
                except Exception as err:  # noqa: BLE001 — 잘못된 파일: 이유를 보인다
                    ui.notify(f"읽지 못했다: {err}", type="negative", multi_line=True)
                    return
                imported(issues, dialog)

            def from_path() -> None:
                try:
                    issues = session.import_batch_path(path.value or "")
                except Exception as err:  # noqa: BLE001 — 경로가 없거나 SST 표가 아니다
                    ui.notify(f"읽지 못했다: {err}", type="negative", multi_line=True)
                    return
                imported(issues, dialog)

            ui.upload(label="Batch Excel (.xlsx)", on_upload=upload, auto_upload=True).props("accept=.xlsx").classes("w-full")
            with ui.row().classes("w-full items-center no-wrap"):
                path = ui.input("or a file path on this PC").classes("col")
                ui.button("Import", icon="folder_open", on_click=from_path).props("outline no-caps")
            with ui.row().classes("w-full justify-between"):
                ui.button("Template", icon="download",
                          on_click=lambda: ui.download.content(session.batch_template(), "sst_batch_input.xlsx")).props("flat no-caps")
                ui.button("Close", on_click=dialog.close).props("flat no-caps")
        dialog.open()

    def columns_dialog() -> None:
        def toggle(field: str, shown: bool) -> None:
            (state["hidden"].discard if shown else state["hidden"].add)(field)
            rebuild_grid()

        with ui.dialog() as dialog, ui.card().classes("w-96"):
            ui.label(f"Columns — {state['view']}").classes("text-h6")
            with ui.scroll_area().classes("h-96 w-full"):
                for c in session.grid_columns(state["view"]):
                    if c["kind"] == "line":
                        continue
                    label = f"{c['group']} · {c['header']}" if c["group"] else c["header"]
                    ui.checkbox(label, value=c["field"] not in state["hidden"],
                                on_change=lambda e, f=c["field"]: toggle(f, e.value)).props("dense")
            with ui.row().classes("w-full justify-end"):
                ui.button("OK", on_click=dialog.close).props("no-caps")
        dialog.open()

    def set_view(e: events.ValueChangeEventArguments) -> None:
        state["view"] = e.value
        rebuild_grid()

    with ui.row().classes("items-center w-full q-gutter-sm"):
        ui.button("Batch settings", icon="tune", on_click=lambda: settings_dialog.open_settings(session, after_settings))\
            .props("outline no-caps").mark("batch-settings")
        ui.button("Import Excel", icon="upload_file", on_click=import_dialog).props("outline no-caps").mark("import")
        ui.button("Datasheet", icon="download",
                  on_click=lambda: ui.download.content(session.datasheet(), f"{session.project.slug}_datasheet.xlsx"))\
            .props("outline no-caps").mark("datasheet")
    with ui.row().classes("items-center w-full q-gutter-sm q-mt-xs"):
        ui.toggle(list(VIEWS), value=state["view"], on_change=set_view).props("no-caps dense unelevated toggle-color=teal-9")
        ui.button("Columns", icon="view_column", on_click=columns_dialog).props("flat dense no-caps").mark("columns")
        ui.space()
        ui.button("+ Line", on_click=add_line).props("outline dense no-caps").mark("add-line")
        ui.button("Delete", icon="delete", on_click=delete).props("outline dense no-caps").mark("delete")
        ui.button("Reset", icon="restart_alt", on_click=reset).props("outline dense no-caps").mark("reset")\
            .tooltip("Reset all values to defaults and clear outputs")
        ui.button("Match", icon="play_arrow", on_click=match).props("dense no-caps").mark("match")\
            .tooltip("Find a match for the given requirements")

    notes()
    state["rows"] = session.batch_rows()
    state["height"] = grid_height(len(state["rows"]))
    grid = ui.aggrid({
        "columnDefs": column_defs(session.grid_columns(state["view"]), state["hidden"]),
        "rowData": state["rows"],
        ":getRowId": "(params) => params.data.line_id",
        "rowSelection": {"mode": "multiRow", "checkboxes": True, "headerCheckbox": True, "enableClickSelection": False},
        "selectionColumnDef": {"pinned": "left", "width": 36, "maxWidth": 36, "resizable": False},
        "defaultColDef": {"sortable": False, "suppressHeaderMenuButton": True, "wrapHeaderText": True, "autoHeaderHeight": True},
        "autoSizeStrategy": {"type": "fitCellContents"},
        "stopEditingWhenCellsLoseFocus": True,
        "rowHeight": 30,
    }, theme="balham", auto_size_columns=False).classes("w-full").style(f"height: {state['height']}px").mark("batch-grid")
    grid.on("cellValueChanged", on_edit)
    grid.on("rowSelected", on_row_selected)
    grid.on("cellClicked", on_cell_clicked)
    notes.refresh()
    ui.label("칸을 두 번 눌러 고친다. 굵은 칸 = 이 줄이 Batch settings를 덮어쓴 값 (비우면 다시 물려받는다). "
             "왼쪽 칸으로 줄을 고르면 [Match] · [Reset] · [Delete]가 그 줄에만 한다.").classes("text-caption text-grey-7")

    # ── 고른 줄: Matched · Product options · 성능 패널 · Warnings · Item & price · Calculation ──
    def pick(label: str) -> None:
        try:
            session.select(state["line"], label)
        except ValueError as err:
            ui.notify(str(err), type="negative")
            return
        refresh_rows()
        details.refresh()
        ui.notify(f"Line {state['line']}: {label}")

    def set_handwheel(value: str | None) -> None:
        session.set_handwheel(state["line"], value)
        refresh_rows()
        details.refresh()

    def toggle_option(code: str, on: bool) -> None:
        current = session.selected_options(state["line"])
        session.set_options(state["line"], current | {code} if on else current - {code})
        refresh_rows()
        details.refresh()

    def options_to_all() -> None:
        session.apply_options_to_all(session.selected_options(state["line"]))
        refresh_rows()
        ui.notify("Options applied to all matched lines")

    def product_options(o: dict[str, Any]) -> None:
        with ui.card().classes("w-80 q-pa-sm"):
            ui.label("Product options").classes("panel-title")
            if o["handwheels"]:
                ui.select(o["handwheels"], value=o["handwheel"], label="Actuator handwheel",
                          on_change=lambda e: set_handwheel(e.value)).props("dense").classes("w-full")
            else:
                ui.input("Actuator handwheel", value="—").props("dense readonly").classes("w-full")
            ui.input("Coupling", value=o["coupling"] or "—").props("dense readonly").classes("w-full")
            ui.input("Power supply", value=o["power_supply"] or "—").props("dense readonly").classes("w-full")
            ui.label("Options").classes("text-weight-medium q-mt-sm")
            for c in o["options"]:
                avail = AVAILABLE.get(c["available"], " (availability unknown)")
                box = ui.checkbox(f"{c['code']} — {c['name']}{avail}", value=c["on"],
                                  on_change=lambda e, code=c["code"]: toggle_option(code, e.value)).props("dense")
                if c["available"] == "N" or (c["blocked_by"] and not c["on"]):
                    box.disable()
                hint = "; ".join(x for x in (c["note"], c["blocked_by"]) if x)
                if hint:
                    ui.label(hint).classes("text-caption text-grey-7 q-ml-lg")
            ui.button("Apply options to all lines", icon="content_copy", on_click=options_to_all).props("flat dense no-caps")

    def item_card(it: dict[str, Any]) -> None:
        with ui.card().classes("w-[32rem] q-pa-sm"):
            ui.label("Item & price (internal)").classes("panel-title")
            if not it:
                ui.label("—")
                return
            ui.label(it["name"]).classes("text-subtitle1 text-teal-9")
            for problem in it["problems"]:
                ui.label(problem).classes("text-warning text-caption")
            rows = [{"item": x["item"], "price": krw(x["price"]), "source": x["source"] or x["note"]} for x in it["lines"]]
            table((("item", "Item"), ("price", "Cost (KRW)"), ("source", "Source")), rows)
            if it["total"] is not None:
                ui.label(f"Cost: {krw(it['total'])} KRW").classes("text-body2")
            else:
                ui.label(f"Cost: unknown — missing prices: {', '.join(it['missing'])}").classes("text-body2 text-warning")
            if it["multiplier"] is not None:
                ui.label(f"Multiplier: × {it['multiplier']} ({it['multiplier_from']})").classes("text-body2")
            if it["proposal"] is not None:
                ui.label(f"Price: {krw(it['proposal'])} KRW").classes("text-subtitle2")
                if it.get("amount") is not None and it.get("quantity") not in (None, 1, 1.0):
                    ui.label(f"Quantity {it['quantity']:g} × Price = {krw(it['amount'])} KRW").classes("text-body2")

    @ui.refreshable
    def details() -> None:
        line_ids = [ln.line_id for ln in session.project.lines]
        if not line_ids:
            ui.label("No lines — [Import Excel] 또는 [+ Line]으로 줄을 더한다.").classes("text-grey-7 q-mt-md")
            return
        if state["line"] not in line_ids:
            state["line"] = line_ids[0]
        d = session.line_detail(state["line"])
        with ui.row().classes("items-center w-full q-mt-md q-gutter-md"):
            ui.select(line_ids, value=state["line"], label="Line", on_change=lambda e: show_line(e.value))\
                .props("dense outlined").classes("w-28")
            ui.label(d["valve_tag"] or "").classes("text-subtitle1 text-weight-medium")
            ui.label(d["status"]).classes("text-subtitle2")
            if d.get("matching_result"):
                ui.label(f"Matching result: {d['matching_result']}" + ("  (Alt.)" if d["alternative"] else ""))\
                    .classes("text-subtitle2")
        for issue in d.get("input_issues", []):
            ui.label(issue).classes("text-warning text-caption")
        if not d["sized"]:
            ui.label("Not sized — [Match]를 누르면 이 줄의 대안(Matched) · Product options · 성능이 나온다.").classes("text-grey-7")
            return
        with ui.row().classes("w-full items-stretch no-wrap q-gutter-md q-mt-xs"):
            with ui.card().classes("col q-pa-sm"):
                ui.label(f"Matched — {len(d['matched'])}").classes("panel-title")
                if d["matched"]:
                    matched = ui.aggrid({
                        "columnDefs": [{"field": k, "headerName": h, "resizable": True} for k, h in MATCHED_COLUMNS],
                        "rowData": d["matched"], "autoSizeStrategy": {"type": "fitCellContents"},
                        "rowSelection": {"mode": "singleRow", "checkboxes": False, "enableClickSelection": True},
                        "defaultColDef": {"suppressHeaderMenuButton": True}, "rowHeight": 28,
                    }, theme="balham", auto_size_columns=False).classes("w-full")\
                        .style(f"height: {min(330, 64 + 28 * len(d['matched']))}px").mark("matched-grid")
                    matched.on("cellClicked", lambda e: pick(e.args["data"]["matching_result"]))
                    ui.label("줄을 누르면 그 대안이 이 줄의 Matching result가 된다 (1순위가 아니면 Alt.).")\
                        .classes("text-caption text-grey-7")
                else:
                    ui.label("No match — 아래 Rejected에서 이유를 본다.").classes("text-grey-7")
                if d["rejected"]:
                    with ui.expansion(f"Rejected (first {len(d['rejected'])})").classes("w-full"):
                        table((("matching_result", "Matching result"), ("status", "Status"), ("reasons", "Reasons")), d["rejected"])
            if d["options"]:
                product_options(d["options"])
        if d["performance"]:
            with ui.row().classes("w-full items-stretch no-wrap q-gutter-md q-mt-xs"):
                for panel in d["performance"]:
                    with ui.card().classes("col q-pa-sm"):
                        ui.label(panel["title"]).classes("panel-title")
                        with ui.grid(columns=2).classes("w-full gap-x-3 gap-y-0 text-body2"):
                            for r in panel["rows"]:
                                ui.label(r["label"]).classes("text-grey-7")
                                ui.label(str(r["value"]))
        with ui.row().classes("w-full items-stretch no-wrap q-gutter-md q-mt-xs"):
            with ui.card().classes("col q-pa-sm"):
                ui.label("Warnings").classes("panel-title")
                if d.get("checks"):
                    table((("name", "Warning"), ("status", "Status"), ("message", "Reason"), ("source", "Source")), d["checks"])
            item_card(d["item"])
        with ui.expansion("Calculation", icon="functions").classes("w-full q-mt-xs"):
            table((("label", "What"), ("expr", "Expression"), ("result", "Result"), ("source", "Source")), d.get("trace", []))

    details()
