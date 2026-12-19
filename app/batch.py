"""Batch — 한 화면에서 입력 → Match → 검토 → 내보내기 (사용자 결정 2026-12-04 "줄 목록 + 탭").

배치 머리 → 도구 줄 하나(왼쪽 = 입력: Import Excel · + Line · Duplicate · Delete · Reset, 오른쪽 = 결과: Match · Datasheet) →
Batch defaults 한 줄 요약 + [Edit] → 상태 개수 칩 · 열 보기(Input · Result · Warnings · All) · [Columns] → 줄 격자(칸에서 바로 고친다) →
고른 줄의 탭 다섯(app/line_panel.py). 줄이 없으면 시작하는 길 둘(엑셀 가져오기 · 여기서 입력)을 카드로 보인다.
Warnings 보기 = 줄 × 경고 이름 표(RQM Warnings 탭의 꼴): 칸은 판정 아이콘, 마우스를 올리면 사유 글, 머리를 누르면 그 경고가 있는 줄이 위로 온다.
[Expand] = 격자 묶음(칩 줄 + 격자)이 창 전체를 덮는다 — 줄이 많을 때 크게 본다([Collapse] · Esc로 돌아온다). [Export] = 지금 보는 표를 엑셀로 받는다.

줄 설정은 Batch defaults를 물려받고 덮어쓴 칸은 굵게 보인다(비우면 다시 물려받는다). [Match] · [Reset]은 체크한 줄에(없으면
모든 줄에), [Duplicate] · [Delete]는 체크한 줄에(없으면 보고 있는 줄에) 한다. 열 이름 · 묶음 머리 · 용어는 SST 배치 화면
(docs/sst.md)을 따른다. 화면은 서비스가 준 열 · 줄 · 패널을 그리기만 한다.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

from nicegui import events, run, ui

from app import line_panel, review, settings_dialog
from app.parts import chip, crumbs, notify_all, reopened, tell_notices
from sizing.service import VIEWS, SizingSession

EDITORS = {"number": "agNumberCellEditor", "choice": "agSelectCellEditor", "text": "agTextCellEditor", "list": "agTextCellEditor"}
DATA_TYPES = {"number": "number", "choice": "text", "text": "text", "list": "text", "flag": "boolean"}
PRIMARY = "no-caps unelevated color=teal-9"
# 경고 열 — 그 칸이 충족이 아닌 줄(서비스가 준 `_warned`)인가, 사유 글(`_why`), 정렬(경고가 있는 줄 > 비교해서 맞은 줄 > 비교하지 않은 빈 칸)
WARNED = "data && data._warned && data._warned.indexOf('FIELD') >= 0"
WARNING_TOOLTIP = "(p) => p.data && p.data._why ? p.data._why[p.colDef.field] : null"
WARNED_ORDER = ("(a, b, x, y) => { const rank = (v, n) => n && n.data && n.data._warned && n.data._warned.indexOf('FIELD') >= 0 "
                "? 2 : (v ? 1 : 0); return rank(a, x) - rank(b, y); }")
# 펼친 격자에서 Esc = 접기 — 칸을 고치는 중(칸 안 편집기 · 고르는 목록)의 Esc는 격자의 것이다(고치기 취소)
ESCAPE = "(e) => { if (!e.target.closest('.ag-cell-inline-editing, .ag-popup')) emit(); }"
EXPAND = {False: ("Expand", "open_in_full"), True: ("Collapse", "close_fullscreen")}   # 펼쳤는가 → 단추의 글 · 아이콘
GRID_MIN, GRID_MAX = 120, 2000   # 끌어서 정하는 격자 높이의 범위 (px)
FOLLOW_SECONDS = 1.0             # 다른 창에서 배치를 바꿨는지 보는 간격 (current)
# 격자와 아래 카드 사이의 손잡이 줄을 끈다 — 끄는 동안은 브라우저에서 격자 상자(손잡이 바로 앞 요소)의 높이만 바꾸고,
# 놓으면 그 높이를 서버에 알린다(emit). 서버가 기억해 다시 그릴 때도 그 높이로 그린다.
DRAG = f"""(e) => {{
  const handle = e.currentTarget || e.target, box = handle.previousElementSibling;
  if (!box) return;
  const startY = e.clientY, start = box.getBoundingClientRect().height;
  const limit = (h) => Math.max({GRID_MIN}, Math.min(h, {GRID_MAX}, window.innerHeight - 140));
  const move = (ev) => {{ box.style.height = limit(start + ev.clientY - startY) + 'px'; }};
  const up = () => {{
    handle.removeEventListener('pointermove', move);
    handle.removeEventListener('pointerup', up);
    handle.removeEventListener('pointercancel', up);
    emit({{height: Math.round(box.getBoundingClientRect().height)}});
  }};
  handle.setPointerCapture(e.pointerId);
  handle.addEventListener('pointermove', move);
  handle.addEventListener('pointerup', up);
  handle.addEventListener('pointercancel', up);
  e.preventDefault();
}}"""


def column_defs(columns: list[dict[str, Any]], hidden: set[str]) -> list[dict[str, Any]]:
    """서비스가 준 열 → AG Grid 열 정의. 이어지는 같은 묶음(SST HeaderText)은 겹친 머리 하나로 묶는다."""
    defs: list[dict[str, Any]] = []
    for c in columns:
        d: dict[str, Any] = {"field": c["field"], "headerName": c["header"], "hide": c["field"] in hidden, "resizable": True,
                             "cellDataType": DATA_TYPES.get(c["editor"] or "", False)}
        if c["pinned"]:
            d["pinned"] = "left"
        if c["kind"] == "result":
            d["cellClass"] = "result-cell"
        if c["kind"] == "valve":  # 적은 값이 아니라 계산해 보인 값(Turns)은 흐리게
            d["cellClassRules"] = {"computed-cell": f"data && data._computed && data._computed.indexOf('{c['field']}') >= 0"}
        if c["kind"] == "input":  # 덮어쓴 칸은 굵게 — 물려받은 값은 보통 글씨
            d["cellClassRules"] = {"override-cell": f"data && data._overridden && data._overridden.indexOf('{c['field']}') >= 0"}
        if c["kind"] == "warning":  # 좁은 열에 아이콘만 — 머리 글은 줄을 바꾼다. 첫 누름에 경고가 있는 줄이 위로 온다
            d.update({"cellClass": "warning-cell", "cellClassRules": {"warning-found": WARNED.replace("FIELD", c["field"])},
                      ":tooltipValueGetter": WARNING_TOOLTIP, "width": 104, "suppressAutoSize": True, "sortable": True,
                      "sortingOrder": ["desc", "asc", None], ":comparator": WARNED_ORDER.replace("FIELD", c["field"])})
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
    return min(420, 96 + 32 * max(lines, 3))


def page(session: SizingSession, data_changed: Callable[[], None]) -> None:
    """data_changed = 앱바의 Data 칩을 다시 그리는 함수 — "Match is blocked" 띠와 같은 것(원본 상태)을 보이므로 같이 그린다."""
    ids = [ln.line_id for ln in session.project.lines]
    state: dict[str, Any] = {"view": VIEWS[0], "line": ids[0] if ids else None, "tab": line_panel.TABS[0], "selected": set(),
                             "hidden": set(), "rows": [], "height": 0, "dragged": None, "grid": None, "box": None, "panel": None,
                             "matching": False, "expanded": False, "area": None, "expand": None,
                             "revision": session.batch_revision, "watcher": None}
    crumbs("Home", "Batch")
    ui.add_css(review.CSS)
    review_dialog = ui.dialog().props("maximized").mark("selection-review")
    # 처음 열 때는 대화창이 화면에 그려진 뒤에야 목록을 스크롤할 수 있다.
    review_dialog.on("show", js_handler="""() => document.querySelector('.review-row.active')
        ?.scrollIntoView({block: 'nearest', inline: 'nearest'})""")
    popup = ui.dialog()  # 검토 중에도 상세 · 확인 대화창은 한 곳을 다시 쓴다

    def line_ids() -> list[str]:
        return [ln.line_id for ln in session.project.lines]

    def current_rows() -> list[dict[str, Any]]:
        """격자 줄 — 보고 있는 줄(아래 탭의 줄)에 표시를 붙인다. 보던 줄이 없어졌으면 첫 줄을 본다."""
        rows = session.batch_rows()
        if rows and state["line"] not in [r["line_id"] for r in rows]:
            state["line"] = rows[0]["line_id"]
        return [{**r, "_current": r["line_id"] == state["line"]} for r in rows]

    # ── 배치 머리 · Match가 막힌 이유 · Batch defaults ──
    @ui.refreshable
    def header() -> None:
        p = session.project
        h = p.header
        with ui.row().classes("items-baseline w-full q-gutter-x-lg q-mt-xs"):
            ui.label(f"Batch {p.name}").classes("text-h6")
            for label, value in (("Batch reference number", h.get("quote_number")), ("Customer", p.customer),
                                 ("Assignee", h.get("assignee"))):
                ui.label(f"{label}: {value or '—'}").classes("text-body2 text-grey-8")
            if p.batch_file:
                ui.label(f"Imported: {p.batch_file}").classes("text-caption text-grey-7")

    @ui.refreshable
    def notes() -> None:
        p = session.project
        blocked = session.match_blocked()
        if blocked:
            with ui.row().classes("w-full items-center no-wrap band band-blocked q-px-md q-py-xs q-gutter-x-sm"):
                ui.icon("block", color="negative")
                ui.label(f"Match is blocked — {blocked}").classes("text-body2")
        found = [("negative", e) for e in p.batch_errors] + [("warning", i) for i in p.batch_issues]
        if found:
            counts = [f"{len(p.batch_errors)} to fix in the Excel file" if p.batch_errors else "",
                      f"{len(p.batch_issues)} note(s)" if p.batch_issues else ""]
            with ui.expansion("Import — " + " · ".join(c for c in counts if c), icon="upload_file", value=bool(p.batch_errors))\
                    .props("dense").classes("w-full band"):
                for tone, text in found:
                    ui.label(text).classes(f"text-{tone} text-caption")

    @ui.refreshable
    def defaults() -> None:
        with ui.row().classes("w-full items-center no-wrap band q-px-md q-py-xs q-gutter-x-md"):
            ui.label("Batch defaults").classes("text-weight-medium")\
                .tooltip("Every line inherits these. A bold cell overrides them for its line; clear the cell to inherit again.")
            ui.label(session.defaults_summary()).classes("col text-body2 text-grey-8 ellipsis")
            ui.button("Edit", icon="tune", on_click=edit_settings)\
                .props("flat dense no-caps").mark("batch-settings")

    def edit_settings() -> None:
        if current():
            settings_dialog.open_settings(popup, session, refresh_all, dialog_guard())

    @ui.refreshable
    def chips() -> None:
        with ui.row().classes("items-center q-gutter-x-xs"):
            chip(f"Lines {len(session.project.lines)}").classes("cursor-pointer").on("click", lambda: open_review())
            for c in session.status_counts():
                chip(f"{c['status']} {c['count']}", c["tone"]).classes("cursor-pointer")\
                    .on("click", lambda _, status=c["status"]: open_review(scope=status)).mark(f"status-{c['status']}")

    @ui.refreshable
    def warning_chips() -> None:
        """경고 이름마다 그 경고가 있는 줄 수 — 경고 열이 보이는 보기(Warnings · All)에서만."""
        if not any(c["kind"] == "warning" for c in session.grid_columns(state["view"])):
            return
        counts = session.warning_counts(state["rows"])
        if counts:
            with ui.row().classes("items-center q-gutter-x-xs q-ml-md").mark("warning-counts"):
                ui.label("Lines with").classes("text-caption text-grey-7")
                for w in counts:
                    chip(f"{w['name']} {w['count']}", "warning").classes("cursor-pointer")\
                        .on("click", lambda _, name=w["name"]: open_review(scope=name)).mark(f"warning-{w['name']}")

    # ── 다시 그리기 (NiceGUI의 refresh는 바로 그리지 않고 이벤트 루프의 다음 차례에 그린다) ──
    def refresh_notes() -> None:
        """Match가 막힌 까닭 띠와 앱바의 Data 칩 — 둘 다 원본 상태를 보이므로 늘 같이 그린다."""
        notes.refresh()
        data_changed()

    def refresh_rows() -> bool:
        """줄 값만 바꿔 넣는다(setGridOption) — 스크롤 · 고른 줄 · 체크한 줄 · 편집 중인 칸이 그대로다. 높이는 격자를 감싼 상자에 준다:
        격자 요소를 고치면(style · props · update) NiceGUI가 격자를 새로 만들어 그것들을 잃는다. 그래서 서버 쪽 옵션의 줄 값은
        갱신을 보내지 않고 바꿔 둔다(options는 바뀌면 갱신을 보내는 사전이다 — 격자를 다시 만들 때 이 값을 쓴다).
        빈 화면 ↔ 격자가 바뀔 때는 아래(격자 + 탭)를 통째로 다시 그리고 True를 돌려준다."""
        state["revision"] = session.batch_revision
        rows = current_rows()
        if state["grid"] is None or not rows:
            state["grid"] = state["panel"] = None  # 곧 다시 그린다 — 그 사이에 옛 격자 · 탭을 건드리지 않게
            refresh_notes()
            work.refresh()
            return True
        state["rows"] = rows
        grid = state["grid"]
        with grid.props.suspend_updates():
            grid.options["rowData"] = rows
        set_height()
        grid.run_grid_method("setGridOption", "rowData", rows)
        chips.refresh()
        warning_chips.refresh()
        refresh_notes()
        return False

    def set_height() -> None:
        """격자 상자의 높이 — 끌어서 정했으면 그 높이, 아니면 줄 수로 정한다."""
        height = state["dragged"] or grid_height(len(state["rows"]))
        if height != state["height"]:
            state["height"] = height
            state["box"].style(f"height: {height}px")

    def on_dragged(e: events.GenericEventArguments) -> None:
        """손잡이 줄을 끌어 놓았다 — 그 높이를 기억한다(Match · 다른 줄 보기 · 줄 수가 바뀌어도 그대로다)."""
        height = (e.args or {}).get("height") if isinstance(e.args, dict) else None
        if isinstance(height, (int, float)) and state["box"] is not None:
            state["dragged"] = int(max(GRID_MIN, min(height, GRID_MAX)))
            set_height()

    def refresh_lines() -> None:
        """줄이 바뀌었다(더하기 · 지우기 · Reset · Match · 다른 줄 보기) — 격자 줄과 고른 줄의 탭."""
        if not refresh_rows():
            state["panel"]()

    def refresh_all() -> None:
        """배치가 통째로 바뀌었다(가져오기 · Batch defaults — 단위가 바뀌면 열 머리도 바뀐다)."""
        state["revision"] = session.batch_revision
        state["grid"] = state["panel"] = None  # 다시 그리기 전 옛 격자에서 온 입력을 받지 않는다
        state["selected"].clear()
        header.refresh()
        defaults.refresh()
        refresh_notes()
        work.refresh()

    def rebuild_grid() -> None:
        grid = state["grid"]
        if grid is None:
            return
        grid.options["columnDefs"] = column_defs(session.grid_columns(state["view"]), state["hidden"])
        grid.options["rowData"] = state["rows"]
        state["selected"].clear()
        grid.update()

    # ── 격자 ──
    def on_edit(e: events.GenericEventArguments) -> None:
        if e.sender is not state["grid"] or not current():
            return
        line_id, field, value = e.args["data"]["line_id"], e.args["colId"], e.args["newValue"]
        try:
            session.edit_cell(line_id, field, value)
        except (ValueError, KeyError) as err:
            ui.notify(str(err), type="negative", multi_line=True)
        finally:  # 받지 않은 값이 격자에 남지 않게 — 무슨 일이 있어도 세션 값으로 다시 그린다
            if not refresh_rows() and state["line"] == line_id:
                state["panel"]()

    def on_row_selected(e: events.GenericEventArguments) -> None:
        if e.sender is not state["grid"] or not current():
            return
        line_id = (e.args.get("data") or {}).get("line_id")
        if line_id is not None:
            (state["selected"].add if e.args.get("selected") else state["selected"].discard)(line_id)

    def on_cell_clicked(e: events.GenericEventArguments) -> None:
        if e.sender is not state["grid"] or not current():
            return
        line_id = (e.args.get("data") or {}).get("line_id")
        if line_id is not None and line_id != state["line"]:
            state["line"] = line_id
            refresh_lines()

    def checked_lines() -> list[str]:
        ids = line_ids()
        return [i for i in ids if i in state["selected"]]

    def target_lines() -> list[str]:
        """체크한 줄 — 없으면 보고 있는 줄."""
        return checked_lines() or [i for i in line_ids() if i == state["line"]]

    # ── 버튼 ──
    def match_running(running: bool) -> None:
        state["matching"] = running
        match_button.props(add="loading") if running else match_button.props(remove="loading")

    async def match() -> None:
        if state["matching"] or not current():
            return
        ids = checked_lines()
        match_running(True)
        failed: Exception | None = None
        try:
            committed = await run.io_bound(session.match, ids or None)
        except (RuntimeError, KeyError) as err:
            failed = err
        finally:
            state["matching"] = False
            if not match_button.is_deleted:
                match_button.props(remove="loading")
        if match_button.is_deleted or not current():
            return
        if failed:
            ui.notify(str(failed), type="negative", multi_line=True)
            refresh_notes()  # 막힌 까닭(원본 파일이 바뀌었다 …)이 그사이에 생겼을 수 있다
            return
        if not committed:
            ui.notify("Match 실행 중에 입력 · 설정 · 마스터 데이터가 변경되어 결과를 폐기 — [Match] 다시 클릭", type="warning")
            return
        tell_notices(session)
        if state["tab"] == line_panel.INPUT:  # 결과가 나왔으니 결과를 보인다
            state["tab"] = line_panel.RESULT
        refresh_lines()
        ui.notify(f"Matched {len(ids) or len(session.project.lines)} line(s)", type="positive")

    def wait_for_match() -> None:
        """이 화면이 돌리지 않은 Match가 돈다(돌려 놓고 떠났다 돌아왔다 · 다른 창에서 배치를 열어 다시 계산한다) — 끝나면 결과를
        그린다. 그동안 [Match]는 눌리지 않는다."""
        match_running(True)
        state["watcher"] = ui.timer(0.3, watch_match)

    def watch_match() -> None:
        if session.matching:
            return
        state["watcher"].cancel()
        match_running(False)
        if not current():
            return
        tell_notices(session)
        refresh_lines()

    def current() -> bool:
        """타이머와 각 동작 직전에 확인한다. 다른 창에서 배치 · 단위 등을 바꿨으면 옛 화면의 입력을 버리고 다시 그린다."""
        if state["revision"] == session.batch_revision:
            return True
        popup.close()
        popup.clear()
        review_dialog.close()
        review_dialog.clear()
        refresh_all()
        ui.notify("다른 창에서 배치 변경됨 — 현재 배치 표시", type="warning")
        if session.matching and not state["matching"]:
            wait_for_match()
        return False

    def dialog_guard() -> Callable[[], bool]:
        """대화창을 연 때의 배치에서만 적용한다. 대기 중에 타이머가 새 배치를 이미 그렸을 수도 있다."""
        revision = state["revision"]
        return lambda: current() and state["revision"] == revision

    def return_to_line(line_id: str, tab: str) -> None:
        if tab:
            state["tab"] = tab
            set_expanded(False)
        state["line"] = line_id
        refresh_lines()
        if tab:
            ui.run_javascript("requestAnimationFrame(() => document.querySelector('.grid-handle')?.scrollIntoView())")

    def open_review(key: str | None = None, scope: str = review.ALL) -> None:
        if not current() or review_dialog.value:
            return
        if not session.project.lines:
            ui.notify("검토할 줄 없음 — 밸브 입력 필요", type="info")
            return
        if session.matching:
            ui.notify("Match 실행 중 — 완료 후 다시 클릭", type="info")
            return
        review.Review(session, review_dialog, popup, refresh_lines, return_to_line).open(state["line"], key, scope)

    def datasheet() -> None:
        """데이터시트를 내려받는다 — [Match]를 돌리지 않은 줄이 있으면 그 줄을 알린다(Output 칸이 빈 채로 나간다)."""
        if not current():
            return
        notify_all(session.datasheet_notes())
        ui.download.content(session.datasheet(), f"{session.project.slug}_datasheet.xlsx")

    def export() -> None:
        """지금 보는 격자를 엑셀로 내려받는다 — 그 열 보기의 보이는 열([Columns]에서 숨긴 열은 빼고) × 모든 줄."""
        if not current():
            return
        ui.download.content(session.grid_export(state["view"], state["hidden"]),
                            f"{session.project.slug}_{state['view'].lower()}.xlsx")

    def quotation() -> None:
        """견적서(1쪽 견적서 + 상세)를 내려받는다 — 만들 수 없으면 까닭을, 단가 없이 실리는 줄이 있으면 그 줄을 알린다."""
        if not current():
            return
        blocked = session.quotation_blocked()
        if blocked:
            refresh_notes()
            ui.notify(blocked, type="warning", multi_line=True)
            return
        try:
            content = session.quotation()
        except ValueError as err:  # 양식(templates/quotation.xlsx)에 모르는 이름이 있다
            ui.notify(str(err), type="negative", multi_line=True)
            return
        notify_all(session.quotation_notes())  # 가격 없는 줄이 많아도 알림은 하나다
        ui.download.content(content, f"{session.project.slug}_quotation.xlsx")

    def confirm(title: str, text: str, action) -> None:
        valid = dialog_guard()

        def accept() -> None:
            if valid():
                dialog.close()
                action()

        with reopened(popup) as dialog, ui.card():
            ui.label(title).classes("text-h6")
            ui.label(text)
            with ui.row().classes("w-full justify-end"):
                ui.button("Cancel", on_click=dialog.close).props("flat no-caps")
                ui.button(title, on_click=accept).props("no-caps").mark(f"confirm {title}")
        dialog.open()

    def reset() -> None:
        if not current():
            return
        ids = checked_lines()
        n = len(ids) or len(session.project.lines)

        def do() -> None:
            session.reset(ids or None)
            refresh_lines()
            ui.notify(f"Reset {n} line(s) to Batch defaults")

        confirm("Reset", f"Reset all values to defaults and clear outputs — {'selected' if ids else 'all'} {n} line(s)?", do)

    def delete() -> None:
        if not current():
            return
        ids = target_lines()
        if not ids:
            ui.notify("삭제할 줄 없음", type="warning")
            return

        def do() -> None:
            session.delete_lines(ids)
            state["selected"].clear()
            refresh_lines()

        confirm("Delete", f"Delete line(s) {', '.join(ids)}?", do)

    def add_line() -> None:
        if not current():
            return
        state["line"], state["tab"] = session.add_line(), line_panel.INPUT
        refresh_lines()

    def duplicate() -> None:
        if not current():
            return
        ids = target_lines()
        if not ids:
            ui.notify("복사할 줄 없음 — [+ Line]으로 줄 추가", type="warning")
            return
        new = [session.duplicate_line(i) for i in ids]
        state["line"], state["tab"] = new[0], line_panel.INPUT
        refresh_lines()
        ui.notify(f"Line {', '.join(ids)} → new line {', '.join(new)}")

    def template() -> None:
        ui.download.content(session.batch_template(), "valve_input.xlsx")

    def imported(issues: list[str], dialog: ui.dialog) -> None:
        dialog.close()
        ids = line_ids()
        state["line"] = ids[0] if ids else None
        state["selected"].clear()
        refresh_all()
        errors = len(session.project.batch_errors)
        ui.notify(f"{len(ids)} line(s) imported" + (f" — {errors} to fix in Excel (Match is blocked)" if errors else
                                                     (f", {len(issues)} note(s)" if issues else "")),
                  type="negative" if errors else "positive")

    def import_dialog() -> None:
        if not current():
            return
        valid = dialog_guard()
        with reopened(popup) as dialog, ui.card().classes("w-[42rem]"):
            ui.label("Import Excel").classes("text-h6")
            if session.project.lines:
                ui.label(f"Replaces the current {len(session.project.lines)} line(s).").classes("text-caption text-warning")

            async def upload(e: events.UploadEventArguments) -> None:
                try:
                    content = await e.file.read()
                    if not valid():
                        return
                    issues = session.import_batch(content, e.file.name)
                except Exception as err:  # noqa: BLE001 — 잘못된 파일: 이유를 보인다
                    ui.notify(f"읽지 못함: {err}", type="negative", multi_line=True)
                    return
                imported(issues, dialog)

            def from_path() -> None:
                if not valid():
                    return
                try:
                    issues = session.import_batch_path(path.value or "")
                except Exception as err:  # noqa: BLE001 — 경로가 없거나 입력 양식이 아니다
                    ui.notify(f"읽지 못함: {err}", type="negative", multi_line=True)
                    return
                imported(issues, dialog)

            ui.upload(label="Input Excel (.xlsx)", on_upload=upload, auto_upload=True).props("accept=.xlsx").classes("w-full")
            with ui.row().classes("w-full items-center no-wrap"):
                path = ui.input("or a file path on this PC").classes("col")
                ui.button("Import", icon="folder_open", on_click=from_path).props("outline no-caps")
            with ui.row().classes("w-full justify-between"):
                ui.button("Input template", icon="download", on_click=template).props("flat no-caps")
                ui.button("Close", on_click=dialog.close).props("flat no-caps")
        dialog.open()

    def columns_dialog() -> None:
        def toggle(field: str, shown: bool) -> None:
            (state["hidden"].discard if shown else state["hidden"].add)(field)
            rebuild_grid()

        with reopened(popup) as dialog, ui.card().classes("w-96"):
            ui.label(f"Columns — {state['view']}").classes("text-h6")
            with ui.scroll_area().classes("h-96 w-full"):
                for c in session.grid_columns(state["view"]):
                    if not c["pinned"]:
                        ui.checkbox(c["name"], value=c["field"] not in state["hidden"],
                                    on_change=lambda e, f=c["field"]: toggle(f, e.value)).props("dense")
            with ui.row().classes("w-full justify-end"):
                ui.button("OK", on_click=dialog.close).props("no-caps")
        dialog.open()

    def set_view(e: events.ValueChangeEventArguments) -> None:
        state["view"] = e.value
        rebuild_grid()
        warning_chips.refresh()

    def set_expanded(expanded: bool) -> None:
        """격자 묶음을 창 전체로 펼치거나 접는다. 묶음의 클래스만 바꾼다 — 격자 요소를 건드리면 NiceGUI가 격자를 새로 만들어
        스크롤 · 체크한 줄 · 정렬을 잃는다(refresh_rows). 펼친 높이는 CSS가 정한다(app/layout.py)."""
        if state["area"] is None or expanded == state["expanded"]:
            return
        state["expanded"] = expanded
        state["area"].classes(add="grid-expanded") if expanded else state["area"].classes(remove="grid-expanded")
        text, icon = EXPAND[expanded]
        state["expand"].set_text(text)
        state["expand"].set_icon(icon)

    # ── 빈 화면 — 시작하는 길 둘 ──
    def empty() -> None:
        with ui.row().classes("w-full items-stretch no-wrap q-gutter-md q-mt-md"):
            with ui.card().classes("col q-pa-md"):
                ui.label("Import Excel").classes("text-subtitle1 text-weight-medium")
                ui.label("입력 양식(엑셀)을 작성해 가져오기").classes("text-body2 text-grey-8")
                with ui.row().classes("q-mt-sm"):
                    ui.button("Import Excel", icon="upload_file", on_click=import_dialog).props(PRIMARY).mark("empty-import")
                    ui.button("Input template", icon="download", on_click=template).props("flat no-caps").mark("template")
            with ui.card().classes("col q-pa-md"):
                ui.label("Enter lines here").classes("text-subtitle1 text-weight-medium")
                ui.label("줄을 추가해 이 화면에서 직접 입력").classes("text-body2 text-grey-8")
                with ui.row().classes("q-mt-sm"):
                    ui.button("+ Line", on_click=add_line).props(PRIMARY).mark("empty-add")

    # ── 줄 격자 + 고른 줄의 탭 ──
    @ui.refreshable
    def work() -> None:
        state["rows"] = current_rows()
        state["grid"] = state["box"] = state["panel"] = state["area"] = state["expand"] = None
        state["selected"].clear()
        if not state["rows"]:
            state["expanded"] = False  # 펼칠 격자가 없다
            empty()
            return
        # 격자 묶음(칩 줄 + 격자) — [Expand]는 이 묶음에 클래스를 붙여 창 전체를 덮게 한다. tabindex: 묶음 안을 누르면 Esc가 여기로 온다
        with ui.column().classes("w-full grid-area" + (" grid-expanded" if state["expanded"] else "")).props("tabindex=-1")\
                .mark("grid-area") as area:
            with ui.row().classes("items-center w-full q-gutter-sm q-mt-xs"):
                chips()
                warning_chips()
                ui.space()
                ui.toggle(list(VIEWS), value=state["view"], on_change=set_view)\
                    .props("no-caps unelevated dense padding='3px 14px' toggle-color=teal-9").mark("views")
                ui.button("Columns", icon="view_column", on_click=columns_dialog).props("flat dense no-caps").mark("columns")
                ui.button("Export", icon="table_view", on_click=export).props("flat dense no-caps").mark("export")\
                    .tooltip("Download this view as an Excel file — the columns shown, all lines")
                text, icon = EXPAND[state["expanded"]]
                state["expand"] = ui.button(text, icon=icon, on_click=lambda: set_expanded(not state["expanded"]))\
                    .props("flat dense no-caps").mark("expand")
            state["height"] = state["dragged"] or grid_height(len(state["rows"]))
            # 격자는 상자를 가득 채운다 — 높이는 상자에 준다(줄 수 · 끌어서 정한 높이). 상자 아래가 끄는 손잡이 줄이다
            box = ui.element("div").classes("w-full grid-box").style(f"height: {state['height']}px").mark("grid-box")
            ui.element("div").classes("grid-handle").mark("grid-handle").on("pointerdown", on_dragged, js_handler=DRAG)\
                .tooltip("Drag to resize the grid")
        with box:
            grid = ui.aggrid({
                "columnDefs": column_defs(session.grid_columns(state["view"]), state["hidden"]),
                "rowData": state["rows"],
                ":getRowId": "(params) => params.data.line_id",
                "rowSelection": {"mode": "multiRow", "checkboxes": True, "headerCheckbox": True, "enableClickSelection": False},
                "selectionColumnDef": {"pinned": "left", "width": 36, "maxWidth": 36, "resizable": False},
                "defaultColDef": {"sortable": False, "suppressHeaderMenuButton": True, "wrapHeaderText": True, "autoHeaderHeight": True},
                "rowClassRules": {"current-line": "data && data._current"},
                "tooltipShowDelay": 300,
                "autoSizeStrategy": {"type": "fitCellContents"},
                "stopEditingWhenCellsLoseFocus": True,
                "singleClickEdit": True,   # 칸을 한 번 누르면 바로 입력한다 (사용자 결정 2026-12-15)
                "rowHeight": 30,
            }, theme="balham", auto_size_columns=False).classes("w-full batch-grid").mark("batch-grid")
        area.on("keydown.escape", lambda: set_expanded(False), js_handler=ESCAPE)
        state["area"], state["box"] = area, box
        grid.on("cellValueChanged", on_edit)
        grid.on("rowSelected", on_row_selected)
        grid.on("cellClicked", on_cell_clicked)
        state["grid"] = grid
        state["panel"] = line_panel.build(session, state, refresh_rows, lambda: state["grid"] is grid and current(), open_review)

    header()
    with ui.row().classes("items-center w-full q-gutter-sm"):
        ui.button("Import Excel", icon="upload_file", on_click=import_dialog).props("outline no-caps").mark("import")
        ui.button("+ Line", on_click=add_line).props("outline no-caps").mark("add-line")
        ui.button("Duplicate", icon="content_copy", on_click=duplicate).props("outline no-caps").mark("duplicate")
        ui.button("Delete", icon="delete", on_click=delete).props("outline no-caps").mark("delete")
        ui.button("Reset", icon="restart_alt", on_click=reset).props("outline no-caps").mark("reset")\
            .tooltip("Reset all values to defaults and clear outputs")
        ui.space()
        match_button = ui.button("Match", icon="play_arrow", on_click=match).props(PRIMARY).mark("match")\
            .tooltip("Find a match for the given requirements")
        ui.button("선정 검토", icon="compare_arrows", on_click=lambda: open_review()).props("outline no-caps color=teal-9").mark("review")
        ui.button("Datasheet", icon="download", on_click=datasheet).props("outline no-caps").mark("datasheet")
        ui.button("Quotation", icon="request_quote", on_click=quotation).props("outline no-caps").mark("quotation")\
            .tooltip("1-page quotation + detail sheet, from templates/quotation.xlsx")
    notes()
    defaults()
    work()
    tell_notices(session)  # 배치를 열면서 생긴 알림(고른 대안 · 핸들을 돌렸다, 다시 계산하지 못했다)을 열자마자 보인다
    if session.matching:
        wait_for_match()
    ui.timer(FOLLOW_SECONDS, current)
