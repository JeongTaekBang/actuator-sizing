"""3 계산 → 깡통 모델 — SST 결과 화면(docs/sst.md): 줄마다 통과 조합을 순위 가격 순으로, 동순위는 "=n"."""

from __future__ import annotations

from collections.abc import Callable

from nicegui import run, ui

from sizing.service import SizingSession

SUMMARY = (("line_id", "Line"), ("valve_tag", "Tag"), ("quantity", "Qty"), ("status", "판정"), ("matching_result", "깡통 모델"),
           ("rank", "Rank"), ("rated_torque", "Rated torque"), ("pct_seating", "% of Seating"), ("stroke_time", "Stroke time (s)"))
MATCHES = (("rank", "Rank"), ("warn", "⚠"), ("status", "판정"), ("range", "Range"), ("matching_result", "Matching result"),
           ("torque", "Torque (N·m)"), ("pct_seating", "% of Seating"), ("thrust", "Thrust (kN)"),
           ("resultant_thrust", "Resultant (kN)"), ("stroke_time", "Stroke time (s)"), ("output_rpm", "Output RPM"),
           ("actuator_rpm", "Actuator RPM"), ("gearbox_ratio", "Gearbox ratio"), ("total_weight", "Total weight (kg)"), ("rank_price", "Rank price (원)"))


def _grid(columns, rows, page_size: int | None = None):
    """SST 결과 격자. 줄이 많으면 SST처럼 쪽으로 나눈다(쪽마다 page_size줄)."""
    options = {"columnDefs": [{"field": k, "headerName": h, "resizable": True, "sortable": True} for k, h in columns],
               "rowData": rows, "defaultColDef": {"minWidth": 70}, "autoSizeStrategy": {"type": "fitCellContents"}}
    if page_size and len(rows) > page_size:
        options.update({"pagination": True, "paginationPageSize": page_size, "paginationPageSizeSelector": False})
        return ui.aggrid(options).classes("w-full").style(f"height: {page_size * 42 + 110}px")
    options["domLayout"] = "autoHeight"
    return ui.aggrid(options).classes("w-full").style("height: auto")


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    state = {"line": session.project.lines[0].line_id if session.project.lines else None}

    @ui.refreshable
    def summary() -> None:
        if not session.results:
            ui.label("[계산]을 누르면 줄마다 조합을 거르고 순위를 매긴다.").classes("text-grey-7")
            return
        _grid(SUMMARY, session.summary_rows())

    @ui.refreshable
    def detail() -> None:
        line_id = state["line"]
        if not session.results or line_id is None:
            return
        rows = session.match_rows(line_id)
        ui.label(f"Line {line_id} — 통과 조합 {len(rows)}개 (줄을 누르면 그 조합을 고른다)").classes("text-subtitle1 q-mt-md")
        if rows:
            grid = _grid(MATCHES, rows, page_size=15)
            grid.on("cellClicked", lambda e: pick(e.args["data"]["matching_result"]))
        d = session.detail(line_id)
        for issue in d.get("input_issues", []):
            ui.label(issue).classes("text-warning text-caption")
        if "checks" in d:
            with ui.card().classes("w-full q-mt-md"):
                ui.label(f"깡통 모델: {d['matching_result']} — {d['status']}").classes("text-h6")
                ui.table(columns=[{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                                  (("name", "점검 (RQM Warnings)"), ("status", "판정"), ("message", "내용"), ("source", "근거"))],
                         rows=d["checks"]).props("dense flat").classes("w-full")
                with ui.expansion("계산 근거", value=True).classes("w-full"):
                    ui.table(columns=[{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                                      (("label", "무엇"), ("expr", "식"), ("result", "결과"), ("source", "출처"))],
                             rows=d["trace"]).props("dense flat").classes("w-full")
        rejected = session.rejected_rows(line_id)
        if rejected:
            with ui.expansion(f"탈락 조합 (앞 {len(rejected)}개)").classes("w-full"):
                ui.table(columns=[{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                                  (("matching_result", "조합"), ("status", "판정"), ("reasons", "이유"))],
                         rows=rejected).props("dense flat").classes("w-full")

    async def calculate() -> None:
        """계산은 스레드에서 돈다 — part-turn은 줄마다 조합이 수천 개라 이벤트 루프를 막으면 연결이 끊긴다."""
        try:
            committed = await run.io_bound(session.run)
        except RuntimeError as err:
            ui.notify(str(err), type="negative")
            return
        if not committed:
            ui.notify("계산하는 동안 설정 · 줄 · 원본이 바뀌어 결과를 버렸다 — [계산]을 다시 누른다", type="warning")
            return
        session.save()
        summary.refresh()
        detail.refresh()
        refresh_steps()
        ui.notify("계산했다", type="positive")

    def pick(label: str) -> None:
        session.choose(state["line"], label)
        session.save()
        summary.refresh()
        detail.refresh()
        ui.notify(f"Line {state['line']}: {label}")

    def select_line(e) -> None:
        state["line"] = e.value
        detail.refresh()

    with ui.row().classes("items-center"):
        ui.button("계산", icon="play_arrow", on_click=calculate)
        ids = [ln.line_id for ln in session.project.lines]
        ui.select(ids, value=state["line"], label="줄", on_change=select_line).classes("w-40")
        ui.button("다음: 구성", icon="arrow_forward", on_click=lambda: ui.navigate.to("/configure")).props("flat")
    summary()
    detail()
