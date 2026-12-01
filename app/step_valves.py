"""2 밸브 데이터 — SST Batch 표(Input 열 A–V)를 올린다. 단위 칸을 읽어 N·m · kN · mm로 바꾼다."""

from __future__ import annotations

from collections.abc import Callable

from nicegui import events, ui

from sizing.service import SizingSession

COLUMNS = (
    ("line_id", "Line ID"), ("valve_tag", "Valve tag"), ("quantity", "Qty"), ("valve_type", "Type"), ("valve_size", "Size"),
    ("valve_class", "Class"), ("seating_torque_nm", "Torque (N·m)"), ("modulating_torque_nm", "Mod. torque (N·m)"),
    ("seating_thrust_kn", "Thrust (kN)"), ("mast_torque_nm", "MAST (N·m)"), ("coupling_type", "Coupling type"),
    ("coupling_dimension_mm", "Coupling dim (mm)"), ("number_of_turns", "Turns"), ("stroke_time_s", "Stroke time (s)"),
    ("sf_torque_pct", "SF torque %"), ("sf_thrust_pct", "SF thrust %"),
)


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    @ui.refreshable
    def table() -> None:
        p = session.project
        if p.batch_file:
            ui.label(f"{p.batch_file} — {len(p.lines)}줄").classes("text-subtitle1")
        for issue in p.batch_issues:
            ui.label(issue).classes("text-warning text-caption")
        if p.lines:
            rows = [{k: (round(v, 3) if isinstance(v, float) else v) for k, v in r.items()} for r in session.line_rows()]
            ui.aggrid({"columnDefs": [{"field": k, "headerName": h, "resizable": True} for k, h in COLUMNS],
                       "rowData": rows, "domLayout": "autoHeight", "defaultColDef": {"minWidth": 70}, "autoSizeStrategy": {"type": "fitCellContents"}}).classes("w-full").style("height: auto")

    def done(issues: list[str]) -> None:
        session.save()
        table.refresh()
        refresh_steps()
        ui.notify(f"{len(session.project.lines)}줄을 읽었다" + (f", 확인 {len(issues)}건" if issues else ""), type="positive")

    async def upload(e: events.UploadEventArguments) -> None:
        try:
            issues = session.import_batch(await e.file.read(), e.file.name)
        except Exception as err:  # 잘못된 파일 — 화면에 이유를 보인다
            ui.notify(f"읽지 못했다: {err}", type="negative", multi_line=True)
            return
        done(issues)

    def from_path() -> None:
        try:
            issues = session.import_batch_path(path.value or "")
        except Exception as err:  # 경로가 없거나 SST 표가 아니다
            ui.notify(f"읽지 못했다: {err}", type="negative", multi_line=True)
            return
        done(issues)

    ui.label("SST Batch 데이터시트(시트 Table, 6행 머리글, 7행부터 줄)를 그대로 올린다. 빈 양식을 받아 Input 열만 채워도 된다.")\
        .classes("text-body2")
    with ui.row().classes("items-center q-my-sm"):
        ui.button("빈 양식 받기", icon="download",
                  on_click=lambda: ui.download.content(session.batch_template(), "sst_batch_input.xlsx")).props("outline")
        ui.upload(label="Batch 엑셀 올리기 (.xlsx)", on_upload=upload, auto_upload=True).props("accept=.xlsx")
    with ui.row().classes("items-center w-full"):
        path = ui.input("또는 이 PC의 파일 경로").classes("w-[40rem]")
        ui.button("경로로 가져오기", icon="folder_open", on_click=from_path).props("outline")
        ui.button("다음: 계산", icon="arrow_forward", on_click=lambda: ui.navigate.to("/results")).props("flat")
    table()
