"""2 밸브 데이터 — SST Batch 표(Input 열 A–V)를 올린다. 단위 칸을 읽어 N·m · kN · mm로 바꾼다.

Requires gearbox(SST a_requires_gearbox)는 Batch 표에 열이 없어 이 격자에서 줄마다 고른다(비우면 1단계 값).
"""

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
GEARBOX_CHOICES = ["", "Any", "Yes", "No"]


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    @ui.refreshable
    def table() -> None:
        p = session.project
        if p.batch_file:
            ui.label(f"{p.batch_file} — {len(p.lines)}줄").classes("text-subtitle1")
        if p.batch_errors:
            ui.label("고쳐서 다시 올려야 한다 — 이대로는 다음 단계로 가지 않는다").classes("text-negative text-weight-medium")
        for err in p.batch_errors:
            ui.label(err).classes("text-negative text-caption")
        for issue in p.batch_issues:
            ui.label(issue).classes("text-warning text-caption")
        if p.lines:
            rows = [{k: (round(v, 3) if isinstance(v, float) else v) for k, v in r.items()} for r in session.line_rows()]
            for r in rows:
                r["requires_gearbox"] = r.get("requires_gearbox") or ""
            gear_col = {"field": "requires_gearbox", "headerName": f"Requires gearbox ✎ (비우면 {p.settings.requires_gearbox})",
                        "editable": True, "cellEditor": "agSelectCellEditor", "cellEditorParams": {"values": GEARBOX_CHOICES},
                        "resizable": True}
            grid = ui.aggrid({"columnDefs": [{"field": k, "headerName": h, "resizable": True} for k, h in COLUMNS] + [gear_col],
                              "rowData": rows, "domLayout": "autoHeight", "defaultColDef": {"minWidth": 70},
                              "autoSizeStrategy": {"type": "fitCellContents"}}).classes("w-full").style("height: auto")
            grid.on("cellValueChanged", lambda e: set_gearbox(e.args["data"]["line_id"], e.args.get("newValue")))
            ui.label("Requires gearbox: Any = 직결이 되면 직결을 먼저, 베벨은 대안으로 · Yes = 기어 조합만 · No = 직결만. "
                     "칸을 두 번 눌러 고른다.").classes("text-caption text-grey-7")

    def set_gearbox(line_id: str, value: str | None) -> None:
        session.set_requires_gearbox(line_id, value)
        session.save()
        refresh_steps()
        ui.notify(f"Line {line_id}: Requires gearbox {value or '(1단계 값)'} — [계산]을 다시 누른다")

    def done(issues: list[str]) -> None:
        session.save()
        table.refresh()
        refresh_steps()
        errors = len(session.project.batch_errors)
        if errors:
            ui.notify(f"{len(session.project.lines)}줄을 읽었다 — 고칠 것 {errors}건 (아래 빨간 줄)", type="negative")
        else:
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
