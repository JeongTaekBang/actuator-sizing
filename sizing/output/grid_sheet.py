"""격자 내보내기 렌더러 — 화면의 Batch 격자(열 보기 하나)를 엑셀 표로 쓴다.

시트 하나 = 묶음 머리(1행 — 묶음이 있는 보기에서만) + 열 머리(자동 필터) + 줄마다 한 행. 값은 화면의 칸 그대로다(Batch 단위 · 화면의 반올림) —
여기서 계산 · 환산하지 않는다. 화면의 표시도 옮긴다: 충족이 아닌 경고 칸은 노란 바탕, 덮어쓴 칸은 굵게, 계산해 보인 칸은 흐리게.
엑셀에는 칸의 툴팁이 없으므로 경고 칸의 사유 글은 둘째 시트(`Warning reasons`)에 (줄, 경고 이름)마다 한 행으로 적는다.
내용(열 · 줄 · 사유)은 서비스가 만든다(SizingSession.grid_export — 화면의 grid_columns · batch_rows와 같은 것). 여기는 쓰기만 한다.
SST 양식이 아니다 — SST Batch 표는 데이터시트(datasheet.py)다.
"""

from __future__ import annotations

from io import BytesIO
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from sizing.batch import HEAD_FILL, SUB_FILL, WHITE, write_cell

WARNED_FILL = PatternFill("solid", fgColor="FFECB3")  # 화면의 노란 칸(.warning-found)
OVERRIDDEN = Font(bold=True, color="0B5563")          # 화면의 덮어쓴 칸(.override-cell)
COMPUTED = Font(color="9E9E9E")                       # 화면의 계산해 보인 칸(.computed-cell)
CENTER = Alignment(horizontal="center")
REASONS_SHEET = "Warning reasons"
REASON_COLUMNS = (("line_id", "Line ID", 9), ("valve_tag", "Valve tag", 16), ("matching_result", "Matching result", 30),
                  ("warning", "Warning", 26), ("status", "Status", 9), ("reason", "Reason", 110))


def _width(texts: list[str]) -> float:
    """열 너비 — 가장 긴 글에 맞춘다(8–42). 한글 · 아이콘은 두 칸으로 센다."""
    longest = max((sum(1 if ch.isascii() else 2 for ch in t) for t in texts), default=0)
    return min(42, max(8, longest + 3))


def _head(cell: Any, text: str | None) -> None:
    """열 머리 칸 — 굵게, 옅은 바탕."""
    write_cell(cell, text)
    cell.font, cell.fill = Font(bold=True), SUB_FILL


def grid_sheet_bytes(title: str, columns: list[dict[str, Any]], rows: list[dict[str, Any]],
                     reasons: list[dict[str, Any]] | None = None) -> bytes:
    """columns = 격자 열(field · header · group · kind · pinned), rows = 격자 줄(칸 값 + `_overridden` · `_computed` · `_warned`),
    reasons = 경고 칸의 사유(REASON_COLUMNS의 칸 이름) — None이면 둘째 시트를 만들지 않는다(경고 열이 없는 보기)."""
    wb = Workbook()
    ws = wb.active
    ws.title = title
    head = 2 if any(col.get("group") for col in columns) else 1   # 열 머리의 행 — 묶음 머리가 있으면 그 아래
    runs: list[list[Any]] = []  # 이어진 같은 묶음 — [묶음, 첫 열, 끝 열] (화면의 겹친 머리와 같다)
    for j, col in enumerate(columns, start=1):
        _head(ws.cell(row=head, column=j), col["header"])
        group = col.get("group")
        if group and runs and runs[-1][0] == group and runs[-1][2] == j - 1:
            runs[-1][2] = j
        elif group:
            runs.append([group, j, j])
        ws.column_dimensions[get_column_letter(j)].width = _width([col["header"], *(str(r.get(col["field"]) or "") for r in rows)])
    for group, first, last in runs:
        cell = ws.cell(row=1, column=first)
        write_cell(cell, group)
        cell.font, cell.fill, cell.alignment = WHITE, HEAD_FILL, CENTER
        if last > first:
            ws.merge_cells(start_row=1, start_column=first, end_row=1, end_column=last)
        else:  # 열이 하나뿐인 묶음 — 묶음 머리가 잘리지 않게 그 열을 넓힌다
            only = ws.column_dimensions[get_column_letter(first)]
            only.width = max(only.width, _width([group]))
    for i, row in enumerate(rows, start=head + 1):
        for j, col in enumerate(columns, start=1):
            field, cell = col["field"], ws.cell(row=i, column=j)
            write_cell(cell, row.get(field))
            if col["kind"] == "warning":
                cell.alignment = CENTER
                if field in row.get("_warned", ()):
                    cell.fill = WARNED_FILL
            if field in row.get("_overridden", ()):
                cell.font = OVERRIDDEN
            elif field in row.get("_computed", ()):
                cell.font = COMPUTED
    pinned = next((j for j, col in enumerate(columns) if not col.get("pinned")), len(columns))  # 왼쪽 고정 열의 수
    ws.freeze_panes = ws.cell(row=head + 1, column=pinned + 1)
    if columns:
        ws.auto_filter.ref = f"A{head}:{get_column_letter(len(columns))}{head + len(rows)}"

    if reasons is not None:
        rs = wb.create_sheet(REASONS_SHEET)
        for j, (_, text, width) in enumerate(REASON_COLUMNS, start=1):
            _head(rs.cell(row=1, column=j), text)
            rs.column_dimensions[get_column_letter(j)].width = width
        for i, reason in enumerate(reasons, start=2):
            for j, (key, _, _) in enumerate(REASON_COLUMNS, start=1):
                cell = rs.cell(row=i, column=j)
                write_cell(cell, reason.get(key))
                cell.alignment = Alignment(vertical="top", wrap_text=key == "reason", horizontal="center" if key == "status" else None)
        rs.freeze_panes = "A2"
        rs.auto_filter.ref = f"A1:{get_column_letter(len(REASON_COLUMNS))}{1 + len(reasons)}"

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
