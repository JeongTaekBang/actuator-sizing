"""데이터시트 렌더러 — SST Batch 표(시트 Table, A–BC: Input A–V + Output W–BC) + 내부용 `Item & price` 시트.

입력 열 · 출력 열 모두 Batch 단위(단위 칸)로 바꿔 소수 셋째 자리까지 쓴다(content.to_unit) — 입력은 밸브 줄의 값과
적지 않아 다른 데서 온 값(Requirement.computed — 계산한 Turns · Stroke time, Batch settings 안전율 표의 안전율: 사이징에 쓴 값이다),
출력은 content.output_values다. [Match]를 돌리지 않은 줄은 출력 칸이
빈 채로 나간다(SST의 Capture 상태 — docs/sst.md). 글은 글로 쓴다(batch.write_cell).
`Item & price` 시트에는 원가 · 고객 배수가 들어가므로 맨 위에 고객에게 보내지 않는다고 적는다.
Included %를 적은 줄이 있으면 그 값을 다시 읽을 수 있게 안전율 표를 `Settings` 시트에 싣는다.
그때 요구 토크 · 추력 식에 들어가는 I–L · S–V열은 표시만 소수 셋째 자리까지 하고 값은 반올림하지 않는다.
"""

from __future__ import annotations

from io import BytesIO
from typing import Any

from openpyxl.styles import Font

from sizing.batch import FIRST_ROW, INPUT_COLUMNS, OUTPUT_COLUMNS, add_safety_sheet, new_table_sheet, write_cell
from sizing.domain.requirement import Settings
from sizing.output.content import NO_MATCH, NOT_SIZED, SheetLine, output_values, to_unit

INTERNAL_SHEET = "Item & price"
INTERNAL_COLUMNS = (("Line ID", 10), ("Valve tag", 16), ("Status", 14), ("Matching result", 26), ("Item name", 40),
                    ("Options", 22), ("Cost (KRW)", 14), ("Missing prices", 26), ("Multiplier", 11), ("Price (KRW)", 14),
                    ("Quantity", 10), ("Amount (KRW)", 16), ("Problems", 60))


def datasheet_bytes(items: list[SheetLine], settings: Settings, header: dict[str, Any]) -> bytes:
    units = settings.units
    included = any(item.req.safety.included_pct is not None for item in items)  # 명시한 0 %도 값이다
    wb, ws = new_table_sheet(units, header)
    for i, item in enumerate(items):
        r = FIRST_ROW + i
        line = vars(item.line) | item.req.computed   # O · Q · S–V열 = 사이징에 쓴 Turns · Stroke time · 안전율(적은 값 또는 다른 데서 온 값)
        for col in INPUT_COLUMNS:
            if col.key:
                cell = ws[f"{col.letter}{r}"]
                value = line.get(col.key)
                if included and col.letter in ("I", "J", "K", "L", "S", "T", "U", "V"):
                    value = units.show(col.unit, value) if col.unit else value
                    if value is not None and value != round(value, 3):
                        cell.number_format = "0.000"
                else:
                    value = to_unit(value, col.unit, units)
                write_cell(cell, value)
        out = output_values(item)
        for col in OUTPUT_COLUMNS:
            if col.key:
                write_cell(ws[f"{col.letter}{r}"], to_unit(out.get(col.key), col.unit, units))

    cs = wb.create_sheet(INTERNAL_SHEET)
    cs["A1"] = "Internal — do not send to the customer (cost and customer multiplier)"
    cs["A1"].font = Font(bold=True, color="C00000")
    for j, (head, width) in enumerate(INTERNAL_COLUMNS, start=1):
        cs.cell(row=3, column=j, value=head).font = Font(bold=True)
        cs.column_dimensions[cs.cell(row=3, column=j).column_letter].width = width
    for i, item in enumerate(items, start=4):
        m, f, q = item.match, item.final, item.quote
        status = m.status.text if m else NO_MATCH if item.sized else NOT_SIZED
        values = (item.line.line_id, item.line.valve_tag, status, m.name if m else None,
                  f.name if f else None, ", ".join(f.options) if f else None, f.cost.total if f else None,
                  ", ".join(f.cost.missing) if f else None, q.multiplier if q else None, q.unit_price if q else None,
                  q.quantity if q else None, q.amount if q else None, "; ".join(f.problems) if f else None)
        for j, value in enumerate(values, start=1):
            write_cell(cs.cell(row=i, column=j), value)

    if included:
        pairs = {item.line.line_id: (item.req.settings.turn_type, item.req.settings.duty) for item in items}
        add_safety_sheet(wb, settings, pairs)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
