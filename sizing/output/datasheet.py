"""데이터시트 렌더러 — SST Batch 표(시트 Table, A–BC: Input A–V + Output W–BC) + 내부용 `Item & price` 시트.

입력 열은 받은 값 그대로, 출력 열은 content.output_values를 단위 칸에 맞춰 바꿔 쓴다.
`Item & price` 시트에는 원가 · 고객 배수가 들어가므로 맨 위에 고객에게 보내지 않는다고 적는다.
"""

from __future__ import annotations

from io import BytesIO
from typing import Any

from openpyxl.styles import Font

from sizing.batch import FIRST_ROW, INPUT_COLUMNS, OUTPUT_COLUMNS, new_table_sheet
from sizing.domain.requirement import Units
from sizing.domain.units import kg_to, kn_to, mm_to, nm_to
from sizing.output.content import SheetLine, output_values

INTERNAL_SHEET = "Item & price"
INTERNAL_COLUMNS = (("Line ID", 10), ("Valve tag", 16), ("Status", 14), ("Matching result", 26), ("Item name", 40),
                    ("Options", 22), ("Cost (KRW)", 14), ("Missing prices", 26), ("Multiplier", 11), ("Price (KRW)", 14),
                    ("Quantity", 10), ("Amount (KRW)", 16), ("Problems", 60))


def _to_unit(value: Any, kind: str, units: Units) -> Any:
    if not isinstance(value, (int, float)):
        return value
    conv = {"torque": lambda x: nm_to(x, units.torque), "force": lambda x: kn_to(x, units.force),
            "length": lambda x: mm_to(x, units.length), "mass": lambda x: kg_to(x, units.mass)}.get(kind)
    return round(conv(value), 3) if conv else round(value, 3)


def datasheet_bytes(items: list[SheetLine], units: Units, header: dict[str, Any]) -> bytes:
    wb, ws = new_table_sheet(units, header)
    for i, item in enumerate(items):
        r = FIRST_ROW + i
        line = item.line.__dict__
        for col in INPUT_COLUMNS:
            if col.key:
                ws[f"{col.letter}{r}"] = _to_unit(line.get(col.key), col.unit, units)
        out = output_values(item)
        for col in OUTPUT_COLUMNS:
            if col.key:
                ws[f"{col.letter}{r}"] = _to_unit(out.get(col.key), col.unit, units)

    cs = wb.create_sheet(INTERNAL_SHEET)
    cs["A1"] = "Internal — do not send to the customer (cost and customer multiplier)"
    cs["A1"].font = Font(bold=True, color="C00000")
    for j, (head, width) in enumerate(INTERNAL_COLUMNS, start=1):
        cs.cell(row=3, column=j, value=head).font = Font(bold=True)
        cs.column_dimensions[cs.cell(row=3, column=j).column_letter].width = width
    for i, item in enumerate(items, start=4):
        m, f, q = item.match, item.final, item.quote
        values = (item.line.line_id, item.line.valve_tag, m.status.text if m else "No match", m.label if m else None,
                  f.name if f else None, ", ".join(f.options) if f else None, f.cost.total if f else None,
                  ", ".join(f.cost.missing) if f else None, q.multiplier if q else None, q.unit_price if q else None,
                  q.quantity if q else None, q.amount if q else None, "; ".join(f.problems) if f else None)
        for j, value in enumerate(values, start=1):
            cs.cell(row=i, column=j, value=value)

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
