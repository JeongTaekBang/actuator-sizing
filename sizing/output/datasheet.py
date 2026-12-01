"""데이터시트 렌더러 — SST Batch 표(58열) + 내부용 `구성·가격` 시트.

입력 열은 받은 값 그대로, 출력 열은 content.output_values를 단위 칸에 맞춰 바꿔 쓴다.
`구성·가격` 시트에는 원가가 들어가므로 "내부용 — 고객 송부 금지"를 적는다.
"""

from __future__ import annotations

from io import BytesIO
from typing import Any

from openpyxl.styles import Font

from sizing.batch import FIRST_ROW, INPUT_COLUMNS, OUTPUT_COLUMNS, new_table_sheet
from sizing.domain.requirement import Units
from sizing.domain.units import kg_to, kn_to, mm_to, nm_to
from sizing.output.content import SheetLine, output_values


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

    cs = wb.create_sheet("구성·가격")
    cs["A1"] = "내부용 — 고객 송부 금지 (원가·고객 배수가 들어 있다)"
    cs["A1"].font = Font(bold=True, color="C00000")
    heads = ["Line ID", "Valve tag", "판정", "깡통 모델", "최종 모델", "옵션", "원가 합계 (원)", "미확인 가격", "문제"]
    for j, h in enumerate(heads, start=1):
        cs.cell(row=3, column=j, value=h).font = Font(bold=True)
    for i, item in enumerate(items, start=4):
        m, f = item.match, item.final
        cs.cell(row=i, column=1, value=item.line.line_id)
        cs.cell(row=i, column=2, value=item.line.valve_tag)
        cs.cell(row=i, column=3, value=str(m.status) if m else "❌")
        cs.cell(row=i, column=4, value=m.label if m else None)
        cs.cell(row=i, column=5, value=f.name if f else None)
        cs.cell(row=i, column=6, value=", ".join(f.options) if f else None)
        cs.cell(row=i, column=7, value=f.cost.total if f else None)
        cs.cell(row=i, column=8, value=", ".join(f.cost.missing) if f else None)
        cs.cell(row=i, column=9, value="; ".join(f.problems) if f else None)
    for j, w in enumerate((10, 16, 12, 24, 40, 24, 16, 30, 50), start=1):
        cs.column_dimensions[cs.cell(row=3, column=j).column_letter].width = w

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()
