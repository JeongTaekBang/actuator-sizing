"""빈 원본 엑셀(master/sizing.xlsx · configuration.xlsx · prices.xlsx)을 schema.py 정의대로 만든다.

이미 있는 파일은 덮어쓰지 않는다(값이 든 원본을 지우지 않기 위해서다). 시트를 고치려면 schema.py를 고치고
새 폴더에 만들어 비교한다.

    python -X utf8 tools/make_master_templates.py            # master/ 에 없는 파일만 만든다
    python -X utf8 tools/make_master_templates.py --out DIR  # 다른 폴더에 만든다
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from openpyxl import Workbook as XlWorkbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master.schema import (  # noqa: E402
    FIRST_DATA_ROW, HEADER_ROW, LABEL_ROW, PROVIDERS, USE_LABELS, WORKBOOKS, Sheet, Workbook,
)
from sizing.master.writer import add_validations, excel_value  # noqa: E402

CARD_COLORS = {
    "Actuator": "2D788C", "Gearbox": "6A5ACD", "Manual handwheel": "8B6914", "Options": "2E8B57",
    "Combinations": "B8860B", "Exclusions": "B22222", "참조": "708090", "메타": "A9A9A9", "가격": "C71585",
}
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
LABEL_FONT = Font(italic=True, color="595959", size=9)
KEY_FONT = Font(bold=True)


def _readme(ws, book: Workbook) -> None:
    lines = [
        (f"{book.title} — {book.filename}", Font(bold=True, size=13)),
        ("이 파일이 원본(source of truth)이다. 앱은 읽기만 하고, 카드 가져오기를 확인했을 때만 시트를 바꾼다.", None),
        ("", None),
        ("값 규칙", Font(bold=True)),
        ("빈 칸 = 미확인 · N/A = 해당 없음 · 0 = 실제 0. 셋을 섞지 않는다. 빈 칸을 0이나 추정값으로 채우지 않는다.", None),
        ("1행 = 열 키(바꾸지 않는다) · 2행 = 설명·단위 · 3행부터 값. 숫자는 숫자 칸으로 쓴다.", None),
        ("출처는 *_source 열에 Sources 시트 id + 쪽으로 적는다(예: GECK-A p.6). 문서끼리 다르면 Conflicts 시트에 적는다.", None),
        ("주문 실적에서 얻은 단서는 note에만 적는다.", None),
        ("", None),
        ("열 용도", Font(bold=True)),
        *[(f"{k}: {v}", None) for k, v in USE_LABELS.items()],
        ("", None),
        ("빈 칸을 채워 줄 곳: " + " · ".join(PROVIDERS), None),
        ("", None),
        ("시트", Font(bold=True)),
        *[(f"{s.name} — [{s.card}] {s.title} · 키: {', '.join(s.key)}", None) for s in book.sheets],
    ]
    for i, (value, font) in enumerate(lines, start=1):
        cell = ws.cell(row=i, column=1, value=value)
        if font:
            cell.font = font
    ws.column_dimensions["A"].width = 120


def _sheet(ws, sheet: Sheet) -> None:
    ws.sheet_properties.tabColor = CARD_COLORS.get(sheet.card, "808080")
    for j, col in enumerate(sheet.columns, start=1):
        head = ws.cell(row=HEADER_ROW, column=j, value=col.key)
        head.fill = HEADER_FILL
        head.font = KEY_FONT if col.key in sheet.key else Font(bold=False)
        label = ws.cell(row=LABEL_ROW, column=j, value=col.header_label)
        label.font = LABEL_FONT
        label.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[get_column_letter(j)].width = max(12, min(40, len(col.key) + 4))
    add_validations(ws, sheet)
    ws.row_dimensions[LABEL_ROW].height = 45
    ws.freeze_panes = ws.cell(row=FIRST_DATA_ROW, column=1)


def build(book: Workbook, path: Path, tables: dict[str, list[dict]] | None = None) -> None:
    """정의대로 원본 파일을 만든다. tables를 주면 3행부터 값을 채운다(원본 구조 옮기기 — tools/migrate_master.py)."""
    wb = XlWorkbook()
    readme = wb.active
    readme.title = "README"
    _readme(readme, book)
    for sheet in book.sheets:
        ws = wb.create_sheet(sheet.name)
        _sheet(ws, sheet)
        for i, row in enumerate((tables or {}).get(sheet.name, [])):
            for j, col in enumerate(sheet.columns, start=1):
                ws.cell(row=FIRST_DATA_ROW + i, column=j, value=excel_value(row.get(col.key)))
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--out", type=Path, default=ROOT / "master")
    args = parser.parse_args(argv)
    for book in WORKBOOKS:
        path = args.out / book.filename
        if path.exists():
            print(f"있음, 건너뜀: {path}")
            continue
        build(book, path)
        print(f"만듦: {path} ({len(book.sheets)}개 시트)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
