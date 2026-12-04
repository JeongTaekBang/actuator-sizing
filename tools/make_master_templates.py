"""빈 원본 엑셀(master/sizing.xlsx · prices.xlsx)을 schema.py 정의대로 만든다.

이미 있는 파일은 덮어쓰지 않는다(값이 든 원본을 지우지 않기 위해서다). 시트를 고치려면 schema.py를 고치고
새 폴더에 만들어 비교한다.

    python -X utf8 tools/make_master_templates.py            # master/ 에 없는 파일만 만든다
    python -X utf8 tools/make_master_templates.py --out DIR  # 다른 폴더에 만든다
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Any

from openpyxl import Workbook as XlWorkbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.domain.values import NA  # noqa: E402
from sizing.master.schema import (  # noqa: E402
    FIRST_DATA_ROW, HEADER_ROW, LABEL_ROW, LIST_SEP, NOT_APPLICABLE, WORKBOOKS, Sheet, Workbook,
)

MAX_ROWS = 2000  # 허용값 드롭다운을 거는 마지막 행
HEADER_FILL = PatternFill("solid", fgColor="DDEBF7")
LABEL_FONT = Font(italic=True, color="595959", size=9)
KEY_FONT = Font(bold=True)
RULES = (
    "1. 빈 칸 = 미확인 · N/A = 해당 없음 · 0 = 실제 0. 빈 칸을 0이나 추정값으로 채우지 않는다.",
    "2. 값은 그 값이 달린 대상의 시트에 한 번 둔다 — 계열 값은 계열 행에, 크기 값은 크기 행에, 모델 값은 모델 행에.",
    "3. 한 시트의 행은 굵은 열(키)로 가린다. 다른 시트를 가리키는 열(크기 · 계열 · 플랜지 …)의 값은 그 시트에 있어야 한다.",
    "4. 1행 = 열 키(바꾸지 않는다) · 2행 = 설명 · 단위 · 3행부터 값. 숫자는 숫자 칸에 쓴다.",
    "5. 고친 뒤 `python -m sizing check`(또는 앱의 Data Admin → Reload)로 오류 · 경고 · 빈 칸을 본다.",
)


def excel_value(value: Any) -> Any:
    """원본 값 → 엑셀 칸: N/A는 글자 'N/A', 목록은 '|'로 이은 글자, 정수인 수는 정수."""
    if value is NA:
        return NOT_APPLICABLE
    if isinstance(value, (tuple, list)):
        return LIST_SEP.join(str(v) for v in value)
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def add_validations(ws, sheet: Sheet) -> None:
    """허용값(enum) 열에 드롭다운을 건다."""
    for j, col in enumerate(sheet.columns, start=1):
        if col.dtype == "enum":
            letter = get_column_letter(j)
            dv = DataValidation(type="list", formula1='"' + ",".join((*col.allowed, NOT_APPLICABLE)) + '"', allow_blank=True)
            dv.error = f"{col.key}: " + " · ".join(col.allowed) + f" · {NOT_APPLICABLE} 또는 빈 칸"
            ws.add_data_validation(dv)
            dv.add(f"{letter}{FIRST_DATA_ROW}:{letter}{MAX_ROWS}")


def _readme(ws, book: Workbook) -> None:
    lines = [
        (f"{book.title} — {book.filename}", Font(bold=True, size=13)),
        ("", None),
        *[(rule, None) for rule in RULES],
        ("", None),
        *[(f"{s.name} — {s.title} · 키: {', '.join(s.key)}", None) for s in book.sheets],
    ]
    for i, (value, font) in enumerate(lines, start=1):
        cell = ws.cell(row=i, column=1, value=value)
        if font:
            cell.font = font
    ws.column_dimensions["A"].width = 120


def _sheet(ws, sheet: Sheet) -> None:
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
    """정의대로 원본 파일을 만든다. tables를 주면 3행부터 값을 채운다(시험 원본 · 일반성 시험이 쓴다)."""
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
