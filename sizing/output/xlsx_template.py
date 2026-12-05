"""엑셀 양식 채우기 — 사람이 엑셀로 고치는 양식 파일에 값을 넣는다. 무엇을 넣는지(견적서 …)는 모른다.

양식을 쓰는 규칙
- 값이 들어갈 칸에 `{{이름}}`을 적는다. 칸 전체가 `{{이름}}` 하나면 값을 그대로 넣는다(숫자는 숫자, 없는 값은 빈 칸).
  글 안에 섞여 있으면("Model : {{models}}") 글자로 바꿔 넣는다.
- `{{line.이름}}`은 줄 값이다. 한 시트에서 한 행(줄 틀)에만 쓴다. 그 행을 줄 수만큼 아래로 되풀이한다 —
  칸 서식 · 가로 병합 · 행 높이 · 수식을 같이 옮긴다(수식은 엑셀에서 아래로 끌어 채운 것과 같다).
- 수식은 평범한 엑셀 수식으로 적는다. 줄을 되풀이하면 다른 칸의 수식을 두 가지로 맞춘다:
  줄 틀보다 아래 행을 가리키면 늘어난 만큼 내리고, 줄 틀에서 끝나는 범위(`SUM(K5:K5)`)는 마지막 줄까지 늘린다.
- 줄 틀 아래의 병합 · 행 높이 · 인쇄 영역 · 쪽 나눔도 같이 내려간다.
  조건부 서식 · 데이터 유효성 범위와 그림 자리는 옮기지 않는다 — 줄 틀 아래에 두지 않는다.
- 모르는 이름, 두 행 이상에 적힌 `{{line.…}}`, 줄 틀에 걸친 세로 병합은 TemplateError다(칸 주소와 함께).
"""

from __future__ import annotations

import re
from collections.abc import Iterator, Mapping, Sequence
from contextlib import contextmanager
from copy import copy
from datetime import date, datetime
from difflib import get_close_matches
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.worksheet._reader import WorksheetReader
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.dimensions import RowDimension
from openpyxl.worksheet.worksheet import Worksheet

NAME = re.compile(r"\{\{\s*([\w.]+)\s*\}\}")
LINE = "line."
_REF = re.compile(r"^(?:(?P<sheet>.+)!)?(?P<c1>\$?[A-Za-z]{1,3}\$?)(?P<r1>\d+)(?::(?P<c2>\$?[A-Za-z]{1,3}\$?)(?P<r2>\d+))?$")


class TemplateError(ValueError):
    """양식을 고쳐야 한다 — 글에 칸 주소가 들어 있다."""


@contextmanager
def _merged_cells_keep_their_format() -> Iterator[None]:
    """읽는 동안만 병합 칸의 서식을 엑셀이 저장한 그대로 둔다.

    openpyxl은 병합 범위를 읽을 때 첫 칸 말고는 서식을 버리고, 첫 칸과 끝 칸의 테두리를 가장자리에 다시 그린다
    (`WorksheetReader.bind_merged_cells` → `MergedCellRange`). 엑셀은 테두리를 칸마다 저장하고 병합 안쪽 선은 그리지 않으므로,
    그대로 읽으면 양식에 없던 선이 생긴다(안쪽 선이 가장자리로 나온다). 여기서는 범위만 적고 칸 서식은 건드리지 않는다.
    openpyxl 버전은 requirements.txt에 고정돼 있다 — 올릴 때 tests/test_xlsx_template.py가 이 동작을 다시 본다.
    """
    original = WorksheetReader.bind_merged_cells

    def bind(reader: Any) -> None:
        ws, ranges = reader.ws, []
        for merged in (reader.parser.merged_cells.mergeCell if reader.parser.merged_cells else ()):
            area = CellRange(merged.ref)
            cells = area.cells
            next(cells)  # 첫 칸은 값이 있는 칸 그대로
            for row, col in cells:
                old = ws._cells.get((row, col))
                new = ws._cells[row, col] = MergedCell(ws, row, col)
                if old is not None:
                    new._style = old._style
            ranges.append(area)
        ws.merged_cells = MultiCellRange(ranges)

    WorksheetReader.bind_merged_cells = bind
    try:
        yield
    finally:
        WorksheetReader.bind_merged_cells = original


def open_form(source: bytes | Path) -> Workbook:
    """양식을 연다 — 병합 칸의 테두리 · 채움이 엑셀이 저장한 그대로다."""
    with _merged_cells_keep_their_format():
        return load_workbook(BytesIO(source) if isinstance(source, bytes) else source)


def fill(template: bytes | Path, fields: Mapping[str, Any], lines: Sequence[Mapping[str, Any]]) -> bytes:
    """양식의 `{{이름}}`에 fields를, 줄 틀의 `{{line.이름}}`에 lines를 한 줄씩 넣은 파일."""
    wb = open_form(template)
    line_rows = {ws.title: _line_row(ws) for ws in wb.worksheets}
    known = set(fields) | {LINE + key for line in lines[:1] for key in line}
    unknown = [f"{ws.title}!{cell.coordinate}: {{{{{name}}}}}{_close(name, known)}"
               for ws in wb.worksheets for cell in _named(ws) for name in NAME.findall(cell.value)
               if name not in known and (lines or not name.startswith(LINE))]
    if unknown:
        raise TemplateError("양식에 모르는 이름이 있다 — " + " · ".join(unknown))
    for ws in wb.worksheets:
        row = line_rows[ws.title]
        if row is not None and len(lines) > 1:
            _repeat(wb, ws, row, len(lines) - 1)
    for ws in wb.worksheets:
        first = line_rows[ws.title]
        for cell in _named(ws):
            values: Mapping[str, Any] = fields
            if first is not None and first <= cell.row < first + max(len(lines), 1):
                line = lines[cell.row - first] if lines else {}
                values = {**fields, **{LINE + key: value for key, value in line.items()}}
            _put(cell, values)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _named(ws: Worksheet) -> list[Any]:
    """`{{이름}}`이 든 글 칸(수식 칸은 아니다)."""
    return [c for c in list(ws._cells.values()) if isinstance(c.value, str) and c.data_type != "f" and NAME.search(c.value)]


def _close(name: str, known: set[str]) -> str:
    near = get_close_matches(name, sorted(known), n=1)
    return f" (비슷한 이름: {near[0]})" if near else ""


def _line_row(ws: Worksheet) -> int | None:
    """줄 틀 — `{{line.…}}`이 적힌 행. 없으면 None, 두 행 이상이면 오류."""
    cells = [c for c in _named(ws) if any(n.startswith(LINE) for n in NAME.findall(c.value))]
    rows = sorted({c.row for c in cells})
    if len(rows) > 1:
        where = ", ".join(sorted(c.coordinate for c in cells if c.row != rows[0]))
        raise TemplateError(f"{ws.title}: 줄 값({{{{line.…}}}})은 한 행에만 적는다 — {rows[0]}행 말고도 {where}에 있다")
    return rows[0] if rows else None


def _put(cell: Any, values: Mapping[str, Any]) -> None:
    whole = NAME.fullmatch(cell.value.strip())
    cell.value = values.get(whole[1]) if whole else NAME.sub(lambda m: _words(values.get(m[1])), cell.value)


def _words(value: Any) -> str:
    """글 안에 섞어 넣는 값 — 없는 값은 빈 글, 12.0은 12, 날짜는 2026-12-05."""
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    return str(value)


# ── 줄 틀 되풀이 ──

def _repeat(wb: Workbook, ws: Worksheet, proto: int, extra: int) -> None:
    """줄 틀(proto행) 아래에 같은 행을 extra개 더 만든다."""
    spanning = sorted(r.coord for r in ws.merged_cells.ranges if r.min_row <= proto <= r.max_row and r.min_row != r.max_row)
    if spanning:
        raise TemplateError(f"{ws.title}: 줄 틀({proto}행)에 걸친 세로 병합은 되풀이할 수 없다 — {', '.join(spanning)}")

    for sheet in wb.worksheets:  # 칸을 옮기기 전에 — 수식이 가리키는 주소가 아직 양식 그대로일 때
        for cell in list(sheet._cells.values()):
            if cell.data_type == "f" and isinstance(cell.value, str):
                cell.value = _follow(cell.value, sheet.title, ws.title, proto, extra,
                                     grow=not (sheet is ws and cell.row == proto))

    ws.insert_rows(proto + 1, extra)  # 값 · 칸 서식은 내려가고, 병합 · 행 높이 · 수식은 그대로 둔다(openpyxl)

    merges = []
    for r in ws.merged_cells.ranges:
        moved = CellRange(r.coord)
        if moved.min_row > proto:
            moved.shift(row_shift=extra)
        merges.append(moved)
    in_row = [r.coord for r in merges if r.min_row == proto]

    dims = ws.row_dimensions
    for row in sorted((r for r in dims if r > proto), reverse=True):
        dim = dims.pop(row)
        dim.index = row + extra
        dims[row + extra] = dim
    height = dims.get(proto)

    cells = [(col, cell) for (row, col), cell in sorted(ws._cells.items()) if row == proto]
    for i in range(1, extra + 1):
        row = proto + i
        for col, src in cells:
            if isinstance(src, MergedCell):
                dst = ws._cells[(row, col)] = MergedCell(ws, row, col)
            else:
                dst = ws.cell(row=row, column=col)
                formula = src.data_type == "f" and isinstance(src.value, str)
                dst.value = Translator(src.value, origin=src.coordinate).translate_formula(dst.coordinate) if formula else src.value
            dst._style = copy(src._style)
        for coord in in_row:
            again = CellRange(coord)
            again.shift(row_shift=i)
            merges.append(again)
        if height is not None:
            dims[row] = RowDimension(ws, index=row, ht=height.ht, hidden=height.hidden, outlineLevel=height.outlineLevel,
                                     collapsed=height.collapsed, s=copy(height._style))
    ws.merged_cells = MultiCellRange(merges)

    if ws.print_area:
        areas = []
        for part in str(ws.print_area).split(","):
            area = CellRange(part.rsplit("!", 1)[-1].replace("$", ""))
            if area.min_row > proto:
                area.shift(row_shift=extra)
            elif area.max_row >= proto:
                area.expand(down=extra)
            areas.append(area.coord)
        ws.print_area = areas
    for brk in ws.row_breaks.brk:
        if brk.id >= proto:
            brk.id += extra


def _follow(formula: str, own: str, target: str, proto: int, extra: int, grow: bool) -> str:
    """수식 속 target 시트의 참조를 줄 되풀이에 맞춘다 — 아래 행은 extra만큼 내리고, grow면 줄 틀에서 끝나는 범위를 늘린다.

    own = 수식이 있는 시트(시트 이름이 없는 참조가 가리키는 곳). 이름 · 열 전체(A:A) · 다른 파일 참조는 건드리지 않는다.
    """
    tokens = Tokenizer(formula)
    changed = False
    for token in tokens.items:
        ref = _REF.match(token.value) if token.type == Token.OPERAND and token.subtype == Token.RANGE else None
        if not ref:
            continue
        sheet = ref["sheet"]
        if (own if sheet is None else sheet.strip("'").replace("''", "'")) != target:
            continue
        first, last = int(ref["r1"]), int(ref["r2"]) if ref["r2"] else None
        if first > proto:
            first, last = first + extra, last + extra if last is not None else None
        elif last is not None and (last > proto or (last == proto and grow)):
            last += extra
        else:
            continue
        token.value = ((sheet + "!") if sheet else "") + f"{ref['c1']}{first}" + (f":{ref['c2']}{last}" if last is not None else "")
        changed = True
    return tokens.render() if changed else formula
