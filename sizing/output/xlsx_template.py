"""엑셀 양식 채우기 — 사람이 엑셀로 고치는 양식 파일에 값을 넣는다. 무엇을 넣는지(견적서 …)는 모른다.

양식을 쓰는 규칙
- 값이 들어갈 칸에 `{{이름}}`을 적는다. 칸 전체가 `{{이름}}` 하나면 값을 그대로 넣는다(숫자는 숫자, 없는 값은 빈 칸).
  글 안에 섞여 있으면("Model : {{models}}") 글자로 바꿔 넣는다.
- `{{목록.이름}}`은 목록의 항목 값이다(견적서: `{{line.…}}` 밸브 줄 · `{{option.…}}` 옵션 줄). 한 시트에서 적는 법은 둘이다.
  - 한 행(줄 틀)에만 적으면 그 행을 항목 수만큼 아래로 되풀이한다 — 칸 서식 · 가로 병합 · 행 높이 · 수식을 같이 옮긴다
    (수식은 엑셀에서 아래로 끌어 채운 것과 같다).
  - 여러 행에 똑같이 적으면(행을 복사한 것) 그 행들이 자리다 — 위에서부터 항목을 하나씩 넣고 남는 행은 비운다.
    행을 끼워 넣지 않으므로 쪽 모양이 그대로다. 항목이 자리보다 많으면 TemplateError다(조용히 빼지 않는다).
- 수식은 평범한 엑셀 수식으로 적는다. 줄을 되풀이하면 다른 칸의 수식을 두 가지로 맞춘다:
  줄 틀보다 아래 행을 가리키면 늘어난 만큼 내리고, 줄 틀에서 끝나는 범위(`SUM(K5:K5)`)는 마지막 줄까지 늘린다.
- 줄 틀 아래의 병합 · 행 높이 · 인쇄 영역 · 쪽 나눔도 같이 내려간다.
  조건부 서식 · 데이터 유효성 범위와 그림 자리는 옮기지 않는다 — 줄 틀 아래에 두지 않는다.
- 모르는 이름, 칸이 서로 다른 자리 행, 줄 틀에 걸친 세로 병합은 TemplateError다(칸 주소와 함께).
- 양식의 문서 속성(작성자 · 마지막 수정자 …)은 결과 파일에 싣지 않는다 — 양식을 엑셀에서 저장한 사람의 이름이 따라가지 않게.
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
from openpyxl.packaging.core import DocumentProperties
from openpyxl.worksheet._reader import WorksheetReader
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.dimensions import RowDimension
from openpyxl.worksheet.worksheet import Worksheet

NAME = re.compile(r"\{\{\s*([\w.]+)\s*\}\}")
Lists = Mapping[str, Sequence[Mapping[str, Any]]]  # 목록 이름(line · option …) → 항목들. 항목마다 같은 이름을 갖는다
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


def fill(template: bytes | Path, fields: Mapping[str, Any], lists: Lists) -> bytes:
    """양식의 `{{이름}}`에 fields를, `{{목록.이름}}`이 적힌 행에 lists의 항목을 하나씩 넣은 파일."""
    wb = open_form(template)
    known = set(fields) | {f"{name}.{key}" for name, items in lists.items() for key in (items[0] if items else ())}
    unknown = [f"{ws.title}!{cell.coordinate}: {{{{{name}}}}}{_close(name, known)}"
               for ws in wb.worksheets for cell in _named(ws) for name in NAME.findall(cell.value)
               if name not in known and (_list_of(name, lists) is None or lists[_list_of(name, lists)])]  # 빈 목록의 이름은 볼 수 없다
    if unknown:
        raise TemplateError("양식에 모르는 이름이 있다 — " + " · ".join(unknown))
    for ws in wb.worksheets:
        rows = _list_rows(ws, lists)
        for name in sorted(rows, key=lambda n: -rows[n][0]):  # 아래 목록부터 — 위쪽 행 번호가 그대로 남는다
            if len(rows[name]) == 1 and len(lists[name]) > 1:
                _repeat(wb, ws, rows[name][0], len(lists[name]) - 1)
    for ws in wb.worksheets:
        slots = _slots(ws, lists)
        values = {row: {**fields, **{f"{name}.{key}": value for key, value in item.items()}}
                  for row, (name, item) in slots.items() if item is not None}
        for cell in _named(ws):
            name, item = slots.get(cell.row, (None, None))
            if name and item is None and name in {_list_of(n, lists) for n in NAME.findall(cell.value)}:
                cell.value = None  # 남는 자리
            else:
                _put(cell, values.get(cell.row, fields))
    wb.properties = DocumentProperties()
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _named(ws: Worksheet) -> list[Any]:
    """`{{이름}}`이 든 글 칸(수식 칸은 아니다)."""
    return [c for c in list(ws._cells.values()) if isinstance(c.value, str) and c.data_type != "f" and NAME.search(c.value)]


def _close(name: str, known: set[str]) -> str:
    near = get_close_matches(name, sorted(known), n=1)
    return f" (비슷한 이름: {near[0]})" if near else ""


def _list_of(name: str, lists: Lists) -> str | None:
    """이름이 속한 목록 (`line.valve_tag` → line). 목록의 이름이 아니면 None."""
    head, dot, _ = name.partition(".")
    return head if dot and head in lists else None


def _list_rows(ws: Worksheet, lists: Lists) -> dict[str, list[int]]:
    """목록 → 그 이름이 적힌 행들. 한 행이면 줄 틀(되풀이한다), 여러 행이면 자리 — 자리 행은 같은 칸에 같은 글이어야 한다.
    한 행은 한 목록의 것이다."""
    found: dict[str, dict[int, dict[str, str]]] = {}
    for cell in _named(ws):
        for name in {_list_of(n, lists) for n in NAME.findall(cell.value)} - {None}:
            found.setdefault(name, {}).setdefault(cell.row, {})[cell.column_letter] = cell.value
    taken: dict[int, str] = {}
    for name, rows in found.items():
        shared = sorted(row for row in rows if row in taken)
        if shared:
            raise TemplateError(f"{ws.title}: {shared[0]}행에 두 목록({taken[shared[0]]} · {name})의 이름이 있다 — 목록마다 다른 행에 적는다")
        taken.update(dict.fromkeys(rows, name))
        first = min(rows)
        odd = [f"{col}{row}" for row in sorted(rows) if rows[row] != rows[first] for col in rows[row]]
        if odd:
            raise TemplateError(f"{ws.title}: {{{{{name}.…}}}}은 한 행에만 적거나(그 행이 되풀이된다) 여러 행에 똑같이 적는다"
                                f"(그 행들이 자리다) — {first}행과 다른 행: {', '.join(odd)}")
    return {name: sorted(rows) for name, rows in found.items()}


def _slots(ws: Worksheet, lists: Lists) -> dict[int, tuple[str, Mapping[str, Any] | None]]:
    """행 → (목록, 그 행에 들어갈 항목). 항목이 모자라 남는 자리는 None이다."""
    slots: dict[int, tuple[str, Mapping[str, Any] | None]] = {}
    for name, rows in _list_rows(ws, lists).items():
        items = lists[name]
        if len(items) > len(rows):
            raise TemplateError(f"{ws.title}: {{{{{name}.…}}}} 항목이 {len(items)}개인데 자리는 {len(rows)}행이다"
                                f"({rows[0]}–{rows[-1]}행) — 양식에 행을 더한다")
        for i, row in enumerate(rows):
            slots[row] = (name, items[i] if i < len(items) else None)
    return slots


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
