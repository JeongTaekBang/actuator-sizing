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
  행 전체로 적은 범위(`SUM(6:6)` · `SUM($5:$5)`)도 같다.
- 줄 틀 아래의 병합 · 행 높이 · 인쇄 영역 · 인쇄 제목 · 쪽 나눔 · 자동 필터 · 틀 고정 · 조건부 서식 · 데이터 유효성 · 이름 정의 ·
  하이퍼링크도 같이 내려간다. 줄 틀을 품은 범위(자동 필터 · 인쇄 영역 · 조건부 서식 …)는 늘어난 줄까지 아래로 늘린다.
  줄 틀에만 건 조건부 서식 · 데이터 유효성의 식은 줄 틀의 수식과 같다 — 줄마다 제 행을 가리킨다(제 행의 범위를 아래로 늘리지 않는다).
- 옮기지 못하는 것은 조용히 틀린 파일을 내지 않고 TemplateError로 멈춘다(칸 주소와 함께): 줄 틀 아래의 그림(그림 자리는 그대로다),
  줄 되풀이에 걸리는 배열 수식, 줄 틀에 닿거나 그 아래에 있는 엑셀 표(표 개체), 열 전체로 잡은 인쇄 영역(`$A:$F` — 행까지 적는다),
  줄 틀이나 그 아래 칸을 가리키는 차트 · 칸에 연결한 글 상자 · 그림에 건 링크(그림 부분과 차트는 파일째 옮기므로 그 안의 칸 참조가 줄을
  따라가지 않는다 — 줄 틀 위의 칸, 열 전체 `$B:$B`, 이름 정의를 가리키는 것은 된다).
- `{{이름}}`은 값 칸에만 적는다. 값 칸이 아닌 자리의 이름은 바꾸지 않으므로 TemplateError다(그 자리를 알린다): 시트 이름 · 이름 정의 ·
  수식 · 메모 · 하이퍼링크(주소 · 설명) · 표시 형식 · 머리글/바닥글 · 데이터 유효성(설명 메시지 · 오류 메시지 · 목록에 직접 적은 항목) ·
  조건부 서식 · 엑셀 표의 머리글과 요약 행(칸은 채워도 표에 같은 글이 따로 남는다), 그림 쪽은 도형(글 상자) · 대체 텍스트 · 개체 이름 ·
  그림의 하이퍼링크 · 차트(직접 적은 제목 · 축 제목 · 계열 이름 · 항목 이름, 차트 안의 글 상자) · SmartArt.
  그 자리에서는 잘못 적은 이름도 같다 — 중괄호 두 개 `{{` · `}}`가 있으면 멈춘다. 칸의 글을 함께 저장해 둔 것(칸을 가리키는 차트 글 ·
  링크의 표시 글)은 그 칸의 것이라 보지 않는다 — 칸은 채운다.
- 이름은 글자 · 숫자 · 밑줄 · 점으로 적고 중괄호는 앞뒤 두 개씩이다. 그 꼴이 아닌 채 글 칸에 남은 중괄호
  (`{{quote-number}}` · `{{ line tag }}` · `{{customer}`)는 채우지 못하므로 TemplateError다 — 양식의 글만 본다(채운 값의 중괄호는 그 값이다).
- 모르는 이름, 칸이 서로 다른 자리 행, 줄 틀에 걸친 세로 병합도 TemplateError다.
- 양식의 문서 속성(작성자 · 마지막 수정자 · 사용자 정의 속성)은 결과 파일에 싣지 않는다 — 양식을 엑셀에서 저장한 사람의 이름이
  따라가지 않게. 결과 파일은 엑셀이 열 때 수식을 다시 계산한다(양식에 저장된 옛 계산값이 보이지 않게).
- 그림(로고 · 묶은 그림 · 도형 …)은 양식의 그림 부분을 파일째 그대로 옮긴다. openpyxl은 그림을 다시 써서 묶음 · 자르기 · 도형을 잃으므로
  거치지 않는다 — 엑셀에서 넣고 묶은 그대로 나온다. 같은 까닭으로 양식 파일을 openpyxl로 다시 저장하지 않는다.
"""

from __future__ import annotations

import posixpath
import re
import warnings
from collections.abc import Iterable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from copy import copy
from datetime import date, datetime
from difflib import get_close_matches
from io import BytesIO
from itertools import chain
from pathlib import Path
from typing import Any
from urllib.parse import unquote
from xml.sax.saxutils import quoteattr
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.drawing.image import Image
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.packaging.core import DocumentProperties
from openpyxl.packaging.custom import CustomPropertyList
from openpyxl.utils import get_column_letter
from openpyxl.worksheet._reader import WorksheetReader
from openpyxl.worksheet.cell_range import CellRange, MultiCellRange
from openpyxl.worksheet.dimensions import RowDimension
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.xml.functions import fromstring

from sizing.batch import write_cell
from PIL import Image as PILImage

NAME = re.compile(r"\{\{\s*([\w.]+)\s*\}\}")
_BRACES = re.compile(r"\{\{|\}\}")  # 이름(NAME)을 뺀 글에 이것이 남으면 잘못 적은 이름이다
Lists = Mapping[str, Sequence[Mapping[str, Any]]]  # 목록 이름(line · option …) → 항목들. 항목마다 같은 이름을 갖는다
LAST_ROW = 1048576  # 엑셀 시트의 마지막 행
_REF = re.compile(r"^(?:(?P<sheet>.+)!)?(?P<c1>\$?[A-Za-z]{1,3}\$?)(?P<r1>\d+)(?::(?P<c2>\$?[A-Za-z]{1,3}\$?)(?P<r2>\d+))?$")
_ROWS = re.compile(r"^(?:(?P<sheet>.+)!)?(?P<c1>\$?)(?P<r1>\d+):(?P<c2>\$?)(?P<r2>\d+)$")  # 행 전체 (4:4 · $4:$6) — 열 자리가 빈 _REF
_AREAS = re.compile(r",(?=(?:[^']*'[^']*')*[^']*$)")  # 작은따옴표 밖의 쉼표 — 시트 이름('A,B'!$A$1:$F$6) 안의 쉼표에서는 나누지 않는다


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
    """양식을 연다 — 병합 칸의 테두리 · 채움이 엑셀이 저장한 그대로다. 열 전체로 잡은 인쇄 영역은 읽을 때 버려지므로
    (결과 파일에 인쇄 영역이 없어진다) TemplateError로 알린다."""
    with _merged_cells_keep_their_format(), warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        wb = load_workbook(BytesIO(source) if isinstance(source, bytes) else source)
    for w in caught:
        text = str(w.message)
        if text.startswith("Print area cannot be set"):
            raise TemplateError("인쇄 영역을 읽을 수 없음 — 열 전체로 지정한 인쇄 영역은 행까지 지정 필요(예: $A$1:$F$40): "
                                + text.rpartition(": ")[2].rstrip("."))
        warnings.warn_explicit(w.message, w.category, w.filename, w.lineno)
    return wb


def fill(template: bytes | Path, fields: Mapping[str, Any], lists: Lists) -> bytes:
    """양식의 `{{이름}}`에 fields를, `{{목록.이름}}`이 적힌 행에 lists의 항목을 하나씩 넣은 파일."""
    form = template if isinstance(template, bytes) else Path(template).read_bytes()
    wb = open_form(form)
    malformed = _malformed_names(wb)
    if malformed:
        raise TemplateError("{{이름}} 형식 오류 — 이름은 글자 · 숫자 · 밑줄 · 점만 사용, 중괄호는 앞뒤 두 개씩 필요: " + " · ".join(malformed))
    known = set(fields) | {f"{name}.{key}" for name, items in lists.items() for key in (items[0] if items else ())}
    unknown = [f"{ws.title}!{cell.coordinate}: {{{{{name}}}}}{_close(name, known)}"
               for ws in wb.worksheets for cell in _named(ws) for name in NAME.findall(cell.value)
               if name not in known and (_list_of(name, lists) is None or lists[_list_of(name, lists)])]  # 빈 목록의 이름은 볼 수 없다
    if unknown:
        raise TemplateError("양식에 알 수 없는 이름 있음 — " + " · ".join(unknown))
    misplaced = _misplaced_names(wb, form)
    if misplaced:
        raise TemplateError("{{이름}}은 값 칸에만 입력 — 다음 자리의 이름은 값으로 바뀌지 않음: " + " · ".join(misplaced))
    pictures, pointed = _picture_rows(form), _drawn_references(form)
    for ws in wb.worksheets:
        rows = _list_rows(ws, lists)
        for name in sorted(rows, key=lambda n: -rows[n][0]):  # 아래 목록부터 — 위쪽 행 번호가 그대로 남는다
            if len(rows[name]) == 1 and len(lists[name]) > 1:
                below = sorted(r for r in pictures.get(ws.title, ()) if r > rows[name][0])
                if below:
                    raise TemplateError(f"{ws.title}: 줄 틀({rows[name][0]}행) 아래에 그림 있음({below[0]}행) — 줄이 늘어도 "
                                        "그림 위치는 옮겨지지 않음. 그림을 줄 틀 위로 이동 필요")
                stale = [where for last, where in pointed.get(ws.title.casefold(), ()) if last >= rows[name][0]]
                if stale:
                    raise TemplateError(f"{ws.title}: 줄 틀({rows[name][0]}행)이나 그 아래 칸을 가리키는 참조 있음 — 그림 · 차트 안의 참조는 "
                                        "줄이 늘어도 옮겨지지 않음. 줄 틀 위의 칸이나 열 전체($B:$B) 참조로 변경 필요: " + " · ".join(stale))
                _repeat(wb, ws, rows[name][0], len(lists[name]) - 1)
    for ws in wb.worksheets:
        slots = _slots(ws, lists)
        values = {row: {**fields, **{f"{name}.{key}": value for key, value in item.items()}}
                  for row, (name, item) in slots.items() if item is not None}
        for cell in _named(ws):
            name, item = slots.get(cell.row, (None, None))
            if cell.hyperlink is not None:
                cell.hyperlink.display = None  # 엑셀이 링크에 함께 적어 둔 칸의 글 — 칸을 채우면 옛 글이다(화면에는 칸의 글이 보인다)
            if name and item is None and name in {_list_of(n, lists) for n in NAME.findall(cell.value)}:
                cell.value = None  # 남는 자리
            else:
                _put(cell, values.get(cell.row, fields))
    wb.properties = DocumentProperties()
    wb.custom_doc_props = CustomPropertyList()
    wb.calculation.fullCalcOnLoad = True  # 양식에 저장된 옛 계산값을 엑셀이 열 때 다시 계산한다
    return _saved_with_form_drawings(wb, form)


HEADER_FOOTERS = ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")


def _malformed_names(wb: Workbook) -> list[str]:
    """`{{이름}}` 꼴이 아닌 채 중괄호가 남은 글 칸(`{{quote-number}}` · `{{ line tag }}` · `{{customer}`) — 이름으로 읽히지 않아
    채우지도 모르는 이름으로 알리지도 못하고 결과에 그대로 남는다. 채우기 전에 양식의 글을 본다(채운 값의 중괄호는 그 값이다)."""
    return [f"{ws.title}!{cell.coordinate}" for ws in wb.worksheets for cell in ws._cells.values()
            if isinstance(cell.value, str) and cell.data_type != "f" and _BRACES.search(NAME.sub(" ", cell.value))]


Places = Iterator[tuple[str, Iterable[str | None]]]  # (자리 — `Detail!A1 메모`, 거기에 사람이 적은 글들)


def _misplaced_names(wb: Workbook, form: bytes) -> list[str]:
    """값 칸이 아닌 자리에 적힌 `{{이름}}` — 그 자리들. 채우지 않는 자리라 결과에 중괄호째 남는다.
    바르게 적었든 잘못 적었든(`{{quote-number}}` · `{{customer}`) 남는 것은 같으므로 중괄호 두 개(_BRACES)를 본다. 같은 자리는 한 번만 알린다."""
    places = chain(_book_places(wb), _drawn_places(form))
    return list(dict.fromkeys(place for place, texts in places if any(_BRACES.search(text or "") for text in texts)))


def _book_places(wb: Workbook) -> Places:
    """openpyxl이 읽어 그대로 다시 쓰는 자리와 거기에 사람이 적은 글 — 값 칸의 글은 아니다(그것은 채운다).
    - 엑셀은 링크 주소의 중괄호를 `%7b` · `%7d`로 저장하므로 주소는 풀어서 본다. 링크의 표시 글(display)은 엑셀이 함께 적어 둔 칸의 글이라 보지 않는다.
    - 엑셀 표의 머리글 · 요약 행은 칸은 채워도 표 부분에 같은 글이 따로 있다(채우면 둘이 달라진다) — 그 글을 본다.
    - 데이터 유효성의 식에는 목록에 직접 적은 항목이 있다(`"{{a}},{{b}}"`)."""
    for title in wb.sheetnames:
        yield f"{title} 시트 이름", [title]
    for name, defined in wb.defined_names.items():
        yield f"{name} 이름 정의", [defined.attr_text, defined.comment]
    for ws in wb.worksheets:
        for name, defined in ws.defined_names.items():
            yield f"{ws.title}!{name} 이름 정의", [defined.attr_text, defined.comment]
        for cell in ws._cells.values():
            at = f"{ws.title}!{cell.coordinate}"
            if cell.data_type == "f":
                yield at + " 수식", [str(getattr(cell.value, "text", cell.value) or "")]
            if cell.comment is not None:
                yield at + " 메모", [cell.comment.text]
            if cell.hyperlink is not None:
                yield at + " 하이퍼링크", [unquote(cell.hyperlink.target or ""), cell.hyperlink.location, cell.hyperlink.tooltip]
            yield at + " 표시 형식", [cell.number_format]
        yield f"{ws.title} 머리글/바닥글", [getattr(getattr(ws, part), side).text for part in HEADER_FOOTERS for side in ("left", "center", "right")]
        for dv in ws.data_validations.dataValidation:
            yield f"{ws.title}!{dv.sqref} 데이터 유효성", [dv.promptTitle, dv.prompt, dv.errorTitle, dv.error, dv.formula1, dv.formula2]
        for cf in ws.conditional_formatting:
            yield f"{ws.title}!{cf.sqref} 조건부 서식", [text for rule in cf.rules for text in (*rule.formula, rule.text)]
        for table in ws.tables.values():
            area = CellRange(table.ref)
            for col, column in enumerate(table.tableColumns, area.min_col):
                yield f"{ws.title}!{get_column_letter(col)}{area.min_row} 표 머리글", [column.name]
                yield f"{ws.title}!{get_column_letter(col)}{area.max_row} 표 요약 행", [column.totalsRowLabel]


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
            raise TemplateError(f"{ws.title}: {shared[0]}행에 두 목록({taken[shared[0]]} · {name})의 이름이 함께 있음 — 목록마다 다른 행에 입력")
        taken.update(dict.fromkeys(rows, name))
        first = min(rows)
        odd = [f"{col}{row}" for row in sorted(rows) if rows[row] != rows[first] for col in rows[row]]
        if odd:
            raise TemplateError(f"{ws.title}: {{{{{name}.…}}}}은 한 행에만 입력하거나(그 행이 반복됨) 여러 행에 똑같이 입력"
                                f"(그 행들이 자리가 됨) — {first}행과 다른 행: {', '.join(odd)}")
    return {name: sorted(rows) for name, rows in found.items()}


def _slots(ws: Worksheet, lists: Lists) -> dict[int, tuple[str, Mapping[str, Any] | None]]:
    """행 → (목록, 그 행에 들어갈 항목). 항목이 모자라 남는 자리는 None이다."""
    slots: dict[int, tuple[str, Mapping[str, Any] | None]] = {}
    for name, rows in _list_rows(ws, lists).items():
        items = lists[name]
        if len(items) > len(rows):
            raise TemplateError(f"{ws.title}: {{{{{name}.…}}}} 항목은 {len(items)}개, 자리는 {len(rows)}행"
                                f"({rows[0]}–{rows[-1]}행) — 양식에 행 추가 필요")
        for i, row in enumerate(rows):
            slots[row] = (name, items[i] if i < len(items) else None)
    return slots


def _put(cell: Any, values: Mapping[str, Any]) -> None:
    """칸의 `{{이름}}`을 값으로 바꾼다. 글 값은 글로 쓴다 — "="로 시작해도 수식이 되지 않는다(batch.write_cell)."""
    whole = NAME.fullmatch(cell.value.strip())
    write_cell(cell, values.get(whole[1]) if whole else NAME.sub(lambda m: _words(values.get(m[1])), cell.value))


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
        raise TemplateError(f"{ws.title}: 줄 틀({proto}행)에 걸친 세로 병합은 반복 불가 — {', '.join(spanning)}")

    tables = sorted(f"{t.displayName}({t.ref})" for t in ws.tables.values() if CellRange(t.ref).max_row >= proto)
    if tables:
        raise TemplateError(f"{ws.title}: 엑셀 표는 줄을 반복할 때 옮길 수 없음 — 범위로 변환 필요: {', '.join(tables)}")

    def follow(expr: Any, own: str, grow: bool = True) -> Any:
        return _follow_expr(expr, own, ws.title, proto, extra, grow)

    def grows(sheet: Worksheet, sqref: MultiCellRange) -> bool:
        """규칙(조건부 서식 · 데이터 유효성)의 식에서 줄 틀에서 끝나는 범위를 늘리는가 — 줄 틀에만 건 규칙은 줄 틀의 수식처럼
        줄마다 제 행을 가리키므로 늘리지 않는다(`COUNTA($A3:$D3)`이 `$A3:$D5`가 되면 줄마다 세 줄을 센다)."""
        return not (sheet is ws and sqref.ranges and all(r.min_row == r.max_row == proto for r in sqref.ranges))

    for sheet in wb.worksheets:  # 칸을 옮기기 전에 — 수식이 가리키는 주소가 아직 양식 그대로일 때
        for cell in list(sheet._cells.values()):
            if cell.data_type == "f" and isinstance(cell.value, str):
                cell.value = _follow(cell.value, sheet.title, ws.title, proto, extra,
                                     grow=not (sheet is ws and cell.row == proto))
            elif cell.data_type == "f":  # 배열 수식 · 데이터 표 — 범위(ref)까지 맞춰 옮기지 못한다
                text = getattr(cell.value, "text", None)
                if (sheet is ws and cell.row >= proto) or text is None or follow(text, sheet.title) != text:
                    raise TemplateError(f"{sheet.title}!{cell.coordinate}: 배열 수식은 줄을 반복할 때 맞춰 옮길 수 없음 — "
                                        "일반 수식으로 변경 필요")
            if cell.hyperlink is not None and cell.hyperlink.location:
                cell.hyperlink.location = follow(cell.hyperlink.location, sheet.title)
        for cf in sheet.conditional_formatting:
            grow = grows(sheet, cf.sqref)
            for rule in cf.rules:
                rule.formula = [follow(f, sheet.title, grow) for f in rule.formula]
        for dv in sheet.data_validations.dataValidation:
            grow = grows(sheet, dv.sqref)
            dv.formula1, dv.formula2 = follow(dv.formula1, sheet.title, grow), follow(dv.formula2, sheet.title, grow)
        for defined in sheet.defined_names.values():
            defined.attr_text = follow(defined.attr_text, sheet.title)
    for defined in wb.defined_names.values():
        defined.attr_text = follow(defined.attr_text, "")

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
                dst.data_type = src.data_type  # 칸의 형 그대로 — "="로 시작하는 글 칸이 수식이 되지 않는다(값만 넣으면 openpyxl이 수식으로 본다)
                if src.hyperlink is not None:
                    dst.hyperlink = copy(src.hyperlink)
            dst._style = copy(src._style)
        for coord in in_row:
            again = CellRange(coord)
            again.shift(row_shift=i)
            merges.append(again)
        if height is not None:
            dims[row] = RowDimension(ws, index=row, ht=height.ht, hidden=height.hidden, outlineLevel=height.outlineLevel,
                                     collapsed=height.collapsed, s=copy(height._style))
    ws.merged_cells = MultiCellRange(merges)

    def moved(coord: str) -> str:
        return _moved(coord, proto, extra)

    if ws.print_area:
        ws.print_area = [moved(part.rsplit("!", 1)[-1]) for part in _AREAS.split(str(ws.print_area))]
    if ws.print_title_rows:
        first, last = (int(n) for n in ws.print_title_rows.replace("$", "").split(":"))
        titles = CellRange(moved(f"A{first}:A{last}"))  # 한 행짜리 범위의 글은 "A1"이다 — 글이 아니라 행 번호로 다시 적는다
        ws.print_title_rows = f"{titles.min_row}:{titles.max_row}"
    for brk in ws.row_breaks.brk:
        if brk.id >= proto:
            brk.id += extra
    if ws.auto_filter.ref:
        ws.auto_filter.ref = moved(ws.auto_filter.ref)
        sort = ws.auto_filter.sortState
        if sort is not None and sort.ref:
            sort.ref = moved(sort.ref)
            for condition in sort.sortCondition:
                condition.ref = moved(condition.ref)
    if ws.freeze_panes:
        pane = CellRange(ws.freeze_panes)
        if pane.min_row > proto + 1:  # 틀 고정 칸 = 고정한 행의 바로 아래 칸
            ws.freeze_panes = moved(ws.freeze_panes)
    formats, ws.conditional_formatting = ws.conditional_formatting, ConditionalFormattingList()
    for cf in formats:
        area = " ".join(moved(r.coord) for r in sorted(cf.sqref.ranges, key=lambda r: r.bounds))
        for rule in cf.rules:
            ws.conditional_formatting.add(area, rule)
    for dv in ws.data_validations.dataValidation:
        dv.sqref = " ".join(moved(r.coord) for r in sorted(dv.sqref.ranges, key=lambda r: r.bounds))
    for cell in ws._cells.values():  # openpyxl은 링크의 자리(ref)를 붙일 때 한 번 적는다 — 옮긴 칸을 따라가게 한다
        if cell.hyperlink is not None:
            cell.hyperlink.ref = cell.coordinate


def _moved(coord: str, proto: int, extra: int) -> str:
    """줄 되풀이 뒤의 범위 — 줄 틀보다 아래면 extra만큼 내리고, 줄 틀을 품으면 아래로 늘린다. 시트 끝까지 잡은 범위는 그대로다."""
    area = CellRange(coord.replace("$", ""))
    if area.max_row + extra > LAST_ROW:
        return area.coord
    if area.min_row > proto:
        area.shift(row_shift=extra)
    elif area.max_row >= proto:
        area.expand(down=extra)
    return area.coord


def _follow_expr(expr: Any, own: str, target: str, proto: int, extra: int, grow: bool) -> Any:
    """수식 칸이 아닌 자리의 식(이름 정의 · 조건부 서식 · 데이터 유효성 · 링크 자리) — "="가 없어도 수식과 같은 규칙으로 맞춘다."""
    if not isinstance(expr, str) or not expr:
        return expr
    if expr.startswith("="):
        return _follow(expr, own, target, proto, extra, grow)
    return _follow("=" + expr, own, target, proto, extra, grow)[1:]


def _follow(formula: str, own: str, target: str, proto: int, extra: int, grow: bool) -> str:
    """수식 속 target 시트의 참조를 줄 되풀이에 맞춘다 — 아래 행은 extra만큼 내리고, grow면 줄 틀에서 끝나는 범위를 늘린다.
    행 전체(4:4 · $4:$6)도 범위와 같다.

    own = 수식이 있는 시트(시트 이름이 없는 참조가 가리키는 곳). 이름 · 열 전체(A:A) · 다른 파일 참조는 건드리지 않는다.
    """
    tokens = Tokenizer(formula)
    changed = False
    for token in tokens.items:
        ref = _reference(token)
        if not ref or _sheet_of(ref, own) != target.casefold():
            continue
        sheet, first, last = ref["sheet"], int(ref["r1"]), int(ref["r2"]) if ref["r2"] else None
        if first > proto:
            first, last = first + extra, last + extra if last is not None else None
        elif last is not None and (last > proto or (last == proto and grow)):
            last += extra
        else:
            continue
        token.value = ((sheet + "!") if sheet else "") + f"{ref['c1']}{first}" + (f":{ref['c2']}{last}" if last is not None else "")
        changed = True
    return tokens.render() if changed else formula


def _reference(token: Token) -> re.Match[str] | None:
    """수식 조각이 행 번호가 있는 칸 참조(칸 · 범위 · 행 전체)면 그 조각들(sheet · r1 · r2 …). 이름 · 열 전체(A:A)는 아니다."""
    return (_REF.match(token.value) or _ROWS.match(token.value)) if token.type == Token.OPERAND and token.subtype == Token.RANGE else None


def _sheet_of(ref: re.Match[str], own: str) -> str:
    """참조가 가리키는 시트의 비교용 이름 — 엑셀은 대소문자를 가리지 않는다. 수식에는 원래 이름을 남긴다."""
    return (own if ref["sheet"] is None else ref["sheet"].strip("'").replace("''", "'")).casefold()


# ── 양식의 그림 ──

_ANCHORS = ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")  # 그림 부분에서 그림 하나의 자리


def _anchors(drawing: bytes) -> list[Any]:
    """그림 부분의 그림 자리들. 엑셀은 새 기능을 쓴 도형을 `mc:AlternateContent`로 감싸 저장하므로(새 엑셀용 · 옛 엑셀용 —
    같은 자리가 둘이다) 뿌리 바로 아래만 보지 않고 어디에 있든 꺼낸다."""
    return [element for element in fromstring(drawing).iter() if element.tag.rpartition("}")[2] in _ANCHORS]


def _anchor_cell(anchor: Any) -> tuple[int | None, int | None]:
    """그림이 시작하는 칸의 (행, 열) — 1부터. 칸에 매이지 않은 그림에는 없다(None)."""
    start = next((child for child in anchor if child.tag.endswith("}from")), None)
    at = {child.tag.rpartition("}")[2]: child.text for child in start} if start is not None else {}
    return (int(at["row"]) + 1 if at.get("row") else None, int(at["col"]) + 1 if at.get("col") else None)


def _picture_rows(form: bytes) -> dict[str, list[int]]:
    """시트 이름 → 그림마다 그 그림이 시작하는 행(1부터). 그림 자리는 줄이 늘어도 옮기지 않는다."""
    found: dict[str, list[int]] = {}
    with ZipFile(BytesIO(form)) as src:
        for title, drawing in _sheet_drawings(src).items():
            for anchor in _anchors(src.read(drawing)):
                row, _ = _anchor_cell(anchor)
                if row is not None:
                    found.setdefault(title, []).append(row)
    return found


_ATTRIBUTES = {"descr": "대체 텍스트", "title": "대체 텍스트", "name": "개체 이름", "tooltip": "하이퍼링크"}  # 그림 자리의 속성 → 자리에 붙이는 말
_RELATED = {"chart": "차트", "chartEx": "차트", "chartUserShapes": "차트", "diagramData": "SmartArt"}  # 관계 종류의 끝말 → 자리에 붙이는 말


def _related(src: ZipFile, part: str, ids: set[str] | None = None) -> Iterator[tuple[str, Any]]:
    """part가 가리키는 부분 가운데 사람이 적은 글 · 칸 참조가 있는 것(_RELATED: 차트 · 새 차트(chartEx) · SmartArt의 글)과 그것이 또 가리키는 것
    (차트 → 차트 안에 그린 글 상자) — (자리에 붙이는 말, 그 부분). ids = 그 관계만 따라간다(그림 자리 하나가 쓰는 관계)."""
    for rid, kind, path in _relationships(src, part):
        word = _RELATED.get(kind.rpartition("/")[2])
        if word and (ids is None or rid in ids):
            yield word, fromstring(src.read(path))
            yield from _related(src, path)


def _drawn(src: ZipFile) -> Iterator[tuple[str, str, Any, list[str], list[tuple[str, Any]]]]:
    """양식의 그림 자리마다 (시트 이름, 자리 — `Detail!H1`, 그림 자리, 그 자리에 건 링크의 주소들, 그 자리가 가리키는 부분들(_related)).
    그림 부분과 그것이 가리키는 부분은 파일째 옮긴다 — 그 안의 글은 채우지 않고, 칸 참조는 줄을 따라가지 않는다.
    엑셀은 링크 주소의 중괄호를 `%7b` · `%7d`로 저장하므로 주소는 풀어서 준다. 파일 안의 자리로 가는 링크의 주소는 `#Detail!A4` 꼴이다."""
    for title, drawing in _sheet_drawings(src).items():
        links = {rid: unquote(address) for rid, _, address in _relationships(src, drawing, external=True)}
        for anchor in _anchors(src.read(drawing)):
            row, col = _anchor_cell(anchor)
            ids = {value for element in anchor.iter() for key, value in element.attrib.items() if "/relationships}" in key}
            yield (title, title + (f"!{get_column_letter(col)}{row}" if row and col else ""), anchor,
                   [links[rid] for rid in ids & links.keys()], list(_related(src, drawing, ids)))


def _typed_texts(part: Any) -> Iterator[str]:
    """그림 부분 · 차트 부분 · SmartArt 부분에 사람이 적은 글 — 문단(도형 · 글 상자의 글, 차트의 제목 · 축 제목, SmartArt의 글)과 차트에 직접 적은
    값(`v`: 계열 이름 · 항목 이름, 새 차트의 제목 · 축 제목). 엑셀은 서식이 바뀌는 곳에서 글을 조각으로 나눠 저장하므로(`{{` + `customer}}`)
    문단마다 조각을 잇는다. 칸을 가리키는 글에 함께 저장된 칸의 글은 꺼내지 않는다 — 그 글은 칸의 것이고, 칸은 채운다(엑셀이 열 때 칸에서
    다시 읽는다): 차트의 `strCache` …, 새 차트에서 식 `f`가 있는 `txData`, 칸에 연결한 글 상자(textlink가 있는 도형)의 글."""
    for element in part:
        kind = element.tag.rpartition("}")[2]
        if kind == "p":
            yield "".join(piece.text or "" for piece in element.iter() if piece.tag.endswith("}t"))
        elif kind == "v":
            yield element.text or ""
        elif not (kind.endswith("Cache") or (kind == "txData" and any(child.tag.endswith("}f") for child in element)) or element.get("textlink")):
            yield from _typed_texts(element)


def _drawn_places(form: bytes) -> Places:
    """그림 부분과 그것이 가리키는 부분(차트 · SmartArt …)의 자리와 거기에 사람이 적은 글."""
    with ZipFile(BytesIO(form)) as src:
        for _, at, anchor, links, related in _drawn(src):
            yield at + " 도형", _typed_texts(anchor)
            for key, word in _ATTRIBUTES.items():
                yield f"{at} {word}", [element.get(key) for element in anchor.iter()]
            yield at + " 하이퍼링크", links
            for word, part in related:
                yield f"{at} {word}", _typed_texts(part)


def _drawn_references(form: bytes) -> dict[str, list[tuple[int, str]]]:
    """가리키는 시트 이름 → 그림 부분 · 차트에 적힌 칸 참조마다 (끝 행, 자리와 참조 — `Detail!H1 차트 Detail!$B$3:$B$4`).
    차트의 식(`f`: 계열의 값 · 항목 · 이름, 칸을 가리키는 제목), 글 상자의 칸 연결(textlink — 차트 안에 그린 글 상자도 같다),
    그림에 건 링크의 자리(`#Detail!A4`)다. 줄이 늘어도 이 참조는 따라가지 않는다.
    행 번호가 없는 참조는 꺼내지 않는다 — 열 전체(`$B:$B`)는 줄이 늘어도 같은 칸들이고, 이름 정의는 이름이 줄을 따라간다."""
    found: dict[str, dict[tuple[int, str], None]] = {}
    with ZipFile(BytesIO(form)) as src:
        for title, at, anchor, links, related in _drawn(src):
            written = [(at + " 하이퍼링크", link[1:]) for link in links if link.startswith("#")]
            for place, part in ((at + " 도형", anchor), *((f"{at} {word}", part) for word, part in related)):
                written += [(place, text) for element in part.iter()
                            for text in (element.get("textlink"), element.text if element.tag.endswith("}f") else None)]
            for place, formula in written:
                for token in Tokenizer("=" + formula.lstrip("=")).items if formula else ():
                    ref = _reference(token)
                    if ref:
                        found.setdefault(_sheet_of(ref, title), {})[int(ref["r2"] or ref["r1"]), f"{place} {token.value}"] = None
    return {sheet: list(refs) for sheet, refs in found.items()}


def _saved_with_form_drawings(wb: Workbook, form: bytes) -> bytes:
    """wb를 파일로 쓰되, 시트마다 그림 부분(drawing)과 그것이 가리키는 그림 파일은 양식의 것을 그대로 넣는다.

    openpyxl이 읽은 그림은 쓰지 않는다 — 묶은 그림은 하나만 남고, 자르기 · 도형은 사라진다. 대신 그림이 있던 시트에 점 하나짜리
    그림을 두어 openpyxl이 그림 부분의 자리(시트의 `<drawing>` · 관계 · Content type)를 만들게 하고, 그 자리에 양식의 그림 부분을 넣는다.
    """
    with ZipFile(BytesIO(form)) as src:
        theirs = _sheet_drawings(src)
        for ws in wb.worksheets:
            ws._charts = []
            ws._images = [Image(_dot())] if ws.title in theirs else []
        buf = BytesIO()
        wb.save(buf)
        if not theirs:
            return buf.getvalue()
        with ZipFile(buf) as out:
            parts = {name: out.read(name) for name in out.namelist()}
            ours = _sheet_drawings(out)
            for drawing in ours.values():  # 점 그림을 지운다
                for _, _, path in _relationships(out, drawing):
                    parts.pop(path, None)
                parts.pop(_rels_path(drawing), None)
        copied: list[str] = []
        for title, drawing in theirs.items():
            parts[ours[title]] = src.read(drawing)
            if _rels_path(drawing) in src.namelist():
                parts[_rels_path(ours[title])] = src.read(_rels_path(drawing))
            pending = [path for _, _, path in _relationships(src, drawing)]
            while pending:  # 그림 부분이 가리키는 것(그림 파일 …)과 그것이 또 가리키는 것
                path = pending.pop()
                if path in copied:
                    continue
                copied.append(path)
                parts[path] = src.read(path)
                if _rels_path(path) in src.namelist():
                    parts[_rels_path(path)] = src.read(_rels_path(path))
                pending += [target for _, _, target in _relationships(src, path)]
        parts[_TYPES] = _with_types(parts[_TYPES], src.read(_TYPES), copied)
    buf = BytesIO()
    with ZipFile(buf, "w", ZIP_DEFLATED) as out:
        for name, data in parts.items():
            out.writestr(name, data)
    return buf.getvalue()


_TYPES = "[Content_Types].xml"


def _dot() -> BytesIO:
    """점 하나짜리 PNG — openpyxl이 그림 부분의 자리를 만들게 하는 그림(결과 파일에는 남지 않는다)."""
    buf = BytesIO()
    PILImage.new("RGBA", (1, 1)).save(buf, "PNG")
    buf.seek(0)
    return buf


def _rels_path(part: str) -> str:
    """부분의 관계 파일 경로 (xl/drawings/drawing1.xml → xl/drawings/_rels/drawing1.xml.rels, 파일 뿌리 "" → _rels/.rels)."""
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _relationships(archive: ZipFile, part: str, external: bool = False) -> list[tuple[str, str, str]]:
    """부분이 가리키는 파일 안의 부분들 — (Id, 관계 종류, 경로). 부분이 아닌 것(하이퍼링크 — 파일 밖의 주소(External)와 파일 안의 자리
    `#Detail!A4`)은 뺀다. external이면 거꾸로 그것들만 — (Id, 관계 종류, 주소)."""
    if _rels_path(part) not in archive.namelist():
        return []
    found = []
    for rel in fromstring(archive.read(_rels_path(part))):
        target = rel.get("Target")
        outside = rel.get("TargetMode") == "External" or (target or "").startswith("#")
        if target and outside == external:
            if not outside:
                target = target[1:] if target.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))
            found.append((rel.get("Id"), rel.get("Type"), target))
    return found


def _sheet_drawings(archive: ZipFile) -> dict[str, str]:
    """시트 이름 → 그 시트의 그림 부분 경로 (그림이 없는 시트는 없다)."""
    book = next(path for _, kind, path in _relationships(archive, "") if kind.endswith("/officeDocument"))
    sheets = {rid: path for rid, _, path in _relationships(archive, book)}
    found = {}
    for element in fromstring(archive.read(book)).iter():
        rid = next((value for key, value in element.attrib.items() if key.endswith("}id")), None)
        if element.tag.endswith("}sheet") and rid in sheets:
            drawing = next((path for _, kind, path in _relationships(archive, sheets[rid]) if kind.endswith("/drawing")), None)
            if drawing:
                found[element.get("name")] = drawing
    return found


def _with_types(ours: bytes, theirs: bytes, added: Sequence[str]) -> bytes:
    """Content types(ours)에 added 부분들의 종류를 더한다 — 양식(theirs)에 적힌 대로: 그 부분의 Override, 없으면 확장자의 Default."""
    def declared(xml: bytes) -> tuple[dict[str, str], dict[str, str]]:
        defaults, overrides = {}, {}
        for element in fromstring(xml):
            if element.tag.endswith("}Default"):
                defaults[element.get("Extension").lower()] = element.get("ContentType")
            elif element.tag.endswith("}Override"):
                overrides[element.get("PartName")] = element.get("ContentType")
        return defaults, overrides

    (have_ext, have_part), (their_ext, their_part) = declared(ours), declared(theirs)
    more = []
    for part in added:
        name, ext = "/" + part, part.rpartition(".")[2].lower()
        if name in their_part and name not in have_part:
            have_part[name] = their_part[name]
            more.append(f"<Override PartName={quoteattr(name)} ContentType={quoteattr(their_part[name])}/>")
        elif name not in their_part and ext in their_ext and ext not in have_ext:
            have_ext[ext] = their_ext[ext]
            more.append(f"<Default Extension={quoteattr(ext)} ContentType={quoteattr(their_ext[ext])}/>")
    text = ours.decode("utf-8")
    cut = text.rindex("</")  # 닫는 Types 태그 앞
    return (text[:cut] + "".join(more) + text[cut:]).encode("utf-8")
