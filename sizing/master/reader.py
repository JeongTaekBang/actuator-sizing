"""원본 엑셀 읽기 — 시트를 schema.py 정의대로 읽어 형을 바꾸고 점검한다.

- 빈 칸 → None(미확인), `N/A` → NA(해당 없음), 0 → 0. 셋을 섞지 않는다.
- 1행 열 키가 정의와 다르면 그 시트는 오류다. 키가 비거나 겹쳐도 오류다.
- 계산값이 파일에 없는 수식(엑셀이 아닌 도구가 써 넣은 수식)은 빈 칸으로 읽힌다 — 말없이 빈 칸이 되지 않게 오류로 알린다.
- 2행은 설명 · 단위 행이고 값은 3행부터다. 2행에 값(숫자 칸의 숫자 · 고르는 칸의 허용값)이 있으면 오류다 — 그 행이 말없이
  빠지지 않게.
- 파일을 열 수 없으면(엑셀이 저장하는 중 · 동기화 중 · 깨진 파일) 그 원본의 오류 한 줄이 된다 — 프로그램은 멈추지 않는다.
- 읽은 때의 파일 도장(고친 시각 · 크기)을 남긴다 — 읽은 뒤 파일이 바뀌었는지 본다(`LoadedWorkbook.stale`).
"""

from __future__ import annotations

import math
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from openpyxl import load_workbook

from sizing.domain.values import NA
from sizing.master.schema import FIRST_DATA_ROW, HEADER_ROW, LABEL_ROW, LIST_SEP, NOT_APPLICABLE, Column, Sheet, Workbook

Row = dict[str, Any]


@dataclass(frozen=True)
class Issue:
    level: str  # "오류" | "경고"
    sheet: str
    row: int | None
    column: str | None
    message: str

    def __str__(self) -> str:
        where = self.sheet + (f" {self.row}행" if self.row else "") + (f" {self.column}" if self.column else "")
        return f"[{self.level}] {where}: {self.message}"


@dataclass
class Table:
    sheet: Sheet
    rows: list[Row] = field(default_factory=list)
    row_numbers: list[int] = field(default_factory=list)


Stamp = tuple[int, int]  # 파일의 고친 시각(ns) · 크기


def file_stamp(path: Path) -> Stamp | None:
    try:
        st = Path(path).stat()
    except OSError:
        return None
    return st.st_mtime_ns, st.st_size


@dataclass
class LoadedWorkbook:
    book: Workbook
    path: Path
    tables: dict[str, Table]
    issues: list[Issue]
    stamp: Stamp | None = None

    @property
    def errors(self) -> list[Issue]:
        return [i for i in self.issues if i.level == "오류"]

    @property
    def stale(self) -> bool:
        """읽은 뒤 파일이 바뀌었다(또는 없어졌다) — 다시 읽어야 한다."""
        return file_stamp(self.path) != self.stamp

    def table(self, name: str) -> Table:
        return self.tables[name]


def _key_value(value: Any) -> Any:
    """겹친 키를 찾을 때 비교하는 값 — N/A는 글자로."""
    return NOT_APPLICABLE if value is NA else value


def _number_text(value: float) -> str:
    return str(int(value)) if float(value).is_integer() else str(value)


def convert(col: Column, raw: Any) -> tuple[Any, str | None]:
    """엑셀 값 하나를 정의대로 바꾼다. (값, 오류 문구)를 돌려준다."""
    if raw is None or (isinstance(raw, str) and raw.strip() == ""):
        return None, None
    if isinstance(raw, str) and raw.strip().upper() == NOT_APPLICABLE:
        return (NA, None) if col.na else (None, f"{NOT_APPLICABLE} 불가 (허용: {', '.join(col.allowed)})")
    if col.dtype == "number":
        if isinstance(raw, bool):
            return None, f"숫자 아님: {raw!r}"
        try:
            number = float(raw) if isinstance(raw, (int, float)) else float(str(raw).strip())
        except ValueError:
            return None, f"숫자 아님: {raw!r}"
        return (number, None) if math.isfinite(number) else (None, f"숫자 아님: {raw!r}")   # 글자 inf · nan은 숫자가 아니다
    text = _number_text(raw) if isinstance(raw, (int, float)) and not isinstance(raw, bool) else str(raw).strip()
    if col.dtype == "enum":
        if text not in col.allowed:
            return None, f"허용값 아님: {text!r} (허용: {', '.join(col.choices)})"
        return text, None
    if col.dtype == "list":
        return tuple(p.strip() for p in text.split(LIST_SEP) if p.strip()), None
    return text, None


def _is_value(col: Column, raw: Any) -> bool:
    """설명 행(2행)의 칸이 값인가 — 숫자 칸에 숫자가, 고르는 칸에 허용값이 있다. 글 칸은 설명과 가릴 수 없어 보지 않는다."""
    if col.dtype not in ("number", "enum"):
        return False
    value, err = convert(col, raw)
    return err is None and value is not None and value is not NA


def read_sheet(ws, sheet: Sheet) -> tuple[Table, list[Issue]]:
    issues: list[Issue] = []
    header = [c.value for c in ws[HEADER_ROW]]
    while header and header[-1] is None:
        header.pop()
    if header != list(sheet.keys):
        issues.append(Issue("오류", sheet.name, HEADER_ROW, None,
                            f"1행 열 키가 정의와 다름. 기대: {list(sheet.keys)} / 실제: {header}"))
        return Table(sheet), issues
    values = [col.key for j, col in enumerate(sheet.columns) if _is_value(col, ws.cell(row=LABEL_ROW, column=j + 1).value)]
    if values:
        issues.append(Issue("오류", sheet.name, LABEL_ROW, values[0], f"{LABEL_ROW}행은 설명 · 단위 행 — 값은 {FIRST_DATA_ROW}행부터 "
                            f"입력 ({LABEL_ROW}행에 값이 있는 열: {', '.join(values)})"))
    table = Table(sheet)
    seen: dict[tuple[Any, ...], int] = {}
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        cells = [ws.cell(row=r, column=j + 1) for j in range(len(sheet.columns))]
        if all(c.value is None or (isinstance(c.value, str) and not c.value.strip()) for c in cells):
            continue
        row: Row = {}
        for col, cell in zip(sheet.columns, cells):
            if cell.data_type == "e":
                value, err = None, f"수식 오류 값 ({cell.value}) — 수정한 뒤 다시 읽기"
            else:
                value, err = convert(col, cell.value)
            if err:
                issues.append(Issue("오류", sheet.name, r, col.key, err))
            elif col.key in sheet.key and (value is None or value is NA):
                issues.append(Issue("오류", sheet.name, r, col.key, "키가 빈 칸이거나 N/A"))
            row[col.key] = value
        key = tuple(_key_value(row[k]) for k in sheet.key)
        if key in seen:
            issues.append(Issue("오류", sheet.name, r, None, f"키가 {seen[key]}행과 중복: {key}"))
        seen.setdefault(key, r)
        table.rows.append(row)
        table.row_numbers.append(r)
    return table, issues


_FORMULA = re.compile(rb"<f[\s>/]")  # 시트 XML의 수식 칸


def _uncomputed(path: Path, book: Workbook, computed: Any) -> list[Issue]:
    """계산값이 파일에 없는 수식 칸 — 값 행(3행부터)의 정의된 열만 본다. 그런 칸은 빈 칸(미확인)으로 읽혀 값이 말없이 사라진다
    (엑셀이 아닌 도구가 수식을 써 넣은 파일 — 엑셀에서 열어 저장하면 계산값이 들어간다). 열마다 한 줄로 알린다(첫 행 · 칸 수).
    엑셀이 빈 글자로 계산한 수식(`=IF(…,"",…)`)은 계산된 빈 칸이다 — 형이 글(str)로 저장된다. 알리지 않는다.
    수식이 하나도 없는 파일(대부분)은 다시 읽지 않는다. computed = 계산값으로 읽은 같은 파일."""
    with zipfile.ZipFile(path) as z:
        if not any(_FORMULA.search(z.read(n)) for n in z.namelist() if n.startswith("xl/worksheets/")):
            return []
    formulas = load_workbook(path)  # 수식 그대로
    issues = []
    for sheet in book.sheets:
        if sheet.name not in formulas.sheetnames:
            continue
        blank: dict[int, list[int]] = {}  # 열(1부터) → 계산값이 없는 행
        for (row, column), cell in sorted(formulas[sheet.name]._cells.items()):
            seen = computed[sheet.name]._cells.get((row, column))
            if (cell.data_type == "f" and row >= FIRST_DATA_ROW and column <= len(sheet.columns)
                    and getattr(seen, "value", None) is None and getattr(seen, "data_type", None) != "str"):
                blank.setdefault(column, []).append(row)
        issues += [Issue("오류", sheet.name, rows[0], sheet.columns[column - 1].key,
                         f"수식의 계산값이 파일에 없어 빈 칸으로 읽힘 ({len(rows)}칸) — 엑셀에서 열어 저장한 뒤 다시 읽기")
                   for column, rows in sorted(blank.items())]
    formulas.close()
    return issues


def read_workbook(path: Path, book: Workbook) -> LoadedWorkbook:
    path = Path(path)
    stamp = file_stamp(path)
    try:
        wb = load_workbook(path, data_only=True)
        tables: dict[str, Table] = {}
        issues: list[Issue] = []
        for sheet in book.sheets:
            if sheet.name not in wb.sheetnames:
                issues.append(Issue("오류", sheet.name, None, None, "시트 없음"))
                tables[sheet.name] = Table(sheet)
                continue
            table, sheet_issues = read_sheet(wb[sheet.name], sheet)
            tables[sheet.name] = table
            issues += sheet_issues
        issues += _uncomputed(path, book, wb)
        wb.close()
    except Exception as err:  # noqa: BLE001 — 깨진 엑셀은 어떤 오류든 낼 수 있다(zip · XML · 시트 내용). 프로그램을 멈추지 않는다
        why = f"파일을 열 수 없음 ({type(err).__name__}: {err}) — 엑셀이 저장 중이거나 동기화 중이면 잠시 뒤 다시 읽기"
        return LoadedWorkbook(book, path, {s.name: Table(s) for s in book.sheets}, [Issue("오류", book.filename, None, None, why)],
                              stamp)
    return LoadedWorkbook(book, path, tables, issues, stamp)
