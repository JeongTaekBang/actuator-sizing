"""원본 엑셀 읽기 — 시트를 schema.py 정의대로 읽어 형을 바꾸고 점검한다.

- 빈 칸 → None(미확인), `N/A` → NA(해당 없음), 0 → 0. 셋을 섞지 않는다.
- 1행 열 키가 정의와 다르면 그 시트는 오류다. 키가 비거나 겹쳐도 오류다.
- 파일을 열 수 없으면(엑셀이 저장하는 중 · 동기화 중 · 깨진 파일) 그 원본의 오류 한 줄이 된다.
- 읽은 때의 파일 도장(고친 시각 · 크기)을 남긴다 — 읽은 뒤 파일이 바뀌었는지 본다(`LoadedWorkbook.stale`).
- Overrides 시트의 value는 덮는 열의 형으로 다시 읽는다(숫자 · 목록 · 허용값). 대상이 틀린 행은 점검(checks.py)이 알린다.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from zipfile import BadZipFile

from openpyxl import load_workbook

from sizing.domain.values import NA, known
from sizing.master.schema import (
    FIRST_DATA_ROW, HEADER_ROW, LIST_SEP, NOT_APPLICABLE, OVERRIDES, Column, Sheet, Workbook, inherited,
)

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

    def key_of(self, row: Row) -> tuple[Any, ...]:
        return tuple(row[k] for k in self.sheet.key)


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
    """겹친 키를 찾을 때 견주는 값 — N/A는 글자로."""
    return NOT_APPLICABLE if value is NA else value


def _number_text(value: float) -> str:
    return str(int(value)) if float(value).is_integer() else str(value)


def convert(col: Column, raw: Any) -> tuple[Any, str | None]:
    """엑셀 값 하나를 정의대로 바꾼다. (값, 오류 문구)를 돌려준다."""
    if raw is None or (isinstance(raw, str) and raw.strip() == ""):
        return None, None
    if isinstance(raw, str) and raw.strip().upper() == NOT_APPLICABLE:
        return NA, None
    if col.dtype == "number":
        if isinstance(raw, bool):
            return None, f"숫자가 아니다: {raw!r}"
        if isinstance(raw, (int, float)):
            return float(raw), None
        try:
            return float(str(raw).strip()), None
        except ValueError:
            return None, f"숫자가 아니다: {raw!r}"
    text = _number_text(raw) if isinstance(raw, (int, float)) and not isinstance(raw, bool) else str(raw).strip()
    if col.dtype == "enum":
        if text not in col.allowed:
            return None, f"허용값이 아니다: {text!r} (허용: {', '.join(col.allowed)}, {NOT_APPLICABLE})"
        return text, None
    if col.dtype == "list":
        return tuple(p.strip() for p in text.split(LIST_SEP) if p.strip()), None
    return text, None


def read_sheet(ws, sheet: Sheet) -> tuple[Table, list[Issue]]:
    issues: list[Issue] = []
    header = [c.value for c in ws[HEADER_ROW]]
    while header and header[-1] is None:
        header.pop()
    if header != list(sheet.keys):
        issues.append(Issue("오류", sheet.name, HEADER_ROW, None,
                            f"1행 열 키가 정의와 다르다. 기대: {list(sheet.keys)} / 실제: {header}"))
        return Table(sheet), issues
    table = Table(sheet)
    seen: dict[tuple[Any, ...], int] = {}
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        raws = [ws.cell(row=r, column=j + 1).value for j in range(len(sheet.columns))]
        if all(v is None or (isinstance(v, str) and not v.strip()) for v in raws):
            continue
        row: Row = {}
        for col, raw in zip(sheet.columns, raws):
            value, err = convert(col, raw)
            if err:
                issues.append(Issue("오류", sheet.name, r, col.key, err))
            row[col.key] = value
        for k in sheet.key:
            if row[k] is None or row[k] is NA:
                issues.append(Issue("오류", sheet.name, r, k, "키가 비었거나 N/A다"))
        key = tuple(_key_value(row[k]) for k in sheet.key)
        if key in seen:
            issues.append(Issue("오류", sheet.name, r, None, f"키가 {seen[key]}행과 겹친다: {key}"))
        seen.setdefault(key, r)
        table.rows.append(row)
        table.row_numbers.append(r)
    return table, issues


def read_workbook(path: Path, book: Workbook) -> LoadedWorkbook:
    path = Path(path)
    stamp = file_stamp(path)
    try:
        wb = load_workbook(path, data_only=True)
    except (OSError, BadZipFile, KeyError, ValueError) as err:
        why = f"파일을 열 수 없다 ({type(err).__name__}: {err}) — 엑셀이 저장하는 중이거나 동기화 중이면 잠시 뒤 다시 읽는다"
        return LoadedWorkbook(book, path, {s.name: Table(s) for s in book.sheets}, [Issue("오류", book.filename, None, None, why)],
                              stamp)
    tables: dict[str, Table] = {}
    issues: list[Issue] = []
    for sheet in book.sheets:
        if sheet.name not in wb.sheetnames:
            issues.append(Issue("오류", sheet.name, None, None, "시트가 없다"))
            tables[sheet.name] = Table(sheet)
            continue
        table, sheet_issues = read_sheet(wb[sheet.name], sheet)
        tables[sheet.name] = table
        issues += sheet_issues
    wb.close()
    if OVERRIDES.name in tables:
        issues += _type_overrides(book, tables[OVERRIDES.name])
    return LoadedWorkbook(book, path, tables, issues, stamp)


def _type_overrides(book: Workbook, table: Table) -> list[Issue]:
    """Overrides.value를 덮는 열의 형으로 바꾼다 — 같은 원본 안의 자식 시트가 물려받는 열일 때만."""
    issues: list[Issue] = []
    names = {s.name for s in book.sheets}
    for n, row in zip(table.row_numbers, table.rows):
        value = row.get("value")
        if row.get("sheet") not in names or not known(value):
            continue
        target = inherited(book.sheet(row["sheet"])).get(row.get("column"))
        if target is None:
            continue
        typed, err = convert(target[1], value)
        if err:
            issues.append(Issue("오류", OVERRIDES.name, n, "value", f"{row['sheet']}.{row['column']}: {err}"))
        row["value"] = typed
    return issues
