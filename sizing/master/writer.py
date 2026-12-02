"""원본 엑셀의 시트(카드) 하나를 바꿔 쓴다 — 카드 가져오기와 값 옮겨 적기 도구가 쓴다.

- 1·2행(열 키·설명)과 서식·허용값 드롭다운은 그대로 두고, 3행부터 값만 바꾼다.
- 정의(schema.py)에 열이 새로 생기면 `sync_header`가 그 열을 제자리에 끼워 넣는다. 값이 든 열은 지우거나 옮기지 않는다.
- 쓰기 전에 원본 사본을 `master/_backup/`에 남긴다(git 밖). 같은 폴더 임시 파일에 쓴 뒤 바꿔치기한다.
"""

from __future__ import annotations

import os
import shutil
from collections.abc import Sequence
from copy import copy
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from sizing.domain.values import NA
from sizing.master.schema import FIRST_DATA_ROW, HEADER_ROW, LABEL_ROW, LIST_SEP, NOT_APPLICABLE, Column, Sheet

MAX_ROWS = 2000  # 허용값 드롭다운을 거는 마지막 행 (tools/make_master_templates.py와 같다)


def excel_value(value: Any) -> Any:
    if value is NA:
        return NOT_APPLICABLE
    if isinstance(value, (tuple, list)):
        return LIST_SEP.join(str(v) for v in value)
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def backup(path: Path) -> Path:
    path = Path(path)
    folder = path.parent / "_backup"
    folder.mkdir(exist_ok=True)
    target = folder / f"{path.stem}_{datetime.now():%Y%m%d-%H%M%S-%f}{path.suffix}"
    shutil.copy2(path, target)
    return target


def add_validations(ws, sheet: Sheet, columns: Sequence[Column] | None = None) -> None:
    """허용값(enum) 열에 드롭다운을 건다 — 빈 양식(tools/make_master_templates.py) · sync_header · 회신 양식이 같이 쓴다.
    columns: 시트에 놓인 열 (회신 양식처럼 일부 열만 놓았을 때). 없으면 정의의 열 전부."""
    for j, col in enumerate(columns if columns is not None else sheet.columns, start=1):
        if col.dtype == "enum":
            letter = get_column_letter(j)
            dv = DataValidation(type="list", formula1='"' + ",".join((*col.allowed, NOT_APPLICABLE)) + '"', allow_blank=True)
            dv.error = f"{col.key}: " + " · ".join(col.allowed) + f" · {NOT_APPLICABLE} 또는 빈 칸"
            ws.add_data_validation(dv)
            dv.add(f"{letter}{FIRST_DATA_ROW}:{letter}{MAX_ROWS}")


def _save(wb, path: Path) -> None:
    """백업 → 같은 폴더 임시 파일 → 바꿔치기. 바꿔치기가 실패하면(엑셀 · OneDrive가 잡고 있다) 임시 파일을 지운다 —
    남은 임시 파일(.prices.tmp.xlsx)이 원본 폴더에 쌓이거나 커밋되지 않게."""
    backup(path)
    tmp = path.with_name(f".{path.stem}.tmp{path.suffix}")
    try:
        wb.save(tmp)
        wb.close()
        os.replace(tmp, path)
    except PermissionError as err:
        raise PermissionError(f"{path.name}을 쓰지 못했다 — 엑셀 등에서 열려 있으면 닫고 다시 한다 ({err})") from err
    finally:
        tmp.unlink(missing_ok=True)


def sync_header(path: Path, sheet: Sheet) -> list[str]:
    """시트 1·2행을 정의에 맞춘다 — 정의에 새로 생긴 열을 제자리에 끼우고, 2행 설명과 허용값 드롭다운을 다시 쓴다.

    시트에 정의에 없는 열이 있거나 열 순서가 정의와 다르면 멈춘다(값을 잃지 않기 위해서다). 끼운 열 키를 돌려준다.
    """
    path = Path(path)
    wb = load_workbook(path)
    ws = wb[sheet.name]
    header = [c.value for c in ws[HEADER_ROW]]
    while header and header[-1] is None:
        header.pop()
    unknown = [h for h in header if h not in sheet.keys]
    if unknown:
        raise ValueError(f"{sheet.name}: 정의에 없는 열 {unknown} — 손으로 정리한다")
    if [k for k in sheet.keys if k in header] != header:
        raise ValueError(f"{sheet.name}: 열 순서가 정의와 다르다 — 손으로 정리한다")
    labels = [ws.cell(row=LABEL_ROW, column=j).value for j in range(1, len(sheet.columns) + 1)]
    if header == list(sheet.keys) and labels == [c.header_label for c in sheet.columns]:
        wb.close()
        return []
    added = []
    for j, col in enumerate(sheet.columns, start=1):
        if ws.cell(row=HEADER_ROW, column=j).value != col.key:
            ws.insert_cols(j)
            for r in (HEADER_ROW, LABEL_ROW):
                ws.cell(row=r, column=j)._style = copy(ws.cell(row=r, column=j + 1)._style)
            ws.cell(row=HEADER_ROW, column=j, value=col.key)
            added.append(col.key)
        ws.cell(row=LABEL_ROW, column=j, value=col.header_label)
        ws.column_dimensions[get_column_letter(j)].width = max(12, min(40, len(col.key) + 4))
    ws.data_validations.dataValidation = []  # 열이 밀렸으니 정의대로 다시 건다
    add_validations(ws, sheet)
    _save(wb, path)
    return added


def write_rows(path: Path, sheet: Sheet, rows: list[dict[str, Any]]) -> None:
    """시트의 값을 rows로 바꾼다. rows의 열 이름은 schema 열 키와 같아야 한다."""
    path = Path(path)
    unknown = {k for r in rows for k in r} - set(sheet.keys)
    if unknown:
        raise ValueError(f"{sheet.name}: 정의에 없는 열 {sorted(unknown)}")
    wb = load_workbook(path)
    ws = wb[sheet.name]
    if ws.max_row >= FIRST_DATA_ROW:
        ws.delete_rows(FIRST_DATA_ROW, ws.max_row - FIRST_DATA_ROW + 1)
    for i, row in enumerate(rows):
        for j, col in enumerate(sheet.columns, start=1):
            ws.cell(row=FIRST_DATA_ROW + i, column=j, value=excel_value(row.get(col.key)))
    _save(wb, path)
