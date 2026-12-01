"""원본 엑셀의 시트(카드) 하나를 바꿔 쓴다 — 카드 가져오기와 값 옮겨 적기 도구가 쓴다.

- 1·2행(열 키·설명)과 서식·허용값 드롭다운은 그대로 두고, 3행부터 값만 바꾼다.
- 쓰기 전에 원본 사본을 `master/_backup/`에 남긴다(git 밖). 같은 폴더 임시 파일에 쓴 뒤 바꿔치기한다.
"""

from __future__ import annotations

import os
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from sizing.domain.values import NA
from sizing.master.schema import FIRST_DATA_ROW, LIST_SEP, NOT_APPLICABLE, Sheet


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
    backup(path)
    tmp = path.with_name(f".{path.stem}.tmp{path.suffix}")
    wb.save(tmp)
    wb.close()
    os.replace(tmp, path)
