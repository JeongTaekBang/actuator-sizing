"""견적서 렌더러 — 양식(templates/quotation.xlsx)에 내용(content.quotation_*)을 채운다.

양식은 사람이 엑셀로 고치는 파일이다(시트 `Quotation` 1쪽 · `Detail` 상세). 글자 · 테두리 · 로고 · 조건 문구 · 열 순서는 양식에서 고치고,
여기는 값의 이름만 안다. 쓸 수 있는 이름은 content.quotation_fields(배치 값) · quotation_lines(`{{line.…}}`, 상세의 밸브 줄) ·
quotation_options(`{{option.…}}`, 1쪽의 OPTION PRICE 줄)가 만든다. 채우는 규칙은 xlsx_template.py다.
고객에게 보내는 파일이므로 원가 · 고객 배수는 싣지 않는다(데이터시트의 `Item & price`에만 있다).
"""

from __future__ import annotations

from collections.abc import Mapping
from datetime import date
from pathlib import Path
from typing import Any

from sizing.batch import INPUT_COLUMNS, OUTPUT_COLUMNS, STEM_COLUMNS
from sizing.domain.requirement import Units
from sizing.output.content import SheetLine, quotation_fields, quotation_lines, quotation_options
from sizing.output.xlsx_template import fill

FORM_NAME = "quotation.xlsx"
KINDS = {col.key: col.unit for col in (*INPUT_COLUMNS, *STEM_COLUMNS, *OUTPUT_COLUMNS) if col.key}  # 열 키 → 값의 종류 (Batch 단위로 바꿀 것)


def quotation_bytes(items: list[SheetLine], units: Units, header: dict[str, Any], option_names: Mapping[str, str | None],
                    form: Path | bytes, today: date) -> bytes:
    """option_names = 옵션 코드 → 이름(원본 Options, 그 차례로 OPTION PRICE 줄에 싣는다)."""
    return fill(form, quotation_fields(items, units, header, today),
                {"line": quotation_lines(items, units, KINDS), "option": quotation_options(items, option_names)})
