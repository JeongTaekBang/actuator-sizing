"""원본 엑셀 정의(sizing/master/schema.py)와 빈 양식 도구를 점검한다."""

from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.master.schema import (
    CONFIGURATION, FIRST_DATA_ROW, HEADER_ROW, LABEL_ROW, PRICES, PROVIDERS, WORKBOOKS, Sheet,
)
from tools import make_master_templates

ALL_SHEETS = [s for book in WORKBOOKS for s in book.sheets]
SST_CARDS = {"Actuator", "Gearbox", "Manual handwheel", "Options", "Combinations", "Exclusions"}


def test_configuration_has_every_sst_card() -> None:
    assert {s.card for s in CONFIGURATION.sheets} >= SST_CARDS


def test_prices_live_apart_from_configuration() -> None:
    assert all(s.card == "가격" for s in PRICES.sheets)
    assert not any(c.use == "price" for s in CONFIGURATION.sheets for c in s.columns)


@pytest.mark.parametrize("sheet", ALL_SHEETS, ids=lambda s: s.name)
def test_sheet_definition_is_consistent(sheet: Sheet) -> None:
    keys = sheet.keys
    assert len(keys) == len(set(keys)), "열 키가 겹친다"
    assert set(sheet.key) <= set(keys), "키 열이 없다"
    assert all(sheet.column(k).use == "key" for k in sheet.key)
    for col in sheet.columns:
        if col.dtype == "enum":
            assert col.allowed, f"{col.key}: 허용값이 없다"
        if col.use in ("calc", "check", "price"):
            assert col.provider in PROVIDERS, f"{col.key}: 빈 칸을 채울 곳이 없다"


@pytest.mark.parametrize("sheet", [s for s in ALL_SHEETS if s.card not in ("메타",)], ids=lambda s: s.name)
def test_value_sheets_carry_sources(sheet: Sheet) -> None:
    has_values = any(c.use not in ("key", "meta") for c in sheet.columns)
    if has_values:
        assert any(c.key.endswith("source") for c in sheet.columns), "출처 열이 없다"


def test_no_combination_values_stored() -> None:
    """조합 값(SST Cb*)은 엔진이 계산한다. 표에 두지 않는다."""
    keys = {c.key.lower() for s in ALL_SHEETS for c in s.columns}
    assert not any(k.startswith("cb") for k in keys)


def test_templates_follow_schema(tmp_path: Path) -> None:
    assert make_master_templates.main(["--out", str(tmp_path)]) == 0
    for book in WORKBOOKS:
        wb = load_workbook(tmp_path / book.filename)
        assert wb.sheetnames == ["README", *[s.name for s in book.sheets]]
        for sheet in book.sheets:
            ws = wb[sheet.name]
            assert [c.value for c in ws[HEADER_ROW]] == list(sheet.keys)
            assert [c.value for c in ws[LABEL_ROW]] == [c.header_label for c in sheet.columns]
            assert ws.max_row == LABEL_ROW and ws.freeze_panes == f"A{FIRST_DATA_ROW}"


def test_templates_never_overwrite(tmp_path: Path) -> None:
    make_master_templates.main(["--out", str(tmp_path)])
    target = tmp_path / CONFIGURATION.filename
    stamp = target.stat().st_mtime_ns
    make_master_templates.main(["--out", str(tmp_path)])
    assert target.stat().st_mtime_ns == stamp
