"""원본 엑셀 정의(sizing/master/schema.py)와 빈 양식 도구를 점검한다 — 평범한 표, 파일 2 · 시트 13."""

from dataclasses import fields
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.domain.catalog import GEARBOX_TYPES, SIZE_VALUES, ActuatorRange, GearboxRange
from sizing.domain.configuration import TRIGGERS
from sizing.master.schema import (
    ACTUATOR_RANGES, ACTUATOR_SIZES, FIRST_DATA_ROW, GEAR_TYPES, GEARBOX_RANGES, GEARBOXES, HEADER_ROW, LABEL_ROW,
    OPTION_TRIGGERS, PRICES, SIZING, WORKBOOKS, Sheet,
)
from tools import make_master_templates

ALL_SHEETS = [s for book in WORKBOOKS for s in book.sheets]
SHEETS = {s.name: s for s in ALL_SHEETS}


def test_two_workbooks_thirteen_plain_tables() -> None:
    """원본은 사이징(액추에이터 · 기어박스 · 플랜지 · 옵션)과 가격 두 파일이다. 조합(SST Combinations)은 계산한다.
    예외를 적는 표 · 규칙 표 · 출처 열은 없다(사용자 결정 2026-12-04)."""
    assert [b.filename for b in WORKBOOKS] == ["sizing.xlsx", "prices.xlsx"]
    assert [s.name for s in SIZING.sheets] == ["ActuatorRanges", "ActuatorSizes", "Actuators", "ActuatorSpeeds", "GearboxRanges",
                                               "Gearboxes", "Flanges", "Options"]
    assert [s.name for s in PRICES.sheets] == ["Meta", "ActuatorPrices", "OptionPrices", "GearboxPrices", "Customers"]
    assert not [c.key for s in ALL_SHEETS for c in s.columns if c.key in ("source", "note") or c.key.endswith("_source")]


def test_prices_live_apart() -> None:
    money = ("price", "krw", "cost", "markup", "multiplier")
    assert not [c.key for s in SIZING.sheets for c in s.columns if any(word in c.key for word in money)]


def _parents(sheet: Sheet) -> list[Sheet]:
    """부모 → 조부모 (없으면 오류가 되는 관계 `Ref.must`를 따라간다)."""
    out: list[Sheet] = []
    for col in sheet.columns:
        if col.ref and col.ref.must:
            parent = SHEETS[col.ref.targets[0].split(".")[0]]
            out += [parent, *_parents(parent)]
    return out


def test_every_ref_points_at_a_key_column_of_a_real_sheet() -> None:
    for sheet in ALL_SHEETS:
        for col in sheet.columns:
            for target in (col.ref.targets if col.ref else ()):
                name, key = target.split(".")
                assert key in SHEETS[name].key, f"{sheet.name}.{col.key} → {target}"


def test_a_value_lives_in_one_table() -> None:
    """계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어. 값은 그 값이 달린 대상의 표에 한 번 —
    자식 표에는 부모를 가리키는 키 열만 있고 부모 표의 열을 다시 적지 않는다."""
    chain = {s.name: [p.name for p in _parents(s)] for s in ALL_SHEETS if _parents(s)}
    assert chain == {"ActuatorSizes": ["ActuatorRanges"], "Actuators": ["ActuatorSizes", "ActuatorRanges"],
                     "ActuatorSpeeds": ["ActuatorSizes", "ActuatorRanges"], "Gearboxes": ["GearboxRanges"]}
    for sheet in ALL_SHEETS:
        for parent in _parents(sheet):
            assert set(sheet.keys) & set(parent.keys) <= set(parent.key), f"{sheet.name}: {parent.name}의 열을 다시 적었다"


def test_engine_objects_follow_the_schema() -> None:
    """엔진(catalog.py · configuration.py)이 읽는 열 · 허용값 = 원본 정의 — 두 곳이 같아야 한다."""
    assert [f.name for f in fields(ActuatorRange)] == list(ACTUATOR_RANGES.keys)
    assert ["size", "range", *SIZE_VALUES] == list(ACTUATOR_SIZES.keys)
    assert [f.name for f in fields(GearboxRange)] == list(GEARBOX_RANGES.keys)
    assert {cls.gear_type for cls in GEARBOX_TYPES} == set(GEAR_TYPES)
    assert all(c in GEARBOXES.keys for cls in GEARBOX_TYPES for c in cls.OWN)
    assert set(TRIGGERS) == set(OPTION_TRIGGERS)


@pytest.mark.parametrize("sheet", ALL_SHEETS, ids=lambda s: s.name)
def test_sheet_definition_is_consistent(sheet: Sheet) -> None:
    keys = sheet.keys
    assert len(keys) == len(set(keys)), "열 키가 겹친다"
    assert sheet.key and keys[:len(sheet.key)] == sheet.key, "키 열이 맨 앞에 있다"
    for col in sheet.columns:
        assert (col.dtype == "enum") == bool(col.allowed), f"{col.key}: 허용값은 enum 열에만 있다"
        assert not (col.info and col.key in sheet.key), f"{col.key}: 키 열은 설명 열이 아니다"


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
    target = tmp_path / PRICES.filename
    stamp = target.stat().st_mtime_ns
    make_master_templates.main(["--out", str(tmp_path)])
    assert target.stat().st_mtime_ns == stamp
