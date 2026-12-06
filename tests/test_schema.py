"""원본 엑셀 정의(sizing/master/schema.py)와 빈 양식 도구를 점검한다 — 평범한 표, 파일 2 · 시트 13."""

from collections.abc import Callable, Iterable, Iterator
from dataclasses import fields, is_dataclass
from pathlib import Path
from typing import Any

import pytest
from openpyxl import load_workbook

from sizing.domain.catalog import GEARBOX_TYPES, Catalog
from sizing.domain.configuration import TRIGGERS, OptionCatalog
from sizing.master.schema import (
    FIRST_DATA_ROW, GEAR_TYPES, GEARBOX_RANGES, GEARBOXES, HEADER_ROW, LABEL_ROW, OPTION_TRIGGERS, PRICES, SIZING, WORKBOOKS,
    Column, Sheet,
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


def test_engine_values_follow_the_schema() -> None:
    """엔진(catalog.py · configuration.py)이 아는 종류 · 조건 = 원본 정의의 허용값."""
    assert {cls.gear_type for cls in GEARBOX_TYPES} == set(GEAR_TYPES)
    assert set(TRIGGERS) == set(OPTION_TRIGGERS)


# 시트 → 그 시트의 행으로 만든 엔진 객체. Flanges는 객체로 만들지 않는다(원본 점검의 기준표).
BUILT: dict[str, Callable[[Catalog, OptionCatalog], Iterable[Any]]] = {
    "ActuatorRanges": lambda cat, opts: cat.ranges.values(),
    "ActuatorSizes": lambda cat, opts: cat.sizes.values(),
    "Actuators": lambda cat, opts: cat.models,
    "ActuatorSpeeds": lambda cat, opts: cat.speeds,
    "GearboxRanges": lambda cat, opts: cat.gearbox_ranges.values(),
    "Gearboxes": lambda cat, opts: cat.gearboxes.values(),
    "Options": lambda cat, opts: opts.options.values(),
}


def _mark(sheet: Sheet, col: Column, tag: str = "") -> str:
    """그 열에만 있는 표시 값. 부모를 가리키는 열은 부모 키의 표시 값을 쓴다 — 행이 이어져야 객체가 만들어진다."""
    if col.ref and col.ref.must:
        name, key = col.ref.targets[0].split(".")
        return _mark(SHEETS[name], next(c for c in SHEETS[name].columns if c.key == key), tag)
    return f"<{sheet.name}.{col.key}{tag}>"


def _marked(sheet: Sheet, tag: str = "", **fixed: Any) -> dict[str, Any]:
    return {c.key: _mark(sheet, c, tag) for c in sheet.columns} | fixed


def _cells(obj: Any, where: str = "") -> Iterator[tuple[str, Any]]:
    """객체에 실린 값 하나하나 (어느 클래스의 어느 칸인지, 값) — 안에 든 객체 · 목록도 따라 들어간다."""
    if is_dataclass(obj):
        for f in fields(obj):
            yield from _cells(getattr(obj, f.name), f"{type(obj).__name__}.{f.name}")
    elif isinstance(obj, (tuple, list)):
        for x in obj:
            yield from _cells(x, where)
    else:
        yield where, obj


def test_every_column_reaches_an_engine_object_and_every_field_has_a_column() -> None:
    """원본의 열과 엔진 객체의 칸은 짝이다 — 한쪽만 더하면 값이 말없이 버려지거나 늘 빈 칸이 된다.

    열마다 서로 다른 표시 값을 넣은 행을 실제 길(Catalog · OptionCatalog)로 객체로 만들어 본다.
    기어의 웜 · 베벨에만 있는 열은 어느 한쪽이 실으면 된다."""
    assert set(BUILT) | {"Flanges"} == {s.name for s in SIZING.sheets}, "새 시트는 BUILT에 넣거나, 객체로 만들지 않는 까닭을 적는다"
    tables = {s.name: [_marked(s)] for s in SIZING.sheets}
    tables["GearboxRanges"] = [_marked(GEARBOX_RANGES, kind, gear_type=kind) for kind in GEAR_TYPES]
    tables["Gearboxes"] = [_marked(GEARBOXES, kind) for kind in GEAR_TYPES]
    cat, opts = Catalog(tables), OptionCatalog(tables)

    dropped, unfed = [], []
    for name, built in BUILT.items():
        objects = list(built(cat, opts))
        assert len(objects) == len(tables[name]), f"{name}: 표시 행이 객체가 되지 않았다"
        cells = [cell for o in objects for cell in _cells(o)]
        carried = {v for _, v in cells if isinstance(v, str)}
        dropped += [f"{name}.{c.key} ({type(objects[0]).__name__})" for c in SHEETS[name].columns
                    if not any(row[c.key] in carried for row in tables[name])]
        unfed += [f"{where} ({name})" for where, v in cells if v is None]
    assert not dropped, "객체에 실리지 않는 열 — 괄호 안 클래스(sizing/domain)에 같은 이름의 칸을 더한다: " + ", ".join(dropped)
    assert not unfed, ("값을 주는 열이 없는 칸 — 괄호 안 시트(sizing/master/schema.py)에 같은 이름의 열을 더하거나 "
                       "from_row에서 넘긴다: " + ", ".join(sorted(set(unfed))))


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
