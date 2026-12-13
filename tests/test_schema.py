"""원본 엑셀 정의(sizing/master/schema.py)와 빈 양식 도구를 점검한다 — 평범한 표, 파일 2 · 시트 13."""

import ast
from collections.abc import Callable, Iterable, Iterator
from dataclasses import dataclass, fields, is_dataclass
from pathlib import Path
from typing import Any

import pytest
from openpyxl import load_workbook

from sizing.domain.catalog import (
    GEARBOX_RANGE_VALUES, GEARBOX_TYPES, RANGE_VALUES, SIZE_VALUES, ActuatorModel, Catalog, Gearbox,
)
from sizing.domain import requirement
from sizing.domain.configuration import TRIGGERS, OptionCatalog
from sizing.master import schema
from sizing.master.schema import (
    DISPLAY, FIRST_DATA_ROW, GEAR_TYPES, GEARBOX_RANGES, GEARBOXES, HEADER_ROW, LABEL_ROW, OPTION_TRIGGERS, PRICES, RULE, SIZING, UNREAD,
    WORKBOOKS, Column, Sheet,
)
from tools import make_master_templates

ROOT = Path(__file__).resolve().parents[1]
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


def test_values_the_input_can_ask_for_are_defined_once() -> None:
    """상 · 주파수 · 회전 형식의 허용값은 요구의 정의(requirement.py) 하나다 — 원본에만 있는 값(요구할 수 없는 상)이나
    요구에만 있는 값이 생기지 않는다. 계열의 회전 형식 이름(Multi-turn …)은 요구의 Turn type(Multi …)마다 하나씩이다."""
    ranges, speeds = SHEETS["ActuatorRanges"], SHEETS["ActuatorSpeeds"]
    assert ranges.column("phases").allowed is speeds.column("phase").allowed is requirement.PHASES
    assert ranges.column("frequencies").allowed is speeds.column("frequency_hz").allowed is requirement.FREQUENCIES
    assert tuple(requirement.RANGE_TURN_TYPES) == requirement.TURN_TYPES
    assert ranges.column("turn_type").allowed == tuple(requirement.RANGE_TURN_TYPES.values()) == ("Multi-turn", "Part-turn", "Linear")
    assert not {"PHASES", "FREQS"} & {n for n, v in vars(schema).items() if isinstance(v, tuple) and v is not requirement.PHASES}


# 시트 → 그 시트의 행으로 만든 엔진 객체.
BUILT: dict[str, Callable[[Catalog, OptionCatalog], Iterable[Any]]] = {
    "ActuatorRanges": lambda cat, opts: cat.ranges.values(),
    "ActuatorSizes": lambda cat, opts: cat.sizes.values(),
    "Actuators": lambda cat, opts: cat.models,
    "ActuatorSpeeds": lambda cat, opts: cat.speeds,
    "GearboxRanges": lambda cat, opts: cat.gearbox_ranges.values(),
    "Gearboxes": lambda cat, opts: cat.gearboxes.values(),
    "Flanges": lambda cat, opts: cat.flanges.values(),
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


def _cells(obj: Any, where: str = "", skip: frozenset[int] = frozenset()) -> Iterator[tuple[str, Any]]:
    """객체에 실린 값 하나하나 (어느 클래스의 어느 칸인지, 값) — 안에 든 객체 · 목록도 따라 들어간다.
    skip = 따라 들어가지 않을 객체(id) — 다른 시트의 행으로 만든 부모 객체의 칸은 그 시트에서 센다.
    빈 목록은 값을 받지 못한 칸이다(None) — 표시 행은 모든 열에 값이 있으므로, 비었다면 주는 열이 없는 것이다."""
    if id(obj) in skip:
        return
    if is_dataclass(obj):
        for f in fields(obj):
            yield from _cells(getattr(obj, f.name), f"{type(obj).__name__}.{f.name}", skip)
    elif isinstance(obj, (tuple, list)):
        if not obj:
            yield where, None
        for x in obj:
            yield from _cells(x, where, skip)
    else:
        yield where, obj


def _marked_tables() -> dict[str, list[dict[str, Any]]]:
    """시트마다 표시 값으로 채운 행 — 기어 계열 · 기어는 종류(웜 · 베벨)마다 한 행."""
    tables = {s.name: [_marked(s)] for s in SIZING.sheets}
    tables["GearboxRanges"] = [_marked(GEARBOX_RANGES, kind, gear_type=kind) for kind in GEAR_TYPES]
    tables["Gearboxes"] = [_marked(GEARBOXES, kind) for kind in GEAR_TYPES]
    return tables


def test_every_column_reaches_an_engine_object_and_every_field_has_a_column() -> None:
    """원본의 열과 엔진 객체의 칸은 짝이다 — 한쪽만 더하면 값이 말없이 버려지거나 늘 빈 칸이 된다.

    열마다 서로 다른 표시 값을 넣은 행을 실제 길(Catalog · OptionCatalog)로 객체로 만들어 본다.
    기어의 웜 · 베벨에만 있는 열은 어느 한쪽이 실으면 된다."""
    assert set(BUILT) == {s.name for s in SIZING.sheets}, "새 시트는 BUILT에 넣거나, 객체로 만들지 않는 까닭을 적는다"
    tables = _marked_tables()
    cat, opts = Catalog(tables), OptionCatalog(tables)

    dropped, unfed = [], []
    objects = {name: list(built(cat, opts)) for name, built in BUILT.items()}
    for name, made in objects.items():
        assert len(made) == len(tables[name]), f"{name}: 표시 행이 객체가 되지 않았다"
        others = frozenset(id(o) for other, rows in objects.items() if other != name for o in rows)
        carried = {v for o in made for _, v in _cells(o) if isinstance(v, str)}        # 부모 객체로 이어진 키 열도 실린 것이다
        classes = " · ".join(sorted({type(o).__name__ for o in made}))                  # 기어 열은 웜 · 베벨 어느 쪽이든 실으면 된다
        dropped += [f"{name}.{c.key} ({classes})" for c in SHEETS[name].columns
                    if not any(row[c.key] in carried for row in tables[name])]
        unfed += [f"{where} ({name})" for o in made for where, v in _cells(o, skip=others) if v is None]   # 제 칸만 센다
    assert not dropped, "객체에 실리지 않는 열 — 괄호 안 클래스(sizing/domain)에 같은 이름의 칸을 더한다: " + ", ".join(dropped)
    assert not unfed, ("값을 주는 열이 없는 칸 — 괄호 안 시트(sizing/master/schema.py)에 같은 이름의 열을 더하거나 "
                       "from_row에서 넘긴다: " + ", ".join(sorted(set(unfed))))


@dataclass(frozen=True)
class _Probe:
    name: Any
    items: tuple


def test_the_column_probe_counts_an_empty_list_as_unfed_and_leaves_parent_objects_to_their_own_sheet() -> None:
    """위 시험이 스스로 틀리지 않는다 — 빈 목록을 값을 받은 칸으로 보지 않고, 부모 객체의 빈 칸을 자식 시트의 탓으로 돌리지 않는다."""
    assert list(_cells(_Probe("S", ()))) == [("_Probe.name", "S"), ("_Probe.items", None)]
    parent = _Probe(None, ("a",))
    child = _Probe("child", (parent,))
    assert ("_Probe.name", None) in list(_cells(child))                                 # 따라 들어가면 부모의 빈 칸이 보인다
    assert list(_cells(child, skip=frozenset({id(parent)}))) == [("_Probe.name", "child")]


def test_a_field_never_hides_a_value_handed_down_from_the_parent_row() -> None:
    """모델 · 기어는 제 행에 없는 값을 부모 행(크기 · 계열)에서 넘겨받는다(`__getattr__` — 제 이름이 없을 때만 불린다).
    넘겨받는 이름과 같은 이름의 칸 · 속성을 제 클래스에 두면 그 길이 말없이 막혀, 부모 값 대신 제 빈 칸이 읽힌다.
    크기와 계열이 같은 이름의 값을 주면 크기 쪽이 계열 쪽을 가린다.
    하나는 일부러 겹친다: 기어의 종류(`gear_type`)는 계열 행의 값이 클래스를 고르므로 클래스의 값과 계열의 값이 늘 같다."""
    def own(cls: type) -> set[str]:
        return {f.name for f in fields(cls)} | {n for k in cls.__mro__ if k is not object for n in vars(k)}

    hidden = own(ActuatorModel) & (set(SIZE_VALUES) | set(RANGE_VALUES))
    assert not hidden, f"ActuatorModel의 칸 · 속성이 크기 · 계열에서 넘겨받는 값을 가린다: {sorted(hidden)}"
    for kind in (Gearbox, *GEARBOX_TYPES):
        hidden = own(kind) & set(GEARBOX_RANGE_VALUES) - {"gear_type"}
        assert not hidden, f"{kind.__name__}의 칸 · 속성이 기어 계열에서 넘겨받는 값을 가린다: {sorted(hidden)}"
    both = set(SIZE_VALUES) & set(RANGE_VALUES)
    assert not both, f"크기와 계열이 같은 이름의 값을 준다 — 크기 쪽이 계열 쪽을 가린다: {sorted(both)}"
    gearboxes = list(Catalog(_marked_tables()).gearboxes.values())
    assert [g.gear_type for g in gearboxes] == [g.gearbox_range.gear_type for g in gearboxes] == list(GEAR_TYPES)


@pytest.mark.parametrize("sheet", ALL_SHEETS, ids=lambda s: s.name)
def test_sheet_definition_is_consistent(sheet: Sheet) -> None:
    keys = sheet.keys
    assert len(keys) == len(set(keys)), "열 키가 겹친다"
    assert sheet.key and keys[:len(sheet.key)] == sheet.key, "키 열이 맨 앞에 있다"
    for col in sheet.columns:
        assert bool(col.allowed) if col.dtype == "enum" else (not col.allowed or col.dtype == "list"), \
            f"{col.key}: 허용값은 고르는 칸(enum)에 꼭, 목록 칸(list)에는 항목의 허용값으로만 있다"
        assert not (col.info and col.key in sheet.key), f"{col.key}: 키 열은 설명 열이 아니다"
        assert not col.number_items or col.dtype == "list", f"{col.key}: 숫자 항목은 목록 칸에만 있다"
        assert (col.above is None and col.at_least is None) or col.dtype == "number" or col.number_items, \
            f"{col.key}: 값의 범위는 숫자 칸 · 숫자 목록 칸에만 있다"
        assert col.use == RULE or not (col.info or col.key in sheet.key), f"{col.key}: 키 열 · 설명 열에는 쓰임을 따로 적지 않는다"
    for low, high in sheet.ordered:
        assert sheet.column(low).dtype == sheet.column(high).dtype == "number", f"{low} ≤ {high}: 숫자 칸끼리 비교한다"


def _names_read(folders: tuple[str, ...] = ("sizing", "app")) -> set[str]:
    """코드가 읽는 이름 — 속성으로 읽은 이름(`x.weight_kg`)과 글자 그대로 적은 이름(`r.get(\"weight_kg\")`).
    원본을 정의 · 점검하는 sizing/master는 보지 않는다(모든 열 이름이 거기 있다). 클래스의 칸 선언은 읽는 것이 아니다.
    이름을 지어서 읽는 곳(`getattr(self, f"hw_{kind}_ratio")`)은 잡지 못한다 — 그런 열은 쓰임을 RULE · DISPLAY로 적어 둔다."""
    names: set[str] = set()
    for folder in folders:
        for path in (ROOT / folder).rglob("*.py"):
            if path.parent == ROOT / "sizing" / "master":
                continue
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                if isinstance(node, ast.Attribute):
                    names.add(node.attr)
                elif isinstance(node, ast.Constant) and isinstance(node.value, str):
                    names.add(node.value)
    return names


def test_a_column_marked_unread_is_read_nowhere() -> None:
    """열의 쓰임(use)은 빈 칸을 나눠 세는 기준이다 — '지금 읽지 않는다'고 적은 열을 코드가 읽기 시작하면 그 표시를 고친다
    (판정에 쓰면 RULE, 결과에 보이기만 하면 DISPLAY). 읽지 않는 열 · 보이기만 하는 열이 무엇인지도 여기에 못박는다."""
    marked = {use: {f"{s.name}.{c.key}" for s in ALL_SHEETS for c in s.columns if c.use == use} for use in (DISPLAY, UNREAD)}
    assert marked[UNREAD] == {"ActuatorRanges.duty_rating", "ActuatorRanges.ip", "ActuatorRanges.ambient_min_c",
                              "ActuatorRanges.ambient_max_c", "ActuatorSizes.hw_side_diameter_mm", "ActuatorSizes.hw_top_diameter_mm",
                              "ActuatorSpeeds.rated_torque_nm", "GearboxRanges.ip", "Flanges.pcd_mm"}
    assert marked[DISPLAY] == {"ActuatorRanges.hw_standard", "ActuatorSizes.weight_kg", "ActuatorSizes.hw_side_ratio",
                               "ActuatorSizes.hw_top_ratio", "Gearboxes.weight_kg", "Meta.value"}
    read = _names_read()
    assert "max_torque_nm" in read and "thrust_max_kn" in read                       # 읽는 열은 잡힌다 (속성 · 글자)
    still_read = sorted(name for name in marked[UNREAD] if name.split(".")[1] in read)
    assert not still_read, f"읽지 않는다고 적은 열을 코드가 읽는다 — schema의 use를 고친다: {still_read}"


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
