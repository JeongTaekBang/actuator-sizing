"""원본 세 파일의 무결성 점검 — 스키마 선언(sizing/master/schema.py)에서 끌어낸다. 값 규칙 · 채울 곳별 빈 칸도 본다.

시트 하나 안의 점검(열 머리 · 형 · 허용값 · 키)은 reader.py가 한다. 여기서는 시트 · 원본 사이와 값 사이를 본다.
- **참조**(Ref · RowRef): 값이 가리키는 시트 열에 있어야 한다. 수준은 `level_of` 한 곳에서 정한다 —
  같은 원본 안의 자식 → 부모(part) · 짝(assoc) 관계가 끊기면 **오류**([Match]를 막는다), 기준표 찾기(lookup) ·
  다른 원본으로 가는 관계는 **경고**. 오타 하나가 조용히 "후보 없음"이 되지 않게 한다.
- **거꾸로 덮기**(Cover): 속도 · 기어마다 가격 행이 있어야 한다 — 경고.
- **Overrides**: 자식 시트가 물려받는 열만, 있는 행만, 값을 적어 덮는다 — 어기면 **오류**. 부모와 같은 값이면 경고.
- **출처**: 값이 든 행에 source가 비었으면 경고.
- **값 규칙**: 정격 ≤ 최대 토크, kW가 크면 토크 · 가격도 크거나 같다, 기어 MA < 비, 최대 입력 × MA ≈ 최대 출력,
  웜 Turns to close ≈ 비 ÷ 4, 베벨 TW ≥ KEY, 기어 배율 ≥ 1, 가격 > 0 — 경고.
- **구성 규칙**: 옵션 전압이 있는 계열이 있으면 OptionRules에 supply=option 규칙이 있어야 한다 — 경고.
- **빈 칸** = 미확인. 열마다 적은 채울 곳(NOAH 기술 · NOAH 영업 · 삼보 · RCK 내부)으로 센다. N/A는 세지 않는다.
  물려받는 값은 값을 든 층에서 한 번만 센다.

읽기 오류가 있는 원본은 점검하지 않는다(빈 표로 보면 모든 참조가 끊긴 것으로 나온다). 그 원본을 가리키는 참조도 건너뛴다.
"""

from __future__ import annotations

from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from typing import Any

from sizing.domain.values import NA, known, row_key, text_of
from sizing.master import schema
from sizing.master.reader import Issue, LoadedWorkbook

ERROR, WARN = "오류", "경고"
WORM_TTC_TOL = 0.02   # 웜 Turns to close ≈ 비 ÷ 4 (90°)
IO_TOL = 0.02         # 최대 입력 × MA ≈ 최대 출력 (삼보는 입력 = 출력 ÷ MA로 인쇄한다)
SHOWN = 12  # 묶은 경고 한 줄에 보이는 행 수


def level_of(ref: schema.Ref | schema.RowRef, same_book: bool) -> str:
    """관계 점검 수준 — 한 곳에서 정한다."""
    return ERROR if same_book and ref.kind in ("part", "assoc") else WARN


@dataclass
class BlankCells:
    sheet: str
    column: str
    count: int
    keys: list[str] = field(default_factory=list)  # 빈 칸이 있는 행의 키 (앞 몇 개)


@dataclass
class BlankGroup:
    provider: str
    count: int
    cells: list[BlankCells]


def _num(v: Any) -> float | None:
    return float(v) if known(v) and isinstance(v, (int, float)) else None


def key_of(sheet: schema.Sheet, row: Mapping[str, Any]) -> str:
    """행 키 글자 (Overrides.row_key 꼴)."""
    return row_key(*(row[k] for k in sheet.key))


def _items(v: Any) -> tuple:
    if not known(v):
        return ()
    return v if isinstance(v, tuple) else (v,)


class _Master:
    """읽기 오류 없는 원본들의 시트를 이름으로 꺼내고, 점검 결과를 원본마다 모은다."""

    def __init__(self, books: Mapping[str, LoadedWorkbook]) -> None:
        self.books = {n: lw for n, lw in books.items() if not lw.errors}
        self.where: dict[str, tuple[str, schema.Sheet]] = {}
        for name, lw in self.books.items():
            for s in lw.book.sheets:
                self.where[s.name] = (name, s)
        self.issues: dict[str, list[Issue]] = {n: [] for n in self.books}

    def rows(self, sheet: str) -> list[tuple[int, dict[str, Any]]]:
        if sheet not in self.where:
            return []
        t = self.books[self.where[sheet][0]].tables[sheet]
        return list(zip(t.row_numbers, t.rows))

    def has(self, sheet: str) -> bool:
        return sheet in self.where

    def values(self, target: str) -> set | None:
        """'Sheet.column'의 값 모음 (목록 칸은 항목마다). 그 시트를 못 읽었으면 None."""
        sheet, col = target.split(".")
        if not self.has(sheet):
            return None
        return {x for _, r in self.rows(sheet) for x in _items(r.get(col))}

    def add(self, level: str, sheet: str, row: int | None, column: str | None, message: str) -> None:
        self.issues[self.where[sheet][0]].append(Issue(level, sheet, row, column, message))


# ── 참조 · 거꾸로 덮기 ───────────────────────────────────────────
def _references(m: _Master) -> None:
    for sheet_name, (book, sheet) in m.where.items():
        failed_rows: set[int] = set()
        for col in sheet.columns:
            ref = col.ref
            if ref is None:
                continue
            pools = [m.values(t) for t in ref.targets]
            if any(p is None for p in pools):
                continue
            allowed = set(ref.allow).union(*pools)
            same = all(m.where[t.split(".")[0]][0] == book for t in ref.targets)
            level = level_of(ref, same)
            missing: dict[str, list[tuple[int, str]]] = defaultdict(list)
            for n, r in m.rows(sheet_name):
                for v in _items(r.get(col.key)):
                    if v not in allowed:
                        missing[text_of(v)].append((n, key_of(sheet, r)))
                        failed_rows.add(n)
            where = " · ".join(ref.targets)
            for v, hits in missing.items():
                if level == ERROR:
                    for n, _ in hits:
                        m.add(ERROR, sheet_name, n, col.key, f"'{v}'이 {where}에 없다 — 이름이 틀렸거나 그 행이 빠졌다")
                else:
                    keys = [k for _, k in hits]
                    m.add(WARN, sheet_name, hits[0][0] if len(hits) == 1 else None, col.key,
                          f"'{v}'이 {where}에 없다 — {len(keys)}행: {', '.join(keys[:SHOWN])}" + (" …" if len(keys) > SHOWN else ""))
        for rr in sheet.row_refs:
            if not m.has(rr.target):
                continue
            target_book = m.where[rr.target][0]
            pool = {tuple(r.get(c) for c in rr.target_columns) for _, r in m.rows(rr.target)}
            for n, r in m.rows(sheet_name):
                if n in failed_rows:
                    continue  # 한 열 참조에서 이미 알렸다
                if tuple(r.get(c) for c in rr.columns) not in pool:
                    desc = " ".join(text_of(r.get(c)) for c in rr.columns)
                    m.add(level_of(rr, target_book == book), sheet_name, n, rr.columns[-1],
                          f"{desc} 행이 {rr.target}에 없다")
        for cover in sheet.covers:
            if not m.has(cover.source):
                continue
            src_sheet = m.where[cover.source][1]
            have = {tuple(r.get(c) for c in cover.columns) for _, r in m.rows(sheet_name)}
            need = []
            for _, r in m.rows(cover.source):
                k = tuple(r.get(c) for c in cover.columns)
                if k not in have and k not in need:
                    need.append(k)
            if need:
                provider = next((c.provider for c in sheet.columns if c.provider), "")

                def show(k: tuple) -> str:
                    return " ".join(text_of(v) + (f" {src_sheet.column(c).unit}" if src_sheet.column(c).unit else "")
                                    for c, v in zip(cover.columns, k))
                m.add(WARN, sheet_name, None, None, f"{sheet_name} 행이 없는 {cover.what} {len(need)}개: "
                      + ", ".join(show(k) for k in need) + (f" ({provider})" if provider else ""))


# ── Overrides · 출처 ─────────────────────────────────────────────
def _parent_value(m: _Master, sheet: schema.Sheet, row: Mapping[str, Any], column: str,
                  overrides: Mapping[tuple[str, str, str], Any]) -> Any:
    """자식 행이 덮기 전에 물려받는 값 — 부모 행(부모의 Overrides 포함)에서 찾는다. 모르면 None."""
    if sheet.parent is None or not m.has(sheet.parent.sheet):
        return None
    parent = m.where[sheet.parent.sheet][1]
    prow = next((r for _, r in m.rows(parent.name) if r.get(parent.key[0]) == row.get(sheet.parent.column)), None)
    if prow is None:
        return None
    k = (parent.name, key_of(parent, prow), column)
    if k in overrides:
        return overrides[k]
    if column in parent.keys:
        return prow.get(column)
    return _parent_value(m, parent, prow, column, overrides)


def _overrides(m: _Master) -> None:
    if not m.has(schema.OVERRIDES.name):
        return
    defined = {s.name for b in schema.WORKBOOKS for s in b.sheets}
    given = {(r.get("sheet"), str(r.get("row_key")), r.get("column")): r.get("value") for _, r in m.rows(schema.OVERRIDES.name)}
    for n, r in m.rows(schema.OVERRIDES.name):
        name, key, col, value = r.get("sheet"), str(r.get("row_key")), r.get("column"), r.get("value")

        def error(column: str, message: str) -> None:
            m.add(ERROR, schema.OVERRIDES.name, n, column, message)

        if not m.has(name):
            if name not in defined:  # 정의에 있는데 그 원본을 못 읽었으면 건너뛴다
                error("sheet", f"시트 '{name}'이 없다")
            continue
        sheet = m.where[name][1]
        if sheet.parent is None:
            error("sheet", f"{name}은 물려받는 시트가 아니다 — 값은 그 시트에 바로 적는다")
            continue
        inherits = schema.inherited(sheet)
        if col not in inherits:
            error("column", f"{name}이 물려받는 열이 아니다 — 물려받는 열: {', '.join(inherits)}")
            continue
        target = next((x for _, x in m.rows(name) if key_of(sheet, x) == key), None)
        if target is None:
            error("row_key", f"{name}에 행 '{key}'이 없다")
            continue
        if value is None:
            error("value", "값이 비었다 — 덮을 값을 적는다(모르면 Overrides에 두지 않는다)")
            continue
        parent_value = _parent_value(m, sheet, target, col, {k: v for k, v in given.items() if k != (name, key, col)})
        if parent_value is not None and parent_value == value:
            m.add(WARN, schema.OVERRIDES.name, n, "value", f"{name} {key} {col}: 부모 값과 같다 — 지워도 된다")


def _sources(m: _Master) -> None:
    for sheet_name, (_, sheet) in m.where.items():
        if "source" not in sheet.keys:
            continue
        values = [c.key for c in sheet.columns if c.use not in ("key", "meta")]
        for n, r in m.rows(sheet_name):
            if r.get("source") is None and (not values or any(known(r.get(c)) for c in values)):
                m.add(WARN, sheet_name, n, "source", f"{key_of(sheet, r)}: 출처가 비었다 — 문서 · 쪽을 적는다")


# ── 값 규칙 · 구성 규칙 ─────────────────────────────────────────
def _values(m: _Master) -> None:
    by_speed: dict[tuple, list[tuple[float, float, int]]] = defaultdict(list)
    for n, r in m.rows("ActuatorSpeeds"):
        mx, rt = _num(r.get("max_torque_nm")), _num(r.get("rated_torque_nm"))
        if mx is not None and rt is not None and rt > mx:
            m.add(WARN, "ActuatorSpeeds", n, "rated_torque_nm", f"정격 {rt:g} > 최대 {mx:g} N·m")
        if mx is not None:
            by_speed[(r["size"], r["phase"], r["frequency_hz"], r["rpm"])].append((r["motor_kw"], mx, n))
    for (size, _phase, hz, rpm), v in by_speed.items():
        v.sort()
        for (kw1, t1, _), (kw2, t2, n2) in zip(v, v[1:]):
            if t2 < t1:
                m.add(WARN, "ActuatorSpeeds", n2, "max_torque_nm",
                      f"{size} {rpm:g} rpm {hz} Hz: {kw2:g} kW 토크 {t2:g} < {kw1:g} kW 토크 {t1:g} N·m")
    for sheet in ("WormGearboxes", "BevelGearboxes"):
        for n, g in m.rows(sheet):
            ratio, ma = _num(g.get("ratio")), _num(g.get("mech_advantage"))
            g_in, g_out = _num(g.get("max_input_torque_nm")), _num(g.get("max_output_torque_nm"))
            name = g["gearbox"]
            if ratio and ma and ma >= ratio:
                m.add(WARN, sheet, n, "mech_advantage", f"{name}: MA {ma:g} ≥ 비 {ratio:g} (효율이 1 이상)")
            if g_in and ma and g_out and abs(g_in * ma / g_out - 1) > IO_TOL:
                m.add(WARN, sheet, n, "max_input_torque_nm",
                      f"{name}: 최대 입력 {g_in:g} × MA {ma:g} = {g_in * ma:.0f} ≠ 최대 출력 {g_out:g} N·m (±{IO_TOL:.0%} 밖)")
            ttc = _num(g.get("turns_to_close"))
            if ratio and ttc and abs(ttc / (ratio / 4) - 1) > WORM_TTC_TOL:
                m.add(WARN, sheet, n, "turns_to_close",
                      f"{name}: Turns to close {ttc:g} ≠ 비 {ratio:g} ÷ 4 = {ratio / 4:g} (±{WORM_TTC_TOL:.0%} 밖)")
            tw, bore = _num(g.get("stem_max_mm")), _num(g.get("bore_max_mm"))
            if tw is not None and bore is not None and tw < bore:
                m.add(WARN, sheet, n, "stem_max_mm", f"{name}: TW {tw:g} < KEY {bore:g} mm")
    by_size: dict[str, list[tuple[float, float, int]]] = defaultdict(list)
    for n, r in m.rows("ActuatorPrices"):
        p = _num(r.get("price_krw"))
        if p is not None:
            by_size[r["size"]].append((r["motor_kw"], p, n))
    for size, v in by_size.items():
        v.sort()
        for (kw1, p1, _), (kw2, p2, n2) in zip(v, v[1:]):
            if p2 < p1:
                m.add(WARN, "ActuatorPrices", n2, "price_krw", f"{size}: {kw2:g} kW {p2:,.0f}원 < {kw1:g} kW {p1:,.0f}원")
    for n, r in m.rows("GearboxPrices"):
        mk = _num(r.get("markup"))
        if mk is not None and mk < 1:
            m.add(WARN, "GearboxPrices", n, "markup", f"{r['gearbox']}: 배율 {mk:g} < 1")
    for sheet, col in (("ActuatorPrices", "price_krw"), ("OptionPrices", "price_krw"), ("GearboxPrices", "cost_krw")):
        for n, r in m.rows(sheet):
            p = _num(r.get(col))
            if p is not None and p <= 0:
                m.add(WARN, sheet, n, col, f"가격 {p:g} ≤ 0")


def _configuration_rules(m: _Master) -> None:
    if not (m.has("ActuatorRanges") and m.has("OptionRules")):
        return
    optional = [r["range"] for _, r in m.rows("ActuatorRanges") if _items(r.get("volts_option"))]
    if optional and not any(r.get("when") == "supply=option" for _, r in m.rows("OptionRules")):
        m.add(WARN, "OptionRules", None, "when", f"옵션 전압이 있는 계열({', '.join(optional[:SHOWN])})에 "
              "붙일 옵션 규칙(supply=option)이 없다 — Product options 기본값에서 빠진다")


def check(books: Mapping[str, LoadedWorkbook]) -> dict[str, list[Issue]]:
    """원본 이름(sizing · configuration · prices) → 더할 오류 · 경고. 읽기 오류가 있는 원본은 건너뛴다."""
    m = _Master(books)
    _references(m)
    _overrides(m)
    _sources(m)
    _values(m)
    _configuration_rules(m)
    return m.issues


def blanks(loaded: Iterable[LoadedWorkbook], sample: int = 5) -> list[BlankGroup]:
    """채울 곳별 빈 칸(미확인). 계산 · 점검 · 가격 열만 센다 — 키 · 표시 · 출처 열과 N/A는 세지 않는다."""
    groups: dict[str, list[BlankCells]] = defaultdict(list)
    for lw in loaded:
        for sheet in lw.book.sheets:
            rows = lw.tables[sheet.name].rows
            for col in sheet.columns:
                if col.use not in ("calc", "check", "price") or not col.provider:
                    continue
                empty = [r for r in rows if r.get(col.key) is None]
                if empty:
                    groups[col.provider].append(BlankCells(sheet.name, col.key, len(empty),
                                                           [key_of(sheet, r) for r in empty[:sample]]))
    order = {p: i for i, p in enumerate(schema.PROVIDERS)}
    return [BlankGroup(p, sum(c.count for c in cells), sorted(cells, key=lambda c: -c.count))
            for p, cells in sorted(groups.items(), key=lambda kv: order.get(kv[0], 99))]


__all__ = ["ERROR", "WARN", "BlankCells", "BlankGroup", "blanks", "check", "key_of", "level_of", "NA"]
