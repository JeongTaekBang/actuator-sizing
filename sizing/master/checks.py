"""원본 두 엑셀의 무결성 점검 — DB의 외래 키 · 값 규칙 · 채울 곳별 빈 칸 (docs/DESIGN.md "0단계 화면" 점검 항목).

시트 하나 안의 점검(열 머리 · 형 · 허용값 · 키)은 reader.py가 한다. 여기서는 시트 사이와 값 사이를 본다.
- **오류** (불러오기를 막는다): 구성 모델 안의 끊긴 참조. 크기 · 계열 · 기어 · 옵션 이름이 상대 시트에 없다.
  오타 하나가 조용히 "후보 없음"이나 "가격 미확인"이 되지 않게 한다.
- **경고** (보이기만 한다)
  - 가격 → 구성 모델 참조, 가격 행이 없는 속도 · 기어. 값보다 가격이 먼저 들어온 정상 경우가 있다(MS).
  - 출처 칸에 Sources id가 없음, Conflicts가 가리키는 시트 · 열 · 행이 없음.
  - 값 규칙: 정격 ≤ 최대 토크, kW가 크면 토크 · 가격도 크거나 같다, 기어 MA < 비, 최대 입력 × MA ≈ 최대 출력,
    웜 Turns to close ≈ 비 ÷ 4, 베벨 TW ≥ KEY, 기어 배율 ≥ 1.
- **빈 칸** = 미확인. schema.py가 열마다 적은 채울 곳(NOAH 기술 · NOAH 영업 · 삼보 · RCK 내부)으로 센다. N/A는 세지 않는다.

읽기 오류가 있는 원본은 이 점검을 건너뛴다(빈 표로 보면 모든 참조가 끊긴 것으로 나온다).
"""

from __future__ import annotations

import fnmatch
import re
from collections import defaultdict
from collections.abc import Iterable
from dataclasses import dataclass, field
from typing import Any

from sizing.domain.values import known
from sizing.master import schema
from sizing.master.reader import Issue, LoadedWorkbook

ERROR, WARN = "오류", "경고"
WORM_TTC_TOL = 0.02   # 웜 Turns to close ≈ 비 ÷ 4 (90°): 카탈로그 2020의 NOAH 웜 32종은 모두 ±2% 안
IO_TOL = 0.02         # 최대 입력 × MA ≈ 최대 출력: 삼보는 입력 = 출력 ÷ MA로 인쇄했다 (55종 모두 ±1.1% 안)
USER_DECISION = "사용자"  # 출처가 문서가 아니라 사용자 결정인 칸 (예: "사용자 결정 2026-11-24 …")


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


class _Book:
    """한 원본의 표를 이름으로 꺼내고, 점검 결과를 그 원본에 모은다."""

    def __init__(self, loaded: LoadedWorkbook) -> None:
        self.loaded = loaded
        self.issues: list[Issue] = []

    def rows(self, sheet: str) -> list[tuple[int, dict[str, Any]]]:
        t = self.loaded.tables[sheet]
        return list(zip(t.row_numbers, t.rows))

    def keys(self, sheet: str, *cols: str) -> set:
        return {tuple(r[c] for c in cols) if len(cols) > 1 else r[cols[0]] for _, r in self.rows(sheet)}

    def add(self, level: str, sheet: str, row: int | None, column: str | None, message: str) -> None:
        self.issues.append(Issue(level, sheet, row, column, message))


def _num(v: Any) -> float | None:
    return float(v) if known(v) and isinstance(v, (int, float)) else None


def _row_key(sheet: schema.Sheet, row: dict[str, Any]) -> str:
    """Conflicts row_key 꼴 (키 값을 |로 잇는다, 500.0 → 500)."""
    return "|".join(str(int(v)) if isinstance(v, float) and v.is_integer() else str(v) for v in (row[k] for k in sheet.key))


# ── 참조 (외래 키) ──────────────────────────────────────────────
def _references(conf: _Book, prices: _Book | None) -> None:
    sizes, ranges = conf.keys("Actuators", "size"), conf.keys("ActuatorRanges", "range")
    gears, options = conf.keys("Gearboxes", "gearbox"), conf.keys("Options", "option")
    flanges = conf.keys("Flanges", "flange")

    def must(book: _Book, level: str, sheet: str, col: str, allowed: set, what: str) -> None:
        for n, r in book.rows(sheet):
            v = r.get(col)
            if known(v) and v not in allowed:
                book.add(level, sheet, n, col, f"'{v}'이 {what}에 없다 — 이름이 틀렸거나 그 행이 빠졌다")

    must(conf, ERROR, "Actuators", "range", ranges, "ActuatorRanges")
    must(conf, ERROR, "ActuatorSpeeds", "size", sizes, "Actuators")
    must(conf, ERROR, "Couplings", "owner", sizes | gears, "Actuators · Gearboxes")
    must(conf, ERROR, "ManualHandwheels", "size", sizes, "Actuators")
    must(conf, ERROR, "OptionAvailability", "size", sizes, "Actuators")
    must(conf, ERROR, "OptionAvailability", "option", options, "Options")
    must(conf, ERROR, "PowerSupplies", "range", ranges, "ActuatorRanges")
    must(conf, ERROR, "PowerSupplies", "option", options, "Options")
    for n, r in conf.rows("PowerSupplies"):
        if r.get("availability") == "옵션" and r.get("option") is None:
            conf.add(WARN, "PowerSupplies", n, "option", "옵션 전원인데 필요한 옵션이 비었다 — 구성 기본값 · 순위 가격에 빠진다")
    must(conf, ERROR, "Combinations", "actuator_size", sizes, "Actuators")
    must(conf, ERROR, "Combinations", "gearbox", gears, "Gearboxes")
    must(conf, WARN, "Couplings", "flange", flanges, "Flanges (한도 표)")
    for sheet, col in (("Actuators", "flanges"), ("Gearboxes", "output_flanges")):
        unknown: dict[str, list[str]] = defaultdict(list)          # 플랜지마다 한 줄로 묶는다
        for _, r in conf.rows(sheet):
            v = r.get(col)
            for f in (v if known(v) else ()):
                if f not in flanges:
                    unknown[f].append(_row_key(conf.loaded.book.sheet(sheet), r))
        for f, rows in unknown.items():
            conf.add(WARN, sheet, None, col, f"플랜지 '{f}'가 Flanges (한도 표)에 없다 — {len(rows)}행: {', '.join(rows)}")
    for n, r in conf.rows("Exclusions"):
        for col in ("when", "then_not"):
            expr = r.get(col)
            if isinstance(expr, str) and "=" in expr:
                kind, value = (s.strip() for s in expr.split("=", 1))
                if kind == "option" and value not in options:
                    conf.add(ERROR, "Exclusions", n, col, f"옵션 '{value}'이 Options에 없다 — 이 규칙이 아무것도 막지 못한다")

    if prices is None:
        return
    speeds = conf.keys("ActuatorSpeeds", "size", "motor_kw")
    no_size: dict[str, int] = defaultdict(int)
    priced_speeds = set()
    for n, r in prices.rows("ActuatorPrices"):
        size, kw = r.get("size"), r.get("motor_kw")
        priced_speeds.add((size, kw))
        if size not in sizes:
            no_size[size] += 1
        elif (size, kw) not in speeds:
            prices.add(WARN, "ActuatorPrices", n, "motor_kw", f"{size} {kw:g} kW 속도 행이 구성 모델(ActuatorSpeeds)에 없다")
    for size, count in no_size.items():
        prices.add(WARN, "ActuatorPrices", None, "size",
                   f"{size}: 가격 {count}행이 있는데 구성 모델(Actuators)에 크기가 없다 — 값이 아직 없거나 이름이 틀렸다")
    must(prices, WARN, "GearboxPrices", "gearbox", gears, "구성 모델 Gearboxes")
    must(prices, WARN, "OptionPrices", "option", options, "구성 모델 Options")
    must(prices, WARN, "OptionPrices", "size", sizes | {"*"}, "구성 모델 Actuators ('*' = 모두)")
    missing_speed = sorted({(s, kw) for s, kw in speeds if (s, kw) not in priced_speeds})
    if missing_speed:
        prices.add(WARN, "ActuatorPrices", None, None, f"가격 행이 없는 액추에이터 {len(missing_speed)}개: "
                   + ", ".join(f"{s} {kw:g} kW" for s, kw in missing_speed) + " (NOAH 영업)")
    priced_gears = prices.keys("GearboxPrices", "gearbox")
    missing_gear = [g for g in (r["gearbox"] for _, r in conf.rows("Gearboxes")) if g not in priced_gears]
    if missing_gear:
        prices.add(WARN, "GearboxPrices", None, None,
                   f"가격 행이 없는 기어 {len(missing_gear)}종: {', '.join(missing_gear)} (NOAH 영업)")


# ── 출처 · Conflicts ────────────────────────────────────────────
def _sources(conf: _Book, books: list[_Book]) -> None:
    ids = conf.keys("Sources", "source_id")
    for book in books:
        for sheet in book.loaded.book.sheets:
            for col in (k for k in sheet.keys if k.endswith("source")):
                for n, r in book.rows(sheet.name):
                    v = r.get(col)
                    if v is None:
                        book.add(WARN, sheet.name, n, col, "출처가 비었다 — Sources id + 쪽을 적는다")
                    elif isinstance(v, str) and not v.startswith(USER_DECISION) and not any(i in v for i in ids):
                        book.add(WARN, sheet.name, n, col, f"출처 '{v[:40]}'에 Sources id가 없다")
    sheets = {s.name: (s, b) for b in books for s in b.loaded.book.sheets}
    for n, r in conf.rows("Conflicts"):
        name, col, key = r.get("sheet"), r.get("column"), str(r.get("row_key"))
        if name not in sheets:
            conf.add(WARN, "Conflicts", n, "sheet", f"시트 '{name}'이 없다")
            continue
        sheet, book = sheets[name]
        if col != "*" and col not in sheet.keys:
            conf.add(WARN, "Conflicts", n, "column", f"{name}에 열 '{col}'이 없다")
        row_keys = [_row_key(sheet, x) for _, x in book.rows(name)]
        if key != "*" and not any(fnmatch.fnmatchcase(k, key) for k in row_keys):
            conf.add(WARN, "Conflicts", n, "row_key", f"{name}에 행 '{key}'이 없다")


# ── 값 규칙 ──────────────────────────────────────────────────────
def _values(conf: _Book, prices: _Book | None) -> None:
    by_speed: dict[tuple, list[tuple[float, float, int]]] = defaultdict(list)
    for n, r in conf.rows("ActuatorSpeeds"):
        mx, rt = _num(r.get("max_torque_nm")), _num(r.get("rated_torque_nm"))
        if mx is not None and rt is not None and rt > mx:
            conf.add(WARN, "ActuatorSpeeds", n, "rated_torque_nm", f"정격 {rt:g} > 최대 {mx:g} N·m")
        if mx is not None:
            by_speed[(r["size"], r["phase"], r["frequency_hz"], r["rpm"])].append((r["motor_kw"], mx, n))
    for (size, phase, hz, rpm), v in by_speed.items():
        v.sort()
        for (kw1, t1, _), (kw2, t2, n2) in zip(v, v[1:]):
            if t2 < t1:
                conf.add(WARN, "ActuatorSpeeds", n2, "max_torque_nm",
                         f"{size} {rpm:g} rpm {hz} Hz: {kw2:g} kW 토크 {t2:g} < {kw1:g} kW 토크 {t1:g} N·m")
    for n, g in conf.rows("Gearboxes"):
        ratio, ma = _num(g.get("ratio")), _num(g.get("mech_advantage"))
        g_in, g_out, ttc = _num(g.get("max_input_torque_nm")), _num(g.get("max_output_torque_nm")), _num(g.get("turns_to_close"))
        name = g["gearbox"]
        if ratio and ma and ma >= ratio:
            conf.add(WARN, "Gearboxes", n, "mech_advantage", f"{name}: MA {ma:g} ≥ 비 {ratio:g} (효율이 1 이상)")
        if g_in and ma and g_out and abs(g_in * ma / g_out - 1) > IO_TOL:
            conf.add(WARN, "Gearboxes", n, "max_input_torque_nm",
                     f"{name}: 최대 입력 {g_in:g} × MA {ma:g} = {g_in * ma:.0f} ≠ 최대 출력 {g_out:g} N·m (±{IO_TOL:.0%} 밖)")
        if g.get("gear_type") == "worm" and ratio and ttc and abs(ttc / (ratio / 4) - 1) > WORM_TTC_TOL:
            conf.add(WARN, "Gearboxes", n, "turns_to_close",
                     f"{name}: Turns to close {ttc:g} ≠ 비 {ratio:g} ÷ 4 = {ratio / 4:g} (±{WORM_TTC_TOL:.0%} 밖)")
        tw, key = _num(g.get("stem_max_mm")), _num(g.get("bore_max_mm"))
        if g.get("gear_type") == "bevel" and tw is not None and key is not None and tw < key:
            conf.add(WARN, "Gearboxes", n, "stem_max_mm", f"{name}: TW {tw:g} < KEY {key:g} mm")
    if prices is None:
        return
    by_size: dict[str, list[tuple[float, float, int]]] = defaultdict(list)
    for n, r in prices.rows("ActuatorPrices"):
        p = _num(r.get("price_krw"))
        if p is not None:
            by_size[r["size"]].append((r["motor_kw"], p, n))
    for size, v in by_size.items():
        v.sort()
        for (kw1, p1, _), (kw2, p2, n2) in zip(v, v[1:]):
            if p2 < p1:
                prices.add(WARN, "ActuatorPrices", n2, "price_krw", f"{size}: {kw2:g} kW {p2:,.0f}원 < {kw1:g} kW {p1:,.0f}원")
    for n, r in prices.rows("GearboxPrices"):
        m = _num(r.get("markup"))
        if m is not None and m < 1:
            prices.add(WARN, "GearboxPrices", n, "markup", f"{r['gearbox']}: 배율 {m:g} < 1")
    for sheet, col in (("ActuatorPrices", "price_krw"), ("OptionPrices", "price_krw"), ("GearboxPrices", "cost_krw")):
        for n, r in prices.rows(sheet):
            p = _num(r.get(col))
            if p is not None and p <= 0:
                prices.add(WARN, sheet, n, col, f"가격 {p:g} ≤ 0")


def check(conf: LoadedWorkbook, prices: LoadedWorkbook | None = None) -> dict[str, list[Issue]]:
    """원본 이름(configuration · prices) → 더할 오류 · 경고. 읽기 오류가 있는 원본은 그 원본만 건너뛴다 —
    가격 파일이 깨져도 구성 모델 점검(끊긴 참조 = 오류)은 한다 (리뷰 반영 2026-12-02)."""
    if conf.errors:
        return {}
    c = _Book(conf)
    p = _Book(prices) if prices is not None and not prices.errors else None
    books = [c] + ([p] if p else [])
    _references(c, p)
    _sources(c, books)
    _values(c, p)
    return {b.loaded.book.name: b.issues for b in books}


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
                                                           [_row_key(sheet, r) for r in empty[:sample]]))
    order = {p: i for i, p in enumerate(schema.PROVIDERS)}
    return [BlankGroup(p, sum(c.count for c in cells), sorted(cells, key=lambda c: -c.count))
            for p, cells in sorted(groups.items(), key=lambda kv: order.get(kv[0], 99))]
