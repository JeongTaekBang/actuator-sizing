"""원본 두 파일의 무결성 점검 — 스키마에 선언한 관계(sizing/master/schema.py)와 표 사이 · 값 사이 규칙. 빈 칸(미확인)도 센다.

시트 하나 안의 점검(열 머리 · 형 · 허용값 · 키)은 reader.py가 한다. 여기서는 시트 · 원본 사이와 값 사이를 본다.
- **관계**(Column.ref): 값이 가리키는 시트 열에 있어야 한다. 부모 행이 없는 자식 행은 **오류**([Match]를 막는다 — 오타 하나가
  조용히 "후보 없음"이 되지 않게), 기준표 · 가격처럼 나중에 채워질 수 있는 것은 **경고**. 수준은 스키마의 `Ref.must`가 정한다.
  부모를 가리키는 칸이 빈 자식 행도 **오류**다(그 행은 말없이 후보에서 빠진다).
- **값의 범위**(열 정의의 `above` · `at_least` — rpm · kW · 토크 · 한도 · 치수 · 무게 · 기어 비 · MA · 고객 배수 …): 0 이하(스템 · 보어
  최소는 0 미만)면 **오류** — 나눗셈이 깨지거나 그 행이 무엇이든 통과 · 탈락하고, 결과물에 0이 실제 값으로 실린다. 없는 값은 N/A,
  모르는 값은 빈 칸으로 적는다. 한 행의 최소 > 최대(시트 정의의 `ordered` — 스템 · 보어 · 주위온도)도 **오류**다.
- **목록 칸의 항목**(열 정의의 `allowed` · `number_items`): 전압 항목은 숫자, 상 · 주파수 항목은 허용값이어야 한다 — 아니면
  **오류**(`380,440`처럼 쉼표로 나눈 칸).
- **계열의 회전 형식**: 엔진은 Multi-turn 액추에이터만 다룬다(직결 · 기어 입력). 그 밖의 형식 · 빈 칸인 계열은 후보가 되지 않는다 — 경고.
- **모델 행**: 크기마다 모델 행(Actuators)이 있어야 한다 — 없으면 그 크기는 후보가 되지 않는다. 경고.
- **가격 행**: 토크표의 (크기, kW)마다 · 기어마다 · 옵션마다 가격 행이 있어야 하고, 가격 행의 (크기, kW)는 토크표에 있어야 한다 — 경고.
  고객 배수 표에 기본(`*`) 행이 없어도 경고다(이름이 없는 고객의 단가가 미확인이 된다).
- **기어 종류**: 그 종류에 없는 값(웜의 추력 · 스템, 베벨의 연장형 부시 보어)은 `N/A`로 적는다 — 빈 칸이면 경고.
- **값 규칙**: 정격 ≤ 최대 토크, kW가 크면 토크 · 가격도 크거나 같다, 기어 MA < 비, 최대 입력 × MA ≈ 최대 출력,
  베벨 TW ≥ KEY, 웜 연장형 부시 ≤ 일반 부시, 기어 배율 ≥ 1, 가격 > 0 — 경고.
- **옵션 전압**: 옵션 전압이 있는 계열이 있으면 그 전압에 붙는 옵션(Options.added_when = supply=option)이 있어야 한다 — 경고.
- **빈 칸** = 미확인. 시트 · 열별로 세고, 그 열을 어디에 쓰는지(열 정의의 `use` — 판정 · 표시만 · 읽지 않음)를 같이 낸다.
  키 열 · 설명 열과 N/A는 세지 않는다.

읽기 오류가 있는 원본은 점검하지 않는다(빈 표로 보면 모든 관계가 끊긴 것으로 나온다). 그 원본을 가리키는 관계도 건너뛴다.
"""

from __future__ import annotations

import math
from collections import defaultdict
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from typing import Any

from sizing.domain.catalog import GEARBOX_TYPES
from sizing.domain.matching import MULTI_TURN
from sizing.domain.values import known, text_of
from sizing.master import schema
from sizing.master.reader import Issue, LoadedWorkbook

ERROR, WARN = "오류", "경고"
IO_TOL = 0.02        # 최대 입력 × MA ≈ 최대 출력 (삼보는 입력 = 출력 ÷ MA로 인쇄한다)
SHOWN = 12  # 묶은 경고 한 줄에 보이는 행 수


@dataclass
class BlankCells:
    sheet: str
    column: str
    count: int
    keys: list[str] = field(default_factory=list)  # 빈 칸이 있는 행의 키 (앞 몇 개)
    use: str = schema.RULE  # 그 열을 어디에 쓰는가 (schema.Column.use) — 판정 · 표시만 · 읽지 않음


def _num(v: Any) -> float | None:
    return float(v) if known(v) and isinstance(v, (int, float)) else None


def key_of(sheet: schema.Sheet, row: Mapping[str, Any]) -> str:
    """행 키 글자 — 키 값을 |로 잇는다 (예: 'MA04|F30')."""
    return "|".join(text_of(row[k]) for k in sheet.key)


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

    def has(self, *sheets: str) -> bool:
        return all(s in self.where for s in sheets)

    def values(self, target: str) -> set | None:
        """'Sheet.column'의 값 모음 (목록 칸은 항목마다). 그 시트를 못 읽었으면 None."""
        sheet, col = target.split(".")
        if not self.has(sheet):
            return None
        return {x for _, r in self.rows(sheet) for x in _items(r.get(col))}

    def add(self, level: str, sheet: str, row: int | None, column: str | None, message: str) -> None:
        self.issues[self.where[sheet][0]].append(Issue(level, sheet, row, column, message))


# ── 관계 ─────────────────────────────────────────────────────────
def _references(m: _Master) -> None:
    for sheet_name, (_, sheet) in m.where.items():
        for col in sheet.columns:
            ref = col.ref
            if ref is None:
                continue
            pools = [m.values(t) for t in ref.targets]
            if any(p is None for p in pools):
                continue
            allowed = set(ref.allow).union(*pools)
            missing: dict[str, list[tuple[int, str]]] = defaultdict(list)
            for n, r in m.rows(sheet_name):
                if ref.must and not known(r.get(col.key)) and col.key not in sheet.key:   # 키 열이 빈 것은 reader가 알린다
                    m.add(ERROR, sheet_name, n, col.key, f"{key_of(sheet, r)}: 참조할 {' · '.join(ref.targets)} 값이 빈 칸 — "
                          "이 행은 후보에서 제외")
                for v in _items(r.get(col.key)):
                    if v not in allowed:
                        missing[text_of(v)].append((n, key_of(sheet, r)))
            where = " · ".join(ref.targets)
            for v, hits in missing.items():
                if ref.must:
                    for n, _ in hits:
                        m.add(ERROR, sheet_name, n, col.key, f"'{v}': {where}에 없음 — 이름이 틀렸거나 그 행이 없음")
                else:
                    keys = [k for _, k in hits]
                    m.add(WARN, sheet_name, hits[0][0] if len(hits) == 1 else None, col.key,
                          f"'{v}': {where}에 없음 — {len(keys)}행: {', '.join(keys[:SHOWN])}" + (" …" if len(keys) > SHOWN else ""))


# ── 표 사이 ──────────────────────────────────────────────────────
def _models(m: _Master) -> None:
    """크기마다 모델 행(Actuators)이 있는가 — 없으면 그 크기의 토크표 · 가격은 있어도 후보가 되지 않는다."""
    if not m.has("ActuatorSizes", "Actuators"):
        return
    modelled = {r["size"] for _, r in m.rows("Actuators")}
    need = [r["size"] for _, r in m.rows("ActuatorSizes") if r["size"] not in modelled]
    if need:
        m.add(WARN, "Actuators", None, None, f"Actuators 행(모델 = 크기 + 출력 플랜지)이 없는 크기 {len(need)}개: "
              + ", ".join(need) + " — 후보에서 제외")


def _price_rows(m: _Master) -> None:
    """토크표의 (크기, kW)마다 · 기어마다 가격 행이 있는가. 가격 행의 (크기, kW)가 토크표에 있는가."""
    if m.has("ActuatorPrices", "ActuatorSpeeds", "ActuatorSizes"):
        speeds = list(dict.fromkeys((r["size"], r["motor_kw"]) for _, r in m.rows("ActuatorSpeeds")))
        priced = {(r["size"], r["motor_kw"]) for _, r in m.rows("ActuatorPrices")}
        need = [k for k in speeds if k not in priced]
        if need:
            m.add(WARN, "ActuatorPrices", None, None, f"ActuatorPrices 행이 없는 액추에이터 {len(need)}개: "
                  + ", ".join(f"{size} {text_of(kw)} kW" for size, kw in need))
        sizes = m.values("ActuatorSizes.size")
        for n, r in m.rows("ActuatorPrices"):
            if r["size"] in sizes and (r["size"], r["motor_kw"]) not in speeds:   # 크기가 없는 행은 관계 점검이 알렸다
                m.add(WARN, "ActuatorPrices", n, "motor_kw", f"{r['size']} {text_of(r['motor_kw'])} 행이 ActuatorSpeeds에 없음")
    if m.has("GearboxPrices", "Gearboxes"):
        priced = {r["gearbox"] for _, r in m.rows("GearboxPrices")}
        need = [g["gearbox"] for _, g in m.rows("Gearboxes") if g["gearbox"] not in priced]
        if need:
            m.add(WARN, "GearboxPrices", None, None, f"GearboxPrices 행이 없는 기어박스 {len(need)}개: " + ", ".join(need))
    if m.has("OptionPrices", "Options"):
        priced = {r["option"] for _, r in m.rows("OptionPrices")}
        need = [o["option"] for _, o in m.rows("Options") if o["option"] not in priced]
        if need:
            m.add(WARN, "OptionPrices", None, None, f"OptionPrices 행이 없는 옵션 {len(need)}개: " + ", ".join(need)
                  + " — 그 옵션이 추가된 줄은 단가 미확인")
    if m.has("Customers") and not any(r["customer"] == "*" for _, r in m.rows("Customers")):
        m.add(WARN, "Customers", None, "customer", "기본 배수(*) 행 없음 — 이 표에 이름이 없는 고객의 단가는 미확인")


def _gear_types(m: _Master) -> None:
    """기어 종류는 계열이 정한다. 그 종류에 없는 값은 N/A로 적는다 — 빈 칸으로 두면 물을 것(미확인)으로 세어진다."""
    own = {cls.gear_type: cls.own_columns() for cls in GEARBOX_TYPES}
    kinds: dict[Any, Any] = {}
    for n, r in m.rows("GearboxRanges"):
        kinds[r["series"]] = r.get("gear_type")
        if not known(r.get("gear_type")):
            m.add(WARN, "GearboxRanges", n, "gear_type", f"{r['series']}: 종류 빈 칸 — 이 계열의 기어는 후보에서 제외")
    for n, g in m.rows("Gearboxes"):
        kind = kinds.get(g.get("series"))
        if kind not in own:
            continue  # 계열 행이 없거나(관계 점검이 알렸다) 종류가 비었다
        for col in (c for other, columns in own.items() if other != kind for c in columns):
            if g.get(col) is None:
                m.add(WARN, "Gearboxes", n, col, f"{g['gearbox']}: {kind} 기어에는 없는 값 — N/A로 입력")


# ── 값 규칙 ──────────────────────────────────────────────────────
def _limits(m: _Master) -> None:
    """값의 범위 — 열 정의의 above(보다 커야 한다) · at_least(이상이어야 한다), 시트 정의의 ordered(최소 ≤ 최대). 어기면 오류다.
    rpm 0은 작동시간 나눗셈을 깨고, 비 · MA · 토크 · 한도 · 배수 0은 틀린 판정 · 단가를 낸다. 0인 무게는 결과물에 실제 값으로 실린다."""
    for sheet_name, (_, sheet) in m.where.items():
        bounded = [c for c in sheet.columns if c.dtype == "number" and (c.above is not None or c.at_least is not None)]
        for n, r in m.rows(sheet_name):
            for col in bounded:
                v = _num(r.get(col.key))
                if v is None:
                    continue
                if col.above is not None and v <= col.above:
                    m.add(ERROR, sheet_name, n, col.key,
                          f"{key_of(sheet, r)}: {v:g} — {col.above:g}보다 커야 함 (없는 값은 N/A, 모르는 값은 빈 칸)")
                elif col.at_least is not None and v < col.at_least:
                    m.add(ERROR, sheet_name, n, col.key, f"{key_of(sheet, r)}: {v:g} — {col.at_least:g} 이상이어야 함")
            for low, high in sheet.ordered:
                a, b = _num(r.get(low)), _num(r.get(high))
                if a is not None and b is not None and a > b:
                    m.add(ERROR, sheet_name, n, low, f"{key_of(sheet, r)}: {low} {a:g} > {high} {b:g} — 최소가 최대보다 큼")


def _item_number(value: Any, above: float | None) -> float | None:
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) and (above is None or v > above) else None


def _list_items(m: _Master) -> None:
    """목록 칸의 항목 — 열 정의가 숫자라고 한 항목(전압)은 숫자, 허용값을 정한 항목(상 · 주파수)은 허용값. 어기면 오류다:
    틀리면 그 계열 전체가 "사양에 없다"로 떨어지거나 멈춘다."""
    for sheet_name, (_, sheet) in m.where.items():
        for col in (c for c in sheet.columns if c.dtype == "list" and (c.number_items or c.allowed)):
            for n, r in m.rows(sheet_name):
                values = _items(r.get(col.key))
                if col.number_items:
                    bad = [text_of(v) for v in values if _item_number(v, col.above) is None]
                    if bad:
                        what = "숫자가 아닌 항목" if col.above is None else f"{col.above:g}보다 큰 숫자가 아닌 항목"
                        m.add(ERROR, sheet_name, n, col.key, f"{key_of(sheet, r)}: {what}: {', '.join(bad)} — "
                              f"'{schema.LIST_SEP}'로 구분해 입력 (예: 380{schema.LIST_SEP}440)")
                else:
                    bad = [text_of(v) for v in values if v not in col.allowed]
                    if bad:
                        m.add(ERROR, sheet_name, n, col.key, f"{key_of(sheet, r)}: 허용값 아님: {', '.join(bad)} "
                              f"(허용: {', '.join(col.allowed)} — '{schema.LIST_SEP}'로 구분)")


def _turn_types(m: _Master) -> None:
    """엔진은 Multi-turn 액추에이터만 다룬다 — 밸브에 바로 달거나(Multi-turn 밸브) 기어 입력축을 돌린다(웜 · 베벨).
    그 밖의 형식 · 빈 칸인 계열의 모델은 후보가 되지 않는다(Matcher._models). 말없이 빠지지 않게 알린다."""
    for n, r in m.rows("ActuatorRanges"):
        kind = r.get("turn_type")
        if kind != MULTI_TURN:
            what = "회전 형식 빈 칸" if kind is None else f"회전 형식이 {text_of(kind)}"
            m.add(WARN, "ActuatorRanges", n, "turn_type", f"{r['range']}: {what} — 이 계열의 액추에이터는 후보에서 제외 "
                  f"({MULTI_TURN}만 지원)")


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
    for n, g in m.rows("Gearboxes"):
        ratio, ma = _num(g.get("ratio")), _num(g.get("mech_advantage"))
        g_in, g_out = _num(g.get("max_input_torque_nm")), _num(g.get("max_output_torque_nm"))
        name = g["gearbox"]
        if ratio and ma and ma >= ratio:
            m.add(WARN, "Gearboxes", n, "mech_advantage", f"{name}: MA {ma:g} ≥ 비 {ratio:g} (효율이 1 이상)")
        if g_in and ma and g_out and abs(g_in * ma / g_out - 1) > IO_TOL:
            m.add(WARN, "Gearboxes", n, "max_input_torque_nm",
                  f"{name}: 최대 입력 {g_in:g} × MA {ma:g} = {g_in * ma:.0f} ≠ 최대 출력 {g_out:g} N·m (±{IO_TOL:.0%} 밖)")
        tw, bore, extended = _num(g.get("stem_max_mm")), _num(g.get("bore_max_mm")), _num(g.get("bore_extended_max_mm"))
        if tw is not None and bore is not None and tw < bore:
            m.add(WARN, "Gearboxes", n, "stem_max_mm", f"{name}: TW {tw:g} < KEY {bore:g} mm")
        if extended is not None and bore is not None and extended > bore:
            m.add(WARN, "Gearboxes", n, "bore_extended_max_mm", f"{name}: 연장형 부시 {extended:g} > 일반 부시 {bore:g} mm")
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


def _option_voltage(m: _Master) -> None:
    if not m.has("ActuatorRanges", "Options"):
        return
    optional = [r["range"] for _, r in m.rows("ActuatorRanges") if _items(r.get("volts_option"))]
    if optional and not any(r.get("added_when") == "supply=option" for _, r in m.rows("Options")):
        m.add(WARN, "Options", None, "added_when", f"옵션 전압이 있는 계열({', '.join(optional[:SHOWN])})에 "
              "추가할 옵션(added_when = supply=option) 없음 — Product options 기본값에 포함되지 않음")


def check(books: Mapping[str, LoadedWorkbook]) -> dict[str, list[Issue]]:
    """원본 이름(sizing · prices) → 더할 오류 · 경고. 읽기 오류가 있는 원본은 건너뛴다."""
    m = _Master(books)
    _references(m)
    _models(m)
    _price_rows(m)
    _gear_types(m)
    _limits(m)
    _list_items(m)
    _turn_types(m)
    _values(m)
    _option_voltage(m)
    return m.issues


def blanks(loaded: Iterable[LoadedWorkbook], sample: int = 5) -> list[BlankCells]:
    """빈 칸(미확인) — 시트 · 열별, 그 열의 쓰임(use)과 함께. 키 열 · 설명 열과 N/A는 세지 않는다."""
    out: list[BlankCells] = []
    for lw in loaded:
        for sheet in lw.book.sheets:
            rows = lw.tables[sheet.name].rows
            for col in sheet.columns:
                if col.info or col.key in sheet.key:
                    continue
                empty = [r for r in rows if r.get(col.key) is None]
                if empty:
                    out.append(BlankCells(sheet.name, col.key, len(empty), [key_of(sheet, r) for r in empty[:sample]], col.use))
    return out


__all__ = ["ERROR", "WARN", "BlankCells", "blanks", "check", "key_of"]
