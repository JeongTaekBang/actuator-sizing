"""저장소 어댑터 — 파일(CSV·엑셀·SQLite·JSON)을 도메인 객체로 바꾸는 일만 한다.

- CatalogRepository: data/catalog/*.csv → Catalog. 가격표는 PriceRepository에서 받는다.
  CSV는 모두 문자열로 읽고(`NA` 계열 코드와 `N/A`가 빈 값이 되지 않게), _schema.csv로 형을 바꾼다.
  빈 칸 = None(미확인), 'N/A' = NA(해당 없음).
- PriceRepository: data/pricing — ICO 스냅샷 + 보충표(ico_supplement.csv) → PriceBook, 고객 배수(customer_terms.csv).
- HistoryRepository: noah_data.db so_domestic(국내 판매) → SalesHistory. 읽기 전용으로 열고, 읽고, 바로 닫는다.
- ValveWorkbook: 밸브 데이터 엑셀 → 줄 기록(LineRecord). 읽기만 한다(엑셀은 밸브 데이터 입력에만 쓴다).
- ProjectStore: 앱 프로젝트 파일(JSON) — 일반 설정·밸브 줄·줄마다 결정. 결과 워크북은 새 파일로 쓴다.
"""
from __future__ import annotations

import csv
import datetime as _dt
import hashlib
import io
import json
import math
import os
import re
import sqlite3
import time
import zipfile
from contextlib import closing
from dataclasses import dataclass
from pathlib import Path

from .domain.actuator import (NA, Catalog, Conflict, EnclosureSpec, MABase, MultiTurnActuator, NAActuator,
                              PartTurnActuator, PowerOption, PriceBook, PriceEntry, SAActuator, known)
from .domain.gearbox import WormGearbox
from .domain.pricing import CustomerTerms, PastSale, SalesHistory
from .project_parse import LineRecord
from . import workbook_schema as W

ROOT = Path(__file__).resolve().parents[1]
CATALOG_DIR = ROOT / "data" / "catalog"
PRICING_DIR = ROOT / "data" / "pricing"


class CatalogError(Exception):
    pass


def read_csv(path: Path) -> list[dict[str, str]]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as e:
        raise CatalogError(f"[오류] {path.name}: UTF-8이 아니다. 엑셀에서 'CSV UTF-8'로 저장했는지 확인 ({e})")
    rows = list(csv.DictReader(io.StringIO(text, newline="")))
    return [{k: (v if v is not None else "").strip() for k, v in r.items()} for r in rows]


def sha256_file(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


@dataclass(frozen=True)
class SchemaCol:
    table: str
    column: str
    description: str
    dtype: str
    unit: str
    allowed: tuple[str, ...]
    use: str
    provider: str


class Schema:
    def __init__(self, rows: list[dict[str, str]]):
        self.cols: dict[str, dict[str, SchemaCol]] = {}
        for r in rows:
            c = SchemaCol(r["table"], r["column"], r["description"], r["dtype"], r["unit"],
                          tuple(x for x in r["allowed"].split("|") if x), r["use"], r["provider"])
            self.cols.setdefault(c.table, {})[c.column] = c

    def provider(self, table: str, column: str) -> str:
        c = self.cols.get(table, {}).get(column)
        return c.provider if c and c.provider != "—" else ""

    def convert(self, table: str, rows: list[dict[str, str]]) -> list[dict]:
        spec = self.cols.get(table)
        if spec is None:
            raise CatalogError(f"[오류] _schema.csv에 표 '{table}'이 없다")
        errors, out = [], []
        if rows:
            header = list(rows[0].keys())
            if set(header) != set(spec):
                errors.append(f"{table}: 열이 스키마와 다르다. 빠짐 {sorted(set(spec) - set(header))}, "
                              f"남음 {sorted(set(header) - set(spec))}")
        for i, r in enumerate(rows, start=2):
            t = {}
            for col, c in spec.items():
                v = r.get(col, "")
                try:
                    t[col] = self._value(v, c)
                except ValueError as e:
                    errors.append(f"{table} {i}행 {col}: {e}")
            out.append(t)
        if errors:
            raise CatalogError("[오류] 모델 정보 테이블 형식\n  " + "\n  ".join(errors))
        return out

    @staticmethod
    def _value(v: str, c: SchemaCol):
        if v == "":
            return None
        if v.upper() == "N/A":
            return v if c.use == "meta" else NA
        if c.dtype == "float":
            return float(v)
        if c.dtype == "int":
            return int(float(v))
        if c.dtype == "list":
            parts = tuple(x.strip() for x in v.split("|") if x.strip())
            return parts
        if c.dtype == "enum":
            if c.allowed and v not in c.allowed:
                raise ValueError(f"'{v}'는 허용값 {c.allowed}에 없다")
            return v
        return v


# ======================================================================  ③ 가격 테이블
class PriceRepository:
    """data/pricing — ICO 스냅샷(ico_<연도>.csv + .meta.json), 보충표, 고객 배수. 형 변환은 같은 _schema.csv를 따른다."""
    TABLES = ("ico_supplement", "customer_terms")

    def __init__(self, pricing_dir: Path = PRICING_DIR, year: int = 2026, schema: Schema | None = None):
        self.pricing_dir = Path(pricing_dir)
        self.year = year
        self.schema = schema or Schema(read_csv(CATALOG_DIR / "_schema.csv"))
        self._raw: dict[str, list[dict[str, str]]] | None = None
        self._book: tuple[PriceBook | None] | None = None

    def raw_tables(self) -> dict[str, list[dict[str, str]]]:
        if self._raw is None:
            self._raw = {t: (read_csv(p) if (p := self.pricing_dir / f"{t}.csv").exists() else [])
                         for t in self.TABLES}
        return self._raw

    def typed(self, table: str) -> list[dict]:
        return self.schema.convert(table, self.raw_tables()[table])

    def meta(self) -> dict | None:
        p = self.pricing_dir / f"ico_{self.year}.meta.json"
        return json.loads(p.read_text(encoding="utf-8")) if p.exists() else None

    def price_book(self) -> PriceBook | None:
        """한 번 읽고 기억한다(가격표는 세션 동안 바뀌지 않는다)."""
        if self._book is None:
            self._book = (self._read_book(),)
        return self._book[0]

    def _read_book(self) -> PriceBook | None:
        p = self.pricing_dir / f"ico_{self.year}.csv"
        if not p.exists():
            return None
        meta = self.meta()
        entries = {}
        for r in read_csv(p):
            price = float(r["price_krw"]) if r["price_krw"] else None
            entries[(r["model"], r["option"])] = PriceEntry(price, r["status"])
        # 보충표: ICO에 없는 키(MA 모델 × kW, MS, 기어박스). 빈 칸은 '요청'(NOAH 영업 회신 대기). ICO가 먼저다.
        for r in self.typed("ico_supplement"):
            k = r["key"]
            if (k, k) not in entries:
                price = r["price_krw"] if known(r["price_krw"]) else None
                entries[(k, k)] = PriceEntry(price, "BASE" if price else "요청")
        sup = self.pricing_dir / "ico_supplement.csv"
        return PriceBook(meta["name"], meta["currency"], meta["valid_to"], meta["source_sha256"], entries,
                         sha256_file(sup) if sup.exists() else "")

    def customer_terms(self) -> tuple[CustomerTerms, ...]:
        return tuple(CustomerTerms(r["customer"], r["multiplier"] if known(r["multiplier"]) else None,
                                   r["source"] or "", r["note"] or "") for r in self.typed("customer_terms"))


# ======================================================================  ② 모델 정보 테이블
class CatalogRepository:
    TABLES = ("actuator_na", "actuator_sa", "actuator_ma", "actuator_ma_base", "electrical", "options",
              "enclosure", "flanges", "aliases", "conflicts",
              "gearbox_worm")

    def __init__(self, catalog_dir: Path = CATALOG_DIR, prices: PriceRepository | None = None):
        self.catalog_dir = Path(catalog_dir)
        self.schema = Schema(read_csv(self.catalog_dir / "_schema.csv"))
        self.prices = prices if prices is not None else PriceRepository(schema=self.schema)
        self._raw: dict[str, list[dict[str, str]]] | None = None

    def raw_tables(self) -> dict[str, list[dict[str, str]]]:
        """문자열 그대로의 행 (독립 검증기와 빈 칸 보고서가 쓴다)."""
        if self._raw is None:
            self._raw = {t: read_csv(self.catalog_dir / f"{t}.csv") for t in self.TABLES}
        return self._raw

    def typed(self, table: str) -> list[dict]:
        return self.schema.convert(table, self.raw_tables()[table])

    def aliases(self) -> dict[str, str]:
        """다른 표기 → 대표 코드 (aliases.csv)."""
        return {r["alias"]: r["canonical"] for r in self.raw_tables()["aliases"]}

    # ------------------------------------------------------------------
    def load(self) -> Catalog:
        conflicts = self._conflicts()
        conf_cols: dict[tuple[str, str], set[str]] = {}
        for c in conflicts:
            if c.status != "open":
                continue
            for k in c.keys:
                conf_cols.setdefault((c.table, k), set()).update(c.columns)

        def conflicted(table, *keys) -> frozenset[str]:
            s = set(conf_cols.get((table, "*"), set()))
            for k in keys:
                s |= conf_cols.get((table, k), set())
            return frozenset(s)

        enc_by_code: dict[str, EnclosureSpec] = {}
        for r in self.typed("enclosure"):
            spec = EnclosureSpec(
                r["group"], _s(r["ip_std"]), r["ip_options"] or (), _s(r["ex_std"]), _s(r["ex_option"]),
                _s(r["ex_option_code"]), _n(r["ambient_min_c"]), _n(r["ambient_max_c"]),
                tuple(float(x) for x in (r["low_temp_options"] or ())), _n(r["modulating_torque_factor"]),
                r["source"], conflicted("enclosure", r["group"]))
            for code in r["codes"] or ():
                enc_by_code[code] = spec

        powers: dict[tuple[str, str], list[PowerOption]] = {}
        for r in self.typed("electrical"):
            powers.setdefault((r["code"], r["type"] or ""), []).append(PowerOption(
                r["voltage_v"], r["phase"], _s(r["available"]), _n(r["rated_current_a"]), r["source"]))

        options: dict[str, dict[str, str]] = {}
        for r in self.typed("options"):
            options.setdefault(r["code"], {})[r["option"]] = r["available"]

        def prov(table):
            return {col: self.schema.provider(table, col) for col in self.schema.cols.get(table, {})}

        part: list[PartTurnActuator] = []
        for r in self.typed("actuator_na"):
            flanges = tuple(x for x in (_s(r["flange_std"]),) + tuple(r["flange_alt"] or ()) if x)
            part.append(NAActuator(
                table="actuator_na", key=r["code"], code=r["code"], family="NA", weight_kg=_n(r["weight_kg"]),
                enclosure=enc_by_code.get(r["code"]), powers=tuple(powers.get((r["code"], ""), [])),
                options=options.get(r["code"], {}),
                sources={"torque": r["perf_source"], "mount": r["mount_source"] or ""},
                conflicted=conflicted("actuator_na", r["code"]), note=r["note"] or "", providers=prov("actuator_na"),
                torque_nm=r["torque_nm"], op_time_50hz_s=r["op_time_50hz_s"], op_time_60hz_s=r["op_time_60hz_s"],
                s4_pct=r["s4_pct"], flanges=flanges, stem_key_max_mm=r["stem_key_max_mm"],
                stem_square_max_mm=r["stem_square_max_mm"]))
        for r in self.typed("actuator_sa"):
            part.append(SAActuator(
                table="actuator_sa", key=f"{r['code']} {r['type']}", code=r["code"], family="SA",
                weight_kg=_n(r["weight_kg"]), enclosure=enc_by_code.get(r["code"]),
                powers=tuple(powers.get((r["code"], r["type"]), [])), options=options.get(r["code"], {}),
                sources={"torque": r["perf_source"], "mount": r["mount_source"] or ""},
                conflicted=conflicted("actuator_sa", f"{r['code']} {r['type']}", r["code"]), note=r["note"] or "",
                providers=prov("actuator_sa"), variant=r["type"], torque_nm=r["torque_nm"],
                op_time_50hz_s=r["op_time_50hz_s"], op_time_60hz_s=r["op_time_60hz_s"],
                flanges=tuple(r["flanges"] or ()), stem_key_max_mm=r["stem_key_max_mm"],
                stem_square_max_mm=r["stem_square_std_mm"],
                square_inserts_mm=tuple(float(x) for x in (r["stem_square_inserts_mm"] or ()))))

        bases: dict[str, list[MABase]] = {}
        for r in self.typed("actuator_ma_base"):
            bases.setdefault(r["model"], []).append(MABase(
                r["flange"], r["stem_key_max_mm"], r["stem_screw_max_mm"], r["base_max_torque_nm"],
                r["max_thrust_kn"], r["source"]))
        multi = []
        for r in self.typed("actuator_ma"):
            key = f"{r['model']} {r['motor_kw']:g}kW {r['hz']}Hz {r['rpm']:g}rpm"
            multi.append(MultiTurnActuator(
                table="actuator_ma", key=key, code=r["model"], family="MA", weight_kg=None,
                enclosure=enc_by_code.get(r["model"]), powers=tuple(powers.get((r["model"], ""), [])),
                options={}, sources={"torque": r["torque_source"],
                                     "mount": "; ".join(sorted({b.source for b in bases.get(r["model"], [])}))},
                conflicted=conflicted("actuator_ma", key, r["model"]), note=r["note"] or "",
                providers=prov("actuator_ma"), model=r["model"], motor_kw=r["motor_kw"], phase=r["phase"],
                hz=r["hz"], rpm=r["rpm"], max_torque_nm=r["max_torque_nm"], rated_torque_nm=r["rated_torque_nm"],
                bases=tuple(bases.get(r["model"], []))))

        worms = []
        for r in self.typed("gearbox_worm"):
            worms.append(WormGearbox(
                code=r["code"], sambo_model=r["sambo_model"] or "", ratio=_n(r["ratio"]),
                mech_advantage=_n(r["mech_advantage"]), max_input_nm=_n(r["max_input_nm"]),
                max_output_nm=_n(r["max_output_nm"]), turns_to_close=_n(r["turns_to_close"]),
                stem_bore_max_mm=_n(r["stem_bore_max_mm"]), stem_key=_s(r["stem_key"]), flange_std=_s(r["flange_std"]),
                flange_alt=tuple(r["flange_alt"] or ()), ip_std=_s(r["ip_std"]),
                sources={"torque": r["perf_source"] or "", "mount": r["mount_source"] or ""}, note=r["note"] or "",
                conflicted=conflicted("gearbox_worm", r["code"]), providers=prov("gearbox_worm")))

        providers = {(t, col): self.schema.provider(t, col) for t in self.schema.cols for col in self.schema.cols[t]}
        return Catalog(tuple(part), tuple(multi), tuple(conflicts), self.prices.price_book(), providers, tuple(worms))

    def _conflicts(self) -> list[Conflict]:
        out = []
        for r in self.typed("conflicts"):
            out.append(Conflict(r["table"], tuple(r["key"].split("|")), tuple(r["column"].split("|")),
                                r["value_a"] or "", r["source_a"] or "", r["value_b"] or "", r["source_b"] or "",
                                r["decide_by"] or "", r["status"] or "open", r["note"] or ""))
        return out


def _s(v):
    return v if isinstance(v, str) and v else None


def _n(v):
    return v if known(v) else None


# ======================================================================  과거 판매 (읽기 전용 DB)
DB_DEFAULT = ROOT.parent / "noah_data.db"       # <NOAH>\noah_data.db — 읽기만 한다 (CLAUDE.md 쓰기 범위)
DB_ENV = "ACTUATOR_SIZING_DB"                    # 다른 DB(시험)를 가리킨다. 빈 값이면 과거가를 끈다
EXCLUDED_SO_STATUSES = frozenset({"Cancelled", "Hold"})   # noahAutomation po_generator/config.py와 같다
# 제품군(OS name)이 스페어·서비스인 줄은 액추에이터 판매가 아니다 (예: 'Electric Spares' 부싱 별각 17*17 (NA015용) 20,000원)
EXCLUDED_PRODUCT_WORDS = ("SPARES", "SERVICE")
_UNSET = object()

_SALES_SQL = ('SELECT "SO_ID", "Line item", "PO receipt date", "Customer name", "Item name", "Item qty", '
              '"Sales Unit Price", "Status", "Order type", "Currency", "OS name" FROM so_domestic')


def _float(v) -> float | None:
    try:
        return float(str(v).replace(",", "")) if v not in (None, "") else None
    except ValueError:
        return None


def _sale(r) -> PastSale | None:
    so, line, date, cust, item, qty, price, status, otype, cur, product = r
    if (str(cur or "").strip() != "KRW" or str(otype or "").strip() != "Product Sales"
            or str(status or "").strip() in EXCLUDED_SO_STATUSES
            or any(w in str(product or "").upper() for w in EXCLUDED_PRODUCT_WORDS)):
        return None
    p = _float(price)
    name = " ".join(str(item or "").split())
    if not p or p <= 0 or not name:
        return None
    return PastSale(str(so or ""), str(line or ""), str(date or "")[:10], " ".join(str(cust or "").split()), name,
                    _float(qty), p, str(status or ""))


class HistoryRepository:
    """noah_data.db so_domestic → SalesHistory (국내 판매: KRW, Product Sales, Cancelled·Hold·스페어·서비스 제외).

    DB는 OneDrive 안의 WAL 파일이다. 연결을 오래 잡으면 OneDrive가 "충돌된 사본"을 만든다
    (noahAutomation dashboard.py 주석). 그래서 부를 때마다 읽기 전용으로 열고, 한 번에 읽고, 바로 닫는다.
    DB를 못 읽으면 예외를 내지 않고 이유가 든 빈 이력을 준다 — 사이징은 과거가 없이도 끝까지 간다."""

    def __init__(self, db_path=_UNSET):
        if db_path is _UNSET:
            env = os.environ.get(DB_ENV)
            db_path = DB_DEFAULT if env is None else (env.strip() or None)
        self.db_path = Path(db_path) if db_path else None
        self._cache: tuple[tuple, SalesHistory] | None = None

    def connect(self) -> sqlite3.Connection:
        """읽기 전용 연결. 부른 쪽이 `closing`으로 바로 닫는다."""
        return sqlite3.connect(self.db_path.resolve().as_uri() + "?mode=ro", uri=True, timeout=2)

    def _signature(self) -> tuple:
        sig = []
        for p in (self.db_path, self.db_path.with_name(self.db_path.name + "-wal")):
            if p.exists():
                st = p.stat()
                sig += [st.st_mtime_ns, st.st_size]
        return tuple(sig)

    def load(self) -> SalesHistory:
        src = "noah_data.db so_domestic"
        if self.db_path is None:
            return SalesHistory(source=src, error=f"과거가를 껐다 (환경 변수 {DB_ENV}가 비었다)")
        if not self.db_path.exists():
            return SalesHistory(source=src, error=f"DB 파일이 없다: {self.db_path}")
        sig = self._signature()
        if self._cache and self._cache[0] == sig:
            return self._cache[1]
        try:
            with closing(self.connect()) as con:
                rows = con.execute(_SALES_SQL).fetchall()
                try:
                    synced = con.execute("SELECT last_sync FROM _sync_meta WHERE table_name = 'so_domestic'").fetchone()
                except sqlite3.Error:
                    synced = None
        except sqlite3.Error as e:
            return SalesHistory(source=src, error=f"DB를 읽지 못했다 ({e})")
        sales = tuple(s for s in (_sale(r) for r in rows) if s is not None)
        stamp = str(synced[0] or "")[:16].replace("T", " ") if synced else ""
        hist = SalesHistory(sales, stamp, f"{self.db_path.name} so_domestic")
        self._cache = (sig, hist)
        return hist


# ======================================================================  ① 밸브 데이터 엑셀 (가져오기만)
class InputError(Exception):
    """화면·명령줄에 그대로 보이는 가져오기 오류."""


@dataclass
class ImportedValves:
    """엑셀에서 읽은 것. 엑셀에는 다시 쓰지 않는다 (2026-12-01 사용자 결정: 엑셀은 밸브 데이터 입력에만)."""
    name: str
    sha256: str
    records: list[LineRecord]
    settings: dict                 # 옛 워크북 Project 시트 값 → 일반 설정의 처음 값 (없으면 빈 dict)
    decisions: dict                # 옛 [결정] 열 → {줄 열쇠: {selected, final_price}}
    errors: list[str]
    ignored: list[str]             # 읽지 않은 머리글 ("시트: 머리글")

    def counts(self) -> dict[str, int]:
        return {k: sum(1 for r in self.records if r.kind == k) for k in ("PT", "MT")}


def _cell(v):
    """엑셀 칸 값 → 프로젝트 파일(JSON)에 쓸 수 있는 값. 날짜는 ISO 글자, 빈 글자는 None."""
    if isinstance(v, (_dt.datetime, _dt.date)):
        return (v.date() if isinstance(v, _dt.datetime) else v).isoformat()
    if isinstance(v, str):
        v = v.strip()
        return v or None
    if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
        return None
    return v


class ValveWorkbook:
    """밸브 데이터 엑셀(빈 양식 templates/valve_input.xlsx, 또는 Project 시트가 든 옛 프로젝트 워크북)을 읽는다.

    - Part-turn·Multi-turn 시트의 머리글로 열을 찾는다(순서가 바뀌어도 된다). 모르는 머리글은 읽지 않고 알린다.
    - 꼭 있어야 하는 머리글은 Tag No와 토크 열뿐이다(workbook_schema.TORQUE_KEYS).
    - 옛 워크북의 Project 시트는 일반 설정의 처음 값으로, [결정] 열은 고른 해법·최종 단가의 처음 값으로 읽는다."""

    @staticmethod
    def read(source: Path | bytes, name: str | None = None) -> ImportedValves:
        import openpyxl
        from openpyxl.utils.exceptions import InvalidFileException
        data = source if isinstance(source, bytes) else Path(source).read_bytes()
        name = name or (Path(source).name if not isinstance(source, bytes) else "upload.xlsx")
        try:
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True, read_only=True)
        except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError) as e:
            raise InputError(f"[오류] {name}: 엑셀(.xlsx)로 읽을 수 없다 ({e})") from e
        try:
            errors, ignored, records, decisions = [], [], [], {}
            for sheet in W.VALVE_SHEETS:
                if sheet not in wb.sheetnames:
                    continue
                kind = W.KIND_OF_SHEET[sheet]
                rows = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
                if not rows:
                    continue
                header = [" ".join(str(v).split()) if v is not None else "" for v in rows[0]]
                known = {h: k for h, k in W.COLUMNS[kind]}
                dec = {h: k for h, k in W.DECISION_COLUMNS}
                idx, didx = {}, {}
                for i, h in enumerate(header):
                    if h in known:
                        idx.setdefault(known[h], i)
                    elif h in dec:
                        didx.setdefault(dec[h], i)
                    elif h:
                        ignored.append(f"{sheet}: {h}")
                if "tag" not in idx:
                    errors.append(f"[오류] '{sheet}' 시트 머리글에 'Tag No'가 없다 — 이 시트는 읽지 않았다")
                    continue
                if not any(k in idx for k in W.TORQUE_KEYS[kind]):
                    heads = " 또는 ".join(h for h, k in W.COLUMNS[kind] if k in W.TORQUE_KEYS[kind])
                    errors.append(f"[오류] '{sheet}' 시트 머리글에 토크 열({heads})이 없다 — 이 시트는 읽지 않았다")
                    continue
                for r, vals in enumerate(rows[1:], start=2):
                    v = {k: _cell(vals[i]) for k, i in idx.items() if i < len(vals) and _cell(vals[i]) is not None}
                    d = {k: _cell(vals[i]) for k, i in didx.items() if i < len(vals) and _cell(vals[i]) is not None}
                    if not v:
                        continue
                    rec = LineRecord(kind, r, v)
                    records.append(rec)
                    if d:
                        decisions[rec.line_id] = d
            settings = _legacy_settings(wb) if W.SHEET_LEGACY_PROJECT in wb.sheetnames else {}
        finally:
            wb.close()
        if not records and not errors:
            errors.append(f"[오류] {name}: Part-turn·Multi-turn 시트에 밸브 줄이 없다")
        return ImportedValves(name, hashlib.sha256(data).hexdigest(), records, settings, decisions, errors, ignored)


def _legacy_settings(wb) -> dict:
    """옛 프로젝트 워크북 Project 시트(항목·값) → 일반 설정. Part-turn이 '미지정'이었으면 Part-turn 칸 값은 버린다
    (옛 규칙: '직접 입력'일 때만 칸을 썼다)."""
    out = {}
    for row in wb[W.SHEET_LEGACY_PROJECT].iter_rows(values_only=True):
        if not row or row[0] is None:
            continue
        key = W.LEGACY_PROJECT_LABELS.get(" ".join(str(row[0]).split()))
        if key and len(row) > 1 and _cell(row[1]) is not None:
            out[key] = _cell(row[1])
    if out.pop("pt_preset", "미지정") != "직접 입력":
        for k in ("pt_sf", "pt_margin"):
            out.pop(k, None)
    return out


# ======================================================================  ①' 프로젝트 파일 (JSON)
HOME_ENV = "ACTUATOR_SIZING_HOME"          # 앱 폴더를 바꾼다(시험). 기본 %LOCALAPPDATA%\actuator-sizing
PROJECT_FORMAT = "actuator-sizing project"
PROJECT_VERSION = 1


def app_home() -> Path:
    """앱 폴더: %LOCALAPPDATA%\\actuator-sizing (OneDrive 동기화 잠금을 피한다, docs/DESIGN.md)."""
    env = os.environ.get(HOME_ENV)
    if env:
        return Path(env)
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(base) / "actuator-sizing"


class ProjectFileError(Exception):
    pass


class ProjectStore:
    """프로젝트 파일 = 일반 설정 + 밸브 줄 + 줄마다 결정(고른 해법·최종 단가) + 가져온 엑셀 이름·sha256.
    결과는 저장하지 않는다(같은 표·설정·줄이면 같은 결과다). 쓰기는 같은 폴더 임시 파일 → 바꿔치기."""

    def __init__(self, folder: Path | None = None):
        self.dir = Path(folder) if folder else app_home() / "projects"

    def new_path(self, name: str) -> Path:
        safe = re.sub(r'[\\/:*?"<>|]', "_", " ".join(str(name).split()))[:40] or "project"
        stamp = _dt.datetime.now().strftime("%y%m%d-%H%M%S")
        p = self.dir / f"{safe}-{stamp}.json"
        n = 1
        while p.exists():
            n += 1
            p = self.dir / f"{safe}-{stamp}-{n}.json"
        return p

    @staticmethod
    def dumps(state: dict) -> bytes:
        return json.dumps(state, ensure_ascii=False, indent=1).encode("utf-8")

    @staticmethod
    def loads(data: bytes, name: str = "") -> dict:
        what = name or "프로젝트 파일"
        try:
            state = json.loads(data.decode("utf-8-sig"))
        except (UnicodeDecodeError, ValueError) as e:
            raise ProjectFileError(f"[오류] {what}: JSON으로 읽을 수 없다 ({e})") from e
        if not isinstance(state, dict) or state.get("format") != PROJECT_FORMAT:
            raise ProjectFileError(f"[오류] {what}: 이 도구의 프로젝트 파일이 아니다")
        if state.get("version") != PROJECT_VERSION:
            raise ProjectFileError(f"[오류] {what}: 프로젝트 파일 버전 {state.get('version')}을 모른다 "
                                   f"(이 도구는 {PROJECT_VERSION})")
        for k, empty in (("settings", {}), ("lines", []), ("decisions", {})):
            state.setdefault(k, empty)
        return state

    def save(self, state: dict, path: Path) -> Path:
        Path(path).parent.mkdir(parents=True, exist_ok=True)
        return write_file_atomic(path, self.dumps(state))

    def load(self, path: Path) -> dict:
        p = Path(path)
        return self.loads(p.read_bytes(), p.name)

    def recent(self, n: int = 8) -> list[dict]:
        """최근 프로젝트: {path, name, customer, lines, saved_at}."""
        if not self.dir.exists():
            return []
        out = []
        for p in sorted((p for p in self.dir.glob("*.json") if not p.name.startswith(".")),
                        key=lambda p: p.stat().st_mtime, reverse=True)[:n]:
            try:
                s = self.load(p)
            except (ProjectFileError, OSError):
                continue
            out.append({"path": p, "name": s.get("name") or p.stem, "customer": s["settings"].get("customer") or "",
                        "lines": len(s["lines"]),
                        "saved_at": _dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M")})
        return out


# ======================================================================  파일 쓰기 (결과 워크북·프로젝트 파일)
class WorkbookLocked(PermissionError):
    """파일이 엑셀에 열려 있거나 쓸 수 없다 (PermissionError라 명령줄의 처리가 그대로 잡는다)."""


def write_file_atomic(target: Path, data: bytes) -> Path:
    """같은 폴더의 임시 파일에 쓰고 바꿔치기한다. 실패하면 원래 파일은 그대로다."""
    target = Path(target)
    tmp = target.with_name(f".{target.stem}.{os.getpid()}.tmp{target.suffix}")
    try:
        tmp.write_bytes(data)
        for attempt in range(3):          # OneDrive 동기화가 잠깐 잡는 경우가 있다
            try:
                os.replace(tmp, target)
                break
            except PermissionError:
                if attempt == 2:
                    raise
                time.sleep(0.3)
    except PermissionError as e:
        try:
            tmp.unlink(missing_ok=True)
        except OSError:
            pass
        raise WorkbookLocked(f"[오류] 파일이 열려 있거나 쓸 수 없다: {target} — 엑셀을 닫거나 다른 이름에 저장") from e
    return target
