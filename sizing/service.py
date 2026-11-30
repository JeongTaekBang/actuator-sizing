"""응용 서비스 — 화면과 명령줄이 함께 쓰는 입구 (SizingSession).

불러오기 → 사이징 → 독립 검증 → 가격 제안 → 결과 시트 저장. 판단은 엔진·도메인이 하고, 여기서는 순서만 잇는다.

화면이 고치는 것(입력 칸, 사이징 상수, 결정 열)은 '연 순간의 원본 바이트 + 입력 칸 격자 + 바뀐 칸(patch)'으로 든다.
- 편집은 격자를 고치고 다시 해석한다. 자기가 쓴 파일을 다시 읽지 않는다(openpyxl로 저장하면 수식 칸의 계산값이 사라진다).
- 쓰기는 언제나 원본 바이트 + patch (+ 결과 시트)다. 명령줄은 patch가 0개라 입력 시트를 건드리지 않는다.
- 화면은 사본에서 작업한다(2026-11-30 사용자 결정). 연 워크북을 자동 저장 폴더에 복사하고, 바뀔 때마다 그 사본에
  입력·결정을 쓴다. 원본은 save_to_source()를 불러야 바뀐다.
파일 형식(openpyxl·sqlite3)은 저장소(repository.py)만 안다. 이 모듈은 그것들을 import하지 않는다.
"""
from __future__ import annotations

import datetime as dt
import json
import math
import os
import re
import threading
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Mapping, Sequence

from . import workbook_schema as W
from .domain.pricing import PriceProposal, PriceSummary, SalesHistory, config_text, terms_for
from .domain.project import Motion, ValveTag, motion_for
from .domain.status import Status
from .domain.verifier import VerifyResult, verify
from .engine import Selection, SizingEngine
from .output import catalog_status
from .output.content import (PRICE_COLUMNS, SELECTION_COLUMNS, PriceSheet, ResultRow, nearest_rejected, price_values,
                             problems, selection_values, summary_text, verify_text)
from .output.result_sheets import write_results
from .repository import (ROOT, CatalogRepository, HistoryRepository, InputGrid, LoadedProject, ProjectWorkbook,
                         SourceChanged, WorkbookLocked, WorkbookWriter, read_grid, sha256_file)

AUTOSAVE_ENV = "ACTUATOR_SIZING_AUTOSAVE_DIR"
TEMPLATE = ROOT / "templates" / "project_input.xlsx"

__all__ = ["SizingSession", "SessionError", "NoWorkbook", "StaleResults", "WorkbookLocked", "SourceChanged",
           "policy_dict", "verifier_input", "tag_id", "autosave_root"]


class SessionError(Exception):
    """화면에 그대로 보이는 한국어 문장."""


class NoWorkbook(SessionError):
    pass


class StaleResults(SessionError):
    pass


def policy_dict(pol) -> dict:
    return {"sf": pol.sf, "torque_margin": pol.torque_margin, "op_time_margin": pol.op_time_margin,
            "min_design_kgm": pol.min_design_kgm, "shortfall_tol": pol.shortfall_tol, "op_time_tol": pol.op_time_tol}


def verifier_input(tag: ValveTag, hz: int) -> dict:
    """도메인 태그 → 독립 검증기가 받는 원래 단위의 숫자 (엔진 계산을 거치지 않는다)."""
    v, r = tag.valve, tag.req
    lo, hi = None, None
    if r.op_time.kind == "max":
        hi = r.op_time.hi
    elif r.op_time.kind == "range":
        lo, hi = r.op_time.lo, r.op_time.hi
    target = r.op_time.lo if r.op_time.kind == "target" else None
    return {
        "tag": tag.tag, "torque_kgm": r.torque.kgm if r.torque else None,
        "thrust_kgf": r.thrust.kgf if r.thrust else None, "lift_mm": v.lift_mm, "pitch_mm": v.stem.pitch_mm,
        "starts": v.stem.starts, "turns": v.turns_given, "op_time_kind": r.op_time.kind,
        "op_time_max_s": hi, "op_time_lo_s": lo, "op_time_target_s": target, "flange": v.flange, "stem_mm": v.stem.size_mm,
        "rising": v.stem.rising, "mode": r.mode, "hz": hz,
    }


def tag_id(tag: ValveTag) -> str:
    """태그 열쇠: 시트 + 행 (ASCII — 화면 위젯 key에 그대로 쓴다). 예: pt-5, mt-14."""
    return f"{'mt' if tag.sheet == W.SHEET_MT else 'pt'}-{tag.line}"


def autosave_root() -> Path:
    """화면 자동 저장 폴더: %LOCALAPPDATA%\\actuator-sizing\\autosave (OneDrive 동기화 잠금을 피한다, docs/DESIGN.md)."""
    env = os.environ.get(AUTOSAVE_ENV)
    if env:
        return Path(env)
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(base) / "actuator-sizing" / "autosave"


def clean_path(text) -> Path:
    """탐색기 '경로로 복사'의 따옴표·앞뒤 공백을 벗기고 %VAR%·~를 푼다."""
    s = str(text or "").strip().strip('"').strip("'").strip()
    return Path(os.path.expanduser(os.path.expandvars(s)))


# ---------------------------------------------------------------- 입력 칸 글자 ↔ 값
def cell_text(v) -> str | None:
    """칸 값 → 편집기 글자. 정수인 실수는 '100'으로 보인다."""
    if v is None:
        return None
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    if isinstance(v, (dt.datetime, dt.date)):
        return v.date().isoformat() if isinstance(v, dt.datetime) else v.isoformat()
    return str(v)


def _number(s: str):
    t = s.replace(",", "").strip()
    try:
        f = float(t)
    except ValueError:
        return None
    if math.isnan(f) or math.isinf(f):
        return None
    return int(f) if re.fullmatch(r"[+-]?\d+", t) else f


def _is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def typed_value(key: str, v, original=None):
    """편집기 글자 → 칸에 쓸 값. 숫자 열·원래 숫자였던 칸은 숫자로, 나머지는 글자 그대로. 빈 글자·NaN은 빈 칸."""
    if v is None:
        return None
    if isinstance(v, float) and math.isnan(v):
        return None
    if _is_number(v):
        return v
    s = str(v).strip()
    if s == "" or s.upper() in ("NAN", "<NA>", "NONE"):
        return None
    if key in W.NUMERIC_KEYS or key in W.NUMBER_OR_TEXT_KEYS or _is_number(original):
        n = _number(s)
        if n is not None:
            return n
    return s


def _same(a, b) -> bool:
    if a in (None, "") and b in (None, ""):
        return True
    if _is_number(a) and _is_number(b):
        return float(a) == float(b)
    return a == b


def price_value(v) -> int | None:
    """최종 단가: 비움(None) 또는 원 단위 정수 ≥ 0. 정수인 실수·'1,500,000' 글자는 받는다."""
    if v is None:
        return None
    if isinstance(v, bool):
        raise SessionError(f"단가 {v!r}는 숫자가 아니다")
    if isinstance(v, str):
        s = v.replace(",", "").replace("원", "").strip()
        if s == "":
            return None
        try:
            v = float(s)
        except ValueError:
            raise SessionError(f"단가 '{v}'를 숫자로 읽을 수 없다")
    if not _is_number(v):
        raise SessionError(f"단가 {v!r}는 숫자가 아니다")
    f = float(v)
    if math.isnan(f) or math.isinf(f):
        raise SessionError(f"단가 {v!r}는 숫자가 아니다")
    if f < 0:
        raise SessionError(f"단가는 0 이상이다 ({f:,.0f})")
    if not f.is_integer():
        raise SessionError(f"단가는 원 단위 정수다 ({f:,.2f})")
    return int(f)


def constant_value(key: str, v):
    """사이징 상수 칸 값: 프리셋은 글자, 나머지는 숫자(빈 값 = 빈 칸). 숫자로 읽히지 않으면 SessionError."""
    if v is None or (isinstance(v, float) and math.isnan(v)):
        return None
    if key.endswith("_preset"):
        return str(v).strip() or None
    if _is_number(v):
        return v
    s = str(v).strip()
    if s == "":
        return None
    n = _number(s)
    if n is None:
        label = next(l for l, k, _d, _h in W.PROJECT_FIELDS if k == key)
        raise SessionError(f"{label}: '{s}'는 숫자가 아니다")
    return n


# ---------------------------------------------------------------- 화면에 주는 묶음
@dataclass(frozen=True)
class InputRow:
    line: int
    values: dict[str, str | None]    # 머리글 → 글자
    motion: str                      # part-turn | multi-turn | ❓
    wrong_sheet: bool
    issues: tuple[str, ...]


@dataclass(frozen=True)
class InputTable:
    sheet: str
    revision: int
    columns: list[str]               # 편집 열 머리글 (결정 열 제외)
    rows: list[InputRow]


@dataclass(frozen=True)
class TagDetail:
    tag_id: str
    tag: str
    sheet: str
    line: int
    status: str
    model: str | None
    chosen_by_user: bool
    checks: list[dict]
    trace: list[dict]
    cost: str
    verify: list[dict]
    verify_text: str
    choices: list[tuple[str, str]]   # (후보 라벨, 판정) — 최적안, 대안, 불가, 평가 불가 순
    nearest: list[str]
    not_evaluable: list[str]
    problems: list[str]


@dataclass(frozen=True)
class DataStatus:
    blanks: dict[str, int]           # 제공 부서 → 빈 칸 수 (요청 워크북과 같다)
    conflicts: int
    price_book: str
    supplement: str
    terms: str
    history: str


@dataclass(frozen=True)
class CatalogView:
    table: str
    columns: list[str]
    descriptions: list[str]
    keys: list[str]
    values: list[list[str]]
    fills: list[list[str | None]]    # 배경색 hex (# 없이). palette.py와 같다
    fonts: list[list[str | None]]    # 글자색 hex
    calc_blank: list[list[bool]]     # 계산 필수 빈 칸
    total_rows: int


# ======================================================================
@dataclass
class SizingSession:
    path: Path | None = None                 # 작업 파일 (명령줄: 워크북 그대로, 화면: 자동 저장 사본)
    repo: CatalogRepository = field(default_factory=CatalogRepository)
    history: HistoryRepository = field(default_factory=HistoryRepository)
    autosave_dir: Path | None = None         # None이면 자동 저장하지 않는다 (명령줄)
    source: Path | None = None               # 화면: 경로로 연 원본 (save_to_source 대상)
    loaded: LoadedProject | None = None
    selections: list[Selection] = field(default_factory=list)
    verifications: dict[int, VerifyResult] = field(default_factory=dict)

    def __post_init__(self):
        self.path = Path(self.path) if self.path else None
        self._lock = threading.RLock()
        self._base: bytes | None = None          # 작업 파일을 연 순간의 바이트
        self._path_sha = ""                      # 작업 파일의 지금 sha256 (우리가 마지막으로 읽거나 쓴 것)
        self._source_sha = ""                    # 원본을 연 순간(또는 마지막으로 저장한)의 sha256
        self._grid: InputGrid | None = None
        self._baseline: InputGrid | None = None
        self._patches: dict = {}
        self._revision = {W.SHEET_PROJECT: 0, W.SHEET_MT: 0, W.SHEET_PT: 0, "results": 0}
        self._tables: dict[str, InputTable] = {}
        self._stale = True
        self._engine: SizingEngine | None = None
        self._raw_tables = None
        self._known_keys: frozenset[str] = frozenset()
        self._sales: SalesHistory = SalesHistory()
        self._sales_by_key: dict = {}
        self._terms = None
        self._proposals: list[PriceProposal] = []
        self._index: dict[str, int] = {}
        self._catalog_status = None
        self.autosaved_at = ""
        self.autosave_error = ""
        self.source_name = self.path.name if self.path else ""

    SHEETS = (W.SHEET_PT, W.SHEET_MT)        # 입력 시트 (화면 하위 탭 순서)
    DEPARTMENTS = tuple(catalog_status.DEPTS)

    @classmethod
    def for_screen(cls, autosave_dir: Path | None = None, **kw) -> "SizingSession":
        return cls(autosave_dir=Path(autosave_dir) if autosave_dir else autosave_root(), **kw)

    @staticmethod
    def constant_fields() -> list[dict]:
        """사이드바 상수 폼의 칸: key, label, help, choices(프리셋이면). 순서는 Project 시트와 같다."""
        presets = {"mt_preset": W.PRESETS_MT, "pt_preset": W.PRESETS_PT}
        return [{"key": key, "label": label, "help": help_, "choices": presets.get(key)}
                for label, key, _d, help_ in W.PROJECT_FIELDS if key in W.CONSTANT_KEYS]

    # ------------------------------------------------------------------ 열기
    @property
    def has_workbook(self) -> bool:
        return self.loaded is not None

    def load(self) -> LoadedProject:
        """작업 파일을 읽는다. 바뀐 칸과 결과는 비운다."""
        with self._lock:
            if self.path is None:
                raise NoWorkbook("열린 워크북이 없다")
            data = self.path.read_bytes()
            self._base = data
            self._path_sha = _sha(data)
            if not self._source_sha:
                self._source_sha = self._path_sha
            self._grid = read_grid(data)
            self._baseline = self._grid.copy()
            self._patches = {}
            self._tables = {}
            self.loaded = ProjectWorkbook.parse(self._grid)
            self.selections, self.verifications, self._proposals, self._index = [], {}, [], {}
            self._stale = True
            for k in self._revision:
                self._revision[k] += 1
            return self.loaded

    def open(self, path) -> Path:
        """로컬 경로의 워크북을 연다. 원본은 읽기만 하고, 자동 저장 폴더에 사본을 만들어 그 사본에서 작업한다."""
        p = clean_path(path)
        if not str(p).strip() or str(p) == ".":
            raise SessionError("워크북 경로가 비었다")
        if p.name.startswith("~$"):
            raise SessionError(f"{p.name}은(는) 엑셀이 만든 잠금 파일이다. 원래 파일을 연다")
        if p.suffix.lower() != ".xlsx":
            raise SessionError(f"{p.name}: .xlsx 워크북만 연다 (양식은 templates/project_input.xlsx)")
        if not p.is_file():
            raise SessionError(f"파일이 없다: {p}")
        data = p.read_bytes()
        return self._open_copy(p.stem, data, source=p)

    def open_bytes(self, name: str, data: bytes) -> Path:
        """업로드한 워크북을 연다. 원래 위치를 모르므로 결과는 [결과 워크북 받기]로 내려받는다."""
        if Path(name).suffix.lower() != ".xlsx":
            raise SessionError(f"{name}: .xlsx 워크북만 연다")
        return self._open_copy(Path(name).stem, data, source=None, name=name)

    def open_autosave(self, work: Path) -> Path:
        """자동 저장 사본을 다시 연다(새로고침 뒤). 원본 경로는 사본 옆의 .json에서 읽는다."""
        work = Path(work)
        meta = _read_meta(work)
        with self._lock:
            self.path, self.source = work, (Path(meta["source"]) if meta.get("source") else None)
            self._source_sha = meta.get("source_sha256", "")
            self.source_name = meta.get("name", work.name)
            self.load()
        return work

    def _open_copy(self, stem: str, data: bytes, source: Path | None, name: str | None = None) -> Path:
        with self._lock:
            self.autosave_dir = self.autosave_dir or autosave_root()
            self.autosave_dir.mkdir(parents=True, exist_ok=True)
            stamp = dt.datetime.now().strftime("%y%m%d-%H%M%S")
            safe = re.sub(r'[\\/:*?"<>|]', "_", stem)[:40] or "workbook"
            work = self.autosave_dir / f"{safe}-{stamp}.xlsx"
            n = 1
            while work.exists():
                n += 1
                work = self.autosave_dir / f"{safe}-{stamp}-{n}.xlsx"
            work.write_bytes(data)
            meta = {"source": str(source) if source else None, "name": name or (source.name if source else work.name),
                    "source_sha256": _sha(data), "opened_at": dt.datetime.now().isoformat(timespec="seconds")}
            work.with_suffix(".json").write_text(json.dumps(meta, ensure_ascii=False, indent=1), encoding="utf-8")
            self.path, self.source, self._source_sha = work, source, meta["source_sha256"]
            self.source_name = meta["name"]
            self.autosaved_at, self.autosave_error = "", ""
            self.load()
            return work

    def recent_autosaves(self, n: int = 5) -> list[dict]:
        """자동 저장 사본 (최근 순): {path, name, source, saved_at}."""
        d = self.autosave_dir or autosave_root()
        if not d.exists():
            return []
        files = sorted((p for p in d.glob("*.xlsx") if not p.name.startswith(".")),
                       key=lambda p: p.stat().st_mtime, reverse=True)[:n]
        out = []
        for p in files:
            meta = _read_meta(p)
            out.append({"path": p, "name": meta.get("name", p.name), "source": meta.get("source"),
                        "saved_at": dt.datetime.fromtimestamp(p.stat().st_mtime).strftime("%Y-%m-%d %H:%M")})
        return out

    # ------------------------------------------------------------------ 실행
    @property
    def stale(self) -> bool:
        """결과가 입력과 맞지 않는다 (아직 돌리지 않았거나, 돌린 뒤 입력이 바뀌었다)."""
        return self._stale

    def revision(self, what: str) -> int:
        return self._revision[what]

    def _ensure_engine(self) -> SizingEngine:
        if self._engine is None:
            catalog = self.repo.load()
            self._engine = SizingEngine(catalog)
            self._raw_tables = self.repo.raw_tables()
            keys = {a.price_key for a in catalog.part_turn + catalog.multi_turn}
            self._known_keys = frozenset(keys | {a.code for a in catalog.part_turn})
        return self._engine

    def run(self) -> list[Selection]:
        with self._lock:
            if self.loaded is None:
                self.load()
            engine = self._ensure_engine()
            proj = self.loaded.project
            self.selections = engine.run(proj, self.loaded.power_for)
            self.verifications = {}
            for i, s in enumerate(self.selections):
                v = self._verify(s)
                if v is not None:
                    self.verifications[i] = v
            self._index = {tag_id(s.tag): i for i, s in enumerate(self.selections)}
            self._sales = self.history.load()
            self._sales_by_key = self._sales.by_key(self.repo.aliases(), self._known_keys)
            self._terms = terms_for(proj.customer, self.repo.prices.customer_terms())
            self._proposals = [self._propose(s) for s in self.selections]
            self._stale = False
            self._revision["results"] += 1
            return self.selections

    def _verify(self, s: Selection) -> VerifyResult | None:
        if s.best is None:
            return None
        proj = self.loaded.project
        pw = self.loaded.power_for(s.tag)
        hz = (pw.hz if pw and pw.hz else None) or proj.hz
        return verify(verifier_input(s.tag, hz), s.best.identity(), self._raw_tables,
                      policy_dict(proj.policy_for(s.tag.motion)))

    def _propose(self, s: Selection) -> PriceProposal:
        t, b = s.tag, s.best
        hist = self._sales_by_key.get(b.drive.actuator.price_key, ()) if b else ()
        book = self._engine.catalog.price_book if self._engine else None
        priced = book.priced_options(b.drive.actuator.code) if (book and b) else frozenset()
        return PriceProposal(tag_id(t), t.tag, t.sheet, t.line, t.qty, b.label if b else None, b.cost if b else None,
                             self._terms, hist, self.loaded.project.customer, t.decision.final_unit_price, priced)

    def errors_for(self, tag: ValveTag) -> list[str]:
        key = f"{tag.sheet} {tag.line}행"
        return [e for e in (self.loaded.errors if self.loaded else []) if key in e]

    # ------------------------------------------------------------------ 결과 (탭 2)
    def _result_index(self, tid: str) -> int:
        if self.loaded is None:
            raise NoWorkbook("열린 워크북이 없다")
        if self._stale:
            raise StaleResults("입력이 바뀌어 결과가 낡았다 — 먼저 [사이징 실행]")
        if tid not in self._index:
            raise SessionError(f"태그 '{tid}'를 결과에서 찾지 못했다")
        return self._index[tid]

    def _result_row(self, i: int) -> ResultRow:
        s = self.selections[i]
        return ResultRow(s, self.verifications.get(i), self.errors_for(s.tag))

    def status_counts(self) -> list[tuple[str, int]]:
        """판정별 태그 수 (판정 순서)."""
        counts = {st: 0 for st in Status}
        for s in self.selections:
            counts[s.status] += 1
        return [(str(st), n) for st, n in counts.items() if n]

    def result_rows(self) -> list[dict]:
        """선정 시트와 같은 열(content.SELECTION_COLUMNS) + tag_id, 사용자 선택."""
        out = []
        for i, s in enumerate(self.selections):
            row = dict(zip(SELECTION_COLUMNS, selection_values(self._result_row(i))))
            row["tag_id"] = tag_id(s.tag)
            row["사용자 선택"] = "예" if s.chosen_by_user else ""
            out.append(row)
        return out

    def detail(self, tid: str) -> TagDetail:
        if tid not in self._index:
            raise SessionError(f"태그 '{tid}'를 결과에서 찾지 못했다")
        i = self._index[tid]
        s, rr = self.selections[i], self._result_row(i)
        b = s.best
        checks, trace = [], []
        if b:
            for v in b.verdicts:
                checks.append({"판정": str(v.status), "점검 행": v.row.label, "내용": v.message, "출처": v.source})
                for tl in v.trace:
                    trace.append({"점검 행": v.row.item, "항목": tl.label, "식": tl.expr, "결과": tl.result,
                                  "출처": tl.source})
        cost = ""
        if b and b.cost:
            lines = ", ".join(f"{l.item} {('미확인' if l.price is None else f'{l.price:,.0f}')}" for l in b.cost.lines)
            cost = f"{lines} = {b.cost.total:,.0f}원" if b.cost.total is not None else f"{lines} (합계 미확인)"
        ver = [{"항목": c.name, "결과": c.result, "내용": c.detail} for c in rr.verify.checks] if rr.verify else []
        seen, choices = set(), []
        ordered = ([b] if b else []) + list(s.alternatives) + [c for c, _ in nearest_rejected(s, len(s.rejected))] \
            + list(s.rejected) + list(s.not_evaluable)
        for c in ordered:
            if c.label not in seen:
                seen.add(c.label)
                choices.append((c.label, str(c.status)))
        nearest = [f"{c.label}: {why.row.item} — {why.message}" if why else c.label for c, why in nearest_rejected(s, 3)]
        ne = [f"{c.label}: " + "; ".join(v.message for v in c.verdicts if v.status is Status.NOT_EVALUABLE)
              for c in s.not_evaluable[:5]]
        return TagDetail(tid, s.tag.tag, s.tag.sheet, s.tag.line, str(s.status), b.label if b else None,
                         s.chosen_by_user, checks, trace, cost, ver, verify_text(rr.verify), choices, nearest, ne,
                         problems(rr))

    def choose(self, tid: str, label: str | None) -> Selection:
        """대안 고르기: 그 태그의 결정만 바꿔 그 태그만 다시 고르고, 독립 검증·가격을 다시 낸다. None = 1순위로.
        불가 후보도 고를 수 있다 — 그러면 판정이 ❌이고 독립 검증이 불충족이다(견적 단계에서 막는다)."""
        with self._lock:
            i = self._result_index(tid)
            s = self.selections[i]
            if label is not None:
                want = " ".join(str(label).split()).upper()
                labels = {c.label for c in ([s.best] if s.best else []) + list(s.alternatives) + list(s.rejected)
                          + list(s.not_evaluable)}
                match = next((l for l in labels if l.upper() == want), None)
                if match is None:
                    raise SessionError(f"'{label}'은(는) {s.tag.tag}의 후보가 아니다")
                label = match
            new_tag = replace(s.tag, decision=replace(s.tag.decision, selected=label))
            self._replace_tag(i, new_tag)
            sel = self._engine.select(new_tag, self.loaded.project, self.loaded.power_for(new_tag))
            self.selections[i] = sel
            v = self._verify(sel)
            if v is None:
                self.verifications.pop(i, None)
            else:
                self.verifications[i] = v
            self._proposals[i] = self._propose(sel)
            self._set_decision(new_tag, "selected", label)
            self._commit("results")
            return sel

    # ------------------------------------------------------------------ 가격 (탭 3)
    def proposals(self) -> list[PriceProposal]:
        return list(self._proposals)

    def price_summary(self) -> PriceSummary:
        return PriceSummary(tuple(self._proposals))

    def price_summary_text(self) -> str:
        return summary_text(self.price_summary())

    def price_rows(self) -> list[dict]:
        """가격 시트와 같은 열(content.PRICE_COLUMNS) + tag_id."""
        out = []
        for p in self._proposals:
            row = dict(zip(PRICE_COLUMNS, price_values(p)))
            row["tag_id"] = p.tag_id
            out.append(row)
        return out

    def price_header(self) -> list[str]:
        """가격표 버전, 고객 배수, 제안가 규칙, 과거가 출처 (가격 시트 머리말·화면 맨 위)."""
        book = self._engine.catalog.price_book if self._engine else self.repo.prices.price_book()
        lines = []
        if book:
            lines.append(f"가격표: {book.name} (~{book.valid_to}, sha256 {book.source_sha256[:8]}) + 보충표 "
                         f"ico_supplement.csv (sha256 {book.supplement_sha256[:8] or '없음'}) — "
                         "MA·MS·기어박스 단가는 NOAH 영업 요청 중")
        else:
            lines.append("가격표 없음")
        customer = self.loaded.project.customer if self.loaded else ""
        terms = self._terms or terms_for(customer, self.repo.prices.customer_terms())
        lines.append(f"고객: {customer or '(빈 칸)'} → {terms}")
        lines.append("제안가 = ICO 원가 × 배수, 원 단위 반올림(.5 올림). 최종 단가는 사용자가 정한다"
                     "(입력 시트 [결정] Final Unit Price 열)")
        lines.append(f"과거 판매가: {self._sales} — 같은 모델·같은 구성(그 모델에서 값이 붙는 옵션: 품명의 PCU·LCU·ALS·"
                     "EXP… 낱말, 부싱 제외)만 요약한다. 뜻을 모르는 접미(SA09X-DF, NA015-MA)·기어·밸브·부속·가공 줄은 "
                     "요약에서 빼고, 스페어·서비스 줄은 읽지 않는다")
        return lines

    def sales_history(self, tid: str) -> list[dict]:
        i = self._index.get(tid)
        if i is None:
            return []
        p = self._proposals[i]
        same = set(map(id, p.same_config))
        return [{"같은 구성": "✓" if id(s) in same else "", "날짜": s.date, "고객": s.customer, "품명": s.item_name,
                 "구성": config_text(p.sale_config(s)), "수량": s.qty, "단가 (KRW)": s.unit_price,
                 "단품": "" if s.comparable else ("기어 포함" if s.geared else "밸브·부속 포함"), "SO": f"{s.so_id}-{s.line}"}
                for s in p.history]

    def set_price(self, tid: str, price) -> PriceProposal:
        """최종 단가를 정한다(사용자 결정). 사이징은 다시 돌리지 않는다."""
        self.set_prices({tid: price})
        return self._proposals[self._index[tid]]

    def set_prices(self, prices: Mapping[str, Any]) -> int:
        """여러 태그의 최종 단가를 한 번에 정한다. 하나라도 잘못이면 아무것도 바꾸지 않는다."""
        with self._lock:
            checked = [(self._result_index(tid), price_value(v)) for tid, v in prices.items()]
            for i, v in checked:
                s = self.selections[i]
                new_tag = replace(s.tag, decision=replace(s.tag.decision, final_unit_price=v))
                self._replace_tag(i, new_tag)
                self.selections[i] = replace(s, tag=new_tag)
                self._proposals[i] = self._propose(self.selections[i])
                self._set_decision(new_tag, "final_price", v)
            if checked:
                self._commit("results")
            return len(checked)

    def accept_proposals(self, only_empty: bool = True) -> int:
        """제안가를 최종 단가로 넣는다(사용자가 누른다). 제안가가 없는 줄(ICO 미확인)은 건너뛴다."""
        picks = {p.tag_id: p.proposed_unit for p in self._proposals
                 if p.model and p.proposed_unit is not None and (p.final_unit is None or not only_empty)}
        return self.set_prices(picks)

    # ------------------------------------------------------------------ 입력 편집 (탭 1·사이드바)
    def _columns(self, sheet: str):
        return W.MT_COLUMNS if sheet == W.SHEET_MT else W.PT_COLUMNS

    def input_table(self, sheet: str) -> InputTable:
        if self.loaded is None:
            raise NoWorkbook("열린 워크북이 없다")
        rev = self._revision[sheet]
        cached = self._tables.get(sheet)
        if cached and cached.revision == rev:
            return cached
        cols = self._columns(sheet)
        editable = [h for h, k in cols if k not in W.DECISION_KEYS]
        idx = {h: self._grid.column(sheet, h) for h, _k in cols}
        rows = []
        for r in range(2, self._grid.rows(sheet) + 1):
            vals = {h: (self._grid.value(sheet, r, c) if c else None) for h, c in idx.items()}
            if all(v in (None, "") for v in vals.values()):
                continue
            vtype = cell_text(vals.get("Type"))
            m = motion_for(vtype)
            wrong = m is not None and ((m is Motion.MULTI_TURN) != (sheet == W.SHEET_MT))
            issues = tuple(e for e in self.loaded.errors if f"{sheet} {r}행" in e)
            rows.append(InputRow(r, {h: cell_text(vals[h]) for h in editable}, m.value if m else "❓", wrong, issues))
        table = InputTable(sheet, rev, editable, rows)
        self._tables[sheet] = table
        return table

    def apply_edits(self, sheet: str, revision: int, edited_rows: Mapping | None = None,
                    added_rows: Sequence[Mapping] = (), deleted_rows: Sequence[int] = ()) -> int:
        """data_editor 편집 상태를 그대로 받아 격자에 반영한다. 지운 줄은 칸만 비운다(행 번호·유효성을 지킨다).
        반영한 칸 수를 준다. 결과는 낡음이 된다."""
        with self._lock:
            if self.loaded is None:
                raise NoWorkbook("열린 워크북이 없다")
            table = self._tables.get(sheet)
            if table is None or revision != self._revision[sheet] or table.revision != revision:
                raise SessionError("편집기가 낡았다 — 다시 그린 표에서 고친다")
            cols = self._columns(sheet)
            key_of = {h: k for h, k in cols}
            col_of = {h: self._grid.column(sheet, h) for h, _k in cols}
            if any(c is None for c in col_of.values()):
                raise SessionError(f"'{sheet}' 시트 머리글이 양식과 다르다 — 편집할 수 없다")
            changes: list[tuple[int, str, Any]] = []
            for pos, ch in (edited_rows or {}).items():
                line = table.rows[int(pos)].line
                changes += [(line, h, v) for h, v in ch.items() if h in table.columns]
            last = max([r.line for r in table.rows] + [1])
            for row in added_rows:
                vals = {h: v for h, v in row.items() if h in table.columns and typed_value(key_of[h], v) is not None}
                if vals:
                    last += 1
                    changes += [(last, h, v) for h, v in vals.items()]
            for pos in deleted_rows:
                line = table.rows[int(pos)].line
                changes += [(line, h, None) for h, _k in cols]
            n = 0
            for line, h, v in changes:
                col = col_of[h]
                new = typed_value(key_of[h], v, self._baseline.value(sheet, line, col))
                if not _same(self._grid.value(sheet, line, col), new):
                    n += 1
                self._patch(sheet, line, col, new)
            if n:
                self.loaded = ProjectWorkbook.parse(self._grid)
                self._stale = True
                self._commit(sheet)
            return n

    def project_view(self) -> dict:
        """Project 시트 칸 값(내부 이름 → 값)과 리비전."""
        if self.loaded is None:
            raise NoWorkbook("열린 워크북이 없다")
        rows = ProjectWorkbook.project_rows(self._grid)
        values = {key: self._grid.value(W.SHEET_PROJECT, rows[key], 2) if key in rows else None
                  for _l, key, _d, _h in W.PROJECT_FIELDS}
        return {"revision": self._revision[W.SHEET_PROJECT], "values": values}

    def set_project_values(self, values: Mapping[str, Any]) -> int:
        """사이징 상수를 Project 시트 칸에 쓴다(원본은 Project 시트다). 다시 해석해 새 오류가 나면 아무것도 쓰지 않는다.
        옛 워크북에 칸이 없으면 줄을 덧붙인다."""
        with self._lock:
            if self.loaded is None:
                raise NoWorkbook("열린 워크북이 없다")
            fields = {key: (label, help_) for label, key, _d, help_ in W.PROJECT_FIELDS}
            rows = ProjectWorkbook.project_rows(self._grid)
            last = self._last_row(W.SHEET_PROJECT)
            cells: list[tuple[int, int, Any]] = []
            for key, v in values.items():
                if key not in W.CONSTANT_KEYS:
                    raise SessionError(f"Project 칸 '{key}'는 화면에서 고치지 않는다")
                new = constant_value(key, v)
                if key in rows:
                    if not _same(self._grid.value(W.SHEET_PROJECT, rows[key], 2), new):
                        cells.append((rows[key], 2, new))
                elif new is not None:
                    last += 1
                    cells += [(last, 1, fields[key][0]), (last, 2, new), (last, 3, fields[key][1])]
            if not cells:
                return 0
            trial = self._grid.copy()
            for r, c, v in cells:
                trial.set(W.SHEET_PROJECT, r, c, v)
            lp = ProjectWorkbook.parse(trial)
            new_errs = [e for e in lp.errors if e.startswith("[오류] Project") and e not in self.loaded.errors]
            if new_errs:
                raise SessionError("\n".join(new_errs))
            for r, c, v in cells:
                self._patch(W.SHEET_PROJECT, r, c, v)
            self.loaded = lp
            self._stale = True
            self._commit(W.SHEET_PROJECT)
            return len(cells)

    def _last_row(self, sheet: str) -> int:
        rows = self._grid.sheets.get(sheet, [])
        last = 1
        for i, r in enumerate(rows, start=1):
            if any(v not in (None, "") for v in r):
                last = i
        return last

    # ------------------------------------------------------------------ 바뀐 칸
    def _replace_tag(self, i: int, new_tag: ValveTag) -> None:
        key = (new_tag.sheet, new_tag.line)
        proj = self.loaded.project
        self.loaded.project = replace(proj, tags=tuple(new_tag if (t.sheet, t.line) == key else t for t in proj.tags))

    def _set_decision(self, tag: ValveTag, key: str, value) -> None:
        header = next(h for h, k in self._columns(tag.sheet) if k == key)
        col = self._grid.column(tag.sheet, header)
        if col is None:
            raise SessionError(f"'{tag.sheet}' 시트에 '{header}' 열이 없다")
        self._patch(tag.sheet, tag.line, col, value)

    def _patch(self, sheet: str, row: int, col: int, value) -> None:
        self._grid.set(sheet, row, col, value)
        if _same(self._baseline.value(sheet, row, col), value):
            self._patches.pop((sheet, row, col), None)
        else:
            self._patches[(sheet, row, col)] = value

    def pending_changes(self) -> list[dict]:
        """원본과 다른 칸: 시트·행·열·전→후."""
        out = []
        for (sheet, row, col), v in sorted(self._patches.items()):
            out.append({"시트": sheet, "행": row, "열": self._baseline.value(sheet, 1, col) or col,
                        "전": cell_text(self._baseline.value(sheet, row, col)), "후": cell_text(v)})
        return out

    @property
    def changed_cells(self) -> int:
        return len(self._patches)

    def _commit(self, what: str) -> None:
        self._revision[what] += 1
        if not (self.autosave_dir and self.path and self._base is not None):
            return
        try:
            WorkbookWriter(self._base).save(self.path, self._patches, clear_results=True, expect_sha256=self._path_sha)
            self._path_sha = sha256_file(self.path)
            self.autosaved_at = dt.datetime.now().strftime("%H:%M:%S")
            self.autosave_error = ""
        except (WorkbookLocked, SourceChanged, OSError, ValueError) as e:
            self.autosave_error = str(e)

    # ------------------------------------------------------------------ 저장
    def _catalog_note(self) -> str:
        book = self._engine.catalog.price_book if self._engine else None
        return (f"모델 정보 테이블: data/catalog (실행 {dt.date.today().isoformat()}). "
                f"가격표: {book.name} (~{book.valid_to})" if book else "가격표 없음")

    def _write_results(self, wb) -> None:
        rows = [self._result_row(i) for i in range(len(self.selections))]
        write_results(wb, rows, self.loaded.project, self._catalog_note(),
                      PriceSheet(self.price_summary(), self.price_header()))

    def _ready(self) -> None:
        if self.loaded is None:
            raise NoWorkbook("열린 워크북이 없다")
        if self._stale:
            self.run()

    def save(self, out: Path | None = None) -> Path:
        """결과 시트 5개와 바뀐 칸을 쓴다. out이 없으면 작업 파일에 쓴다. 파일이 열려 있으면 WorkbookLocked
        (PermissionError), 연 뒤에 작업 파일이 바뀌었으면 SourceChanged."""
        with self._lock:
            self._ready()
            target = Path(out) if out else self.path
            same = self.path is not None and target.resolve() == self.path.resolve()
            WorkbookWriter(self._base).save(target, self._patches, self._write_results,
                                            expect_sha256=self._path_sha if same else None)
            if same:
                self._path_sha = sha256_file(target)
            return target

    def save_to_source(self) -> Path:
        """[원래 파일에 저장]: 경로로 연 원본에 결과와 바뀐 칸을 쓴다. 연 뒤에 원본이 바뀌었으면 덮어쓰지 않는다."""
        with self._lock:
            if self.source is None:
                raise SessionError("업로드한 워크북은 원래 위치를 모른다 — [결과 워크북 받기]로 내려받는다")
            self._ready()
            WorkbookWriter(self._base).save(self.source, self._patches, self._write_results,
                                            expect_sha256=self._source_sha or None)
            self._source_sha = sha256_file(self.source)
            return self.source

    def result_bytes(self) -> bytes:
        """결과 시트와 바뀐 칸이 든 워크북 (내려받기)."""
        with self._lock:
            self._ready()
            return WorkbookWriter(self._base).to_bytes(self._patches, self._write_results)

    def result_file_name(self) -> str:
        stem = Path(self.source_name or "project").stem
        return f"{stem}_result_{dt.date.today().strftime('%y%m%d')}.xlsx"

    # ------------------------------------------------------------------ 자료 상태·모델 테이블 (워크북 없이)
    def _status(self):
        if self._catalog_status is None:
            self._catalog_status = catalog_status.collect(self.repo)
        return self._catalog_status

    def data_status(self) -> DataStatus:
        st = self._status()
        book = self.repo.prices.price_book()
        sup = st.tables["ico_supplement"]
        sup_blank = sum(1 for row in sup.rows for c in row if c.state == "request")
        book_txt = f"{book.name} (~{book.valid_to}, sha256 {book.source_sha256[:8]})" if book else "가격표 없음"
        customer = self.loaded.project.customer if self.loaded else ""
        terms = terms_for(customer, self.repo.prices.customer_terms())
        hist = self.history.load()
        return DataStatus({d: len(v) for d, v in st.requests.items()}, len(st.conflicts), book_txt,
                          f"보충표 {len(sup.rows)}키, 가격 빈 칸 {sup_blank} (NOAH 영업 요청)", str(terms), str(hist))

    def catalog_tables(self) -> list[str]:
        return list(catalog_status.TABLE_KEYS)

    def catalog_legend(self) -> list[tuple[str, str, str]]:
        return catalog_status.legend()

    def catalog_view(self, table: str, depts: Sequence[str] = ()) -> CatalogView:
        st = self._status().tables[table]
        keep = [i for i, row in enumerate(st.rows)
                if not depts or any(c.state == "request" and c.provider in depts for c in row)]
        rows = [st.rows[i] for i in keep]
        return CatalogView(table, st.columns, st.descriptions, [st.keys[i] for i in keep],
                           [[c.value for c in r] for r in rows], [[c.fill for c in r] for r in rows],
                           [[c.font for c in r] for r in rows], [[c.calc for c in r] for r in rows], len(st.rows))

    def request_workbook(self) -> bytes:
        """빈 칸 요청 워크북 (gaps.py와 같다)."""
        return catalog_status.render_bytes(self._status())

    @staticmethod
    def blank_template() -> bytes:
        return TEMPLATE.read_bytes()

    def autosave_info(self) -> dict:
        return {"path": self.path, "source": self.source, "at": self.autosaved_at, "error": self.autosave_error,
                "changed": len(self._patches)}


def _sha(data: bytes) -> str:
    import hashlib
    return hashlib.sha256(data).hexdigest()


def _read_meta(work: Path) -> dict:
    p = Path(work).with_suffix(".json")
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
