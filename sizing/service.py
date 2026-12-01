"""응용 서비스 — 화면과 명령줄이 함께 쓰는 입구 (SizingSession).

엑셀은 밸브 데이터를 들여오는 데만 쓴다(2026-12-01 사용자 결정). 프로젝트(일반 설정·밸브 줄·줄마다 고른 해법과
최종 단가)는 앱 프로젝트 파일(JSON, repository.ProjectStore)에 있고 바뀔 때마다 자동 저장한다. 결과는 저장하지
않는다 — 같은 모델 표·설정·줄이면 같은 결과가 나온다(열 때 다시 돈다).
흐름은 AX(RQM) 전동 사이징 툴과 같다: 일반 설정 → 엑셀 가져오기 → 밸브 줄 고치기 → 사이징 실행 → 결과·대안
→ 가격 → 결과 워크북 내보내기. 데이터시트·견적서는 다음 단계다.
판단은 엔진·도메인이, 해석은 project_parse가, 파일 형식은 저장소·출력이 한다. 여기서는 순서만 잇는다.
"""
from __future__ import annotations

import copy
import datetime as dt
import math
import os
import re
import threading
from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import Any, Mapping, Sequence

from . import workbook_schema as W
from .domain.pricing import PriceProposal, PriceSummary, SalesHistory, config_text, terms_for
from .domain.project import ValveTag
from .domain.status import Status
from .domain.verifier import VerifyResult, verify
from .engine import Selection, SizingEngine
from .output import catalog_status
from .output.explain import Explanation, build_explanation
from .output.content import (PRICE_COLUMNS, SELECTION_COLUMNS, PriceSheet, ResultRow, nearest_rejected, price_values,
                             problems, selection_values, summary_text, verify_text)
from .output.result_sheets import results_workbook_bytes
from .project_parse import LineRecord, LoadedProject, default_settings, load_project, parse_settings
from .repository import (PROJECT_FORMAT, PROJECT_VERSION, ROOT, CatalogRepository, HistoryRepository, InputError,
                         ProjectFileError, ProjectStore, ValveWorkbook, WorkbookLocked, write_file_atomic)

TEMPLATE = ROOT / "templates" / "valve_input.xlsx"

__all__ = ["SizingSession", "SessionError", "NoProject", "StaleResults", "WorkbookLocked", "policy_dict",
           "verifier_input", "tag_id"]


class SessionError(Exception):
    """화면에 그대로 보이는 한국어 문장."""


class NoProject(SessionError):
    pass


class StaleResults(SessionError):
    pass


def policy_dict(pol) -> dict:
    return {"sf": pol.sf, "torque_margin": pol.torque_margin, "op_time_margin": pol.op_time_margin,
            "min_design_kgm": pol.min_design_kgm, "shortfall_tol": pol.shortfall_tol, "op_time_tol": pol.op_time_tol,
            "setting_step": pol.setting_step}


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
        "tag": tag.tag, "torque_kgm": r.torque.kgm if r.torque else None, "torque_nm": r.torque.nm if r.torque else None,
        "angle": v.angle_deg,
        "thrust_kgf": r.thrust.kgf if r.thrust else None, "lift_mm": v.lift_mm, "pitch_mm": v.stem.pitch_mm,
        "starts": v.stem.starts, "turns": v.turns_given, "op_time_kind": r.op_time.kind,
        "op_time_max_s": hi, "op_time_lo_s": lo, "op_time_target_s": target, "flange": v.flange, "stem_mm": v.stem.size_mm,
        "rising": v.stem.rising, "mode": r.mode, "hz": hz,
    }


def tag_id(tag: ValveTag) -> str:
    """태그 열쇠: 시트 + 행 (ASCII — 화면 위젯 key에 그대로 쓴다). 예: pt-5, mt-14. 프로젝트 파일의 줄 열쇠와 같다."""
    return f"{'mt' if tag.sheet == W.SHEET_MT else 'pt'}-{tag.line}"


def clean_path(text) -> Path:
    """탐색기 '경로로 복사'의 따옴표·앞뒤 공백을 벗기고 %VAR%·~를 푼다."""
    s = str(text or "").strip().strip('"').strip("'").strip()
    return Path(os.path.expanduser(os.path.expandvars(s)))


def _now() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def _safe(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", " ".join(str(name or "").split()))[:40] or "project"


def new_state(name: str) -> dict:
    """빈 프로젝트 (일반 설정은 기본값)."""
    now = _now()
    return {"format": PROJECT_FORMAT, "version": PROJECT_VERSION, "name": name, "created": now, "updated": now,
            "source": None, "settings": default_settings(), "lines": [], "decisions": {}}


def _records(state: dict) -> list[LineRecord]:
    return [LineRecord(l["kind"], int(l["row"]), dict(l["values"])) for l in state["lines"]]


# ---------------------------------------------------------------- 칸 글자 ↔ 값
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
    """편집기 글자 → 칸 값. 숫자 열·원래 숫자였던 칸은 숫자로, 나머지는 글자 그대로. 빈 글자·NaN은 빈 칸."""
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


def setting_value(key: str, v):
    """일반 설정 칸 값: 글자·프리셋은 글자, 숫자는 숫자(빈 값 = 빈 칸), 계열은 'NA, SA' 글자."""
    kind = W.SETTINGS_KIND[key]
    label = W.SETTINGS_LABEL[key]
    if v is None or (isinstance(v, float) and math.isnan(v)):
        if kind == "families":
            raise SessionError(f"{label}: 하나 이상 고른다")
        return None
    if kind == "families":
        words = [str(x) for x in v] if isinstance(v, (list, tuple, set, frozenset)) else str(v).replace(";", ",").split(",")
        words = [" ".join(w.split()).upper() for w in words if str(w).strip()]
        if not words:
            raise SessionError(f"{label}: 하나 이상 고른다")
        return ", ".join(dict.fromkeys(words))
    if kind == "number":
        if _is_number(v):
            return v
        s = str(v).strip()
        if s == "":
            return None
        n = _number(s)
        if n is None:
            raise SessionError(f"{label}: '{s}'는 숫자가 아니다")
        return n
    s = " ".join(str(v).split())
    return s or None


def _pol_text(p) -> str:
    sf = f"SF {p.sf:g}" if p.sf else "SF 미지정"
    parts = [sf]
    if p.torque_margin:
        parts.append(f"토크 마진 {p.torque_margin:.0%}")
    if p.setting_step:
        parts.append(f"설정 단위 {p.setting_step:.0%}")
    if p.op_time_margin:
        parts.append(f"작동시간 여유 {p.op_time_margin:.0%}")
    if p.min_design_kgm:
        parts.append(f"설계 토크 최소 {p.min_design_kgm:g} kg·m")
    if p.shortfall_tol:
        parts.append(f"부족 허용오차 {p.shortfall_tol * 100:g}%")
    rule = f"기준 = 토크 × {p.sf_value:g}" + (f" ÷ {1 - p.torque_margin:g}" if p.torque_margin else "")
    return f"{p.name} ({' · '.join(parts)}) → {rule}"


# ---------------------------------------------------------------- 화면에 주는 묶음
@dataclass(frozen=True)
class InputRow:
    line: int                        # 줄 열쇠 (가져온 엑셀의 행 번호)
    values: dict[str, str | None]    # 머리글 → 글자
    issues: tuple[str, ...]          # 그 줄의 [오류]·[확인]


@dataclass(frozen=True)
class InputTable:
    kind: str                        # PT | MT
    revision: int
    columns: list[str]               # 편집 열 머리글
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
    explanation: Explanation | None = None     # 산출 근거 (변수·계산 단계·본품+구성·왜 이 모델인가)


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
    repo: CatalogRepository = field(default_factory=CatalogRepository)
    history: HistoryRepository = field(default_factory=HistoryRepository)
    store: ProjectStore | None = None        # None이면 자동 저장하지 않는다 (명령줄)
    state: dict | None = None                # 프로젝트 (JSON과 같은 모양)
    path: Path | None = None                 # 프로젝트 파일
    loaded: LoadedProject | None = None
    selections: list[Selection] = field(default_factory=list)
    verifications: dict[int, VerifyResult] = field(default_factory=dict)

    KINDS = ("PT", "MT")                     # 밸브 입력 하위 탭 순서
    DEPARTMENTS = tuple(catalog_status.DEPTS)

    def __post_init__(self):
        self._lock = threading.RLock()
        self._revision = {"settings": 0, "PT": 0, "MT": 0, "results": 0}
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
        self.saved_at = ""
        self.save_error = ""

    @classmethod
    def for_screen(cls, home: Path | None = None, **kw) -> "SizingSession":
        """화면용: 프로젝트를 앱 폴더(home/projects, 기본 %LOCALAPPDATA%\\actuator-sizing\\projects)에 자동 저장한다."""
        return cls(store=ProjectStore(Path(home) / "projects" if home else None), **kw)

    # ------------------------------------------------------------------ 프로젝트
    @property
    def has_project(self) -> bool:
        return self.state is not None

    def _need_project(self) -> None:
        if self.state is None:
            raise NoProject("열린 프로젝트가 없다 — 엑셀을 가져오거나 프로젝트를 연다")

    def _adopt(self, state: dict, path: Path | None) -> None:
        self.state, self.path = state, path
        self._reparse()
        self._stale = True
        self.selections, self.verifications, self._proposals, self._index = [], {}, [], {}
        self._tables = {}
        self.saved_at, self.save_error = "", ""
        for k in self._revision:
            self._revision[k] += 1

    def _reparse(self) -> None:
        self.loaded = load_project(self.state["settings"], _records(self.state), self.state["decisions"])

    def _save(self) -> None:
        self.state["updated"] = _now()
        if not (self.store and self.path):
            return
        try:
            self.store.save(self.state, self.path)
            self.saved_at = dt.datetime.now().strftime("%H:%M:%S")
            self.save_error = ""
        except (OSError, WorkbookLocked) as e:
            self.save_error = str(e)

    def _commit(self, what: str) -> None:
        self._revision[what] += 1
        self._save()

    def new_project(self, name: str = "") -> Path | None:
        with self._lock:
            name = " ".join(str(name or "").split()) or "새 프로젝트"
            self._adopt(new_state(name), self.store.new_path(name) if self.store else None)
            self._save()
            return self.path

    def import_excel(self, name: str, data: bytes) -> str:
        """밸브 데이터 엑셀을 들여온다. 열린 프로젝트가 없으면 파일 이름으로 새 프로젝트를 만들고(옛 워크북이면 Project
        시트 값을 일반 설정으로), 있으면 그 프로젝트의 밸브 줄을 바꾼다(일반 설정은 그대로). 엑셀에는 다시 쓰지 않는다."""
        if Path(name).suffix.lower() != ".xlsx":
            raise SessionError(f"{name}: .xlsx 엑셀만 가져온다 (빈 양식은 templates/valve_input.xlsx)")
        try:
            imp = ValveWorkbook.read(data, name)
        except InputError as e:
            raise SessionError(str(e)) from e
        if not imp.records:
            raise SessionError("\n".join(imp.errors) or f"{name}: 밸브 줄이 없다")
        with self._lock:
            fresh = self.state is None
            state = new_state(Path(name).stem) if fresh else copy.deepcopy(self.state)
            if fresh:
                state["settings"].update(imp.settings)
            state["lines"] = [{"kind": r.kind, "row": r.row, "values": dict(r.values)} for r in imp.records]
            state["decisions"] = {k: dict(v) for k, v in imp.decisions.items()}
            state["source"] = {"file": name, "sha256": imp.sha256, "imported": _now()}
            path = (self.store.new_path(state["name"]) if self.store else None) if fresh else self.path
            self._adopt(state, path)
            self._save()
        n = imp.counts()
        msg = f"{name}: Part-turn {n['PT']}줄, Multi-turn {n['MT']}줄을 가져왔다"
        if imp.settings and fresh:
            msg += f" · 옛 Project 시트 {len(imp.settings)}칸을 일반 설정으로 읽었다"
        elif imp.settings:
            msg += " · 옛 Project 시트는 읽지 않았다(이 프로젝트의 일반 설정을 그대로 쓴다)"
        if imp.errors:
            msg += " · " + " / ".join(imp.errors)
        if imp.ignored:
            msg += f" · 읽지 않은 열 {len(imp.ignored)}개 ({', '.join(imp.ignored[:6])}{' …' if len(imp.ignored) > 6 else ''})"
        return msg

    def import_path(self, path) -> str:
        """로컬 경로의 밸브 데이터 엑셀을 가져온다(읽기만 한다)."""
        p = clean_path(path)
        if not str(p).strip() or str(p) == ".":
            raise SessionError("엑셀 경로가 비었다")
        if p.name.startswith("~$"):
            raise SessionError(f"{p.name}은(는) 엑셀이 만든 잠금 파일이다. 원래 파일을 고른다")
        if p.suffix.lower() != ".xlsx":
            raise SessionError(f"{p.name}: .xlsx 엑셀만 가져온다 (빈 양식은 templates/valve_input.xlsx)")
        if not p.is_file():
            raise SessionError(f"파일이 없다: {p}")
        return self.import_excel(p.name, p.read_bytes())

    def open_project(self, path) -> Path:
        """프로젝트 파일을 연다. 결과는 저장하지 않으므로 줄이 있으면 바로 다시 돌린다."""
        p = clean_path(path)
        try:
            state = (self.store or ProjectStore()).load(p)
        except (ProjectFileError, OSError) as e:
            raise SessionError(str(e)) from e
        with self._lock:
            self._adopt(state, p)
        if state["lines"]:
            self.run()
        return p

    def open_project_bytes(self, name: str, data: bytes) -> Path | None:
        """올린 프로젝트 파일을 연다. 앱 폴더에 사본을 만들어 그 사본에 자동 저장한다."""
        try:
            state = ProjectStore.loads(data, name)
        except ProjectFileError as e:
            raise SessionError(str(e)) from e
        with self._lock:
            path = self.store.new_path(state.get("name") or Path(name).stem) if self.store else None
            self._adopt(state, path)
            self._save()
        if state["lines"]:
            self.run()
        return path

    def recent_projects(self, n: int = 8) -> list[dict]:
        return self.store.recent(n) if self.store else []

    def rename_project(self, name: str) -> str:
        with self._lock:
            self._need_project()
            name = " ".join(str(name or "").split())
            if not name:
                raise SessionError("프로젝트 이름이 비었다")
            self.state["name"] = name
            self._save()
            return name

    def project_bytes(self) -> bytes:
        self._need_project()
        return ProjectStore.dumps(self.state)

    def project_file_name(self) -> str:
        return f"{_safe(self.state['name'] if self.state else 'project')}.json"

    def project_info(self) -> dict:
        self._need_project()
        src = self.state.get("source") or {}
        counts = {k: sum(1 for l in self.state["lines"] if l["kind"] == k) for k in self.KINDS}
        return {"name": self.state["name"], "path": self.path, "saved_at": self.saved_at, "error": self.save_error,
                "source": src.get("file"), "customer": self.state["settings"].get("customer") or "", "counts": counts}

    # ------------------------------------------------------------------ 일반 설정 (AX General)
    @staticmethod
    def settings_fields(group: str) -> list[dict]:
        """일반 설정 묶음의 칸: key, label, kind, help, choices(프리셋·계열), labels(계열 이름)."""
        spec = {k: (label, kind, help_) for k, label, kind, _d, help_ in W.SETTINGS_FIELDS}
        out = []
        for key in W.SETTINGS_GROUPS[group]:
            label, kind, help_ = spec[key]
            choices = W.PRESETS_MT if kind == "preset" else (list(W.PT_FAMILIES) if kind == "families" else None)
            out.append({"key": key, "label": label, "kind": kind, "help": help_, "choices": choices,
                        "labels": dict(W.PT_FAMILIES) if kind == "families" else None})
        return out

    def settings_values(self) -> dict:
        self._need_project()
        return {k: self.state["settings"].get(k, W.SETTINGS_DEFAULT[k]) for k in W.SETTINGS_KEYS}

    def set_settings(self, values: Mapping[str, Any]) -> int:
        """일반 설정을 바꾼다. 다시 해석해 새 [오류]가 나면 아무것도 바꾸지 않는다. 바꾼 칸 수를 준다."""
        with self._lock:
            self._need_project()
            cur = self.state["settings"]
            new = dict(cur)
            changed = 0
            for key, v in values.items():
                if key not in W.SETTINGS_KIND:
                    raise SessionError(f"일반 설정에 '{key}' 칸이 없다")
                tv = setting_value(key, v)
                if not _same(cur.get(key, W.SETTINGS_DEFAULT[key]), tv):
                    new[key] = tv
                    changed += 1
            if not changed:
                return 0
            before = parse_settings(cur)[1]
            fresh = [e for e in parse_settings(new)[1] if e not in before]
            if fresh:
                raise SessionError("\n".join(fresh))
            self.state["settings"] = new
            self._reparse()
            self._stale = True
            self._commit("settings")
            return changed

    def settings_summary(self) -> list[str]:
        """지금 설정을 말로: 공통 한 줄, Part-turn 한 줄, Multi-turn 한 줄."""
        self._need_project()
        st, errs, warns = parse_settings(self.state["settings"])
        fams = " · ".join(label for code, label in W.PT_FAMILIES.items() if code in st.pt_families)
        ex = f"방폭 {st.ex.raw}" if st.ex.required else "비방폭"
        amb = ""
        if st.ambient[0] is not None or st.ambient[1] is not None:
            amb = f" · 주위온도 {'' if st.ambient[0] is None else f'{st.ambient[0]:g}'}~" \
                  f"{'' if st.ambient[1] is None else f'{st.ambient[1]:g}'}°C"
        lines = [f"공통: {st.power or '전원 미입력'} · {st.hz} Hz · {st.ip or 'IP 미입력'} · {ex}{amb}",
                 f"Part-turn 계열: {fams} — {_pol_text(st.policy_part)}",
                 f"Multi-turn 계열: MA 직결 — {_pol_text(st.policy_multi)}"]
        return lines + errs + warns

    # ------------------------------------------------------------------ 밸브 줄 (AX Valve input / Actuator details)
    def _columns(self, kind: str) -> list[tuple[str, str]]:
        """편집기 열: 빈 양식 열 + 구성 열 + 줄에 값이 있는 선택 열 (workbook_schema 순서)."""
        present = {k for l in self.state["lines"] if l["kind"] == kind for k in l["values"]}
        show = set(W.TEMPLATE[kind]) | set(W.CONFIG_KEYS) | present
        return [(h, k) for h, k in W.COLUMNS[kind] if k in show]

    def lines_table(self, kind: str) -> InputTable:
        self._need_project()
        rev = self._revision[kind]
        cached = self._tables.get(kind)
        if cached and cached.revision == rev:
            return cached
        cols = self._columns(kind)
        sheet = W.SHEET_OF_KIND[kind]
        rows = []
        for l in sorted((l for l in self.state["lines"] if l["kind"] == kind), key=lambda l: l["row"]):
            rows.append(InputRow(l["row"], {h: cell_text(l["values"].get(k)) for h, k in cols},
                                 tuple(self.loaded.issues_for(sheet, l["row"]))))
        table = InputTable(kind, rev, [h for h, _k in cols], rows)
        self._tables[kind] = table
        return table

    def apply_line_edits(self, kind: str, revision: int, edited_rows: Mapping | None = None,
                         added_rows: Sequence[Mapping] = (), deleted_rows: Sequence[int] = ()) -> int:
        """화면 편집기 상태(바꾼 칸·더한 줄·지운 줄)를 프로젝트 줄에 반영한다. 반영한 칸 수를 준다. 결과는 낡음이 된다."""
        with self._lock:
            self._need_project()
            table = self._tables.get(kind)
            if table is None or revision != self._revision[kind] or table.revision != revision:
                raise SessionError("편집기가 낡았다 — 다시 그린 표에서 고친다")
            key_of = {h: k for h, k in W.COLUMNS[kind]}
            lines = {l["row"]: l for l in self.state["lines"] if l["kind"] == kind}
            n = 0
            for pos, ch in (edited_rows or {}).items():
                vals = lines[table.rows[int(pos)].line]["values"]
                for h, v in ch.items():
                    if h not in table.columns:
                        continue
                    k = key_of[h]
                    new = typed_value(k, v, vals.get(k))
                    if _same(vals.get(k), new):
                        continue
                    if new is None:
                        vals.pop(k, None)
                    else:
                        vals[k] = new
                    n += 1
            last = max(list(lines) + [1])
            for row in added_rows:
                vals = {key_of[h]: typed_value(key_of[h], v) for h, v in row.items() if h in table.columns}
                vals = {k: v for k, v in vals.items() if v is not None}
                if vals:
                    last += 1
                    self.state["lines"].append({"kind": kind, "row": last, "values": vals})
                    n += len(vals)
            deleted = {table.rows[int(pos)].line for pos in deleted_rows}
            gone = deleted | {r for r, l in lines.items() if not l["values"]}     # 칸을 모두 지운 줄도 뺀다
            if gone:
                self.state["lines"] = [l for l in self.state["lines"] if not (l["kind"] == kind and l["row"] in gone)]
                for r in gone:
                    self.state["decisions"].pop(f"{kind.lower()}-{r}", None)
                n += len(deleted)
            if n:
                self._reparse()
                self._stale = True
                self._commit(kind)
            return n

    # ------------------------------------------------------------------ 실행
    @property
    def stale(self) -> bool:
        """결과가 입력과 맞지 않는다 (아직 돌리지 않았거나, 돌린 뒤 입력·설정이 바뀌었다)."""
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
            self._need_project()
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
        gear = b.drive.gearbox.code if b and not b.drive.is_direct else None
        return PriceProposal(tag_id(t), t.tag, t.sheet, t.line, t.qty, b.label if b else None, b.cost if b else None,
                             self._terms, hist, self.loaded.project.customer, t.decision.final_unit_price, priced, gear)

    def errors_for(self, tag: ValveTag) -> list[str]:
        return self.loaded.issues_for(tag.sheet, tag.line) if self.loaded else []

    # ------------------------------------------------------------------ 결과 (탭 3)
    def _result_index(self, tid: str) -> int:
        self._need_project()
        if self._stale:
            raise StaleResults("입력·설정이 바뀌어 결과가 낡았다 — 먼저 [사이징 실행]")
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
        # 화면 후보 목록: 최적안 + 대안 앞 20 + 가까운 탈락 5 + 평가 불가 5. 그 밖은 이름을 적어 고른다(거른 기어 조합 포함)
        ordered = ([b] if b else []) + list(s.alternatives[:20]) + [c for c, _ in nearest_rejected(s, 5)] \
            + list(s.not_evaluable[:5])
        for c in ordered:
            if c.label not in seen:
                seen.add(c.label)
                choices.append((c.label, str(c.status)))
        nearest = [f"{c.label}: {why.row.item} — {why.message}" if why else c.label for c, why in nearest_rejected(s, 3)]
        ne = [f"{c.label}: " + "; ".join(v.message for v in c.verdicts if v.status is Status.NOT_EVALUABLE)
              for c in s.not_evaluable[:5]]
        return TagDetail(tid, s.tag.tag, s.tag.sheet, s.tag.line, str(s.status), b.label if b else None,
                         s.chosen_by_user, checks, trace, cost, ver, verify_text(rr.verify), choices, nearest, ne,
                         problems(rr), build_explanation(s))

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
                if match is None:                      # 평가 전에 거른 기어 조합도 이름으로 고를 수 있다
                    pw = self.loaded.power_for(s.tag)
                    built = self._engine.drive_for_label(want, (pw.hz if pw and pw.hz else None)
                                                         or self.loaded.project.hz)
                    if built is None or built.motion is not s.tag.motion:
                        raise SessionError(f"'{label}'은(는) {s.tag.tag}의 후보가 아니다")
                    match = built.label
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
            self._set_decision(tid, "selected", label)
            self._commit("results")
            return sel

    # ------------------------------------------------------------------ 가격 (탭 4)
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
        lines.append("제안가 = ICO 원가 × 배수, 원 단위 반올림(.5 올림). 최종 단가는 사용자가 정한다(프로젝트 파일에 남는다)")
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
            checked = [(tid, self._result_index(tid), price_value(v)) for tid, v in prices.items()]
            for tid, i, v in checked:
                s = self.selections[i]
                new_tag = replace(s.tag, decision=replace(s.tag.decision, final_unit_price=v))
                self._replace_tag(i, new_tag)
                self.selections[i] = replace(s, tag=new_tag)
                self._proposals[i] = self._propose(self.selections[i])
                self._set_decision(tid, "final_price", v)
            if checked:
                self._commit("results")
            return len(checked)

    def accept_proposals(self, only_empty: bool = True) -> int:
        """제안가를 최종 단가로 넣는다(사용자가 누른다). 제안가가 없는 줄(ICO 미확인)은 건너뛴다."""
        picks = {p.tag_id: p.proposed_unit for p in self._proposals
                 if p.model and p.proposed_unit is not None and (p.final_unit is None or not only_empty)}
        return self.set_prices(picks)

    # ------------------------------------------------------------------ 결정
    def _replace_tag(self, i: int, new_tag: ValveTag) -> None:
        key = (new_tag.sheet, new_tag.line)
        proj = self.loaded.project
        self.loaded.project = replace(proj, tags=tuple(new_tag if (t.sheet, t.line) == key else t for t in proj.tags))

    def _set_decision(self, tid: str, key: str, value) -> None:
        d = self.state["decisions"].setdefault(tid, {})
        if value is None:
            d.pop(key, None)
        else:
            d[key] = value
        if not d:
            self.state["decisions"].pop(tid, None)

    # ------------------------------------------------------------------ 결과 워크북 (내보내기)
    def _catalog_note(self) -> str:
        book = self._engine.catalog.price_book if self._engine else None
        return (f"모델 정보 테이블: data/catalog (실행 {dt.date.today().isoformat()}). "
                f"가격표: {book.name} (~{book.valid_to})" if book else "가격표 없음")

    def _ready(self) -> None:
        self._need_project()
        if not self.state["lines"]:
            raise SessionError("밸브 줄이 없다 — 엑셀을 가져온다")
        if self._stale:
            self.run()

    def export_results_bytes(self) -> bytes:
        """결과 워크북(새 파일): 선정·검증·대안·빈 칸·가격. 밸브 데이터 엑셀에는 쓰지 않는다."""
        with self._lock:
            self._ready()
            rows = [self._result_row(i) for i in range(len(self.selections))]
            return results_workbook_bytes(rows, self.loaded.project, self._catalog_note(),
                                          PriceSheet(self.price_summary(), self.price_header()))

    def export_results(self, path) -> Path:
        """결과 워크북을 파일로 쓴다(명령줄). 파일이 엑셀에 열려 있으면 WorkbookLocked."""
        return write_file_atomic(Path(path), self.export_results_bytes())

    def result_file_name(self) -> str:
        return f"{_safe(self.state['name'] if self.state else 'project')}_result_{dt.date.today().strftime('%y%m%d')}.xlsx"

    # ------------------------------------------------------------------ 자료 상태·모델 테이블 (프로젝트 없이)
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
        """밸브 데이터 입력 빈 양식 (Part-turn·Multi-turn 시트, 필수 열만)."""
        return TEMPLATE.read_bytes()
