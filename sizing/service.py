"""SizingSession — 화면(NiceGUI)과 명령줄이 부르는 한 곳 (CLAUDE.md 층 ⑥).

흐름은 AX2009 RQM 사이징 툴(Inside Sales Guide Appendix 4, docs/rqm.md)과 SST(docs/sst.md)를 따른다:
0 데이터 → 1 기본 설정 → 2 밸브 데이터 → 3 계산·깡통 모델 → 4 구성·최종 모델 → 5 데이터시트.
앞 단계가 끝나야 다음 단계가 열린다.
"""

from __future__ import annotations

from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any

from sizing.batch import read_batch, template_bytes
from sizing.domain.catalog import Catalog
from sizing.domain.configuration import Configurator, FinalModel, OptionChoice
from sizing.domain.matching import LineResult, Match, Matcher
from sizing.domain.pricing import PriceBook, won
from sizing.domain.requirement import REQUIRES_GEARBOX, Requirement, SafetyFactor, Settings, Units  # noqa: F401 (화면이 쓴다)
from sizing.master import checks, registry
from sizing.master.binding import engine_tables
from sizing.master.reader import LoadedWorkbook, read_workbook
from sizing.master.schema import WORKBOOKS, Workbook
from sizing.output.content import SheetLine, match_row, summary_row
from sizing.output.datasheet import datasheet_bytes
from sizing.project import Project, recent_projects

ROOT = Path(__file__).resolve().parents[1]
MASTER_DIR = ROOT / "master"

STEPS: tuple[tuple[str, str], ...] = (
    ("data", "데이터"),
    ("settings", "기본 설정"),
    ("valves", "밸브 데이터"),
    ("results", "계산 · 깡통 모델"),
    ("configure", "구성 · 최종 모델"),
    ("datasheet", "데이터시트"),
)


@dataclass(frozen=True)
class StepState:
    """단계 하나의 상태. 화면 왼쪽 단계 목록이 그대로 읽는다."""

    index: int
    key: str
    title: str
    done: bool
    enabled: bool


class SizingSession:
    """사이징 한 건(프로젝트)의 상태와 동작. 화면은 이 객체만 부른다."""

    def __init__(self, master_dir: Path = MASTER_DIR, project: Project | None = None) -> None:
        self.master_dir = Path(master_dir)
        self.project = project or Project()
        self.loaded: dict[str, LoadedWorkbook] = {}
        self.catalog: Catalog | None = None
        self.prices: PriceBook | None = None
        self.results: dict[str, LineResult] = {}
        self._done: set[str] = set()
        self._generation = 0  # 결과를 무효로 하는 변경마다 오른다 — 도는 중인 계산이 옛 입력의 결과를 들여놓지 않게(run)
        self.notices: list[str] = []  # 화면이 한 번 알린다 (예: 열지 못한 프로젝트 파일)
        self._read_master()

    # ── 프로젝트 ──
    _shared: dict[Path, SizingSession] = {}

    @classmethod
    def shared(cls) -> SizingSession:
        """화면이 쓰는 세션 — 앱 홈 하나에 하나다. 처음 한 번만 최근 프로젝트를 이어서 연다(resume).

        페이지를 열 때마다 resume하면 계산을 다시 하는데, part-turn(MA × 웜기어)은 15줄에 2초가 넘게 걸려
        그동안 이벤트 루프가 막히고 브라우저 연결이 끊겼다. 원본 엑셀을 고친 뒤에는 0단계 [다시 읽기]로 다시 읽는다.
        """
        key = registry.home()
        if key not in cls._shared:
            cls._shared[key] = cls.resume()
        return cls._shared[key]

    @classmethod
    def resume(cls, master_dir: Path = MASTER_DIR) -> SizingSession:
        """가장 최근 프로젝트를 이어서 연다. 열지 못하는 파일(깨짐 · 다른 형식 · 더 새 판)은 건너뛰고 알린다 —
        파일 하나가 앱 전체를 막지 않는다. 결과는 저장하지 않으므로 다시 계산한다."""
        notices, project = [], None
        for path in recent_projects():
            try:
                project = Project.load(path)
                break
            except Exception as err:  # noqa: BLE001 — 어떤 파일이든 건너뛰고 이유를 알린다
                notices.append(f"{path.name}을 열지 못해 건너뛰었다: {err}")
        session = cls(master_dir, project)
        session.notices = notices
        session._recompute()
        return session

    def _recompute(self) -> None:
        if self.project.lines and self.project.settings_applied and self.catalog:
            self.run()

    def _invalidate(self) -> None:
        """결과를 버리고 세대를 올린다. 도는 중인 계산(run)은 끝나도 옛 입력으로 낸 결과를 들여놓지 않는다."""
        self._generation += 1
        self.results = {}

    def new_project(self, name: str) -> None:
        self.project = Project(name=name.strip() or "새 프로젝트")
        self._invalidate()
        self._done = set()

    def open_project(self, path: str) -> None:
        project = Project.load(Path(path))  # 못 열면 여기서 멈춘다 — 지금 프로젝트는 그대로다
        self.project = project
        self._invalidate()
        self._done = set()
        self._recompute()

    @staticmethod
    def recent() -> list[dict[str, str]]:
        return [{"path": str(p), "name": p.stem} for p in recent_projects()]

    # ── 0 데이터 ──
    def _books(self) -> tuple[Workbook, ...]:
        return WORKBOOKS  # 사이징(sizing.xlsx) · 구성(configuration.xlsx) · 가격(prices.xlsx)

    def reload_master(self) -> None:
        """0단계 [다시 읽기] — 원본이 바뀌었을 수 있으니 결과를 버리고 구성 확정도 다시 하게 한다."""
        self._read_master()
        self.project.configured = False

    def _read_master(self) -> None:
        self.loaded = {}
        for book in self._books():
            path = self.master_dir / book.filename
            if path.exists():
                self.loaded[book.name] = read_workbook(path, book)
        # 시트 · 원본 사이 점검 (참조 · 값 규칙) — 오류는 불러오기를 막는다 (sizing/master/checks.py)
        for name, issues in checks.check(self.loaded).items():
            self.loaded[name].issues.extend(issues)
        rows = {n: {s: t.rows for s, t in lw.tables.items()} for n, lw in self.loaded.items() if not lw.errors}
        # 엔진은 사이징 원본(액추에이터 · 기어박스)과 구성 원본(옵션)을 엔진 꼴로 펼친 표를 받는다 (sizing/master/binding.py)
        self.catalog = (Catalog(engine_tables(rows["sizing"], rows["configuration"]))
                        if "sizing" in rows and "configuration" in rows else None)
        self.prices = PriceBook(rows["prices"]) if "prices" in rows else None
        self._invalidate()

    def master_status(self) -> list[dict[str, Any]]:
        out = []
        for book in self._books():
            lw = self.loaded.get(book.name)
            if lw is None:
                out.append({"workbook": book.filename, "title": book.title, "state": "✗", "path": str(self.master_dir / book.filename),
                            "errors": ["파일이 없다"], "sheets": [], "accepted_at": None})
                continue
            st = registry.status(lw)
            out.append({
                "workbook": book.filename, "title": book.title, "state": st.state, "path": st.path,
                "sha256": st.file_sha256[:12], "accepted_at": st.accepted_at, "errors": [str(e) for e in lw.errors],
                "layout_from": st.layout_from, "layout": book.layout,
                "changed_cells": sum(len(c.cells) for s in st.sheets for c in s.changes),
                "changed_rows": sum(1 for s in st.sheets for c in s.changes if c.kind != "Modified"),
                "warnings": [str(i) for i in lw.issues if i.level == checks.WARN],
                "sheets": [{"name": s.name, "card": book.sheet(s.name).card, "rows": s.rows, "state": s.state, **s.counts(),
                            "changes": [{"kind": c.kind, "key": " | ".join(str(k) for k in c.key),
                                         "cells": "; ".join(f"{x.column}: {x.before} → {x.after}" for x in c.cells)}
                                        for c in s.changes]}
                           for s in st.sheets],
            })
        return out

    def blank_cells(self) -> list[dict[str, Any]]:
        """채울 곳별 빈 칸(미확인) — NOAH 기술 · NOAH 영업 · 삼보에 물을 것 (sizing/master/checks.py)."""
        return [{"provider": g.provider, "count": g.count,
                 "cells": [{"sheet": c.sheet, "column": c.column, "count": c.count, "keys": ", ".join(c.keys)} for c in g.cells]}
                for g in checks.blanks(self.loaded.values())]

    def accept_master(self) -> None:
        """원본들을 함께 받아들인다 — 하나라도 오류가 있으면 아무것도 적지 않는다(반쯤 받아들인 기록이 남지 않게)."""
        bad = [f"{lw.book.filename} 오류 {len(lw.errors)}개" for lw in self.loaded.values() if lw.errors]
        if bad:
            raise ValueError(", ".join(bad) + " — 고친 뒤 불러온다")
        registry.accept(*self.loaded.values())  # 기록(state.json)은 한 번에 쓴다

    @property
    def data_ready(self) -> bool:
        return len(self.loaded) == len(self._books()) and all(s["state"] == "✓" for s in self.master_status())

    # ── 1 기본 설정 ──
    @property
    def settings(self) -> Settings:
        return self.project.settings

    def apply_settings(self, settings: Settings, header: dict[str, Any] | None = None, customer: str | None = None) -> None:
        self.project.settings = settings
        if header is not None:
            self.project.header = header
        if customer is not None:
            self.project.customer = customer or None
        self.project.settings_applied = True
        self.project.configured = False
        self._invalidate()

    # ── 2 밸브 데이터 ──
    @staticmethod
    def batch_template() -> bytes:
        return template_bytes()

    def import_batch(self, content: bytes, filename: str) -> list[str]:
        """올린 Batch를 줄로 바꾼다. 돌려주는 것 = 오류(고쳐서 다시 올린다) + 알림. 오류가 있으면 2단계가 끝나지 않는다."""
        batch = read_batch(content)
        self.project.lines = batch.lines
        self.project.batch_issues = batch.issues
        self.project.batch_errors = batch.errors
        self.project.batch_file = filename
        header = {k: v for k, v in batch.header.items() if v}
        self.project.header = {**header, **{k: v for k, v in self.project.header.items() if v}}
        self.project.choices, self.project.options, self.project.handwheels = {}, {}, {}
        self.project.configured = False
        self._invalidate()
        return batch.errors + batch.issues

    def import_batch_path(self, path: str) -> list[str]:
        """이 PC의 경로로 가져오기 (따옴표는 떼고 읽는다)."""
        p = Path(path.strip().strip('"'))
        return self.import_batch(p.read_bytes(), p.name)

    def line_rows(self) -> list[dict[str, Any]]:
        return [ln.__dict__.copy() for ln in self.project.lines]

    def ranges_without_values(self) -> list[tuple[str, str]]:
        """구성 모델에 크기 · 속도 행이 하나도 없는 액추에이터 계열과 그 설명 (예: MS — NOAH 최신 토크표 대기)."""
        if not self.catalog:
            return []
        return [(r.range, r.description or "") for r in self.catalog.ranges.values()
                if not any(sp.size == a.size for a in self.catalog.sizes_in([r.range]) for sp in self.catalog.speeds)]

    def set_requires_gearbox(self, line_id: str, value: str | None) -> None:
        """줄의 Requires gearbox(SST a_requires_gearbox)를 바꾼다. Any · Yes · No가 아니면 비운다(= 1단계 값).
        결과는 다시 계산해야 하므로 지우고, 그 줄의 고른 조합과 구성 확정을 푼다."""
        value = value if value in REQUIRES_GEARBOX else None
        self.project.lines = [replace(ln, requires_gearbox=value) if ln.line_id == line_id else ln for ln in self.project.lines]
        self.project.choices.pop(line_id, None)
        self.project.configured = False
        self._invalidate()

    # ── 3 계산 ──
    def _price_of(self, m: Match) -> float | None:
        """순위 가격 = 액추에이터(크기 × kW) + 필요 옵션(1단계 설정 · 옵션 전원, 엔진의 RequiredOptions) + 기어박스(원가 × 배율)
        (DESIGN "판단"). 하나라도 미확인이면 미확인 — 순위는 정격 토크 → kW로 세운다."""
        if not self.prices:
            return None
        size = m.speed.size
        parts = [self.prices.actuator(size, m.speed.motor_kw).price_krw]
        parts += [self.prices.option(o, size).price_krw for o in m.values.get("RequiredOptions", ())]
        if m.gearbox is not None:
            parts.append(self.prices.gearbox(m.gearbox.name).price_krw)
        return None if any(p is None for p in parts) else sum(parts)

    def requirement(self, line_id: str) -> Requirement:
        line = next(ln for ln in self.project.lines if ln.line_id == line_id)
        return Requirement(line, self.project.settings)

    def run(self) -> bool:
        """계산한다(화면은 스레드에서 부른다). 시작할 때의 원본 · 설정 · 줄로 계산하고, 그사이 설정 · 줄 · 원본 · 프로젝트가
        바뀌었으면(세대가 다르면) 섞인 결과를 들여놓지 않고 False를 돌려준다."""
        if not self.catalog:
            raise RuntimeError("구성 모델을 읽지 못했다 — 0단계 데이터를 확인한다")
        generation, settings, lines = self._generation, self.project.settings, list(self.project.lines)
        matcher = Matcher(self.catalog, self._price_of)
        results = {ln.line_id: matcher.match(Requirement(ln, settings)) for ln in lines}
        if generation != self._generation:
            return False
        self.results = results
        return True

    def chosen(self, line_id: str) -> Match | None:
        res = self.results.get(line_id)
        if not res:
            return None
        label = self.project.choices.get(line_id)
        if label:
            for m in res.matches:
                if m.label == label:
                    return m
        return res.best

    def choose(self, line_id: str, label: str) -> None:
        """다른 조합을 고른다 — 그 줄의 옵션을 비우고, 구성 확정을 다시 하게 한다."""
        self.project.choices[line_id] = label
        self.project.options.pop(line_id, None)
        self.project.configured = False

    def summary_rows(self) -> list[dict[str, Any]]:
        return [summary_row(self.sheet_line(ln.line_id)) for ln in self.project.lines]

    def match_rows(self, line_id: str) -> list[dict[str, Any]]:
        res = self.results.get(line_id)
        return [match_row(m) for m in res.matches] if res else []

    def rejected_rows(self, line_id: str, limit: int = 10) -> list[dict[str, Any]]:
        res = self.results.get(line_id)
        if not res:
            return []
        rows = []
        for m in res.rejected[:limit]:
            reasons = [c.message for c in m.checks if not c.status.selectable]
            rows.append({"matching_result": m.label, "status": str(m.status), "reasons": "; ".join(reasons)})
        return rows

    def detail(self, line_id: str) -> dict[str, Any]:
        m = self.chosen(line_id)
        res = self.results.get(line_id)
        if not m:
            return {"input_issues": res.input_issues if res else []}
        return {
            "matching_result": m.label, "status": str(m.status),
            "checks": [{"name": c.name, "status": str(c.status), "message": c.message, "source": c.source or ""} for c in m.checks],
            "trace": [{"label": t.label, "expr": t.expr, "result": t.result, "source": t.source or ""} for t in m.trace],
            "values": m.values, "input_issues": res.input_issues if res else [],
        }

    # ── 4 구성 ──
    def configurator(self) -> Configurator:
        return Configurator(self.catalog, self.prices or PriceBook({}))

    def option_choices(self, line_id: str) -> list[OptionChoice]:
        m = self.chosen(line_id)
        if not m:
            return []
        chosen = set(self.project.options[line_id]) if line_id in self.project.options else None
        return self.configurator().choices(m, self.requirement(line_id), chosen)

    def selected_options(self, line_id: str) -> set[str]:
        if line_id in self.project.options:
            return set(self.project.options[line_id])
        return self.configurator().defaults(self.requirement(line_id), self.chosen(line_id))

    def set_options(self, line_id: str, codes: set[str]) -> None:
        self.project.options[line_id] = sorted(codes)

    def apply_options_to_all(self, codes: set[str]) -> None:
        for ln in self.project.lines:
            if self.chosen(ln.line_id):
                self.project.options[ln.line_id] = sorted(codes)

    def handwheel_choices(self, line_id: str) -> list[str]:
        m = self.chosen(line_id)
        return [h.hw_type for h in self.catalog.handwheels_for(m.speed.size)] if m and self.catalog else []

    def set_handwheel(self, line_id: str, hw_type: str | None) -> None:
        if hw_type:
            self.project.handwheels[line_id] = hw_type
        else:
            self.project.handwheels.pop(line_id, None)

    def final(self, line_id: str) -> FinalModel | None:
        m = self.chosen(line_id)
        if not m:
            return None
        return self.configurator().final(m, self.requirement(line_id), self.selected_options(line_id),
                                         self.project.handwheels.get(line_id))

    def proposal(self, line_id: str) -> dict[str, Any]:
        f = self.final(line_id)
        if not f:
            return {}
        mult, who = self.prices.multiplier(self.project.customer) if self.prices else (None, "가격표 없음")
        total = f.cost.total
        return {"lines": [{"item": p.item, "price": p.price_krw, "source": p.source or "", "note": p.note or ""} for p in f.cost.lines],
                "total": total, "multiplier": mult, "multiplier_from": who,
                "proposal": won(total * mult) if total is not None and mult is not None else None}

    # ── 5 데이터시트 ──
    def sheet_line(self, line_id: str) -> SheetLine:
        line = next(ln for ln in self.project.lines if ln.line_id == line_id)
        m = self.chosen(line_id)
        return SheetLine(line, Requirement(line, self.project.settings), m, self.final(line_id) if m else None)

    def datasheet(self) -> bytes:
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        return datasheet_bytes(items, self.project.settings.units, self.project.header)

    # ── 단계 ──
    def mark_done(self, key: str) -> None:
        """단계를 마쳤다고 적는다. 4단계 구성 확정은 프로젝트에 저장한다(새로 고침·다시 열기에도 남는다)."""
        if key == "configure":
            self.project.configured = True
        self._done.add(key)

    def _step_done(self, key: str) -> bool:
        if key == "data":
            return self.data_ready
        if key == "settings":
            return self.project.settings_applied
        if key == "valves":
            # 옛 프로젝트 파일은 토크 빈 칸을 batch_issues에 적었다 — 그것도 막는다
            return (bool(self.project.lines) and not self.project.batch_errors
                    and not any("Valve required torque" in i for i in self.project.batch_issues))
        if key == "results":
            return bool(self.results) and len(self.results) == len(self.project.lines)
        if key == "configure":
            return self.project.configured
        return key in self._done

    def steps(self) -> list[StepState]:
        """단계 목록. 첫 단계는 늘 열려 있고, 그다음은 앞 단계가 모두 끝나야 열린다."""
        states: list[StepState] = []
        open_ = True
        for i, (key, title) in enumerate(STEPS):
            done = self._step_done(key) and open_  # 잠긴 단계는 ✓로 보이지 않는다
            states.append(StepState(i, key, title, done, open_))
            open_ = open_ and done
        return states

    def save(self) -> Path:
        return self.project.save()
