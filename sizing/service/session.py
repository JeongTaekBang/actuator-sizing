"""SizingSession — 화면(NiceGUI)과 명령줄이 부르는 창구 (CLAUDE.md 층 ⑥ 바로 아래).

흐름은 AX2009 RQM 사이징 툴(Inside Sales Guide Appendix 4, docs/rqm.md)과 SST(docs/sst.md)를 따른다:
0 데이터 → 1 기본 설정 → 2 밸브 데이터 → 3 계산·깡통 모델 → 4 구성·최종 모델 → 5 데이터시트. 앞 단계가 끝나야 다음 단계가 열린다.
- 일은 맡은 것에 넘긴다: 원본(MasterData) · 엔진(Matcher) · 구성(Configurator) · 가격(PriceBook) · 1단계 폼(forms) ·
  3단계 줄(views) · 단계(steps).
- 프로젝트가 바뀌면 창구가 저장한다(자동 저장 — 화면은 저장을 부르지 않는다). 결과는 저장하지 않고 다시 계산한다.
"""

from __future__ import annotations

import os
from dataclasses import replace
from pathlib import Path
from typing import Any

from sizing.batch import read_batch, template_bytes
from sizing.domain.catalog import Catalog
from sizing.domain.configuration import Configurator, FinalModel, OptionCatalog, OptionChoice
from sizing.domain.evaluation import Evaluation, LineResult
from sizing.domain.matching import Matcher
from sizing.domain.pricing import Bom, PriceBook, Quote
from sizing.domain.requirement import REQUIRES_GEARBOX, Requirement, Settings
from sizing.master import registry
from sizing.master.reader import LoadedWorkbook
from sizing.output.content import SheetLine, summary_row
from sizing.output.datasheet import datasheet_bytes
from sizing.project import Project, recent_projects
from sizing.service import forms, views
from sizing.service.master import MasterData
from sizing.service.steps import StepState, step_states

ROOT = Path(__file__).resolve().parents[2]
MASTER_DIR = ROOT / "master"
ENV_MASTER = "ACTUATOR_SIZING_MASTER"  # 원본 폴더를 바꾼다 — 시험은 검증한 예제 원본을 쓴다(tests/conftest.py)


def default_master_dir() -> Path:
    """원본 폴더: 환경 변수 ACTUATOR_SIZING_MASTER가 있으면 그것, 없으면 저장소 master/."""
    return Path(os.environ.get(ENV_MASTER) or MASTER_DIR)


class SizingSession:
    """사이징 한 건(프로젝트)의 상태와 동작. 화면은 이 객체만 부른다."""

    def __init__(self, master_dir: Path | None = None, project: Project | None = None) -> None:
        self.master_dir = Path(master_dir) if master_dir else default_master_dir()
        self.project = project or Project()
        self.master = MasterData(self.master_dir)
        self.results: dict[str, LineResult] = {}
        self._done: set[str] = set()
        self._generation = 0  # 결과를 무효로 하는 변경마다 오른다 — 도는 중인 계산이 옛 입력의 결과를 들여놓지 않게(run)
        self.notices: list[str] = []  # 화면이 한 번 알린다 (예: 열지 못한 프로젝트 파일)

    # 원본에서 나온 객체 (화면 · 시험이 읽는다)
    @property
    def loaded(self) -> dict[str, LoadedWorkbook]:
        return self.master.loaded

    @property
    def catalog(self) -> Catalog | None:
        return self.master.catalog

    @property
    def options(self) -> OptionCatalog | None:
        return self.master.options

    @property
    def prices(self) -> PriceBook | None:
        return self.master.prices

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
    def resume(cls, master_dir: Path | None = None) -> SizingSession:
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

    def _changed(self) -> None:
        """프로젝트가 바뀌었다 — 저장한다(자동 저장)."""
        self.project.save()

    def save(self) -> Path:
        return self.project.save()

    def new_project(self, name: str) -> None:
        self.project = Project(name=name.strip() or "새 프로젝트")
        self._invalidate()
        self._done = set()
        self._changed()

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
    def reload_master(self) -> None:
        """0단계 [다시 읽기] — 원본이 바뀌었을 수 있으니 결과를 버리고 구성 확정도 다시 하게 한다."""
        self.master.read()
        self._invalidate()
        self.project.configured = False
        self._changed()

    def master_status(self) -> list[dict[str, Any]]:
        return self.master.status()

    def blank_cells(self) -> list[dict[str, Any]]:
        return self.master.blank_cells()

    def accept_master(self) -> None:
        self.master.accept()

    @property
    def data_ready(self) -> bool:
        return self.master.ready

    # ── 1 기본 설정 ──
    @property
    def settings(self) -> Settings:
        return self.project.settings

    def settings_choices(self) -> dict[str, Any]:
        """1단계 고를 거리 — 전압 · 옵션 카드 · 출력 플랜지 · 계열 · 기어 계열."""
        return forms.choices(self.catalog, self.options, self.settings)

    def settings_form(self) -> tuple[dict[str, Any], dict[tuple[str, str], dict]]:
        """1단계 폼과 안전율 표 (화면이 그대로 묶는다). 계열을 비워 두었으면 원본의 기본 선택 계열을 보인다."""
        s = self.settings
        if not s.actuator_ranges and self.catalog:
            s = s.with_(actuator_ranges=self.catalog.default_ranges())
        return forms.form_of(s, dict(self.project.header), self.project.customer)

    def apply_settings_form(self, form: dict[str, Any], sf: dict[tuple[str, str], dict]) -> None:
        settings, header, customer = forms.settings_of(self.settings, form, sf)
        self.apply_settings(settings, header, customer)

    def apply_settings(self, settings: Settings, header: dict[str, Any] | None = None, customer: str | None = None) -> None:
        self.project.settings = settings
        if header is not None:
            self.project.header = header
        if customer is not None:
            self.project.customer = customer or None
        self.project.settings_applied = True
        self.project.configured = False
        self._invalidate()
        self._changed()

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
        self._changed()
        return batch.errors + batch.issues

    def import_batch_path(self, path: str) -> list[str]:
        """이 PC의 경로로 가져오기 (따옴표는 떼고 읽는다)."""
        p = Path(path.strip().strip('"'))
        return self.import_batch(p.read_bytes(), p.name)

    def line_rows(self) -> list[dict[str, Any]]:
        return [ln.__dict__.copy() for ln in self.project.lines]

    def ranges_without_values(self) -> list[tuple[str, str]]:
        """원본에 크기 · 속도 행이 하나도 없는 액추에이터 계열과 그 설명 (예: MS — NOAH 최신 토크표 대기)."""
        if not self.catalog:
            return []
        return [(r.range, r.description or "") for r in self.catalog.ranges.values()
                if not any(sp.size == m.size for m in self.catalog.models_in([r.range]) for sp in self.catalog.speeds)]

    def set_requires_gearbox(self, line_id: str, value: str | None) -> None:
        """줄의 Requires gearbox(SST a_requires_gearbox)를 바꾼다. Any · Yes · No가 아니면 비운다(= 1단계 값).
        결과는 다시 계산해야 하므로 지우고, 그 줄의 고른 조합과 구성 확정을 푼다."""
        value = value if value in REQUIRES_GEARBOX else None
        self.project.lines = [replace(ln, requires_gearbox=value) if ln.line_id == line_id else ln for ln in self.project.lines]
        self.project.choices.pop(line_id, None)
        self.project.configured = False
        self._invalidate()
        self._changed()

    # ── 3 계산 ──
    def _price_of(self, m: Any) -> float | None:
        """순위 가격 = 액추에이터(크기 × kW) + 기어박스(원가 × 배율) — 사이징 물건만이다(사용자 결정 2026-12-02).
        옵션은 구성 단계에서 붙는다. 하나라도 미확인이면 미확인 — 순위는 정격 토크 → kW로 세운다."""
        if not self.prices:
            return None
        return self.prices.cost(Bom(m.speed.size, m.speed.motor_kw, m.gearbox.name if m.gearbox else None)).total

    def _line(self, line_id: str):
        return next(ln for ln in self.project.lines if ln.line_id == line_id)

    def requirement(self, line_id: str) -> Requirement:
        return Requirement(self._line(line_id), self.project.settings)

    def run(self) -> bool:
        """계산한다(화면은 스레드에서 부른다). 시작할 때의 원본 · 설정 · 줄로 계산하고, 그사이 설정 · 줄 · 원본 · 프로젝트가
        바뀌었으면(세대가 다르면) 섞인 결과를 들여놓지 않고 False를 돌려준다."""
        if not self.catalog:
            raise RuntimeError("사이징 원본을 읽지 못했다 — 0단계 데이터를 확인한다")
        generation, settings, lines = self._generation, self.project.settings, list(self.project.lines)
        matcher = Matcher(self.catalog, self._price_of)
        results = {ln.line_id: matcher.match(Requirement(ln, settings)) for ln in lines}
        if generation != self._generation:
            return False
        self.results = results
        return True

    def chosen(self, line_id: str) -> Evaluation | None:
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
        self._changed()

    def summary_rows(self) -> list[dict[str, Any]]:
        return [summary_row(self.sheet_line(ln.line_id)) for ln in self.project.lines]

    def match_rows(self, line_id: str) -> list[dict[str, Any]]:
        return views.match_rows(self.results.get(line_id))

    def rejected_rows(self, line_id: str, limit: int = 10) -> list[dict[str, Any]]:
        return views.rejected_rows(self.results.get(line_id), limit)

    def detail(self, line_id: str) -> dict[str, Any]:
        return views.detail(self.chosen(line_id), self.results.get(line_id))

    # ── 4 구성 (분칠) ──
    def configurator(self) -> Configurator:
        return Configurator(self.options or OptionCatalog({}), self.prices or PriceBook({}))

    def option_choices(self, line_id: str) -> list[OptionChoice]:
        m = self.chosen(line_id)
        if not m:
            return []
        chosen = set(self.project.options[line_id]) if line_id in self.project.options else None
        return self.configurator().choices(m, self.requirement(line_id), chosen)

    def selected_options(self, line_id: str) -> set[str]:
        """고른 옵션 — 고른 적이 없으면 기본(1단계 옵션 카드 + 구성 원본 OptionRules)."""
        if line_id in self.project.options:
            return set(self.project.options[line_id])
        return self.configurator().defaults(self.requirement(line_id), self.chosen(line_id))

    def set_options(self, line_id: str, codes: set[str]) -> None:
        self.project.options[line_id] = sorted(codes)
        self._changed()

    def apply_options_to_all(self, codes: set[str]) -> None:
        for ln in self.project.lines:
            if self.chosen(ln.line_id):
                self.project.options[ln.line_id] = sorted(codes)
        self._changed()

    def handwheel_choices(self, line_id: str) -> list[str]:
        m = self.chosen(line_id)
        return [h.hw_type for h in m.model.handwheels] if m else []

    def set_handwheel(self, line_id: str, hw_type: str | None) -> None:
        if hw_type:
            self.project.handwheels[line_id] = hw_type
        else:
            self.project.handwheels.pop(line_id, None)
        self._changed()

    def final(self, line_id: str) -> FinalModel | None:
        m = self.chosen(line_id)
        if not m:
            return None
        return self.configurator().final(m, self.requirement(line_id), self.selected_options(line_id),
                                         self.project.handwheels.get(line_id))

    def quote(self, line_id: str) -> Quote | None:
        """견적 한 줄 — 최종 원가 × 고객 배수 = 제안가, × 수량 = 금액."""
        f = self.final(line_id)
        if not f:
            return None
        quantity = self._line(line_id).quantity
        if not self.prices:
            return Quote(f.cost, None, "가격표 없음", quantity if quantity is not None else 1.0)
        return self.prices.quote(f.cost, self.project.customer, quantity)

    def proposal(self, line_id: str) -> dict[str, Any]:
        f, q = self.final(line_id), self.quote(line_id)
        if not f or not q:
            return {}
        return {"lines": [{"item": p.item, "price": p.price_krw, "source": p.source or "", "note": p.note or ""} for p in f.cost.lines],
                "total": f.cost.total, "multiplier": q.multiplier, "multiplier_from": q.multiplier_from,
                "proposal": q.unit_price, "quantity": q.quantity, "amount": q.amount}

    # ── 5 데이터시트 ──
    def sheet_line(self, line_id: str) -> SheetLine:
        line = self._line(line_id)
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
            self._changed()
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
        return step_states(self._step_done)
