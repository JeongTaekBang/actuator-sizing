"""SizingSession — 화면(NiceGUI)과 명령줄이 부르는 창구 (CLAUDE.md 층 ⑥ 바로 아래).

SST 배치(docs/sst.md)를 따른다. 배치(프로젝트) 하나 = Batch settings(기본값) + 밸브 줄.
- 입력도 상속이다: 줄은 Batch settings를 물려받고, 덮어쓴 칸(줄 입력 — SST `a_*` 줄 속성, `LINE_INPUTS`)만 다르다.
- [Match]는 고른 줄을(없으면 모든 줄을) 사이징하고, [Reset]은 고른 줄의 덮어쓴 칸 · 결과 · 고른 대안을 지운다.
  줄을 고치면 그 줄의 결과만 지운다(Not sized). Batch settings · 원본이 바뀌면 모든 줄의 결과를 지운다.
- 줄을 고르면 Matched(대안)에서 고르고(select) Product options를 정한다. 1순위가 아니면 Alt.가 켜진다.
- 일은 맡은 것에 넘긴다: 원본(MasterData) · 엔진(Matcher) · 구성(Configurator) · 가격(PriceBook) · Batch settings 폼(forms) ·
  결과 줄(views).
- 프로젝트가 바뀌면 창구가 저장한다(자동 저장 — 화면은 저장을 부르지 않는다). 결과는 저장하지 않고 다시 계산한다.
- 화면(app/batch.py · app/line_panel.py)은 격자 열(grid_columns) · 줄(batch_rows) · 칸 고치기(edit_cell) · 고른 줄의 입력 폼
  (input_form) · 탭 내용(line_detail)을 받아 그리기만 한다. 격자 칸과 폼 칸은 같은 edit_cell로 들어온다.
"""

from __future__ import annotations

import json
import os
from collections.abc import Iterable
from dataclasses import replace
from datetime import date, datetime
from pathlib import Path
from typing import Any

from sizing.batch import read_batch, template_bytes, valve_value
from sizing.domain.catalog import Catalog
from sizing.domain.configuration import Configurator, FinalModel, OptionCatalog, OptionChoice
from sizing.domain.evaluation import Evaluation, LineResult
from sizing.domain.matching import Matcher
from sizing.domain.pricing import Bom, PriceBook, Quote
from sizing.domain.requirement import (DUTIES, ENCLOSURES, FREQUENCIES, LINE_INPUTS, PHASES, REQUIRES_GEARBOX,
                                       SETTING_INPUTS, TURN_TYPES, InputError, Requirement, Settings, ValveLine,
                                       line_settings, setting_input)
from sizing.master.reader import LoadedWorkbook
from sizing.output.content import SheetLine, output_values, quotation_options
from sizing.output.datasheet import datasheet_bytes
from sizing.output.quotation import FORM_NAME, quotation_bytes
from sizing.project import Project, delete_project, home, recent_projects
from sizing.service import forms, views
from sizing.service.master import MasterData

ROOT = Path(__file__).resolve().parents[2]
MASTER_DIR = ROOT / "master"
ENV_MASTER = "ACTUATOR_SIZING_MASTER"  # 원본 폴더를 바꾼다 — 시험은 검증한 예제 원본을 쓴다(tests/conftest.py)
TEMPLATES_DIR = ROOT / "templates"
ENV_TEMPLATES = "ACTUATOR_SIZING_TEMPLATES"  # 양식 폴더를 바꾼다 (견적서 양식 quotation.xlsx)
DESCRIPTIVE = ("valve_tag", "quantity", "valve_type", "valve_size", "valve_class")  # 사이징에 들지 않는 밸브 칸 — 고쳐도 결과는 그대로
HEADER_LABELS = {"quote_number": "Quote Number", "revision": "Revision #", "customer": "Customer", "description": "Description",
                 "assignee": "Assignee", "created": "Created"}


def _listed(line_ids: list[str], shown: int = 10) -> str:
    """알림에 적는 줄 번호 — "Line 3, 5, 7". 많으면 앞의 몇 개와 개수."""
    more = f" … ({len(line_ids)}줄)" if len(line_ids) > shown else ""
    return "Line " + ", ".join(line_ids[:shown]) + more


def default_master_dir() -> Path:
    """원본 폴더: 환경 변수 ACTUATOR_SIZING_MASTER가 있으면 그것, 없으면 저장소 master/."""
    return Path(os.environ.get(ENV_MASTER) or MASTER_DIR)


def default_templates_dir() -> Path:
    """양식 폴더: 환경 변수 ACTUATOR_SIZING_TEMPLATES가 있으면 그것, 없으면 저장소 templates/."""
    return Path(os.environ.get(ENV_TEMPLATES) or TEMPLATES_DIR)


class SizingSession:
    """사이징 한 건(배치 · 프로젝트)의 상태와 동작. 화면은 이 객체만 부른다."""

    def __init__(self, master_dir: Path | None = None, project: Project | None = None, persist: bool = True) -> None:
        """persist=False — 프로젝트 파일을 쓰지 않는다(명령줄: 엑셀 한 파일 → 데이터시트)."""
        self.master_dir = Path(master_dir) if master_dir else default_master_dir()
        self.project = project or Project()
        self.persist = persist
        self.master = MasterData(self.master_dir)
        self.results: dict[str, LineResult] = {}
        self._generation = 0  # 결과를 무효로 하는 변경마다 오른다 — 도는 중인 계산이 옛 입력의 결과를 들여놓지 않게(match)
        self.notices: list[str] = []  # 화면이 한 번 알린다 (예: 열지 못한 프로젝트 파일, 새 결과에 없는 고른 대안)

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

    # ── 프로젝트 (배치) ──
    _shared: dict[Path, SizingSession] = {}

    @classmethod
    def shared(cls) -> SizingSession:
        """화면이 쓰는 세션 — 앱 홈 하나에 하나다. 처음 한 번만 최근 프로젝트를 이어서 연다(resume).

        페이지를 열 때마다 resume하면 계산을 다시 하는데, part-turn(MA × 웜기어)은 15줄에 2초가 넘게 걸려
        그동안 이벤트 루프가 막히고 브라우저 연결이 끊겼다. 원본 엑셀을 고친 뒤에는 다시 읽기(reload_master)로 다시 읽는다.
        """
        key = home()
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
        """열 때 결과를 다시 계산한다 — [Match]를 막는 것(match_blocked)이 없을 때만."""
        if self.project.lines and self.match_blocked() is None:
            self.match()

    def _invalidate(self, line_ids: Iterable[str] | None = None) -> None:
        """결과를 버리고(line_ids가 없으면 모든 줄) 세대를 올린다. 도는 중인 계산(match)은 끝나도 옛 입력으로 낸 결과를
        들여놓지 않는다."""
        self._generation += 1
        if line_ids is None:
            self.results = {}
        else:
            for i in line_ids:
                self.results.pop(i, None)

    def _changed(self) -> None:
        """프로젝트가 바뀌었다 — 저장한다(자동 저장)."""
        if self.persist:
            self.project.save()

    def save(self) -> Path:
        return self.project.save()

    def new_project(self, name: str) -> None:
        self.project = Project(name=name.strip() or "New batch")
        self._invalidate()
        self._changed()

    def open_project(self, path: str) -> None:
        project = Project.load(Path(path))  # 못 열면 여기서 멈춘다 — 지금 프로젝트는 그대로다
        self.project = project
        self._invalidate()
        self._recompute()

    def delete_batch(self, path: str) -> None:
        """Home [Delete] — 배치 파일을 프로젝트 폴더의 `_deleted`로 옮긴다(없애지 않는다 — 탐색기에서 되돌릴 수 있다).
        열려 있는 배치를 지우면 빈 새 배치가 된다 — 그 배치의 파일은 무엇을 넣을 때 생긴다. 못 옮기면 아무것도 바뀌지 않는다."""
        target = Path(path)
        current = self.project.path is not None and target.resolve() == self.project.path.resolve()
        delete_project(target)
        if current:
            self.project = Project()
            self._invalidate()

    @staticmethod
    def recent() -> list[dict[str, str]]:
        return [{"path": str(p), "name": p.stem} for p in recent_projects()]

    def batches(self) -> list[dict[str, Any]]:
        """Home — 최근 배치(프로젝트 파일) 목록: 이름 · Quote Number · Customer · 줄 수 · 고친 때. 열지 못하는 파일도 이유와 함께 보인다."""
        out = []
        for path in recent_projects():
            row: dict[str, Any] = {"path": str(path), "name": path.stem, "current": path == self.project.path,
                                   "updated": datetime.fromtimestamp(path.stat().st_mtime).strftime("%Y-%m-%d %H:%M"),
                                   "quote_number": "", "customer": "", "lines": None, "problem": ""}
            try:
                d = json.loads(path.read_text(encoding="utf-8"))
                header = d.get("header") or {}
                row.update(name=d.get("name") or path.stem, quote_number=header.get("quote_number") or "",
                           customer=header.get("customer") or d.get("customer") or "", lines=len(d.get("lines") or []))
            except (OSError, ValueError, AttributeError) as err:
                row.update(problem=f"열 수 없다: {err}")
            out.append(row)
        return out

    # ── 원본 (Data Admin) ──
    def reload_master(self) -> None:
        """[다시 읽기] — 원본이 바뀌었을 수 있으니 모든 줄의 결과를 버린다."""
        self.master.read()
        self._invalidate()

    def master_status(self) -> list[dict[str, Any]]:
        return self.master.status()

    def blank_cells(self) -> list[dict[str, Any]]:
        return self.master.blank_cells()

    @property
    def data_ready(self) -> bool:
        """원본을 모두 읽었고 오류가 없다."""
        return self.master.ready

    @property
    def data_state(self) -> str:
        """앱바 Data 칩 — ✓ 읽었고 오류 없음 · ⚠ 읽은 뒤 원본 파일이 바뀌었다 · ✗ 오류."""
        if not self.data_ready:
            return "✗"
        return "⚠" if self.master.changed_files() else "✓"

    def match_blocked(self) -> str | None:
        """[Match]를 막는 이유 — 없으면 None. 원본을 읽지 못했거나, 점검 오류가 있거나, 읽은 뒤 원본 파일이 바뀌었거나
        (옛 값으로 계산하지 않게 — 다시 읽는다), 가져온 Batch 파일에 고칠 것이 있다(그대로 두면 값이 말없이 '요구 없음'이 된다)."""
        if not self.catalog:
            return "사이징 원본을 읽지 못했다 — Data Admin에서 확인한다"
        if not self.data_ready:
            return "원본에 점검 오류가 있다 — Data Admin에서 확인한다"
        changed = self.master.changed_files()
        if changed:
            return f"원본 파일이 바뀌었다 ({', '.join(changed)}) — Data Admin에서 [Reload]로 다시 읽는다"
        if self.project.batch_errors:
            return "가져온 Batch 파일에 고칠 것이 있다 — 엑셀을 고쳐 다시 가져온다"
        return None

    # ── Batch settings (모든 줄의 기본값) ──
    @property
    def settings(self) -> Settings:
        return self.project.settings

    def settings_choices(self) -> dict[str, Any]:
        """Batch settings 고를 거리 — 전압 · 옵션 카드 · 출력 플랜지 · 계열 · 기어 계열."""
        return forms.choices(self.catalog, self.options, self.settings)

    def settings_form(self) -> tuple[dict[str, Any], dict[tuple[str, str], dict]]:
        """Batch settings 폼과 안전율 표 (화면이 그대로 묶는다). 계열을 비워 두었으면 원본의 기본 선택 계열을 보인다."""
        s = self.settings
        if not s.actuator_ranges and self.catalog:
            s = s.with_(actuator_ranges=self.catalog.default_ranges())
        return forms.form_of(s, dict(self.project.header), self.project.customer)

    def apply_settings_form(self, form: dict[str, Any], sf: dict[tuple[str, str], dict]) -> None:
        settings, header, customer = forms.settings_of(self.settings, form, sf)
        self.apply_settings(settings, header, customer)

    def apply_settings(self, settings: Settings, header: dict[str, Any] | None = None, customer: str | None = None) -> None:
        """Batch settings를 바꾼다 — 모든 줄이 물려받으므로 모든 줄의 결과를 지운다. 머리말은 받은 칸만 바꾼다
        (폼에 없는 칸 — Batch 파일의 Created — 은 남긴다)."""
        self.project.settings = settings
        if header is not None:
            self.project.header = {**self.project.header, **header}
        if customer is not None:
            self.project.customer = customer or None
        self._invalidate()
        self._changed()

    # ── 줄 (Batch 격자) ──
    @staticmethod
    def batch_template() -> bytes:
        return template_bytes()

    def import_batch(self, content: bytes, filename: str) -> list[str]:
        """[Import Excel] — 입력 엑셀(SST Batch 표 + 줄 설정 열 + Settings 시트)을 이 배치의 줄로 바꾼다.
        돌려주는 것 = 오류(엑셀을 고쳐 다시 가져온다) + 알림. 오류가 있으면 [Match]를 막는다.

        파일에 적힌 값이 이긴다: 단위 칸 → Batch settings 단위(데이터시트도 그 단위로 쓴다), Settings 시트의 빈 칸이 아닌 값 →
        Batch settings, 줄 설정 칸 → 그 줄이 덮어쓴 칸. 머리말은 배치에 이미 있는 값이 남고, 파일 값과 다르면 알린다
        (고객이 다르면 고객 배수도 다르다). 설정 칸은 격자 칸 · 폼과 같은 검증(_stored_input)을 지나고, 틀린 칸은
        "7행 BK열 Voltage: …"로 알린다 — 말없이 기본값이 되지 않는다.
        값을 모두 바꾼 뒤에 한 번에 넣는다 — 읽다가 멈추면 배치는 그대로다(반쯤 바뀐 배치가 남지 않는다).
        줄이 바뀌었으므로 화면에서 덮어쓴 칸 · 고른 대안 · Product options를 지운다."""
        batch = read_batch(content)
        p = self.project
        errors, notices = list(batch.errors), list(batch.issues)
        settings = p.settings.with_(units=batch.units)
        stored = {name: self._stored_cell(name, cell, errors) for name, cell in batch.settings.items()}
        settings = line_settings(settings, {k: v for k, v in stored.items() if v is not None}, SETTING_INPUTS)
        if batch.safety:
            safety = dict(settings.safety)
            for key, cells in batch.safety.items():
                safety[key] = replace(settings.safety_for(*key), **cells)
            settings = settings.with_(safety=safety)
        inputs: dict[str, dict[str, Any]] = {}
        for line_id, cells in batch.inputs.items():
            given = {name: self._stored_cell(name, cell, errors) for name, cell in cells.items()}
            given = {k: v for k, v in given.items() if v is not None and not self._inherited(k, v, settings)}
            if given:
                inputs[line_id] = given
        kept = {k: v for k, v in p.header.items() if v}
        header = {**{k: v for k, v in batch.header.items() if v}, **kept}
        differs = [f"{HEADER_LABELS.get(k, k)} '{kept[k]}'(파일 '{v}')" for k, v in batch.header.items()
                   if v and k in kept and str(kept[k]) != str(v)]
        if differs:
            notices.append("머리말이 파일과 다르다 — 배치 값을 그대로 두었다: " + ", ".join(differs)
                           + ". 바꾸려면 Batch settings에서 고친다")
        p.settings, p.inputs = settings, inputs
        p.lines, p.batch_issues, p.batch_errors, p.batch_file = batch.lines, notices, errors, filename
        p.header = header
        p.customer = p.customer or header.get("customer")
        p.choices, p.options, p.handwheels = {}, {}, {}
        self._invalidate()
        self._changed()
        return errors + notices

    def _stored_cell(self, name: str, cell: Any, errors: list[str]) -> Any:
        """엑셀 칸 하나 → 저장할 값. 틀리면 그 칸 자리와 이유를 errors에 넣고 None을 돌려준다."""
        try:
            return self._stored_input(name, cell.value)
        except InputError as err:
            errors.append(f"{cell.where}: {err.reason}")
        except (ValueError, TypeError):  # 검증이 예상하지 못한 꼴의 값 — 가져오기를 멈추지 않고 그 칸을 알린다
            errors.append(f"{cell.where}: 읽을 수 없는 값이다 ({cell.value!r})")
        return None

    def import_batch_path(self, path: str) -> list[str]:
        """이 PC의 경로로 가져오기 (따옴표는 떼고 읽는다)."""
        p = Path(path.strip().strip('"'))
        return self.import_batch(p.read_bytes(), p.name)

    def _line(self, line_id: str) -> ValveLine:
        for ln in self.project.lines:
            if ln.line_id == line_id:
                return ln
        raise KeyError(f"Line {line_id}가 없다")

    def _ids(self, line_ids: Iterable[str] | None) -> list[str]:
        """고른 줄 — 없으면 모든 줄 (SST [Match] · [Reset]). 없는 줄은 KeyError."""
        ids = list(line_ids or ())
        for i in ids:
            self._line(i)
        return ids or [ln.line_id for ln in self.project.lines]

    def line_inputs(self, line_id: str) -> dict[str, Any]:
        """그 줄이 Batch settings를 덮어쓴 칸 (없으면 빈 dict — 모두 물려받는다)."""
        self._line(line_id)
        return dict(self.project.inputs.get(line_id, {}))

    def settings_for(self, line_id: str) -> Settings:
        """그 줄의 설정 = Batch settings + 그 줄이 덮어쓴 칸."""
        return line_settings(self.settings, self.project.inputs.get(line_id))

    def requirement(self, line_id: str) -> Requirement:
        return Requirement(self._line(line_id), self.settings_for(line_id))

    def add_line(self) -> str:
        """[+ Line] — 빈 밸브 줄을 더하고 그 Line ID를 돌려준다(숫자 Line ID 중 가장 큰 것 + 1). 입력은 Batch settings를 물려받는다."""
        new_id = self._next_id()
        self.project.lines.append(ValveLine(new_id))
        self._changed()
        return new_id

    def _next_id(self) -> str:
        return str(max((int(ln.line_id) for ln in self.project.lines if ln.line_id.isdecimal()), default=0) + 1)

    def duplicate_line(self, line_id: str) -> str:
        """[Duplicate] — 그 줄의 밸브 값과 덮어쓴 설정을 새 줄로 베끼고 새 Line ID를 돌려준다(비슷한 밸브를 이어 넣을 때).
        결과 · 고른 대안 · Product options는 베끼지 않는다 — 새 줄은 Not sized다."""
        source = self._line(line_id)
        new_id = self._next_id()
        self.project.lines.append(replace(source, line_id=new_id))
        if line_id in self.project.inputs:
            self.project.inputs[new_id] = {k: list(v) if isinstance(v, list) else v for k, v in self.project.inputs[line_id].items()}
        self._changed()
        return new_id

    def delete_lines(self, line_ids: Iterable[str]) -> None:
        """[Delete] — 고른 줄을 지운다(고른 줄이 없으면 아무것도 지우지 않는다). 그 줄의 입력 · 결과 · 고른 대안도 지운다."""
        ids = set(line_ids)
        for i in ids:
            self._line(i)
        if not ids:
            return
        self.project.lines = [ln for ln in self.project.lines if ln.line_id not in ids]
        self._forget(ids)
        self._invalidate(ids)
        self._changed()

    def update_line(self, line_id: str, key: str, value: Any) -> None:
        """밸브 값 한 칸을 고친다(SST Batch 입력 열 B–V, 안쪽 단위 N·m · kN · mm — 화면은 edit_cell로 Batch 단위를 넘긴다). Line ID는 바꾸지 않는다 — 입력 ·
        결과가 Line ID로 묶여 있다. 사이징에 드는 칸이면 그 줄의 결과를 지운다."""
        if key == "line_id":
            raise ValueError("Line ID는 바꾸지 않는다 — 줄을 지우고 새로 더한다")
        line = self._line(line_id)
        new = replace(line, **{key: valve_value(key, value)})
        if new == line:
            return
        self.project.lines = [new if ln.line_id == line_id else ln for ln in self.project.lines]
        if key not in DESCRIPTIVE:
            self._invalidate([line_id])
        self._changed()

    def set_input(self, line_id: str, name: str, value: Any) -> None:
        """줄 입력 한 칸을 덮어쓴다(SST `a_*` 줄 속성). 비우거나(None · "") Batch settings와 같은 값이면 덮어쓰기를 지운다 —
        그 줄은 다시 Batch settings를 물려받는다. 고를 수 없는 값 · 숫자가 아닌 글자는 ValueError. 그 줄의 결과만 지운다."""
        self._line(line_id)
        if name not in LINE_INPUTS:
            raise InputError(name, "줄마다 덮어쓸 수 있는 항목이 아니다")
        stored = self._stored_input(name, value)
        if stored is not None and self._inherited(name, stored):
            stored = None
        before = self.project.inputs.get(line_id, {})
        inputs = {k: v for k, v in before.items() if k != name} | ({name: stored} if stored is not None else {})
        if inputs == before:
            return
        if inputs:
            self.project.inputs[line_id] = inputs
        else:
            self.project.inputs.pop(line_id, None)
        self._invalidate([line_id])
        self._changed()

    def _stored_input(self, name: str, value: Any) -> Any:
        """설정 한 칸 → 저장할 값(빈 칸은 None). 격자 칸 · 폼 · 엑셀 칸이 같이 쓰는 검증 — 고를 수 없는 값 · 숫자가 아닌 글자 ·
        원본에 없는 이름은 InputError(ValueError)."""
        stored = None if value is None or value == "" else setting_input(name, value)
        self._check_names(name, stored)
        return stored

    def _inherited(self, name: str, stored: Any, settings: Settings | None = None) -> bool:
        """저장할 값이 Batch settings(가져오는 중이면 새로 들어올 settings)와 같다 — 덮어쓸 것이 없다."""
        settings = settings or self.settings
        return getattr(line_settings(settings, {name: stored}), name) == getattr(settings, name)

    def _check_names(self, name: str, stored: Any) -> None:
        """계열 · 기어 계열 · 옵션 카드 · 출력 플랜지는 원본에 있는 이름만 — 없는 이름은 말없이 후보를 없앤다."""
        if stored is None:
            return
        c = self.settings_choices()
        allowed = {"actuator_ranges": c["ranges"], "gearbox_ranges": c["gearbox_ranges"], "option_cards": list(c["option_cards"]),
                   "output_flange": c["flanges"]}.get(name)
        if allowed is None:
            return
        unknown = [v for v in (stored if isinstance(stored, list) else [stored]) if v not in allowed]
        if unknown:
            raise InputError(name, f"{', '.join(unknown)}은 원본에 없다 (고를 수 있는 것: {', '.join(a for a in allowed if a)})")

    def reset(self, line_ids: Iterable[str] | None = None) -> None:
        """[Reset] — 고른 줄의(없으면 모든 줄의) 입력을 Batch settings 기본값으로 돌리고 결과를 지운다(SST "Reset all values
        to defaults and clear outputs"). 덮어쓴 칸 · 고른 대안 · Product options · 핸들을 지운다. 밸브 값은 그대로다."""
        ids = self._ids(line_ids)
        self._forget(ids)
        self._invalidate(ids)
        self._changed()

    def _forget(self, line_ids: Iterable[str]) -> None:
        """줄의 덮어쓴 칸 · 고른 대안 · Product options · 핸들을 지운다."""
        p = self.project
        for i in line_ids:
            for kept in (p.inputs, p.choices, p.options, p.handwheels):
                kept.pop(i, None)

    def ranges_without_values(self) -> list[tuple[str, str]]:
        """원본에 크기 · 속도 행이 하나도 없는 액추에이터 계열과 그 설명 (사람이 아직 채우지 않은 계열)."""
        if not self.catalog:
            return []
        return [(r.range, r.description or "") for r in self.catalog.ranges.values()
                if not any(sp.size == m.size for m in self.catalog.models_in([r.range]) for sp in self.catalog.speeds)]

    # ── Match ──
    def _price_of(self, m: Any) -> float | None:
        """순위 가격 = 액추에이터(크기 × kW) + 기어박스(원가 × 배율) — 사이징 물건만이다(사용자 결정 2026-12-02).
        옵션은 Product options에서 붙는다. 하나라도 미확인이면 미확인 — 순위는 정격 토크 → kW로 세운다."""
        if not self.prices:
            return None
        return self.prices.cost(Bom(m.speed.size, m.speed.motor_kw, m.gearbox.name if m.gearbox else None)).total

    def match(self, line_ids: Iterable[str] | None = None) -> bool:
        """[Match] — 고른 줄을(없으면 모든 줄을) 사이징한다. 화면은 스레드에서 부른다.

        시작할 때의 원본 · 설정 · 줄로 계산하고, 그사이 무엇이든 바뀌었으면(세대가 다르면) 섞인 결과를 들여놓지 않고 False를
        돌려준다. 막는 것(match_blocked)이 있으면 RuntimeError. 다시 계산한 줄의 고른 대안이 새 결과에 없으면 1순위로 돌리고 알린다.
        """
        blocked = self.match_blocked()
        if blocked:
            raise RuntimeError(blocked)
        generation = self._generation
        requirements = {i: self.requirement(i) for i in self._ids(line_ids)}
        matcher = Matcher(self.catalog, self._price_of)
        results = {i: matcher.match(req) for i, req in requirements.items()}
        if generation != self._generation:
            return False
        self.results.update(results)
        self._reconcile(list(results))
        return True

    def _reconcile(self, line_ids: list[str]) -> None:
        """다시 계산한 줄의 고른 대안이 새 Matched에 없으면 1순위로 돌리고 알린다 — 말없이 다른 조합이 되지 않게."""
        dropped = []
        for i in line_ids:
            label = self.project.choices.get(i)
            if label and not any(m.label == label for m in self.results[i].matches):
                for kept in (self.project.choices, self.project.options, self.project.handwheels):
                    kept.pop(i, None)
                dropped.append(i)
                self.notices.append(f"Line {i}: 고른 대안 {label}이 새 결과에 없어 1순위로 돌렸다")
        if dropped:
            self._changed()

    def chosen(self, line_id: str) -> Evaluation | None:
        """그 줄의 Matching result — 고른 대안, 없으면 1순위."""
        res = self.results.get(line_id)
        if not res:
            return None
        label = self.project.choices.get(line_id)
        return next((m for m in res.matches if m.label == label), res.best) if label else res.best

    def select(self, line_id: str, label: str) -> None:
        """Matched에서 대안을 고른다 — 그 줄의 Matching result가 된다(1순위가 아니면 Alt.). 그 줄의 Matched에 없는 이름은
        ValueError. 조합이 바뀌면 그 줄의 Product options · 핸들은 기본으로 돌아간다."""
        res = self.results.get(line_id)
        if not res or not any(m.label == label for m in res.matches):
            raise ValueError(f"Line {line_id}: {label}은 이 줄의 Matched 결과에 없다 — 먼저 Match한다")
        current = self.chosen(line_id)
        if current is not None and current.label == label:
            return
        self.project.choices[line_id] = label
        self.project.options.pop(line_id, None)
        self.project.handwheels.pop(line_id, None)
        self._changed()

    def is_alternative(self, line_id: str) -> bool:
        """Alt. — 고른 Matching result가 1순위가 아니다."""
        res, m = self.results.get(line_id), self.chosen(line_id)
        return bool(res and m and res.best and m.label != res.best.label)

    def line_status(self, line_id: str) -> str:
        """Batch 격자의 줄 상태 — Not sized(Match 전이거나 줄 · Batch settings · 원본이 바뀌었다) · No match ·
        고른 Matching result의 판정(OK · Check · Input missing)."""
        self._line(line_id)
        if line_id not in self.results:
            return views.NOT_SIZED
        m = self.chosen(line_id)
        return views.status_text(m.status) if m else views.NO_MATCH

    def result_lines(self) -> list[dict[str, Any]]:
        """줄마다 결과 한 줄 — Line ID · Valve tag · Status · Matching result · Warnings (명령줄이 찍는다).
        Warnings = 입력에서 빠진 것 + 고른 조합의 충족이 아닌 판정. 맞는 것이 없으면 가까운 탈락 조합 몇 개와 이유."""
        out = []
        for ln in self.project.lines:
            i = ln.line_id
            res, m = self.results.get(i), self.chosen(i)
            warnings = list(res.input_issues) if res else []
            if m:
                warnings += [f"{c.name}: {c.message}" for c in m.warnings]
            elif res:
                warnings += [f"{r['matching_result']} — {r['reasons']}" for r in views.rejected_rows(res, 3)]
            out.append({"line_id": i, "valve_tag": ln.valve_tag or "", "status": self.line_status(i),
                        "matching_result": m.label if m else "", "warnings": warnings})
        return out

    # ── Batch 격자 · 아래 패널 (화면이 그대로 보인다) ──
    def _choices(self) -> dict[str, Any]:
        """고르는 칸의 고를 값 — 허용값과 원본에서 온다 (격자 열 · 입력 폼이 같이 쓴다)."""
        c = self.settings_choices()
        return {"turn_type": list(TURN_TYPES), "duty": list(DUTIES), "phase": list(PHASES), "frequency_hz": list(FREQUENCIES),
                "requires_gearbox": list(REQUIRES_GEARBOX), "enclosure_type": list(ENCLOSURES), "output_flange": c["flanges"],
                "actuator_ranges": c["ranges"], "gearbox_ranges": c["gearbox_ranges"], "option_cards": c["option_cards"]}

    def grid_columns(self, view: str) -> list[dict[str, Any]]:
        """Batch 격자 열 — 그 열 보기(Input · Result · All)에 보이는 것. pinned = 어느 보기에서나 왼쪽에 고정해 보이는 열."""
        if view not in views.VIEWS:
            raise ValueError(f"열 보기가 아니다: {view}")
        choices, units = self._choices(), self.settings.units
        return [{"field": col.field, "header": col.title(units), "name": col.full_name(units), "group": col.group,
                 "kind": col.kind, "editor": col.editor, "pinned": col.pinned,
                 "choices": choices.get(col.field, []) if col.editor == "choice" else []}
                for col in views.GRID_COLUMNS if col.shown_in(view)]

    def matched_columns(self) -> list[tuple[str, str]]:
        """Matched(대안) 격자의 (칸, 머리) — 단위가 있는 열은 Batch 단위를 붙인다."""
        return views.matched_columns(self.settings.units)

    def _default_ranges(self) -> tuple[str, ...]:
        return self.catalog.default_ranges() if self.catalog else ()

    def _batch_row(self, line: ValveLine) -> dict[str, Any]:
        i = line.line_id
        item = self.sheet_line(i)
        return views.batch_row(line, item.req.settings, self.project.inputs.get(i, {}), self.results.get(i),
                               item if item.match else None, item.quote, self.line_status(i), self.is_alternative(i),
                               self._default_ranges())

    def batch_rows(self) -> list[dict[str, Any]]:
        """Batch 격자 줄 — 밸브 값 · 그 줄의 설정(물려받은 값 또는 덮어쓴 값, _overridden) · 상태 · 결과."""
        return [self._batch_row(ln) for ln in self.project.lines]

    def status_counts(self) -> list[dict[str, Any]]:
        """줄 상태별 개수(상태 · 개수 · 색조) — 화면의 개수 칩."""
        return views.status_counts([self.line_status(ln.line_id) for ln in self.project.lines])

    def defaults_summary(self) -> str:
        """Batch defaults 한 줄 요약 — 모든 줄이 물려받는 값과 Batch 단위."""
        return views.defaults_summary(self.settings)

    def input_form(self, line_id: str) -> list[dict[str, Any]]:
        """고른 줄의 입력 폼 — 묶음(Valve · Torque & thrust · Stroke · Duty & power supply · Selection · Safety factors)마다 칸.
        칸을 고치면 격자와 같이 edit_cell을 부른다(검증이 한 곳)."""
        return views.input_form(self._batch_row(self._line(line_id)), self.settings_for(line_id), self.settings.units,
                                self._choices(), self._default_ranges())

    def edit_cell(self, line_id: str, field: str, value: Any) -> None:
        """Batch 격자 · 입력 폼의 칸 하나를 고친다 — 줄 입력이면 set_input, 밸브 값이면 update_line. 토크 · 추력 · 길이 칸은
        Batch 단위로 받아 안쪽 단위로 바꿔 둔다(예: kgf·m 배치에서 10 → 98 N·m). 계열 칸의 'All' = 빈 목록
        (기어 계열은 모두, 액추에이터 계열은 원본의 기본 선택)."""
        if field in LINE_INPUTS:
            self.set_input(line_id, field, value)
        elif field in views.QUANTITY:
            self.update_line(line_id, field, self.settings.units.read(views.QUANTITY[field], valve_value(field, value)))
        else:
            self.update_line(line_id, field, value)

    def line_detail(self, line_id: str) -> dict[str, Any]:
        """고른 줄의 탭에 보이는 것 — 상태(와 색조) · Matched(대안) · Rejected · 성능 패널 넷 · Warnings · 계산 근거 ·
        Product options · Item & price."""
        res, item = self.results.get(line_id), self.sheet_line(line_id)
        d = views.detail(item.match, res)
        status = self.line_status(line_id)
        d.update({"line_id": line_id, "valve_tag": item.line.valve_tag, "status": status, "tone": views.TONES.get(status),
                  "sized": res is not None, "alternative": self.is_alternative(line_id),
                  "matched": views.match_rows(res, self.settings.units),
                  "rejected": views.rejected_rows(res), "performance": views.performance(item),
                  "options": self.product_options(line_id), "item": self.proposal(line_id)})
        return d

    def product_options(self, line_id: str) -> dict[str, Any]:
        """Product options — SST 드롭다운 셋(Actuator handwheel · Coupling · Power supply) + 원본의 옵션(Options — 가능 여부 ·
        조건). Coupling · Power supply는 엔진이 정한 하나다(요구 전원 · 베이스로 고른다)."""
        item = self.sheet_line(line_id)
        m = item.match
        if m is None:
            return {}
        chosen = self.selected_options(line_id)
        hws = m.model.handwheels
        current = self.project.handwheels.get(line_id) or next((h.hw_type for h in hws if h.standard), None)
        return {
            "handwheels": {h.hw_type: h.hw_type.title() + (" (standard)" if h.standard else "") for h in hws},
            "handwheel": current, "coupling": output_values(item).get("CouplingType"),
            "power_supply": m.values.get("PowerSupplyName"),
            "options": [{"code": c.code, "name": c.name, "available": c.available, "condition": c.condition,
                         "on": c.code in chosen} for c in self.option_choices(line_id)],
        }

    def match_rows(self, line_id: str) -> list[dict[str, Any]]:
        return views.match_rows(self.results.get(line_id), self.settings.units)

    def rejected_rows(self, line_id: str, limit: int = 10) -> list[dict[str, Any]]:
        return views.rejected_rows(self.results.get(line_id), limit)

    def detail(self, line_id: str) -> dict[str, Any]:
        return views.detail(self.chosen(line_id), self.results.get(line_id))

    # ── Product options ──
    def configurator(self) -> Configurator:
        return Configurator(self.options or OptionCatalog({}), self.prices or PriceBook({}))

    def option_choices(self, line_id: str) -> list[OptionChoice]:
        m = self.chosen(line_id)
        return self.configurator().choices(m, self.requirement(line_id)) if m else []

    def _auto_options(self, line_id: str) -> set[str]:
        """자동 옵션 — 그 줄의 Control type 카드 + 요구가 붙이는 옵션(Options.added_when). 줄 · 조합이 바뀌면 같이 바뀐다."""
        return self.configurator().defaults(self.requirement(line_id), self.chosen(line_id))

    def selected_options(self, line_id: str) -> set[str]:
        """고른 옵션 = (자동 옵션 − 사람이 뺀 것) ∪ 사람이 더한 것. 자동 옵션은 늘 지금의 요구로 다시 계산한다 — 옵션을 한 번
        누른 뒤에 Duty를 Modulating으로 바꿔도 PCU가 붙는다. v2 파일의 목록(고른 옵션 전체)은 그 목록 그대로다."""
        stored = self.project.options.get(line_id)
        if isinstance(stored, list):
            return set(stored)
        auto = self._auto_options(line_id)
        return (auto - set(stored["remove"])) | set(stored["add"]) if stored else auto

    def set_options(self, line_id: str, codes: set[str]) -> None:
        """그 줄의 옵션을 codes로 한다 — 자동 옵션과 견줘 더한 것 · 뺀 것만 적어 둔다(같으면 적지 않는다)."""
        self._store_options(line_id, set(codes) - self._auto_options(line_id), self._auto_options(line_id) - set(codes))
        self._changed()

    def _store_options(self, line_id: str, add: set[str], remove: set[str]) -> None:
        if add or remove:
            self.project.options[line_id] = {"add": sorted(add), "remove": sorted(remove)}
        else:
            self.project.options.pop(line_id, None)

    def apply_options_to_all(self, line_id: str) -> None:
        """[Apply to all] — 그 줄에서 사람이 더한 것 · 뺀 것을 Matching result가 있는 다른 줄에도 옮긴다. 줄마다의 자동 옵션
        (그 줄의 요구가 붙이는 PCU · EXP · HV600)은 그대로다 — 한 줄의 옵션 목록으로 다른 줄의 것을 덮지 않는다."""
        auto, chosen = self._auto_options(line_id), self.selected_options(line_id)
        add, remove = chosen - auto, auto - chosen
        for ln in self.project.lines:
            if self.chosen(ln.line_id):
                self._store_options(ln.line_id, add, remove)
        self._changed()

    def handwheel_choices(self, line_id: str) -> list[str]:
        m = self.chosen(line_id)
        return [h.hw_type for h in m.model.handwheels] if m else []

    def set_handwheel(self, line_id: str, hw_type: str | None) -> None:
        """Actuator handwheel — 표준 핸들을 고르면 기록하지 않는다(기본이 표준이다)."""
        m = self.chosen(line_id)
        standard = next((h.hw_type for h in m.model.handwheels if h.standard), None) if m else None
        if hw_type and hw_type != standard:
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
        return self._quote(f, self._line(line_id).quantity) if f else None

    def _quote(self, f: FinalModel, quantity: float | None) -> Quote:
        if not self.prices:
            return Quote(f.cost, None, "가격표 없음", quantity)
        return self.prices.quote(f.cost, self.project.customer, quantity)

    def proposal(self, line_id: str) -> dict[str, Any]:
        """Item & price — Item name · 원가 줄 · 원가 합계 · 고객 배수 · 제안가 · 수량 · 금액 · 문제."""
        f = self.final(line_id)
        if not f:
            return {}
        q = self._quote(f, self._line(line_id).quantity)
        return {"name": f.name, "problems": list(f.problems), "missing": list(f.cost.missing),
                "lines": [{"item": p.item, "price": p.price_krw, "note": p.note or ""} for p in f.cost.lines],
                "total": f.cost.total, "multiplier": q.multiplier, "multiplier_from": q.multiplier_from,
                "proposal": q.unit_price, "quantity": q.quantity, "amount": q.amount}

    # ── 데이터시트 ──
    def sheet_line(self, line_id: str) -> SheetLine:
        line, m = self._line(line_id), self.chosen(line_id)
        f = self.final(line_id) if m else None
        return SheetLine(line, self.requirement(line_id), m, f, self._quote(f, line.quantity) if f else None,
                         sized=line_id in self.results)

    def _unsized(self) -> list[str]:
        """[Match]를 돌리지 않은 줄 — Match 전이거나, 줄 · Batch settings · 원본이 바뀌어 결과를 지운 줄."""
        return [ln.line_id for ln in self.project.lines if ln.line_id not in self.results]

    def datasheet_notes(self) -> list[str]:
        """데이터시트를 내면서 알릴 것 — [Match]를 돌리지 않은 줄은 Output 칸이 빈 채로 나간다(SST의 Capture 상태)."""
        unsized = self._unsized()
        return [f"Match를 돌리지 않은 줄({_listed(unsized)})은 Output 칸이 빈 채로 나간다 — [Match]를 먼저 한다"] if unsized else []

    def datasheet(self) -> bytes:
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        return datasheet_bytes(items, self.project.settings.units, self.project.header)

    # ── 견적서 (1쪽 견적서 + 상세) ──
    def quotation_blocked(self) -> str | None:
        """견적서를 만들 수 없는 까닭 (없으면 None) — 양식 파일이 없다 · 사이징된 줄이 없다 · [Match]를 돌리지 않은 줄이 있다 ·
        Quantity가 빈 줄이 있다(사용자 결정 2026-12-05). 안 돌린 줄을 "No match"로, 빈 수량을 0원으로 내보내지 않는다."""
        form = default_templates_dir() / FORM_NAME
        if not form.is_file():
            return f"견적서 양식이 없다: {form}"
        if not any(self.chosen(ln.line_id) for ln in self.project.lines):
            return "사이징된 줄이 없다 — [Match]를 먼저 한다"
        unsized = self._unsized()
        if unsized:
            return f"Match를 돌리지 않은 줄이 있다 ({_listed(unsized)}) — [Match]를 먼저 한다"
        blank = [ln.line_id for ln in self.project.lines if ln.quantity is None]
        if blank:
            return f"Quantity가 빈 줄이 있다 ({_listed(blank)}) — 수량을 채운다"
        return None

    def _option_names(self) -> dict[str, str | None]:
        """옵션 코드 → 이름 (원본 Options의 차례)."""
        return {o.code: o.name for o in self.configurator().catalog.options.values()}

    def quotation_notes(self) -> list[str]:
        """견적서를 내면서 알릴 것 — 단가 없이 실리는 줄(맞는 것이 없다 · 물건 값이 빠졌다)과 옵션(옵션 값이 빠졌다). 빼지는 않는다."""
        notes = []
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        for item in items:
            ln, quote = item.line, item.quote
            who = f"Line {ln.line_id}" + (f" {ln.valve_tag}" if ln.valve_tag else "")
            if item.match is None:
                notes.append(f"{who}: {views.NO_MATCH if item.sized else views.NOT_SIZED} — 단가 없이 실린다")
            elif quote is None or quote.base_price is None:
                missing = ", ".join(p.item for p in quote.cost.lines if not p.option and p.price_krw is None) if quote else ""
                why = missing or (quote.multiplier_from if quote and quote.multiplier is None else "")
                notes.append(f"{who}: 가격이 없다{f' ({why})' if why else ''} — 단가 빈 칸으로 실린다")
        for row in quotation_options(items, self._option_names()):
            if row["unit_price"] is None:
                notes.append(f"Option {row['code']}: 가격이 없다 — OPTION PRICE에 단가 빈 칸으로 실린다 (Line {row['lines']})")
        return notes

    def quotation(self, today: date | None = None) -> bytes:
        """견적서 파일 — 양식(templates/quotation.xlsx)에 줄마다 고른 조합과 물건 값을, 1쪽의 OPTION PRICE 줄에 옵션 값을 채운다
        (값 = 원가 × 고객 배수). 만들 수 없으면(quotation_blocked) · 양식이 틀렸으면(TemplateError) ValueError다."""
        blocked = self.quotation_blocked()
        if blocked:
            raise ValueError(blocked)
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        header = {**self.project.header, "customer": self.project.header.get("customer") or self.project.customer,
                  "description": self.project.header.get("description") or self.project.name}
        return quotation_bytes(items, self.project.settings.units, header, self._option_names(),
                               default_templates_dir() / FORM_NAME, today or date.today())
