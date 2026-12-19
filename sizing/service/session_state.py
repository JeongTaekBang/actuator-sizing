"""세션 조각 1 — 상태 · 원본 · 저장 (맨 아래 조각. 조각의 차례는 session.py 머리 글에 있다).

세션의 상태는 여기 `__init__` 한 곳에서만 만든다: 원본 폴더 · 프로젝트 · 원본(MasterData) · 결과 · 세대 · 알림 · Match 잠금.
위 조각들이 지키는 두 약속도 여기 있다 — 결과를 무효로 하는 변경은 `_invalidate`, 프로젝트를 바꾼 변경은 `_changed`를 부른다.
"""

from __future__ import annotations

import os
import threading
from collections.abc import Iterable
from pathlib import Path
from typing import Any

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import OptionCatalog
from sizing.domain.evaluation import LineResult
from sizing.domain.pricing import PriceBook
from sizing.domain.requirement import Settings
from sizing.master.reader import LoadedWorkbook
from sizing.project import Project
from sizing.service.master import MasterData

ROOT = Path(__file__).resolve().parents[2]
MASTER_DIR = ROOT / "master"
ENV_MASTER = "ACTUATOR_SIZING_MASTER"  # 원본 폴더를 바꾼다 — 시험은 검증한 예제 원본을 쓴다(tests/conftest.py)
TEMPLATES_DIR = ROOT / "templates"
ENV_TEMPLATES = "ACTUATOR_SIZING_TEMPLATES"  # 양식 폴더를 바꾼다 (견적서 양식 quotation.xlsx)


def default_master_dir() -> Path:
    """원본 폴더: 환경 변수 ACTUATOR_SIZING_MASTER가 있으면 그것, 없으면 저장소 master/."""
    return Path(os.environ.get(ENV_MASTER) or MASTER_DIR)


def default_templates_dir() -> Path:
    """양식 폴더: 환경 변수 ACTUATOR_SIZING_TEMPLATES가 있으면 그것, 없으면 저장소 templates/."""
    return Path(os.environ.get(ENV_TEMPLATES) or TEMPLATES_DIR)


class SessionState:
    """세션의 상태와 원본. 위 조각은 여기서 만든 상태만 쓴다 — 새 상태는 이 `__init__`에 더한다."""

    def __init__(self, master_dir: Path | None = None, project: Project | None = None, persist: bool = True) -> None:
        """persist=False — 프로젝트 파일을 쓰지 않는다(명령줄: 엑셀 한 파일 → 데이터시트)."""
        self.master_dir = Path(master_dir) if master_dir else default_master_dir()
        self.project = project or Project()
        self.persist = persist
        self.master = MasterData(self.master_dir)
        self.results: dict[str, LineResult] = {}
        self._selection_undo: dict[str, list[dict[str, Any]]] = {}  # 줄별 선정 변경 기록 — 같은 계산 결과를 보는 동안만
        self._generation = 0  # 결과를 무효로 하는 변경마다 오른다 — 도는 중인 계산이 옛 입력의 결과를 들여놓지 않게(match)
        self._edits = 0  # 결과를 지우지 않는 수정도 다른 창에 알려야 한다 (머리말 · 줄 추가 등)
        self.notices: list[str] = []  # 화면이 한 번 알린다 (예: 열지 못한 프로젝트 파일, 새 결과에 없는 고른 대안)
        self._variants: dict[str, tuple[Any, str, Any]] = {}  # 줄 → (고른 조합, 고른 플랜지, 그 플랜지로 다시 평가한 것) — chosen이 쓴다
        self._matching = threading.Lock()  # [Match]는 한 번에 하나만 돈다 — 화면은 스레드에서 돌리고, 떠났다 돌아와도 안다(matching)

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

    @property
    def settings(self) -> Settings:
        return self.project.settings

    # ── 두 약속: 결과를 버린다 · 프로젝트가 바뀌었다 ──
    def _invalidate(self, line_ids: Iterable[str] | None = None) -> None:
        """결과를 버리고(line_ids가 없으면 모든 줄) 세대를 올린다. 도는 중인 계산(match)은 끝나도 옛 입력으로 낸 결과를
        들여놓지 않는다."""
        self._generation += 1
        if line_ids is None:
            self.results = {}
            self._selection_undo.clear()
        else:
            for i in line_ids:
                self.results.pop(i, None)
                self._selection_undo.pop(i, None)

    def _changed(self, *, from_match: bool = False) -> None:
        """프로젝트가 바뀌었다 — 저장한다. Match가 이전 선택을 정리한 것은 새 입력으로 세지 않는다."""
        if not from_match:
            self._edits += 1
        if self.persist:
            self.project.save()

    @property
    def batch_revision(self) -> tuple[int, int]:
        """화면이 그린 배치와 지금 배치가 같은지 비교하는 값. 배치 교체 · 다시 읽기와 프로젝트 수정 모두를 본다."""
        return self._generation, self._edits

    def save(self) -> Path:
        return self.project.save()

    # ── 원본 (Data Admin) ──
    def reload_master(self) -> None:
        """[다시 읽기] — 원본이 바뀌었을 수 있으니 모든 줄의 결과를 버린다."""
        self.master.read()
        self._invalidate()

    def master_status(self) -> list[dict[str, Any]]:
        return self.master.status()

    def _master_changed(self) -> str | None:
        """읽어 둔 값으로 사이징 · 견적을 진행할 수 없으면 바뀐 파일을 알린다."""
        changed = self.master.changed_files()
        if changed:
            return f"마스터 데이터 파일이 변경됨 ({', '.join(changed)}) — Data Admin에서 [Reload] 필요"
        return None

    def blank_cells(self) -> list[dict[str, Any]]:
        return self.master.blank_cells()

    def ranges_without_values(self) -> list[tuple[str, str]]:
        """원본에 크기 · 속도 행이 하나도 없는 액추에이터 계열과 그 설명 (사람이 아직 채우지 않은 계열)."""
        if not self.catalog:
            return []
        return [(r.range, r.description or "") for r in self.catalog.ranges.values()
                if not any(sp.size == m.size for m in self.catalog.models_in([r.range]) for sp in self.catalog.speeds)]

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
