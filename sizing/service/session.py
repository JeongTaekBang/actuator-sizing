"""SizingSession — 화면(NiceGUI)과 명령줄이 부르는 창구 (CLAUDE.md 층 ⑥ 바로 아래).

SST 배치(docs/sst.md)를 따른다. 배치(프로젝트) 하나 = Batch settings(기본값) + 밸브 줄.
- 입력도 상속이다: 줄은 Batch settings를 물려받고, 덮어쓴 칸(줄 입력 — SST `a_*` 줄 속성, `LINE_INPUTS`)만 다르다.
- [Match]는 고른 줄을(없으면 모든 줄을) 사이징하고, [Reset]은 고른 줄의 덮어쓴 칸 · 결과 · 고른 대안을 지운다.
  줄을 고치면 그 줄의 결과만 지운다(Not sized). Batch settings · 원본이 바뀌면 모든 줄의 결과를 지운다.
- 화면에서 Matched의 후보를 비교한 뒤 선정과 Product options를 함께 적용한다(apply_selection). 1순위가 아니면 Alt.가 켜진다.
- 일은 맡은 것에 넘긴다: 원본(MasterData) · 엔진(Matcher) · 구성(Configurator) · 가격(PriceBook) · Batch settings 폼(forms) ·
  결과 줄(views).
- 프로젝트가 바뀌면 창구가 저장한다(자동 저장 — 화면은 저장을 부르지 않는다). 결과는 저장하지 않고 다시 계산한다.
- 화면(app/batch.py · app/line_panel.py)은 격자 열(grid_columns) · 줄(batch_rows) · 칸 고치기(edit_cell) · 고른 줄의 입력 폼
  (input_form) · 탭 내용(line_detail)을 받아 그리기만 한다. 격자 칸과 폼 칸은 같은 edit_cell로 들어온다.

창구는 하나지만 동작은 일의 종류대로 조각 파일에 나눠 담았다. 조각은 아래에서 위로 쌓인다 — 위 조각은 아래 조각을 부르고,
아래 조각은 위 조각을 부르지 않는다(tests/test_structure.py가 막는다). 새 동작은 그 일을 맡은 조각에 더한다.

    session_state.py      SessionState      상태 · 원본 · 저장 · 두 약속(_invalidate · _changed)
    session_inputs.py     SessionInputs     Batch settings · 줄 · 줄 입력의 검증
    session_import.py     SessionImport     입력 엑셀 가져오기
    session_match.py      SessionMatch      [Match] · 대안 고르기 · 줄 상태
    session_product.py    SessionProduct    Product options · 최종 모델 · 가격
    session_documents.py  SessionDocuments  데이터시트 · 견적서
    session_screen.py     SessionScreen     화면이 그리는 내용 (Batch 격자 · 아래 패널)
    session_review.py     SessionReview     선정 검토 · 대안 미리보기 · 변경과 실행 취소
    session.py            SizingSession     창구 — 세션 열기 · 배치 파일 (이 파일)

조각 안에서는 늘 `self.이름(...)`으로 부른다 — 시험이 세션 하나의 동작을 바꿔 끼울 수 있게.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

from sizing.project import DEFAULT_NAME, Project, delete_project, home, modified, recent_projects
from sizing.service.session_review import SessionReview


class SizingSession(SessionReview):
    """사이징 한 건(배치 · 프로젝트)의 상태와 동작. 화면은 이 객체만 부른다."""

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
                notices.append(f"{path.name}: 열지 못해 건너뜀 ({err})")
        session = cls(master_dir, project)
        session.notices = notices
        session._recompute()
        return session

    def _recompute(self) -> None:
        """열 때 결과를 다시 계산한다 — [Match]를 막는 것(match_blocked)이 없을 때만. 다시 계산이 깨져도 배치는 열린다:
        줄은 Not sized로 남고 까닭을 알린다(배치 파일 하나가 앱을 막지 않는다 — 화면은 처음 뜰 때 이 길을 지난다).
        [Match]가 도는 중이면 끝나기를 기다렸다 계산한다 — 도는 중인 것은 깨진 것이 아니다([Match] 중에 배치 열기 · [Open] 두 번)."""
        if not self.project.lines or self.match_blocked() is not None:
            return
        try:
            self.match(wait=True)
        except Exception as err:  # noqa: BLE001 — 무엇이 깨졌든 배치는 열고 까닭을 알린다
            self._invalidate()
            self.notices.append(f"저장된 결과를 다시 계산하지 못함 ({type(err).__name__}: {err}) — 줄은 Not sized로 표시")

    # ── 배치 파일 (Home) ──
    def new_project(self, name: str) -> None:
        """새 배치 — 파일을 먼저 쓴 뒤에 바꾼다. 못 쓰면 여기서 멈추고 지금 배치는 그대로다."""
        project = Project(name=name.strip() or DEFAULT_NAME)
        if self.persist:
            project.save()
        self.project = project
        self._invalidate()

    def _is_open(self, path: Path) -> bool:
        """그 파일이 지금 열린 배치다."""
        return self.project.path is not None and path.resolve() == self.project.path.resolve()

    def open_project(self, path: str) -> None:
        """Home [Open] — 이미 열린 배치면 다시 읽지 않는다. 무엇이 열려 있는지는 여기서 본다: 화면의 목록은 그린 때의 것이라
        그 뒤 다른 창에서 배치를 바꿨을 수 있다."""
        if self._is_open(Path(path)):
            return
        project = Project.load(Path(path))  # 못 열면 여기서 멈춘다 — 지금 프로젝트는 그대로다
        self.project = project
        self._invalidate()
        self._recompute()

    def delete_batch(self, path: str) -> None:
        """Home [Delete] — 배치 파일을 프로젝트 폴더의 `_deleted`로 옮긴다(없애지 않는다 — 탐색기에서 되돌릴 수 있다).
        열려 있는 배치를 지우면 빈 새 배치가 된다 — 그 배치의 파일은 무엇을 넣을 때 생긴다. 못 옮기면 아무것도 바뀌지 않는다."""
        target = Path(path)
        current = self._is_open(target)
        delete_project(target)
        if current:
            self.project = Project()
            self._invalidate()

    def batches(self) -> list[dict[str, Any]]:
        """Home — 배치(프로젝트 파일) 목록 전부, 최근에 고친 것부터: 이름 · Quote Number · Customer · 줄 수 · 고친 때.
        읽을 수 없는 파일(깨짐 · 프로젝트 파일이 아님 · 더 새 판)도 까닭과 함께 보인다 — 목록에서 지울 수 있게. [Open]과 같은 읽기를
        거치므로, 까닭이 없는 줄은 열린다."""
        out = []
        for path in recent_projects():
            row: dict[str, Any] = {"path": str(path), "name": path.stem, "current": path == self.project.path,
                                   "updated": datetime.fromtimestamp(modified(path)).strftime("%Y-%m-%d %H:%M"),
                                   "quote_number": "", "customer": "", "lines": None, "problem": ""}
            try:
                p = Project.load(path)
                row.update(name=p.name or path.stem, quote_number=p.header.get("quote_number") or "",
                           customer=p.customer or "", lines=len(p.lines))
            except (OSError, ValueError) as err:
                row.update(problem=f"읽을 수 없음: {err}")
            out.append(row)
        return out
