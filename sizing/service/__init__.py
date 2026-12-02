"""서비스 — 화면(NiceGUI)과 명령줄이 부르는 한 곳 (CLAUDE.md 층 ⑥ 바로 아래).

창구는 `SizingSession`(session.py)이다. 일은 맡은 것에 넘긴다:
- master.py `MasterData`: 원본 세 파일 읽기 · 점검 · 불러온 기록 · 엔진 객체(Catalog · OptionCatalog · PriceBook)
- forms.py: 1단계 고를 거리 · 폼 ↔ Settings
- views.py: 3단계 결과 줄
- steps.py: 단계 판정 (RQM 순서)
프로젝트는 바뀔 때마다 창구가 저장한다(자동 저장).
"""

from sizing.domain.requirement import REQUIRES_GEARBOX, Requirement, SafetyFactor, Settings, Units
from sizing.service.forms import DUTIES, TURNS
from sizing.service.session import ENV_MASTER, MASTER_DIR, ROOT, SizingSession
from sizing.service.steps import STEPS, StepState

__all__ = ["SizingSession", "STEPS", "StepState", "ENV_MASTER", "MASTER_DIR", "ROOT", "TURNS", "DUTIES",
           "REQUIRES_GEARBOX", "Requirement", "SafetyFactor", "Settings", "Units"]
