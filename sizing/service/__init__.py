"""서비스 — 화면(NiceGUI)과 명령줄이 부르는 한 곳 (CLAUDE.md 층 ⑥ 바로 아래).

창구는 `SizingSession`(session.py)이다 — 배치 하나(Batch settings + 밸브 줄, 줄은 덮어쓴 칸만 다르다). 일은 맡은 것에 넘긴다:
- master.py `MasterData`: 원본 세 파일 읽기 · 점검 · 불러온 기록 · 엔진 객체(Catalog · OptionCatalog · PriceBook)
- forms.py: Batch settings 고를 거리 · 폼 ↔ Settings
- views.py: 결과 줄(Matched · 탈락 · 계산 근거)과 판정 라벨
- steps.py: 옛 단계 화면의 단계 판정 (배치 화면으로 바꿀 때 지운다)
프로젝트는 바뀔 때마다 창구가 저장한다(자동 저장).
"""

from sizing.domain.requirement import LINE_INPUTS, REQUIRES_GEARBOX, Requirement, SafetyFactor, Settings, Units
from sizing.service.forms import DUTIES, TURNS
from sizing.service.session import ENV_MASTER, MASTER_DIR, ROOT, SizingSession
from sizing.service.steps import STEPS, StepState

__all__ = ["SizingSession", "STEPS", "StepState", "ENV_MASTER", "MASTER_DIR", "ROOT", "TURNS", "DUTIES",
           "LINE_INPUTS", "REQUIRES_GEARBOX", "Requirement", "SafetyFactor", "Settings", "Units"]
