"""서비스 — 화면(NiceGUI)과 명령줄이 부르는 한 곳 (CLAUDE.md 층 ⑥ 바로 아래).

창구는 `SizingSession`(session.py)이다 — 배치 하나(Batch settings + 밸브 줄, 줄은 덮어쓴 칸만 다르다).
그 동작은 일의 종류대로 조각 파일(session_*.py)에 나눠 담았다 — 차례와 맡은 일은 session.py 머리 글에 있다. 일은 맡은 것에 넘긴다:
- master.py `MasterData`: 원본 두 파일 읽기 · 점검 · 엔진 객체(Catalog · OptionCatalog · PriceBook)
- forms.py: Batch settings 고를 거리 · 폼 ↔ Settings
- views.py: Batch 격자 열 · 줄, Matched(대안), 성능 패널, 판정 · 계산 근거
프로젝트는 바뀔 때마다 창구가 저장한다(자동 저장).
"""

from sizing.domain.requirement import LINE_INPUTS, REQUIRES_GEARBOX, Requirement, SafetyFactor, Settings, Units
from sizing.service.forms import DUTIES, TURNS
from sizing.service.session import SizingSession
from sizing.service.session_state import ENV_MASTER, ENV_TEMPLATES, MASTER_DIR, ROOT, TEMPLATES_DIR
from sizing.service.views import VIEWS

__all__ = ["SizingSession", "VIEWS", "ENV_MASTER", "ENV_TEMPLATES", "MASTER_DIR", "TEMPLATES_DIR", "ROOT", "TURNS", "DUTIES",
           "LINE_INPUTS", "REQUIRES_GEARBOX", "Requirement", "SafetyFactor", "Settings", "Units"]
