"""단계 — AX2009 RQM 순서(Inside Sales Guide Appendix 4): 0 데이터 → 1 기본 설정 → 2 밸브 데이터 → 3 계산 · 깡통 모델
→ 4 구성 · 최종 모델 → 5 데이터시트. 첫 단계는 늘 열려 있고, 그다음은 앞 단계가 모두 끝나야 열린다."""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass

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


def step_states(done: Callable[[str], bool]) -> list[StepState]:
    """단계마다 (끝남, 열림). 잠긴 단계는 ✓로 보이지 않는다."""
    states: list[StepState] = []
    open_ = True
    for i, (key, title) in enumerate(STEPS):
        finished = open_ and done(key)
        states.append(StepState(i, key, title, finished, open_))
        open_ = open_ and finished
    return states
