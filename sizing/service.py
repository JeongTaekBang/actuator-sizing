"""SizingSession — 화면(NiceGUI)과 명령줄이 부르는 한 곳 (CLAUDE.md 층 ⑥).

화면 흐름은 AX2009 RQM 사이징 툴(Inside Sales Guide PUB000-120-00 Appendix 4, p.97–104)과
SST 화면을 따른다: 데이터 → 기본 설정 → 밸브 데이터 → 계산·깡통 모델 → 구성 → 데이터시트.
앞 단계가 끝나야 다음 단계가 열린다.
"""

from __future__ import annotations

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


class SizingSession:
    """사이징 한 건(프로젝트)의 상태와 동작. 화면은 이 객체만 부른다."""

    def __init__(self) -> None:
        self._done: set[str] = set()

    def steps(self) -> list[StepState]:
        """단계 목록. 첫 단계는 늘 열려 있고, 그다음은 앞 단계가 모두 끝나야 열린다."""
        states: list[StepState] = []
        open_ = True
        for i, (key, title) in enumerate(STEPS):
            done = key in self._done
            states.append(StepState(i, key, title, done, open_))
            open_ = open_ and done
        return states
