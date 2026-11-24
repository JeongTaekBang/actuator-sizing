"""판정 상태 — 이름·아이콘·순서를 이 한 곳에서 정한다.

순서 두 가지:
- severity: 여러 판정을 합칠 때 더 나쁜 쪽을 고른다 (충족 < 확인필요 < Clarification < Deviation < 평가 불가 < 불가).
- 최적안 순서: 충족 > 확인필요 > Clarification > Deviation. 불가·평가 불가는 최적안이 될 수 없다.
"""
from __future__ import annotations

from enum import Enum
from typing import Iterable


class Status(Enum):
    OK = ("충족", "✅", 0)
    UNVERIFIED = ("확인필요", "⚠", 1)
    CLARIFY = ("Clarification", "❓", 2)
    DEVIATION = ("Deviation", "△", 3)
    NOT_EVALUABLE = ("평가 불가", "⬜", 4)
    FAIL = ("불가", "❌", 5)

    def __init__(self, label: str, icon: str, severity: int):
        self.label = label
        self.icon = icon
        self.severity = severity

    @property
    def selectable(self) -> bool:
        """최적안·대안이 될 수 있는가."""
        return self not in (Status.FAIL, Status.NOT_EVALUABLE)

    def __str__(self) -> str:
        return f"{self.icon} {self.label}"


def worst(statuses: Iterable[Status]) -> Status:
    items = list(statuses)
    return max(items, key=lambda s: s.severity) if items else Status.OK
