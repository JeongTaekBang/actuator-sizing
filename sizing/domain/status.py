"""판정 상태 — 한 곳에 정의한다 (CLAUDE.md "판단 규칙의 근거").

순서: 충족 > 확인필요 > 입력 부족. 불가와 평가 불가는 고를 수 없다. 화면 · 데이터시트는 영어 라벨(text)을 쓴다(사용자 결정 2026-12-02).
- 충족: 모든 근거가 확인된 값으로 통과
- 확인필요: 통과했지만 근거에 빈 칸·출처 충돌·확인필요 규칙이 있다
- 입력 부족: 요구가 빠져 판정할 수 없다 (예: multi-turn인데 turns가 없다)
- 불가: 물리적·상업적으로 안 된다
- 평가 불가: 계산에 꼭 필요한 모델 값이 비었다
"""

from __future__ import annotations

from enum import Enum


class Status(Enum):
    OK = ("충족", "✅", 0, "OK")
    CHECK = ("확인필요", "⚠", 1, "Check")
    CLARIFY = ("입력 부족", "❓", 2, "Input missing")
    NOT_EVALUABLE = ("평가 불가", "⬜", 3, "Not evaluable")
    FAIL = ("불가", "❌", 4, "Fail")

    def __init__(self, label: str, icon: str, severity: int, english: str) -> None:
        self.label = label
        self.icon = icon
        self.severity = severity
        self.english = english

    @property
    def text(self) -> str:
        """화면 · 데이터시트 라벨 (예: ⚠ Check)."""
        return f"{self.icon} {self.english}"

    @property
    def selectable(self) -> bool:
        return self in (Status.OK, Status.CHECK, Status.CLARIFY)

    def __str__(self) -> str:
        return f"{self.icon} {self.label}"


def worst(statuses: list[Status] | tuple[Status, ...]) -> Status:
    return max(statuses, key=lambda s: s.severity, default=Status.OK)
