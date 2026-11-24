"""계산 근거 — 사람이 손으로 따라 계산할 수 있게 한 줄씩 남긴다."""
from __future__ import annotations

from dataclasses import dataclass, field

from .actuator import MissingField
from .checklist import ChecklistRow
from .status import Status


@dataclass(frozen=True)
class TraceLine:
    label: str
    expr: str
    result: str = ""
    source: str = ""

    def __str__(self) -> str:
        s = f"{self.label}: {self.expr}"
        if self.result:
            s += f" → {self.result}"
        if self.source:
            s += f"  [{self.source}]"
        return s


@dataclass(frozen=True)
class Verdict:
    """점검 한 행의 판정."""
    row: ChecklistRow
    status: Status
    message: str = ""
    needs_options: tuple[str, ...] = ()
    trace: tuple[TraceLine, ...] = ()
    missing: tuple[MissingField, ...] = ()
    source: str = ""
    data: dict = field(default_factory=dict, compare=False)
    rank_status: Status | None = None   # 순위에 쓰는 상태 (None이면 status와 같다)

    @property
    def ranking_status(self) -> Status:
        return self.rank_status or self.status

    def __str__(self) -> str:
        return f"{self.status.icon} {self.row.label} — {self.message}"
