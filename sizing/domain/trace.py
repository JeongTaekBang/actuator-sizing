"""계산 근거 — 사람이 손으로 따라 계산할 수 있게 한 줄씩 남긴다.

한 줄(TraceLine)은 단계 이름·대입한 식·결과에 더해, 그 단계의 열쇠(key)와 계산에 들어간 값(TraceVar)을 든다.
값마다 어디서 왔는지(입력·설정·모델 표)를 적어 두고, 역할 문장과 기호 식은 sizing/output/explain.py 용어집 한 곳에
둔다(후보 수천 개마다 같은 글을 반복하지 않게). 숫자는 점검이 계산한 값 그대로다.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from .actuator import MissingField
from .checklist import ChecklistRow
from .status import Status


@dataclass(frozen=True)
class TraceVar:
    """계산에 들어간 값 하나.
    origin: input(밸브 입력의 줄·열) | setting(일반 설정의 칸) | model(모델 정보 표의 칸) | calc(앞 단계 결과)
    ref: input = 내부 이름(열), setting = 설정 키, model = '표|행 키|열'"""
    key: str
    value: float | str | None
    unit: str = ""
    origin: str = "calc"
    ref: str = ""
    source: str = ""
    flag: str = ""

    def text(self) -> str:
        v = self.value
        if v is None:
            return "—"
        if isinstance(v, float):
            v = f"{v:,.4g}" if abs(v) < 1000 else f"{v:,.0f}"
        return f"{v} {self.unit}".strip()


@dataclass(frozen=True)
class TraceLine:
    label: str
    expr: str
    result: str = ""
    source: str = ""
    key: str = ""                          # 단계 열쇠 (output/explain.py STEPS)
    vars: tuple[TraceVar, ...] = ()
    ok: bool | None = None                 # 이 단계의 조건을 만족했나 (조건이 없는 단계는 None)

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
