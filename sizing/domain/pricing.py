"""③ 가격 — ICO 원가 = 모델 기본가 + 고른 옵션가 (볼트 Noah ICO 가격표와 옵션.md "가격을 쌓는 규칙").

1단계에서는 순위(조건을 맞춘 후보 가운데 싼 쪽)에만 쓴다. 고객 배수·과거가·제안가는 2단계.
"""
from __future__ import annotations

from dataclasses import dataclass

from .actuator import Actuator, PriceBook


@dataclass(frozen=True)
class CostLine:
    item: str
    price: float | None
    status: str          # BASE | PRICE | FREE | INCL | N/A | 없음


@dataclass(frozen=True)
class CostBreakdown:
    code: str
    lines: tuple[CostLine, ...]
    book: str

    @property
    def total(self) -> float | None:
        """모든 줄의 가격을 알 때만 합계를 낸다. 하나라도 모르면 None(추정하지 않는다)."""
        if any(l.price is None for l in self.lines):
            return None
        return sum(l.price for l in self.lines)

    @property
    def unknown_items(self) -> list[str]:
        return [l.item for l in self.lines if l.price is None]


def cost_for(actuator: Actuator, options: tuple[str, ...], book: PriceBook | None) -> CostBreakdown | None:
    if book is None:
        return None
    code = actuator.code
    lines = []
    base = book.base(code)
    # 모델 기본가 0원은 가격이 아니다 — ICO의 MA03 행은 0원·비고 'Temporary'다. 0으로 더하지 않고 미확인으로 둔다.
    lines.append(CostLine(code, base.price if base and base.price else None, base.status if base else "없음"))
    for opt in dict.fromkeys(actuator.implied_options() + tuple(options)):
        e = book.option(code, opt)
        if e is None:
            lines.append(CostLine(opt, None, "없음"))
        elif e.status in ("FREE", "INCL"):
            lines.append(CostLine(opt, 0.0, e.status))
        elif e.status == "N/A":
            lines.append(CostLine(opt, None, "N/A"))
        else:
            lines.append(CostLine(opt, e.price, e.status))
    return CostBreakdown(code, tuple(lines), book.name)
