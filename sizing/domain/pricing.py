"""가격 — prices.xlsx(③)의 행에서 만든다. 합계가 하나라도 미확인이면 합계도 미확인이다.

- 견적 물건(`Bom`) 하나를 `PriceBook.cost`가 원가 줄로 조립한다 — 순위 가격도 최종 원가도 이 한 곳에서 낸다.
  - 액추에이터: 크기 × 모터 출력(kW)
  - 옵션: 옵션 × 크기 · 계열 · `*`(모두) — 가장 구체적인 행이 이긴다
  - 기어박스: 원가 × 배율 (예: NOAH 견적 BACK DATA "기어박스 20% UP" = 1.2)
- 순위 가격 = 사이징 물건(액추에이터 + 기어)만이다. 옵션은 Product options에서 붙는다(사용자 결정 2026-12-02).
- 견적(`Quote`): 제안가 = 원가 합계 × 고객 배수, 원 단위로 반올림(.5는 올림). 금액 = 제안가 × 수량.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from typing import Any

from sizing.domain.catalog import fmt
from sizing.domain.values import known

Row = dict[str, Any]


@dataclass(frozen=True)
class PriceLine:
    item: str
    price_krw: float | None
    source: str | None
    note: str | None = None


@dataclass
class CostBreakdown:
    lines: list[PriceLine] = field(default_factory=list)

    @property
    def total(self) -> float | None:
        if not self.lines or any(line.price_krw is None for line in self.lines):
            return None
        return sum(line.price_krw for line in self.lines)

    @property
    def missing(self) -> list[str]:
        return [line.item for line in self.lines if line.price_krw is None]


@dataclass(frozen=True)
class Bom:
    """견적 물건 — 액추에이터(크기 × 모터 출력) [+ 기어] [+ 옵션]."""

    size: str
    motor_kw: float
    gearbox: str | None = None
    options: tuple[str, ...] = ()
    range: str | None = None  # 옵션 가격을 계열 행에서 찾는다


def won(value: float) -> int:
    """원 단위 반올림(.5는 올림). Python round는 은행가 반올림이라 쓰지 않는다."""
    return int(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


class PriceBook:
    def __init__(self, tables: dict[str, list[Row]]) -> None:
        self.meta = {r["item"]: r.get("value") for r in tables.get("Meta", [])}
        self._act = {(r["size"], float(r["motor_kw"])): r for r in tables.get("ActuatorPrices", [])}
        self._opt = {(r["option"], r["applies_to"]): r for r in tables.get("OptionPrices", [])}
        self._gear = {r["gearbox"]: r for r in tables.get("GearboxPrices", [])}
        self._cust = {r["customer"]: r for r in tables.get("Customers", [])}

    @staticmethod
    def _price(row: Row | None) -> float | None:
        return float(row["price_krw"]) if row and known(row.get("price_krw")) else None

    def actuator(self, size: str, motor_kw: float) -> PriceLine:
        row = self._act.get((size, float(motor_kw)))
        return PriceLine(f"{size} {fmt(motor_kw)}kW", self._price(row), row.get("source") if row else None,
                         None if row else "가격 행이 없다 (NOAH 영업)")

    def option(self, option: str, size: str, range_: str | None = None) -> PriceLine:
        """크기 행 → 계열 행 → `*` 행 — 가장 구체적인 것이 이긴다."""
        row = self._opt.get((option, size)) or (self._opt.get((option, range_)) if range_ else None) or self._opt.get((option, "*"))
        return PriceLine(option, self._price(row), row.get("source") if row else None,
                         None if row else "가격 행이 없다 (NOAH 영업)")

    def gearbox(self, gearbox: str) -> PriceLine:
        row = self._gear.get(gearbox)
        if not row or not known(row.get("cost_krw")) or not known(row.get("markup")):
            return PriceLine(gearbox, None, row.get("source") if row else None, "원가·배율 미확인 (NOAH 영업)")
        return PriceLine(gearbox, float(row["cost_krw"]) * float(row["markup"]), row.get("source"),
                         f"원가 {fmt(float(row['cost_krw']))} × {fmt(float(row['markup']))}")

    def cost(self, bom: Bom) -> CostBreakdown:
        """원가 줄: 액추에이터 → 옵션 → 기어 차례."""
        lines = [self.actuator(bom.size, bom.motor_kw), *(self.option(o, bom.size, bom.range) for o in bom.options)]
        if bom.gearbox:
            lines.append(self.gearbox(bom.gearbox))
        return CostBreakdown(lines)

    def quote(self, cost: CostBreakdown, customer: str | None, quantity: float | None = 1.0) -> Quote:
        mult, who = self.multiplier(customer)
        return Quote(cost, mult, who, quantity if quantity is not None else 1.0)

    def multiplier(self, customer: str | None) -> tuple[float | None, str]:
        key = (customer or "").strip()
        row = self._cust.get(key) or self._cust.get("*")
        if not row or not known(row.get("multiplier")):
            return None, "고객 배수 미확인"
        return float(row["multiplier"]), ("기본(*)" if row["customer"] == "*" else row["customer"])


@dataclass(frozen=True)
class Quote:
    """견적 한 줄 — 원가 × 고객 배수 = 제안가(원 단위), × 수량 = 금액. 하나라도 미확인이면 미확인."""

    cost: CostBreakdown
    multiplier: float | None
    multiplier_from: str
    quantity: float = 1.0

    @property
    def unit_price(self) -> int | None:
        total = self.cost.total
        return won(total * self.multiplier) if total is not None and self.multiplier is not None else None

    @property
    def amount(self) -> int | None:
        return None if self.unit_price is None else won(self.unit_price * self.quantity)
