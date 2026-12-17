"""가격 — prices.xlsx(③)의 행에서 만든다. 합계가 하나라도 미확인이면 합계도 미확인이다.

- 견적 물건(`Bom`) 하나를 `PriceBook.cost`가 원가 줄로 조립한다 — 순위 가격도 최종 원가도 이 한 곳에서 낸다.
  - 액추에이터: 크기 × 모터 출력(kW)
  - 옵션: 옵션 × 크기 · 계열 · `*`(모두) — 가장 구체적인 행이 이긴다
  - 기어박스: 원가 × 배율 (예: NOAH 견적 BACK DATA "기어박스 20% UP" = 1.2)
- 순위 가격 = 사이징 물건(액추에이터 + 기어)만이다. 옵션은 Product options에서 붙는다(사용자 결정 2026-12-02).
- 견적(`Quote`): 물건 값 = (액추에이터 + 기어) 원가 × 고객 배수, 옵션 값 = 옵션마다 원가 × 고객 배수 — 각각 원 단위로
  반올림(.5는 올림). 제안가 = 물건 값 + 옵션 값들. 금액 = 제안가 × 수량. 견적서는 물건 값과 옵션 값을 따로 적는다
  (1쪽의 BASE PRICE · OPTION PRICE) — 나눠 적은 값의 합이 제안가와 같도록 값마다 반올림한다.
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
    note: str | None = None  # 가격이 어떻게 나왔나 · 왜 없나 (예: "원가 101,160 × 1.2", "가격 행이 없다")
    option: bool = False     # 옵션 줄 — 견적서에서 물건 값(액추에이터 + 기어)과 따로 적는다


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


def won(value: float | Decimal) -> int:
    """원 단위 반올림(.5는 올림). Python round는 은행가 반올림이라 쓰지 않는다."""
    return int(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def times(value: float, by: float) -> Decimal:
    """값 × 배수를 적힌 숫자 그대로 곱한다 — float로 곱하면 1,310,730 × 1.15가 1507339.4999999998이 되어 반올림이 1원 내려간다."""
    return Decimal(str(value)) * Decimal(str(by))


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
        return PriceLine(f"{size} {fmt(motor_kw)}kW", self._price(row), None if row else "가격 행 없음")

    def option(self, option: str, size: str, range_: str | None = None) -> PriceLine:
        """크기 행 → 계열 행 → `*` 행 — 가장 구체적인 것이 이긴다."""
        row = self._opt.get((option, size)) or (self._opt.get((option, range_)) if range_ else None) or self._opt.get((option, "*"))
        return PriceLine(option, self._price(row), None if row else "가격 행 없음", option=True)

    def gearbox(self, gearbox: str) -> PriceLine:
        row = self._gear.get(gearbox)
        if not row or not known(row.get("cost_krw")) or not known(row.get("markup")):
            return PriceLine(gearbox, None, "원가 · 배율 미확인")
        return PriceLine(gearbox, float(times(float(row["cost_krw"]), float(row["markup"]))),
                         f"원가 {fmt(float(row['cost_krw']))} × {fmt(float(row['markup']))}")

    def cost(self, bom: Bom) -> CostBreakdown:
        """원가 줄: 액추에이터 → 옵션 → 기어 차례."""
        lines = [self.actuator(bom.size, bom.motor_kw), *(self.option(o, bom.size, bom.range) for o in bom.options)]
        if bom.gearbox:
            lines.append(self.gearbox(bom.gearbox))
        return CostBreakdown(lines)

    def quote(self, cost: CostBreakdown, customer: str | None, quantity: float | None = 1.0) -> Quote:
        mult, who = self.multiplier(customer)
        return Quote(cost, mult, who, quantity)

    def multiplier(self, customer: str | None) -> tuple[float | None, str]:
        key = (customer or "").strip()
        row = self._cust.get(key) or self._cust.get("*")
        if not row or not known(row.get("multiplier")):
            return None, "고객 배수 미확인"
        return float(row["multiplier"]), ("default (*)" if row["customer"] == "*" else row["customer"])


@dataclass(frozen=True)
class Quote:
    """견적 한 줄 — 물건 값 + 옵션 값들 = 제안가(원 단위), × 수량 = 금액. 하나라도 미확인이면 제안가도 미확인.
    수량이 빈 칸(None = 미확인)이면 금액도 미확인이다 — 1로 계산하지 않는다(사용자 결정 2026-12-05)."""

    cost: CostBreakdown
    multiplier: float | None
    multiplier_from: str
    quantity: float | None = 1.0

    def _sell(self, cost: float | None) -> int | None:
        return won(times(cost, self.multiplier)) if cost is not None and self.multiplier is not None else None

    @property
    def base_price(self) -> int | None:
        """물건 값 — (액추에이터 + 기어) 원가 × 고객 배수. 옵션은 들지 않는다."""
        base = [line.price_krw for line in self.cost.lines if not line.option]
        return self._sell(sum(base)) if base and all(price is not None for price in base) else None

    @property
    def option_prices(self) -> dict[str, int | None]:
        """옵션 → 옵션 값(원가 × 고객 배수). 가격을 모르는 옵션은 None."""
        return {line.item: self._sell(line.price_krw) for line in self.cost.lines if line.option}

    @property
    def unit_price(self) -> int | None:
        parts = [self.base_price, *self.option_prices.values()]
        return None if any(part is None for part in parts) else sum(parts)

    @property
    def amount(self) -> int | None:
        return None if self.unit_price is None or self.quantity is None else won(times(self.unit_price, self.quantity))
