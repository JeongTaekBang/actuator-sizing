"""가격 — prices.xlsx(③)의 행에서 만든다. 합계가 하나라도 미확인이면 합계도 미확인이다.

- 액추에이터: 크기 × 모터 출력(kW)
- 옵션: 옵션 × 크기(`*`면 모든 크기)
- 기어박스: 원가 × 배율 (예: NOAH 견적 BACK DATA "기어박스 20% UP" = 1.2)
- 제안가 = 원가 합계 × 고객 배수, 원 단위로 반올림(.5는 올림)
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


def won(value: float) -> int:
    """원 단위 반올림(.5는 올림). Python round는 은행가 반올림이라 쓰지 않는다."""
    return int(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


class PriceBook:
    def __init__(self, tables: dict[str, list[Row]]) -> None:
        self.meta = {r["item"]: r.get("value") for r in tables.get("Meta", [])}
        self._act = {(r["size"], float(r["motor_kw"])): r for r in tables.get("ActuatorPrices", [])}
        self._opt = {(r["option"], r["size"]): r for r in tables.get("OptionPrices", [])}
        self._gear = {r["gearbox"]: r for r in tables.get("GearboxPrices", [])}
        self._cust = {r["customer"]: r for r in tables.get("Customers", [])}

    @staticmethod
    def _price(row: Row | None) -> float | None:
        return float(row["price_krw"]) if row and known(row.get("price_krw")) else None

    def actuator(self, size: str, motor_kw: float) -> PriceLine:
        row = self._act.get((size, float(motor_kw)))
        return PriceLine(f"{size} {fmt(motor_kw)}kW", self._price(row), row.get("source") if row else None,
                         None if row else "가격 행이 없다 (NOAH 영업)")

    def option(self, option: str, size: str) -> PriceLine:
        row = self._opt.get((option, size)) or self._opt.get((option, "*"))
        return PriceLine(option, self._price(row), row.get("source") if row else None,
                         None if row else "가격 행이 없다 (NOAH 영업)")

    def gearbox(self, gearbox: str) -> PriceLine:
        row = self._gear.get(gearbox)
        if not row or not known(row.get("cost_krw")) or not known(row.get("markup")):
            return PriceLine(gearbox, None, row.get("source") if row else None, "원가·배율 미확인 (NOAH 영업)")
        return PriceLine(gearbox, float(row["cost_krw"]) * float(row["markup"]), row.get("source"),
                         f"원가 {fmt(float(row['cost_krw']))} × {fmt(float(row['markup']))}")

    def multiplier(self, customer: str | None) -> tuple[float | None, str]:
        key = (customer or "").strip()
        row = self._cust.get(key) or self._cust.get("*")
        if not row or not known(row.get("multiplier")):
            return None, "고객 배수 미확인"
        return float(row["multiplier"]), ("기본(*)" if row["customer"] == "*" else row["customer"])
