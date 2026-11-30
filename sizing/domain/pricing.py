"""③ 가격 — ICO 원가, 고객 배수, 과거 판매가, 제안가 (볼트 Noah ICO 가격표와 옵션.md "가격을 쌓는 규칙").

- ICO 원가 = 모델 기본가 + 고른 옵션가. 한 줄이라도 모르면 합계를 내지 않는다(추정하지 않는다).
  1단계부터 part-turn 순위(조건을 맞춘 후보 가운데 싼 쪽)에 쓴다.
- 제안가 = ICO 원가 × 고객 배수(data/pricing/customer_terms.csv. 기본 1.25는 2026-11-24 사용자 결정)를
  소수점 첫째 자리에서 반올림한 원 단위다(2026-11-30 사용자 결정, .5는 올린다).
- 과거 판매가 = noah_data.db so_domestic의 같은 모델 판매. 품명이 자유 표기라 모델 키로만 맞추고,
  옵션은 맞추지 않으며 품명 원문을 그대로 보인다. 기어·밸브가 함께 든 판매는 요약에서 뺀다.
- 최종 단가는 사용자가 정한다(입력 시트 `[결정] Final Unit Price` 열). 이 모듈은 값을 정하지 않는다.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal
from typing import Mapping, Sequence

from .actuator import Actuator, PriceBook

# 값을 모르는 줄의 상태 → 이유 (화면·결과 시트에 그대로 쓴다)
_WHY = {
    "요청": "보충표 빈 칸 — NOAH 영업 요청 중 (data/pricing/ico_supplement.csv)",
    "없음": "가격표에 없다",
    "N/A": "ICO에서 N/A (안 되는 옵션)",
    "BASE": "ICO 0원 행 (임시) — 가격이 아니다",
}


@dataclass(frozen=True)
class CostLine:
    item: str
    price: float | None
    status: str          # BASE | PRICE | FREE | INCL | N/A | 요청(보충표 빈 칸) | 없음

    @property
    def why_unknown(self) -> str:
        return "" if self.price is not None else _WHY.get(self.status, self.status)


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

    @property
    def unknown_reasons(self) -> list[str]:
        return [f"{l.item} ({l.why_unknown})" for l in self.lines if l.price is None]


def _base_entry(book: PriceBook, actuator: Actuator):
    """기본가 행: price_key(MA는 모델 × kW) → 모델 코드 순으로 찾는다. 가격이 있는 행이 먼저다.
    모델 기본가 0원은 가격이 아니다 — ICO의 MA03 행은 0원·비고 'Temporary'다."""
    keys = list(dict.fromkeys((actuator.price_key, actuator.code)))
    found = [(k, book.base(k)) for k in keys if book.base(k) is not None]
    priced = next(((k, e) for k, e in found if e.price), None)
    if priced:
        return priced
    return found[0] if found else (keys[0], None)


def cost_for(actuator: Actuator, options: tuple[str, ...], book: PriceBook | None) -> CostBreakdown | None:
    if book is None:
        return None
    code = actuator.code
    key, base = _base_entry(book, actuator)
    lines = [CostLine(key, base.price if base and base.price else None, base.status if base else "없음")]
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


def won(x) -> int:
    """원 단위 — 소수점 첫째 자리에서 반올림, .5는 올린다(2026-11-30 사용자 결정).
    Python round()는 은행가 반올림(2.5 → 2)이라 쓰지 않는다."""
    return int(Decimal(str(x)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


# ---------------------------------------------------------------- 고객 배수
_CORP = re.compile(r"\(주\)|㈜|주식회사|\(유\)|유한회사|\(재\)|재단법인|\(사\)|사단법인")


def company_key(name) -> str:
    """회사명 비교 열쇠: (주)·주식회사·㈜ 같은 법인 표기와 공백·문장부호를 뺀다. '(주)삼신' = '주식회사 삼신'."""
    s = _CORP.sub("", str(name or ""))
    return re.sub(r"[\s.,·\-_()（）]", "", s).upper()


@dataclass(frozen=True)
class CustomerTerms:
    """고객별 배수 (data/pricing/customer_terms.csv). customer '*'는 기본 행이다."""
    customer: str
    multiplier: float | None
    source: str = ""
    note: str = ""

    @property
    def is_default(self) -> bool:
        return self.customer == "*"

    def __str__(self) -> str:
        who = "기본" if self.is_default else self.customer
        m = "미확인" if self.multiplier is None else f"{self.multiplier:g}"
        return f"{who} 배수 {m}" + (f" ({self.source})" if self.source else "")


def terms_for(customer: str, terms: Sequence[CustomerTerms]) -> CustomerTerms:
    """고객 이름이 맞는 행 → 없으면 기본(*) 행 → 그것도 없으면 배수 미확인."""
    key = company_key(customer)
    if key:
        for t in terms:
            if not t.is_default and company_key(t.customer) == key:
                return t
    default = next((t for t in terms if t.is_default), None)
    return default or CustomerTerms("*", None, "", "customer_terms.csv에 기본(*) 행이 없다")


# ---------------------------------------------------------------- 과거 판매
_GEARED = re.compile(r"SBWG|SB-V|SB-MT|TM-W")
# 밸브·부속·가공이 함께 들었거나 그것만 판 줄 (so_domestic 예: 'NA150 + BFV350A', 'BUSH 가공 NA028, 038, 050',
# 'FLANGE 제작 NA028', 'DC24V_NA015_PCU + 2" BALL (2WAY)', 'SA09X-MA + ADAPTER')
_BUNDLED = re.compile(r"\s\+\s|BFV|VALVE|밸브|\bBALL\b|가공|제작|부싱|BUSH|FLANGE|브라켓|BRACKET|ADAPTER|교환|수리")


@dataclass(frozen=True)
class PastSale:
    """so_domestic 한 줄(국내 판매). 단가는 원 단위, 날짜는 PO receipt date(YYYY-MM-DD)."""
    so_id: str
    line: str
    date: str
    customer: str
    item_name: str
    qty: float | None
    unit_price: float
    status: str = ""

    @property
    def geared(self) -> bool:
        """기어박스가 함께 든 판매 (품명에 SBWG·SB-V 등)."""
        return bool(_GEARED.search(self.item_name.upper()))

    @property
    def bundled(self) -> bool:
        """밸브·부속·가공이 함께 든(또는 그것만 판) 줄 (품명에 ' + ', BFV, VALVE, BALL, 가공, 부싱, FLANGE 등)."""
        return bool(_BUNDLED.search(self.item_name.upper()))

    @property
    def comparable(self) -> bool:
        """액추에이터 단품 판매로 볼 수 있는가 (요약에 쓴다)."""
        return not (self.geared or self.bundled)


# 품명 → 모델 키. 표기 예(so_domestic 2026): NA-028 (17*17mm), NA015 ver2, VR42323 NA015, AC220V…,
# SA05X-DA, SA-09 (11*11mm), SA05L-PCU 220V, MA01_0.2kW_34RPM, MA01_0.75_19RPM_SBWG-35-1SM, MA003/SBWG-07-1SM
_PART_TURN = (
    (re.compile(r"(?<![A-Z0-9])NA[-\s]?0*(\d{1,3})(?!\d)"), lambda m: f"NA{int(m.group(1)):03d}"),
    (re.compile(r"(?<![A-Z0-9])SA[-\s]?0*(\d{1,3})([LXS])?(?![A-Z0-9])"),
     lambda m: f"SA{int(m.group(1)):03d}{m.group(2) or ''}"),
    (re.compile(r"(?<![A-Z0-9])SR[-\s]?0*(\d{1,2})(?!\d)"), lambda m: f"SR{int(m.group(1)):02d}"),
)
_MULTI_TURN = re.compile(r"(?<![A-Z0-9])(MA|MS)[-\s]?0*(\d{1,2})(?!\d)")
_KW = re.compile(r"(\d+(?:\.\d+)?)\s*KW")
_KW_BARE = re.compile(r"^[\s_/(-]*(\d+(?:\.\d+)?)(?=[\s_/)-])")      # MA01_0.75_19RPM: 단위 없이 kW


def sale_model_key(item_name: str, aliases: Mapping[str, str] | None = None,
                   known_keys: frozenset[str] = frozenset()) -> str | None:
    """판매 품명에서 가격 키(모델 코드, MA는 모델 × kW)를 읽는다. 읽지 못하면 None — 추정하지 않는다.

    aliases: aliases.csv(다른 표기 → 대표 코드, 예: SA009 → SA009S). known_keys가 있으면 그 안의 키만 낸다.
    MA는 kW를 못 읽었거나 표에 없는 조합이면 모델만 낸다(MA01). MS는 모델 키다(MS 표는 4단계)."""
    s = " ".join(str(item_name or "").upper().split())
    if not s:
        return None
    aliases = aliases or {}
    for pattern, fmt in _PART_TURN:
        m = pattern.search(s)
        if m:
            key = fmt(m)
            key = aliases.get(key, key)
            return key if not known_keys or key in known_keys else None
    m = _MULTI_TURN.search(s)
    if not m:
        return None
    model = f"{m.group(1)}{int(m.group(2)):02d}"
    if m.group(1) == "MS":
        return model
    rest = s[m.end():]
    kw = _KW.search(rest) or _KW_BARE.match(rest)
    if kw:
        key = f"{model} {float(kw.group(1)):g}kW"
        if not known_keys or key in known_keys:
            return key
    return model


@dataclass(frozen=True)
class SalesHistory:
    """과거 판매 전체와 출처. 읽지 못했으면 error에 이유가 있고 sales는 비어 있다."""
    sales: tuple[PastSale, ...] = ()
    synced_at: str = ""
    source: str = ""
    error: str = ""

    def by_key(self, aliases: Mapping[str, str] | None = None,
               known_keys: frozenset[str] = frozenset()) -> dict[str, tuple[PastSale, ...]]:
        """모델 키 → 그 모델의 판매(최근 순)."""
        out: dict[str, list[PastSale]] = {}
        for sale in self.sales:
            k = sale_model_key(sale.item_name, aliases, known_keys)
            if k:
                out.setdefault(k, []).append(sale)
        return {k: tuple(sorted(v, key=lambda x: (x.date, x.so_id, x.line), reverse=True)) for k, v in out.items()}

    def __str__(self) -> str:
        if self.error:
            return f"과거가 없음: {self.error}"
        return f"{self.source} — 판매 {len(self.sales):,}줄" + (f", 동기화 {self.synced_at}" if self.synced_at else "")


# ---------------------------------------------------------------- 제안
@dataclass(frozen=True)
class PriceProposal:
    """태그 한 줄의 가격 근거. 최종 단가는 사용자가 정한 값을 그대로 담는다(여기서 정하지 않는다)."""
    tag_id: str
    tag: str
    sheet: str
    line: int
    qty: int
    model: str | None                    # 선정 라벨. 없으면 선정 없음
    cost: CostBreakdown | None
    terms: CustomerTerms
    history: tuple[PastSale, ...] = ()   # 같은 모델 키의 판매, 최근 순
    customer: str = ""                   # 프로젝트 고객 (같은 고객 과거가)
    final_unit: float | None = None

    @property
    def ico_unit(self) -> float | None:
        return self.cost.total if self.cost else None

    @property
    def proposed_unit(self) -> int | None:
        """ICO × 배수, 원 단위 반올림. 둘 중 하나라도 모르면 None."""
        if self.ico_unit is None or self.terms.multiplier is None:
            return None
        return won(Decimal(str(self.ico_unit)) * Decimal(str(self.terms.multiplier)))

    @property
    def comparable(self) -> tuple[PastSale, ...]:
        return tuple(s for s in self.history if s.comparable)

    @property
    def last_sale(self) -> PastSale | None:
        return self.comparable[0] if self.comparable else None

    @property
    def same_customer_last(self) -> PastSale | None:
        key = company_key(self.customer)
        return next((s for s in self.comparable if key and company_key(s.customer) == key), None)

    @property
    def history_range(self) -> tuple[float, float, int] | None:
        """단품 판매의 (최저, 최고, 건수)."""
        prices = [s.unit_price for s in self.comparable]
        return (min(prices), max(prices), len(prices)) if prices else None

    @property
    def history_median(self) -> float | None:
        """단품 판매가의 중앙값. 같은 모델이라도 옵션(PCU·LCU 등)이 섞여 있어 범위가 넓다 — 품명을 함께 본다."""
        prices = sorted(s.unit_price for s in self.comparable)
        if not prices:
            return None
        mid = len(prices) // 2
        return prices[mid] if len(prices) % 2 else (prices[mid - 1] + prices[mid]) / 2

    @property
    def amount(self) -> float | None:
        return None if self.final_unit is None else self.final_unit * self.qty

    @property
    def ratio(self) -> float | None:
        """최종 단가 ÷ ICO 원가 (고객 배수와 같은 뜻)."""
        if self.final_unit is None or not self.ico_unit:
            return None
        return self.final_unit / self.ico_unit

    @property
    def margin(self) -> float | None:
        """마진율 = (최종 단가 − ICO 원가) ÷ 최종 단가."""
        if self.final_unit is None or self.ico_unit is None or self.final_unit <= 0:
            return None
        return (self.final_unit - self.ico_unit) / self.final_unit

    @property
    def notes(self) -> tuple[str, ...]:
        if self.model is None:
            return ("선정 없음 — 가격을 낼 수 없다",)
        out = []
        if self.cost is None:
            out.append("가격표 없음")
        elif self.cost.total is None:
            out += [f"ICO 미확인: {r}" for r in self.cost.unknown_reasons]
        if self.terms.multiplier is None:
            out.append(f"고객 배수 미확인 — {self.terms.note or 'customer_terms.csv'}")
        if self.final_unit is None:
            out.append("최종 단가 미입력")
        elif self.final_unit == 0:
            out.append("최종 단가 0원")
        elif self.ico_unit is not None and self.final_unit < self.ico_unit:
            out.append("최종 단가가 ICO 원가보다 낮다")
        return tuple(out)


@dataclass(frozen=True)
class PriceSummary:
    """합계. 모든 줄을 알 때만 합계를 내고, 모르는 줄 수를 함께 준다. 선정이 없는 줄은 합계에서 뺀다."""
    lines: tuple[PriceProposal, ...]

    @property
    def priced(self) -> tuple[PriceProposal, ...]:
        return tuple(p for p in self.lines if p.model is not None)

    @property
    def unselected(self) -> int:
        return len(self.lines) - len(self.priced)

    @property
    def qty(self) -> int:
        return sum(p.qty for p in self.priced)

    @property
    def ico_unknown(self) -> int:
        return sum(1 for p in self.priced if p.ico_unit is None)

    @property
    def final_missing(self) -> int:
        return sum(1 for p in self.priced if p.final_unit is None)

    @property
    def ico_known_total(self) -> float:
        return sum(p.ico_unit * p.qty for p in self.priced if p.ico_unit is not None)

    @property
    def amount_known_total(self) -> float:
        return sum(p.amount for p in self.priced if p.amount is not None)

    @property
    def ico_total(self) -> float | None:
        return self.ico_known_total if self.priced and not self.ico_unknown else None

    @property
    def amount_total(self) -> float | None:
        return self.amount_known_total if self.priced and not self.final_missing else None

    @property
    def ratio(self) -> float | None:
        if self.ico_total is None or self.amount_total is None or not self.ico_total:
            return None
        return self.amount_total / self.ico_total

    @property
    def margin(self) -> float | None:
        if self.ico_total is None or self.amount_total is None or self.amount_total <= 0:
            return None
        return (self.amount_total - self.ico_total) / self.amount_total
