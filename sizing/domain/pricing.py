"""③ 가격 — ICO 원가, 고객 배수, 과거 판매가, 제안가 (볼트 Noah ICO 가격표와 옵션.md "가격을 쌓는 규칙").

- ICO 원가 = 모델 기본가 + 고른 옵션가. 한 줄이라도 모르면 합계를 내지 않는다(추정하지 않는다).
  1단계부터 part-turn 순위(조건을 맞춘 후보 가운데 싼 쪽)에 쓴다.
- 제안가 = ICO 원가 × 고객 배수(data/pricing/customer_terms.csv. 기본 1.25는 2026-11-24 사용자 결정)를
  소수점 첫째 자리에서 반올림한 원 단위다(2026-11-30 사용자 결정, .5는 올린다).
- 과거 판매가 = noah_data.db so_domestic의 같은 모델 판매 가운데 같은 구성(값이 붙는 옵션이 같은 것)만 요약한다
  (2026-11-30 사용자 결정 "옵션까지 맞추기"). 품명이 자유 표기라 옵션은 품명의 낱말(PCU, LCU, ALS, EXP …)로 읽고,
  그 모델에서 값이 붙는 ICO 옵션만 비교한다. 구성을 알 수 없는 접미(SA09X-DF, NA015-MA)와 기어·밸브·부속이 든 줄은
  요약에서 빼고, 품명 원문은 그대로 보인다.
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


def cost_for_drive(drive, options: tuple[str, ...], book: PriceBook | None) -> CostBreakdown | None:
    """구동 조합의 원가: 액추에이터 본품 + 옵션 (+ 기어박스 한 줄). 기어박스 가격은 보충표(ico_supplement.csv)의
    삼보 키로 찾는다(NOAH 발주 표기 = gearbox_worm.code). 값이 비면 합계를 내지 않는다."""
    base = cost_for(drive.actuator, options, book)
    gearbox = getattr(drive, "gearbox", None)
    if base is None or gearbox is None:
        return base
    e = book.base(gearbox.price_key)
    line = CostLine(gearbox.price_key, e.price if e and e.price else None, e.status if e else "없음")
    return CostBreakdown(base.code, base.lines + (line,), base.book)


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

    @property
    def options(self) -> frozenset[str]:
        """품명에 적힌 옵션 (ICO 옵션 코드)."""
        return sale_options(self.item_name)

    @property
    def config_unknown(self) -> bool:
        """모델 코드 뒤에 뜻을 모르는 접미가 붙었다 (SA09X-DF, NA015-MA) — 구성을 알 수 없다."""
        return sale_suffix_unknown(self.item_name)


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


# 품명의 옵션 낱말 → ICO 옵션 코드. so_domestic 2026 표기에서 모았다: 'NA015 PCU LCU', 'NA015 ALS INT PCU EXP',
# 'NA028, 비례제어', 'NA028 (BLDC TYPE)', 'SA05L-PCU 220V', 'SA05L SCP', 'NA015 ALS PIU', 'DC24V_NA015_PCU'.
# '4-20mA'는 PCU(비례 입력)인지 CPT(위치 출력)인지 갈리지 않아 읽지 않는다.
_OPTION_WORDS = (
    (re.compile(r"PCU|비례"), "PCU+PIU"),
    (re.compile(r"CPT"), "CPT+PIU"),
    (re.compile(r"(?<!PCU\+)(?<!PCU )PIU"), "PIU"),
    (re.compile(r"LCU"), "LCU"),
    (re.compile(r"ALS"), "ALS"),
    (re.compile(r"EXP|방폭"), "EXP"),
    (re.compile(r"EXT"), "EXT"),
    (re.compile(r"INTEGRAL|(?<![A-Z])INT(?![A-Z])"), "INTEGRAL"),
    (re.compile(r"SCP"), "SCP"),
    (re.compile(r"BLDC"), "BLDC"),
    (re.compile(r"IMS"), "IMS"),
    (re.compile(r"ATS"), "ATS"),
    (re.compile(r"DC\s?24\s?V|24\s?VDC|24V\s?DC"), "DC24V"),
    (re.compile(r"MODBUS|PROFIBUS"), "Modbus, Profibus"),
    (re.compile(r"HART|FOUNDATION"), "HART, Foundation Fieldbus"),
)
_SUFFIX = re.compile(r"[-_]([A-Z]{2,4})(?![A-Z])")
_OPTION_SUFFIXES = {"PCU", "LCU", "ALS", "EXP", "EXT", "INT", "SCP", "CPT", "PIU", "BLDC", "IMS", "ATS"}
# 부싱은 값이 작고 품명에 적는 방식이 제각각(17*17mm, 부싱 가공)이라 구성 비교에서 뺀다
_NOT_COMPARED = frozenset({"Bush", "Bush-SQ", "Bush-STAR"})


def sale_options(item_name) -> frozenset[str]:
    """판매 품명에 적힌 옵션 (ICO 옵션 코드)."""
    s = " ".join(str(item_name or "").upper().split())
    return frozenset(code for pattern, code in _OPTION_WORDS if pattern.search(s))


def sale_suffix_unknown(item_name) -> bool:
    """part-turn 모델 코드 바로 뒤의 '-XX'·'_XXX' 접미가 옵션 낱말이 아니면 구성을 모른다(SA09X-DF, NA015-MA, NA028_SMI,
    SA009-IO). 볼트 Noah SA.md 모델 표기: SA09X-MA = DC24V·방폭·NPT·정역제어보드로 쓰지만 코드 뜻은 확인하지 않았다."""
    s = " ".join(str(item_name or "").upper().split())
    for pattern, _fmt in _PART_TURN:
        m = pattern.search(s)
        if m:
            suffix = _SUFFIX.match(s[m.end():])
            return bool(suffix) and suffix.group(1) not in _OPTION_SUFFIXES
    return False


def config_text(config: frozenset[str] | None) -> str:
    if config is None:
        return "모름"
    return " · ".join(sorted(config)) or "기본"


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
    priced_options: frozenset[str] = frozenset()   # 이 모델에서 값이 붙는 ICO 옵션 (PriceBook.priced_options)
    gearbox: str | None = None                     # 기어 조합이면 기어박스 코드 (같은 기어가 든 판매를 비교한다)

    @property
    def ico_unit(self) -> float | None:
        return self.cost.total if self.cost else None

    @property
    def proposed_unit(self) -> int | None:
        """ICO × 배수, 원 단위 반올림. 둘 중 하나라도 모르면 None."""
        if self.ico_unit is None or self.terms.multiplier is None:
            return None
        return won(Decimal(str(self.ico_unit)) * Decimal(str(self.terms.multiplier)))

    # ---------------------------------------------------------- 과거 판매: 같은 구성만 요약한다
    @property
    def config(self) -> frozenset[str]:
        """선정의 구성 = 원가에 값으로 붙은 옵션(SA L 모델의 PCU·SCP처럼 타입에 딸린 옵션 포함, 부싱 제외)."""
        if self.cost is None:
            return frozenset()
        return frozenset(l.item for l in self.cost.lines[1:] if l.status == "PRICE") - _NOT_COMPARED

    def sale_config(self, sale: PastSale) -> frozenset[str] | None:
        """판매의 구성 = 품명에 적힌 옵션 가운데 이 모델에서 값이 붙는 것. 뜻을 모르는 접미가 있으면 None(모름)."""
        if sale.config_unknown:
            return None
        return sale.options & (self.priced_options - _NOT_COMPARED)

    @property
    def comparable(self) -> tuple[PastSale, ...]:
        """비교할 판매: 직결은 단품 판매(기어·밸브·부속이 든 줄 제외), 기어 조합은 같은 기어박스가 품명에 든 판매
        (밸브·부속이 든 줄 제외. 예: 'MA01_0.75_19RPM_SBWG-35-1SM')."""
        if self.gearbox:
            code = re.sub(r"[-\s]", "", self.gearbox.upper())
            return tuple(s for s in self.history if s.geared and not s.bundled
                         and code in re.sub(r"[-\s]", "", s.item_name.upper()))
        return tuple(s for s in self.history if s.comparable)

    @property
    def same_config(self) -> tuple[PastSale, ...]:
        """같은 구성의 단품 판매, 최근 순."""
        return tuple(s for s in self.comparable if self.sale_config(s) == self.config)

    @property
    def history_counts(self) -> tuple[int, int, int, int]:
        """같은 모델 판매: (같은 구성, 다른 구성, 구성 모름, 기어·밸브·부속)."""
        same = len(self.same_config)
        unknown = sum(1 for s in self.comparable if s.config_unknown)
        return same, len(self.comparable) - same - unknown, unknown, len(self.history) - len(self.comparable)

    @property
    def last_sale(self) -> PastSale | None:
        return self.same_config[0] if self.same_config else None

    @property
    def same_customer_last(self) -> PastSale | None:
        key = company_key(self.customer)
        return next((s for s in self.same_config if key and company_key(s.customer) == key), None)

    @property
    def history_range(self) -> tuple[float, float, int] | None:
        """같은 구성 판매의 (최저, 최고, 건수)."""
        prices = [s.unit_price for s in self.same_config]
        return (min(prices), max(prices), len(prices)) if prices else None

    @property
    def history_median(self) -> float | None:
        """같은 구성 판매가의 중앙값. 품명에 적지 않은 구성(패키지 등)이 섞일 수 있어 범위와 함께 본다."""
        prices = sorted(s.unit_price for s in self.same_config)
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
        if self.comparable and not self.same_config:
            out.append(f"같은 구성({config_text(self.config)})의 과거 판매 없음 — 같은 모델 판매는 태그별 과거 판매에서 본다")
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
