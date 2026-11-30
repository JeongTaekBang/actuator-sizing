"""③ 가격 — ICO 원가 = 모델 기본가 + 고른 옵션가 (볼트 Noah ICO 가격표와 옵션.md "가격을 쌓는 규칙"),
고객 배수·제안가(ICO × 배수, 원 단위 반올림), 과거 판매가(품명 → 모델 키), 합계."""
from decimal import Decimal

import pytest

from sizing.domain.actuator import PriceBook, PriceEntry
from sizing.domain.pricing import (CostBreakdown, CostLine, CustomerTerms, PastSale, PriceProposal, PriceSummary,
                                   SalesHistory, company_key, cost_for, sale_model_key, terms_for, won)
from tests.helpers import ROOT, find, read_rows


def _ico(model, option):
    return next(r for r in read_rows(ROOT / "data" / "pricing" / "ico_2026.csv")
                if r["model"] == model and r["option"] == option)


def test_total_only_when_every_line_is_known():
    known = CostBreakdown("X", (CostLine("X", 100.0, "BASE"), CostLine("A", 0.0, "FREE")), "book")
    assert known.total == 100.0 and known.unknown_items == []
    unknown = CostBreakdown("X", (CostLine("X", 100.0, "BASE"), CostLine("B", None, "없음")), "book")
    assert unknown.total is None and unknown.unknown_items == ["B"]      # 추정하지 않는다


def test_no_price_book_means_no_cost(catalog):
    assert cost_for(find(catalog, "NA028"), (), None) is None


def test_na028_with_options(catalog):
    a = find(catalog, "NA028")
    c = cost_for(a, ("Bush-SQ", "EXP"), catalog.price_book)
    assert [(l.item, l.status) for l in c.lines] == [("NA028", "BASE"), ("Bush-SQ", "PRICE"), ("EXP", "PRICE")]
    want = sum(float(_ico("NA028", o)["price_krw"]) for o in ("NA028", "Bush-SQ", "EXP"))
    assert c.total == want


def test_na_and_missing_options_are_unknown(catalog):
    c = cost_for(find(catalog, "NA028"), ("Bush", "NOPE"), catalog.price_book)
    assert [(l.item, l.price, l.status) for l in c.lines[1:]] == [("Bush", None, "N/A"), ("NOPE", None, "없음")]
    assert c.total is None


def test_sa_type_brings_its_implied_option(catalog):
    # SA L 모델의 PCU 타입은 PCU+PIU 가격을 함께 쌓는다 (볼트 Noah SA.md 모델 표기)
    c = cost_for(find(catalog, "SA005L PCU"), (), catalog.price_book)
    assert [l.item for l in c.lines] == ["SA005L", "PCU+PIU"]
    assert c.total == float(_ico("SA005L", "SA005L")["price_krw"]) + float(_ico("SA005L", "PCU+PIU")["price_krw"])


def test_zero_base_price_is_unknown_not_zero(catalog):
    # ICO의 MA03 행은 0원·비고 'Temporary'다. 0원(실제 0)으로 더하지 않고 미확인으로 둔다 (CLAUDE.md 빈 칸·N/A·0)
    assert catalog.price_book.base("MA03").price == 0.0
    ma03 = next(a for a in catalog.multi_turn if a.model == "MA03")
    c = cost_for(ma03, (), catalog.price_book)
    assert c.lines[0].price is None and c.total is None


def test_free_option_costs_zero(catalog):
    c = cost_for(find(catalog, "SA005 ON-OFF"), ("ALS",), catalog.price_book)
    assert (c.lines[1].price, c.lines[1].status) == (0.0, "FREE")


# ---------------------------------------------------------------- 가격 키와 보충표 (2026-11-30: MA는 모델 × kW)
def test_price_key(catalog):
    assert find(catalog, "NA028").price_key == "NA028"
    assert find(catalog, "SA005L PCU").price_key == "SA005L"
    assert find(catalog, "MA02 1.5kW 19rpm").price_key == "MA02 1.5kW"


def test_ma_base_is_a_supplement_request(catalog):
    c = cost_for(find(catalog, "MA02 1.5kW 19rpm"), (), catalog.price_book)
    assert (c.lines[0].item, c.lines[0].price, c.lines[0].status) == ("MA02 1.5kW", None, "요청")
    assert c.total is None and "NOAH 영업 요청 중" in c.unknown_reasons[0]


def _book(entries):
    return PriceBook("시험", "KRW", "2026-12-31", "0" * 64, entries)


def test_filled_supplement_price_is_used(catalog):
    a = find(catalog, "MA02 1.5kW 19rpm")
    book = _book({("MA02 1.5kW", "MA02 1.5kW"): PriceEntry(2_000_000.0, "BASE"), ("MA02", "MA02"): PriceEntry(0.0, "BASE")})
    assert cost_for(a, (), book).total == 2_000_000.0


def test_model_level_zero_row_is_unknown(catalog):
    # ICO의 모델 단위 MA03 행(0원, Temporary)만 있으면 그 행을 보되 0원은 가격이 아니다
    a = next(x for x in catalog.multi_turn if x.model == "MA03")
    c = cost_for(a, (), _book({("MA03", "MA03"): PriceEntry(0.0, "BASE")}))
    assert (c.lines[0].item, c.lines[0].price) == ("MA03", None) and "0원" in c.lines[0].why_unknown


# ---------------------------------------------------------------- 반올림 (2026-11-30 사용자 결정: 소수점 첫째 자리에서 반올림)
@pytest.mark.parametrize("x, want", [(479893.75, 479894), (2.5, 3), (3.5, 4), (100.49, 100), (Decimal("479893.5"), 479894),
                                     (130000.00000000001, 130000)])
def test_won_rounds_half_up(x, want):
    assert won(x) == want            # round()는 은행가 반올림(2.5 → 2)이라 쓰지 않는다


# ---------------------------------------------------------------- 고객 배수
def test_company_key_ignores_corporate_marks():
    assert company_key("(주)삼신") == company_key("주식회사 삼신") == company_key(" 삼신 ㈜") == "삼신"
    assert company_key("") == "" and company_key(None) == ""


def test_terms_for_customer_default_and_missing():
    terms = (CustomerTerms("*", 1.25, "기본"), CustomerTerms("주식회사 삼신", 1.2, "협의"))
    assert terms_for("(주)삼신", terms).multiplier == 1.2
    assert terms_for("다른 회사", terms).is_default and terms_for("", terms).multiplier == 1.25
    none = terms_for("X", (CustomerTerms("A", 1.1),))
    assert none.multiplier is None and "기본(*) 행이 없다" in none.note


def test_default_multiplier_comes_from_customer_terms(repo):
    default = [t for t in repo.prices.customer_terms() if t.is_default]
    assert len(default) == 1 and default[0].multiplier == 1.25 and "2026-11-24" in default[0].source


# ---------------------------------------------------------------- 품명 → 모델 키 (so_domestic은 자유 표기다)
KNOWN = frozenset({"NA015", "NA028", "SA003", "SA005", "SA005L", "SA005X", "SA009S", "SA009X", "SA009L",
                   "MA01 0.2kW", "MA01 0.75kW", "MA02 0.75kW"})
ALIASES = {"SA009": "SA009S"}


@pytest.mark.parametrize("item, key", [
    ("NA-028 (17*17mm)", "NA028"), ("NA015 ver2", "NA015"), ("VR42323 NA015, AC220V,1PH,60Hz, M20, IP68", "NA015"),
    ('NA028(Ver2) PCU+LCU 3-PF3/4"', "NA028"), ("SA05X-DA", "SA005X"), ("SA-09 (11*11mm)", "SA009S"),
    ("SA05L-PCU 220V", "SA005L"), ("SA-003 (AC220V)", "SA003"), ("SA09X-DF 4-20ma", "SA009X"),
    ("SA005A", None),                                                     # 모르는 접미사는 추정하지 않는다
    ("MA01_0.2kW_34RPM", "MA01 0.2kW"), ("MA01_0.75_19RPM_SBWG-35-1SM_132.:1", "MA01 0.75kW"),
    ("MA02/0.75kW/43RPM/ON-OFF/SBWG-04-1SM", "MA02 0.75kW"), ("STANDARD_MA01_0.2kW_INCHING", "MA01 0.2kW"),
    ("MA003/SBWG-07-1SM", "MA03"),                                        # kW를 못 읽으면 모델만
    ("MA01 5.5kW 19RPM", "MA01"),                                         # 표에 없는 조합도 모델만
    ("MS-01(0.4kW) 380V 3PH 60Hz PCU 62.5RPM", "MS01"),
    ("NA017", None), ("NOS65-M-FC", None), ("LIMIT SWITCH BOX / NLB", None), ("", None),
])
def test_sale_model_key(item, key):
    assert sale_model_key(item, ALIASES, KNOWN) == key


def _sale(date, price, item="NA028", customer="(주)삼신", so="S"):
    return PastSale(so + date, "1", date, customer, item, 1, price)


def test_sales_history_by_key_is_newest_first():
    h = SalesHistory((_sale("2026-03-01", 1.0), _sale("2026-05-01", 2.0, "NA-028 (14*14mm)"), _sale("2026-04-01", 3.0, "NOS")))
    by = h.by_key(ALIASES, KNOWN)
    assert list(by) == ["NA028"] and [s.unit_price for s in by["NA028"]] == [2.0, 1.0]
    assert str(SalesHistory(error="DB 파일이 없다")).startswith("과거가 없음")


# ---------------------------------------------------------------- 제안
def _proposal(ico=383915.0, mult=1.25, final=None, history=(), customer="(주)삼신", qty=2):
    line = CostLine("NA028", ico, "BASE") if ico is not None else CostLine("NA028", None, "요청")
    return PriceProposal("pt-2", "T-1", "Part-turn", 2, qty, "NA028", CostBreakdown("NA028", (line,), "book"),
                         CustomerTerms("*", mult, "시험"), tuple(history), customer, final)


def test_proposal_is_ico_times_multiplier_rounded():
    assert _proposal().proposed_unit == 479894               # 383,915 × 1.25 = 479,893.75 → 479,894
    assert _proposal(mult=None).proposed_unit is None
    assert _proposal(ico=None).proposed_unit is None


def test_amount_ratio_margin():
    p = _proposal(ico=400000.0, final=500000)
    assert (p.amount, p.ratio, p.margin) == (1_000_000, 1.25, 0.2)
    assert _proposal(final=None).margin is None and _proposal(ico=None, final=1).ratio is None


@pytest.mark.parametrize("kw, note", [
    ({"final": None}, "최종 단가 미입력"), ({"final": 0}, "최종 단가 0원"), ({"final": 300000}, "ICO 원가보다 낮다"),
    ({"ico": None, "final": 500000}, "ICO 미확인: NA028"), ({"mult": None, "final": 500000}, "고객 배수 미확인"),
])
def test_notes(kw, note):
    assert any(note in n for n in _proposal(**kw).notes)


def test_history_summary_uses_single_unit_sales():
    hist = (_sale("2026-09-01", 900000, "NA028 + BFV 100A"), _sale("2026-08-01", 480000, customer="다른 곳"),
            _sale("2026-07-01", 470000, customer="주식회사 삼신"), _sale("2026-06-01", 2600000, "NA028 SBWG-04"))
    p = _proposal(history=hist)
    assert p.last_sale.unit_price == 480000                  # 밸브 포함(맨 위)과 기어 포함은 뺀다
    assert p.same_customer_last.unit_price == 470000         # (주)삼신 = 주식회사 삼신
    assert p.history_range == (470000, 480000, 2)


def test_summary_totals_only_when_every_line_is_known():
    a, b = _proposal(ico=100.0, final=150, qty=2), _proposal(ico=200.0, final=None, qty=1)
    s = PriceSummary((a, b))
    assert s.ico_total == 400.0 and s.amount_total is None and s.final_missing == 1 and s.amount_known_total == 300
    unselected = PriceProposal("pt-3", "T-2", "Part-turn", 3, 1, None, None, CustomerTerms("*", 1.25))
    full = PriceSummary((a, _proposal(ico=200.0, final=300, qty=1), unselected))
    assert (full.ico_total, full.amount_total, full.unselected) == (400.0, 600, 1)
    assert full.ratio == 1.5 and full.margin == pytest.approx(1 / 3)



@pytest.mark.parametrize("item, comparable", [
    ("NA015 PCU", True), ("NA-028 (17*17mm)", True), ("NA028 + BFV EPDM 10K 200A", False),
    ("BUSH 가공 NA028, 038, 050", False), ("FLANGE 제작 NA028", False), ('DC24V_NA015_PCU + 2" BALL (2WAY)', False),
    ("SA09X-MA + ADAPTER", False), ("NA028(부싱가공 포함)", False), ("MA01_0.75_19RPM_SBWG-35-1SM_132.:1", False),
])
def test_single_unit_sales(item, comparable):
    # 단품이 아닌 줄(밸브·부속·가공·기어)은 요약(최근가·범위·중앙값)에서 뺀다. 목록에는 남는다
    assert _sale("2026-01-01", 1.0, item).comparable is comparable


def test_history_median():
    hist = tuple(_sale(f"2026-0{m}-01", v) for m, v in ((5, 400000), (4, 1100000), (3, 390000)))
    assert _proposal(history=hist).history_median == 400000
    assert _proposal(history=hist[:2]).history_median == 750000
    assert _proposal().history_median is None


# ---------------------------------------------------------------- 같은 구성만 요약 (2026-11-30 사용자 결정 "옵션까지 맞추기")
from sizing.domain.pricing import config_text, sale_options, sale_suffix_unknown  # noqa: E402


@pytest.mark.parametrize("item, options", [
    ("NA015 PCU LCU", {"PCU+PIU", "LCU"}), ("NA015 PCU+LCU", {"PCU+PIU", "LCU"}), ("NA015-PCU 17*17", {"PCU+PIU"}),
    ("NA015 ALS INT PCU EXP", {"ALS", "INTEGRAL", "PCU+PIU", "EXP"}), ("NA028, 비례제어", {"PCU+PIU"}),
    ("NA028 (BLDC TYPE)", {"BLDC"}), ("NA015 ALS PIU", {"ALS", "PIU"}), ("SA05L SCP", {"SCP"}),
    ("SA-05X(DC 24V,ON/OFF TYPE)_SCP", {"DC24V", "SCP"}), ("NA080 Integral", {"INTEGRAL"}), ("NA015 ver2", set()),
    ("NA-028 (17*17mm)", set()), ("SA09X-DF 4-20ma", set()),            # 4-20mA는 PCU인지 CPT인지 갈리지 않아 읽지 않는다
])
def test_sale_options(item, options):
    assert sale_options(item) == frozenset(options)


@pytest.mark.parametrize("item, unknown", [
    ("SA09X-DF", True), ("SA05X-DA (ST-12000-A)", True), ("NA015-MA", True), ("NA028_SMI", True), ("SA009-IO", True),
    ("SA09X-DF-I", True), ("SA05L-PCU 220V", False), ("NA015-PCU 17*17", False), ("NA-028 (17*17mm)", False),
    ("NA050.Ver2", False), ("SA05X", False), ("MA01_0.2kW_34RPM", False),
])
def test_unknown_suffix_means_unknown_config(item, unknown):
    # 볼트 Noah SA.md: SA09X-MA 같은 접미는 구성 코드인데 뜻을 확인하지 않았다 → 기본형으로 셈하지 않는다
    assert sale_suffix_unknown(item) is unknown


PRICED = frozenset({"PCU+PIU", "LCU", "ALS", "EXP", "DC24V", "SCP", "Bush-SQ"})


def _configured(options=(), history=(), priced=PRICED, customer="(주)삼신"):
    lines = (CostLine("NA015", 300000.0, "BASE"),) + tuple(CostLine(o, 100000.0, "PRICE") for o in options)
    return PriceProposal("pt-2", "T-1", "Part-turn", 2, 1, "NA015", CostBreakdown("NA015", lines, "book"),
                         CustomerTerms("*", 1.25), tuple(history), customer, None, priced)


def test_same_config_only():
    hist = (_sale("2026-09-01", 1100000, "NA015 PCU LCU"), _sale("2026-08-01", 1900000, "NA015-MA"),
            _sale("2026-07-01", 850000, "NA015 PCU", customer="다른 곳"), _sale("2026-06-01", 900000, "NA015 + BFV"),
            _sale("2026-05-01", 540000, "NA015"), _sale("2026-04-01", 830000, "NA015-PCU 17*17"))
    p = _configured(("PCU+PIU",), hist)
    assert p.config == {"PCU+PIU"} and config_text(p.config) == "PCU+PIU"
    assert [s.unit_price for s in p.same_config] == [850000, 830000]
    assert p.last_sale.unit_price == 850000 and p.same_customer_last.unit_price == 830000     # (주)삼신
    assert p.history_range == (830000, 850000, 2) and p.history_median == 840000
    assert p.history_counts == (2, 2, 1, 1)            # 같은 구성 · 다른 구성(PCU LCU, 기본) · 모름(-MA) · 밸브 포함
    assert p.sale_config(hist[1]) is None and config_text(None) == "모름"


def test_free_or_unpriced_words_do_not_split_configs():
    # 값이 붙지 않는 옵션(이 모델에서 FREE·N/A인 낱말)은 구성 비교에서 뺀다 — 'SA005 ALS'(ALS FREE)는 기본형과 같다
    p = _configured((), (_sale("2026-01-01", 155000, "SA005 ALS"),), priced=frozenset({"EXT"}))
    assert p.config == frozenset() and len(p.same_config) == 1


def test_bushing_is_not_compared():
    p = _configured(("Bush-SQ",), (_sale("2026-01-01", 540000, "NA015"),))
    assert p.config == frozenset() and len(p.same_config) == 1


def test_type_options_must_be_stated():
    # SA L 모델은 PCU·SCP 타입이 원가에 붙는다. 품명에 타입이 없는 'SA005L'은 어느 타입과도 같은 구성으로 보지 않는다
    lines = (CostLine("SA005L", 400000.0, "BASE"), CostLine("PCU+PIU", 100000.0, "PRICE"))
    hist = (_sale("2026-02-01", 530000, "SA005L"), _sale("2026-01-01", 520000, "SA05L-PCU 220V"),
            _sale("2025-12-01", 670000, "SA05L SCP"))
    p = PriceProposal("pt-2", "T", "Part-turn", 2, 1, "SA005L PCU", CostBreakdown("SA005L", lines, "b"),
                      CustomerTerms("*", 1.25), hist, "", None, frozenset({"PCU+PIU", "SCP"}))
    assert [s.unit_price for s in p.same_config] == [520000]


def test_no_same_config_sale_is_noted():
    p = _configured(("DC24V",), (_sale("2026-01-01", 540000, "NA015"),))
    assert p.last_sale is None and p.history_range is None
    assert any("같은 구성(DC24V)의 과거 판매 없음" in n for n in p.notes)
    assert not any("같은 구성" in n for n in _configured().notes)          # 과거 판매가 아예 없으면 적지 않는다


def test_priced_options_come_from_the_book(catalog):
    priced = catalog.price_book.priced_options("NA015")
    assert {"PCU+PIU", "LCU", "EXP", "DC24V"} <= priced and "NA015" not in priced
    assert "ALS" not in catalog.price_book.priced_options("SA005")       # SA005의 ALS는 FREE
