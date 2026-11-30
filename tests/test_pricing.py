"""③ 가격 — ICO 원가 = 모델 기본가 + 고른 옵션가 (볼트 Noah ICO 가격표와 옵션.md "가격을 쌓는 규칙")."""
from sizing.domain.pricing import CostBreakdown, CostLine, cost_for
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
