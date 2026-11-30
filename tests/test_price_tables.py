"""③ 가격 테이블 — ICO 보충표(MA·MS·기어박스 키, 가격 빈 칸 = NOAH 영업 요청)와 고객 배수 (docs/DESIGN.md 가격 테이블).

빈 칸 = 미확인. 가격은 회신이 오기 전까지 비워 두고, 기본 배수 1.25는 customer_terms.csv에만 둔다(코드에 두지 않는다).
"""
import ast

from sizing.output import catalog_status
from tests.helpers import ROOT, read_rows
from tools.make_ico_supplement import FIELDS, ma_rows, merge

ICO = ROOT / "data" / "pricing" / "ico_2026.csv"


def test_supplement_keys(repo):
    rows = repo.prices.typed("ico_supplement")
    ma = {(r["model"], r["motor_kw"]) for r in repo.typed("actuator_ma")}
    assert len(ma) == 22
    assert {r["key"] for r in rows if r["family"] == "MA"} == {f"{m} {kw:g}kW" for m, kw in ma}   # 모델 × kW
    assert {r["key"] for r in rows if r["family"] == "MS"} == {"MS01", "MS02"}
    gears = [r for r in rows if r["family"] == "GEARBOX"]
    assert gears and all(r["key"].startswith(("SBWG", "SB-")) and r["motor_kw"] == "N/A" for r in gears)   # 삼보만
    assert all(r["price_krw"] is None and r["source"] is None for r in rows)       # NOAH 영업 회신 전까지 빈 칸


def test_supplement_does_not_overlap_ico(repo):
    ico_models = {r["model"] for r in read_rows(ICO)}
    assert {r["key"] for r in repo.prices.raw_tables()["ico_supplement"]} & ico_models == set()


def test_every_ma_row_has_a_price_key(catalog):
    entries = catalog.price_book.entries
    assert all((a.price_key, a.price_key) in entries for a in catalog.multi_turn)
    assert catalog.price_book.supplement_sha256 and len(catalog.price_book.supplement_sha256) == 64


def test_tool_keeps_filled_rows():
    filled = {**{k: "" for k in FIELDS}, "key": "MA01 0.2kW", "family": "MA", "model": "MA01", "motor_kw": "0.2",
              "price_krw": "1000000", "source": "NOAH 영업 회신 2027-01-05"}
    rows, added, gone = merge([filled, {**filled, "key": "OLD", "price_krw": ""}], ma_rows())
    assert rows[0] == filled                              # 채운 가격·출처는 그대로
    assert "MA01 0.2kW" not in added and len(added) == 21
    assert gone == ["OLD"] and any(r["key"] == "OLD" for r in rows)        # 지우지 않고 알린다


def test_supplement_blanks_are_noah_sales_requests(repo):
    st = catalog_status.collect(repo)
    reqs = [(q.table, q.key, q.column) for q in st.requests["NOAH 영업"]]
    assert ("ico_supplement", "MA01 0.2kW", "price_krw") in reqs
    assert sum(1 for t, _k, _c in reqs if t == "ico_supplement") == len(repo.prices.raw_tables()["ico_supplement"])
    assert not [q for q in st.requests["RCK 내부"] if q.table == "customer_terms"]       # 기본 배수가 차 있다
    sup = st.tables["ico_supplement"]
    cell = sup.rows[0][sup.columns.index("price_krw")]
    assert cell.state == "request" and not cell.calc                                     # 가격은 계산 필수가 아니다


def test_default_multiplier_is_not_in_code():
    found = []
    for path in list((ROOT / "sizing").rglob("*.py")) + list((ROOT / "app").rglob("*.py")):
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Constant) and node.value == 1.25:
                found.append(path.relative_to(ROOT).as_posix())
    assert found == []
