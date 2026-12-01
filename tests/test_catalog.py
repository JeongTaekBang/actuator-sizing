"""② 모델 정보 테이블 점검 — 옮겨 적기 오류는 검증기로 잡히지 않으므로 표 자체를 본다 (docs/DESIGN.md 사이징 검증 3).

인코딩, 열 집합, 자료형, 빈 칸·N/A·0 구분, 키 중복, 크기·rpm에 따른 토크 단조성, 표끼리의 참조, 제공 부서, ②·③ 정합성.
"""
import re
import warnings
from collections import Counter, defaultdict

import pytest

import gaps
from sizing import palette
from sizing.domain.actuator import NA, known
from sizing.repository import CatalogError, CatalogRepository, Schema, SchemaCol, read_csv
from tests.helpers import ROOT, read_rows

PRICING = ROOT / "data" / "pricing" / "ico_2026.csv"


def _size(code: str) -> int:
    return int(re.search(r"\d+", code).group())


# ---------------------------------------------------------------- 읽기
@pytest.mark.parametrize("table", CatalogRepository.TABLES)
def test_every_table_converts_by_schema(repo, table):
    rows = repo.typed(table)
    assert rows, table


def test_row_counts(catalog):
    assert len([a for a in catalog.part_turn if a.family == "NA"]) == 16
    assert len([a for a in catalog.part_turn if a.family == "SA"]) == 9
    assert len(catalog.multi_turn) == 378
    assert len(catalog.worm_gearboxes) == 30
    assert len(catalog.conflicts) == 4


def test_blank_na_zero_are_different():
    col = SchemaCol("t", "x", "", "float", "", (), "check", "NOAH 기술")
    meta = SchemaCol("t", "m", "", "str", "", (), "meta", "—")
    assert Schema._value("", col) is None                 # 빈 칸 = 미확인
    assert Schema._value("N/A", col) is NA                 # 해당 없음
    assert Schema._value("n/a", col) is NA
    assert Schema._value("N/A", meta) == "N/A"             # 메타 열은 글자 그대로
    zero = Schema._value("0", col)
    assert zero == 0.0 and known(zero)                     # 실제 0
    assert not known(None) and not known(NA)


def test_noah_na_codes_are_not_blank(repo):
    na = {r["code"]: r for r in repo.typed("actuator_na")}
    assert "NA006" in na and isinstance(na["NA006"]["code"], str)
    assert na["NA100"]["motor_w_dc"] is NA                 # 카탈로그 '–' → N/A
    assert na["NA120"]["flange_std"] is None               # V2 전용, 치수표에 없다 → 빈 칸


def test_enum_and_list_values():
    enum = SchemaCol("t", "phase", "", "enum", "", ("1", "3", "DC"), "key", "—")
    with pytest.raises(ValueError):
        Schema._value("2", enum)
    lst = SchemaCol("t", "flanges", "", "list", "", (), "check", "NOAH 기술")
    assert Schema._value("F03|F05| F07 |", lst) == ("F03", "F05", "F07")


def test_cp949_csv_is_rejected(tmp_path):
    p = tmp_path / "bad.csv"
    p.write_bytes("code,note\nNA006,한글 비고\n".encode("cp949"))
    with pytest.raises(CatalogError, match="UTF-8"):
        read_csv(p)


def test_column_set_must_match_schema(repo):
    rows = [dict(r, extra="1") for r in repo.raw_tables()["aliases"]]
    with pytest.raises(CatalogError, match="열이 스키마와 다르다"):
        repo.schema.convert("aliases", rows)


# ---------------------------------------------------------------- 키
@pytest.mark.parametrize("table, keys", [*gaps.TABLE_KEYS.items(), ("aliases", ["alias"])])
def test_keys_are_unique(repo, table, keys):
    raw = {**repo.raw_tables(), **repo.prices.raw_tables()}       # 가격 표(보충표·고객 배수)도 같은 규칙
    c = Counter(tuple(r[k] for k in keys) for r in raw[table])
    assert [k for k, n in c.items() if n > 1] == []


# ---------------------------------------------------------------- 토크 단조성
def test_na_torque_grows_with_size(repo):
    rows = sorted(repo.typed("actuator_na"), key=lambda r: _size(r["code"]))
    t = [r["torque_nm"] for r in rows]
    assert t == sorted(t) and len(set(t)) == len(t)


def test_sa_torque_grows_with_size(repo):
    by_size = defaultdict(set)
    for r in repo.typed("actuator_sa"):
        by_size[_size(r["code"])].add(r["torque_nm"])
    sizes = sorted(by_size)
    assert all(len(by_size[s]) == 1 for s in sizes)            # 같은 크기는 타입이 달라도 같은 토크
    t = [by_size[s].pop() for s in sizes]
    assert t == sorted(t) and len(set(t)) == len(t)


def test_ma_torque_falls_or_holds_as_rpm_rises(repo):
    groups = defaultdict(list)
    for r in repo.typed("actuator_ma"):
        groups[(r["model"], r["motor_kw"], r["hz"])].append((r["rpm"], r["max_torque_nm"], r["rated_torque_nm"]))
    for key, rows in groups.items():
        rows.sort()
        for (rpm0, mx0, rt0), (rpm1, mx1, rt1) in zip(rows, rows[1:]):
            assert mx1 <= mx0, (key, rpm0, rpm1)
            if known(rt0) and known(rt1):
                assert rt1 <= rt0, (key, rpm0, rpm1)


def test_ma_torque_holds_or_grows_with_kw(repo):
    groups = defaultdict(list)
    for r in repo.typed("actuator_ma"):
        groups[(r["model"], r["hz"], r["rpm"])].append((r["motor_kw"], r["max_torque_nm"]))
    for key, rows in groups.items():
        rows.sort()
        for (kw0, t0), (kw1, t1) in zip(rows, rows[1:]):
            assert t1 >= t0, (key, kw0, kw1)


def test_ma_model_max_torque_grows_with_size(repo):
    mx = defaultdict(float)
    for r in repo.typed("actuator_ma"):
        mx[r["model"]] = max(mx[r["model"]], r["max_torque_nm"])
    models = sorted(mx, key=_size)
    t = [mx[m] for m in models]
    assert t == sorted(t) and len(set(t)) == len(t), dict(mx)


# ---------------------------------------------------------------- 표끼리의 참조
@pytest.fixture(scope="module")
def codes(repo):
    raw = repo.raw_tables()
    pt = {r["code"] for r in raw["actuator_na"]} | {r["code"] for r in raw["actuator_sa"]}
    mt = {r["model"] for r in raw["actuator_ma"]}
    return pt, mt


def test_aliases_point_to_real_codes(repo, codes):
    pt, _ = codes
    for r in repo.raw_tables()["aliases"]:
        assert r["canonical"] in pt and r["alias"] not in pt, r


def test_options_electrical_enclosure_codes_exist(repo, codes):
    pt, mt = codes
    raw = repo.raw_tables()
    assert {r["code"] for r in raw["options"]} <= pt
    assert {r["code"] for r in raw["electrical"]} <= pt | mt
    sa_types = {(r["code"], r["type"]) for r in raw["actuator_sa"]}
    for r in raw["electrical"]:
        if r["type"]:
            assert (r["code"], r["type"]) in sa_types, r
    enc = [c for r in raw["enclosure"] for c in r["codes"].split("|") if c]
    assert len(enc) == len(set(enc)) and set(enc) == pt | mt   # 모든 모델이 외함 묶음 하나에만 든다
    assert {r["model"] for r in raw["actuator_ma_base"]} == mt


def test_conflicts_point_to_real_cells(repo):
    raw = repo.raw_tables()
    key_col = {"actuator_na": "code", "actuator_ma": "model", "actuator_ma_base": "model", "enclosure": "group",
               "gearbox_worm": "code"}
    for c in repo.typed("conflicts"):
        cols = repo.schema.cols[c["table"]]
        assert set(c["column"].split("|")) <= set(cols), c
        for k in c["key"].split("|"):
            if k != "*":
                assert k in {r[key_col[c["table"]]] for r in raw[c["table"]]}, (c["table"], k)


# ---------------------------------------------------------------- 출처·제공 부서
def test_every_column_has_a_provider(repo):
    for table, cols in repo.schema.cols.items():
        for name, c in cols.items():
            assert c.provider, (table, name)
            assert c.provider == "—" or c.provider in palette.PROVIDER, (table, name, c.provider)
            if c.use in ("calc", "check", "display", "price") and table not in ("flanges",):
                assert c.provider in palette.PROVIDER, (table, name)     # 빈 칸을 채울 부서가 정해져 있다


@pytest.mark.parametrize("table, source_cols", [
    ("actuator_na", ["perf_source"]), ("actuator_sa", ["perf_source", "mount_source"]),
    ("actuator_ma", ["torque_source"]), ("actuator_ma_base", ["source"]), ("electrical", ["source"]),
    ("options", ["source"]), ("enclosure", ["source"]), ("flanges", ["source"]),
    ("gearbox_worm", ["perf_source", "mount_source"]),
])
def test_every_row_has_its_source(repo, table, source_cols):
    for r in repo.raw_tables()[table]:
        for col in source_cols:
            assert r[col], (table, r, col)


def test_na_mount_source_matches_mount_values(repo):
    # 장착 열(플랜지·square)이 있으면 출처가 있고, 없으면(NA120·NA350) 출처도 비었다
    for r in repo.raw_tables()["actuator_na"]:
        assert bool(r["mount_source"]) == bool(r["flange_std"] or r["stem_square_max_mm"]), r["code"]


# ---------------------------------------------------------------- ②·③ 정합성
def test_priced_option_is_available_in_catalog(repo):
    """가격이 있는 옵션은 ②에서 가능이어야 한다(오류). 반대 방향(②에서 가능인데 가격이 없다)은 경고만 낸다.
    options.csv를 처음에 ICO로 만들었기 때문이다 (docs/DESIGN.md 가격 테이블)."""
    opts = {(r["code"], r["option"]): r["available"] for r in repo.raw_tables()["options"]}
    ico = {(r["model"], r["option"]): r for r in read_rows(PRICING)}
    errors = [k for k, r in ico.items() if r["status"] == "PRICE" and k in opts and opts[k] == "N"]
    assert errors == []
    no_price = [k for k, a in opts.items() if a == "Y" and (k not in ico or ico[k]["status"] != "PRICE")]
    if no_price:
        warnings.warn(f"②에서 가능인데 ICO 가격이 없는 옵션 {len(no_price)}개: {no_price[:5]}")


def test_price_book_snapshot_meta(repo):
    book = repo.prices.price_book()
    assert book.currency == "KRW" and len(book.source_sha256) == 64
    assert book.base("NA028").status == "BASE" and book.base("NA028").price > 0


# ---------------------------------------------------------------- 삼보 웜기어 (삼보산업 카다로그 2020 p.194–201, 두 번 옮겨 적기)
WORM_SIZES = ["BF", "0", "00", "01", "02", "03", "35", "04", "05", "55", "06", "07", "75", "08", "09", "10"]


def _size_of(code: str) -> str:
    return re.match(r"SBWG-(BF|\d+)", code).group(1)


def test_worm_turns_to_close_is_ratio_over_four(catalog):
    # 90°는 1/4바퀴라 입력 회전수 = 기어비 ÷ 4 (볼트 기어박스.md, 전동 가이드 p.80)
    for g in catalog.worm_gearboxes:
        assert g.turns_to_close == pytest.approx(g.ratio / 4, rel=0.005), g.code


def test_worm_output_is_input_times_mechanical_advantage(catalog):
    # 최대 출력 ≈ 최대 입력 × MA (카탈로그 값끼리 맞는지 — 옮겨 적기 오류를 잡는다)
    for g in catalog.worm_gearboxes:
        assert g.max_output_nm == pytest.approx(g.max_input_nm * g.mech_advantage, rel=0.015), g.code
        assert 0 < g.mech_advantage < g.ratio, g.code                       # 효율 < 100%


def test_worm_size_rows_share_output_bore_and_flanges(catalog):
    by_size = defaultdict(list)
    for g in catalog.worm_gearboxes:
        by_size[_size_of(g.code)].append(g)
    assert list(by_size) == WORM_SIZES
    for size, gs in by_size.items():
        assert len({(g.max_output_nm, g.stem_bore_max_mm, g.flanges) for g in gs}) == 1, size
        assert {g.code for g in gs} <= {f"SBWG-{size}M", f"SBWG-{size}-1SM"}, size


def test_worm_output_does_not_shrink_with_size(catalog):
    out = {}
    for g in catalog.worm_gearboxes:
        out[_size_of(g.code)] = g.max_output_nm
    seq = [out[s] for s in WORM_SIZES]
    assert seq == sorted(seq)
