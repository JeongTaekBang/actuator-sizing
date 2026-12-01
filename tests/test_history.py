"""과거 판매가 — noah_data.db so_domestic을 읽기 전용으로 열고, 읽고, 바로 닫는다 (CLAUDE.md 쓰기 범위).

DB는 OneDrive 안의 WAL 파일이라 연결을 오래 잡으면 OneDrive가 "충돌된 사본"을 만든다(noahAutomation dashboard.py).
시험은 시험용 DB(tests/helpers.make_sales_db)로 한다.
"""
import hashlib
import os
import sqlite3
from contextlib import closing

import pytest

from sizing.repository import DB_ENV, HistoryRepository
from tests.helpers import SALES, make_sales_db


def _sha(p):
    return hashlib.sha256(p.read_bytes()).hexdigest()


@pytest.fixture
def db(tmp_path):
    return make_sales_db(tmp_path / "sales.db")


def test_reads_domestic_product_sales_only(db):
    h = HistoryRepository(db).load()
    assert h.error == "" and h.synced_at == "2026-11-30 08:00" and h.source == "sales.db so_domestic"
    ids = {s.so_id for s in h.sales}
    # Cancelled·Hold(noahAutomation과 같다), Service, KRW 아닌 행, 단가 빈 행, 스페어 제품군(OS name)은 뺀다
    assert ids == {"SOD-2026-0001", "SOD-2026-0002", "SOD-2026-0003", "SOD-2026-0009", "SOD-2026-0010",
                   "SOD-2026-0011", "SOD-2026-0012"}
    first = next(s for s in h.sales if s.so_id == "SOD-2026-0001")
    assert (first.date, first.unit_price, first.qty, first.customer) == ("2026-03-02", 470000.0, 2.0, "주식회사 삼신")
    assert next(s for s in h.sales if s.so_id == "SOD-2026-0012").customer == "주식회사 삼신"     # 공백을 줄인다


def test_opens_read_only_and_closes_at_once(db, tmp_path):
    before = _sha(db)
    repo = HistoryRepository(db)
    repo.load()
    assert _sha(db) == before
    moved = db.rename(tmp_path / "moved.db")          # 연결이 남아 있으면 Windows에서 옮길 수 없다
    with closing(HistoryRepository(moved).connect()) as con:
        with pytest.raises(sqlite3.OperationalError):
            con.execute("DELETE FROM so_domestic")
    assert _sha(moved) == before


def test_missing_or_broken_db_is_reported_not_raised(tmp_path):
    h = HistoryRepository(tmp_path / "none.db").load()
    assert h.sales == () and "DB 파일이 없다" in h.error and str(h).startswith("과거가 없음")
    bad = tmp_path / "bad.db"
    bad.write_bytes(b"not a database" * 100)
    assert "DB를 읽지 못했다" in HistoryRepository(bad).load().error


def test_environment_variable(monkeypatch, db):
    monkeypatch.setenv(DB_ENV, "")
    off = HistoryRepository()
    assert off.db_path is None and "껐다" in off.load().error
    monkeypatch.setenv(DB_ENV, str(db))
    assert HistoryRepository().db_path == db


def test_cache_follows_the_file(db):
    repo = HistoryRepository(db)
    n = len(repo.load().sales)
    assert repo.load() is repo.load()                   # 파일이 그대로면 다시 읽지 않는다
    with closing(sqlite3.connect(db)) as con:            # 시험 DB에만 쓴다 (동기화가 DB를 바꾼 상황)
        con.execute("INSERT INTO so_domestic VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    ("SOD-2026-0099", "1", "2026-11-01", "새 고객", "NA009", "1", "250000", "미출고", "Product Sales", "KRW",
                     "Noah NA"))
        con.commit()
    # 실제 동기화는 파일 시각을 바꾼다. 시험에서는 쓰기가 너무 빨라 같은 시각·같은 크기로 남을 때가 있어(Windows 파일
    # 시각 갱신) 시각을 1초 앞으로 민다 — 그래야 '파일이 바뀌면 다시 읽는다'를 매번 같은 조건으로 본다.
    st = db.stat()
    os.utime(db, ns=(st.st_atime_ns, st.st_mtime_ns + 1_000_000_000))
    assert len(repo.load().sales) == n + 1


def test_fixture_has_every_case():
    statuses = {r[7] for r in SALES} | {r[8] for r in SALES} | {r[9] for r in SALES} | {r[10] for r in SALES}
    assert {"Cancelled", "Hold", "Service", "SA", "Electric Spares"} <= statuses
