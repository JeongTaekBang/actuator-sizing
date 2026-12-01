"""공통 fixture — 실제 모델 정보 테이블(data/catalog)과 벤치마크 입력을 한 번만 읽는다.

시험은 실제 noah_data.db와 %LOCALAPPDATA%에 기대지 않는다: 시험용 판매 DB와 tmp 앱 폴더를 환경 변수로 가리킨다.
"""
from __future__ import annotations

import pytest

from sizing.repository import DB_ENV, HOME_ENV, CatalogRepository
from tests.helpers import load_fixture, make_sales_db


@pytest.fixture(scope="session", autouse=True)
def isolated_paths(tmp_path_factory):
    d = tmp_path_factory.mktemp("env")
    db = make_sales_db(d / "sales.db")
    mp = pytest.MonkeyPatch()
    mp.setenv(DB_ENV, str(db))
    mp.setenv(HOME_ENV, str(d / "home"))
    yield {"db": db, "home": d / "home"}
    mp.undo()


@pytest.fixture(scope="session")
def repo() -> CatalogRepository:
    return CatalogRepository()


@pytest.fixture(scope="session")
def catalog(repo):
    return repo.load()


@pytest.fixture(scope="session")
def ma72():
    """견적서 양식-2(NOAH 25-2633) 72개 태그 — 옛 프로젝트 워크북(Project 시트)을 가져오기로 읽는다."""
    return load_fixture("ma72_project.xlsx")


@pytest.fixture(scope="session")
def ma72_tags(ma72):
    tags = {t.tag: t for t in ma72.project.tags}
    assert len(tags) == 72
    return tags


@pytest.fixture(scope="session")
def part_turn():
    """part-turn 정답 사례 (tools/make_part_turn_fixture.py: 밸브 엑셀 + part_turn_settings.json)."""
    return load_fixture("part_turn_project.xlsx")
