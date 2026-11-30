"""공통 fixture — 실제 모델 정보 테이블(data/catalog)과 벤치마크 워크북을 한 번만 읽는다."""
from __future__ import annotations

import pytest

from sizing.repository import CatalogRepository, ProjectWorkbook
from tests.helpers import FIX


@pytest.fixture(scope="session")
def repo() -> CatalogRepository:
    return CatalogRepository()


@pytest.fixture(scope="session")
def catalog(repo):
    return repo.load()


@pytest.fixture(scope="session")
def ma72():
    """견적서 양식-2(NOAH 25-2633) 72개 태그 워크북."""
    return ProjectWorkbook(FIX / "ma72_project.xlsx").load()


@pytest.fixture(scope="session")
def ma72_tags(ma72):
    tags = {t.tag: t for t in ma72.project.tags}
    assert len(tags) == 72
    return tags


@pytest.fixture(scope="session")
def part_turn():
    """part-turn 정답 사례 워크북 (tools/make_part_turn_fixture.py)."""
    return ProjectWorkbook(FIX / "part_turn_project.xlsx").load()
