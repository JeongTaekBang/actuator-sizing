import pytest


@pytest.fixture
def anyio_backend() -> str:
    """비동기 시험(화면 user_simulation)은 anyio 플러그인의 asyncio로 돈다."""
    return "asyncio"
