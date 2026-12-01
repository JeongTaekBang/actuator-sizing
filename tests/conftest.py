from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import FIRST_ROW, template_bytes
from sizing.master.registry import ENV_HOME


@pytest.fixture
def anyio_backend() -> str:
    """비동기 시험(화면 user_simulation)은 anyio 플러그인의 asyncio로 돈다."""
    return "asyncio"


@pytest.fixture(autouse=True)
def app_home(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """불러온 기록·프로젝트 파일은 시험마다 임시 폴더에 둔다 (실제 %LOCALAPPDATA%를 건드리지 않는다)."""
    home = tmp_path / "home"
    monkeypatch.setenv(ENV_HOME, str(home))
    return home


def batch_bytes(lines: list[dict]) -> bytes:
    """SST Batch 표 꼴의 입력 엑셀을 만든다. lines: 열 글자 → 값."""
    wb = load_workbook(BytesIO(template_bytes()))
    ws = wb["Table"]
    for i, cells in enumerate(lines):
        for letter, value in cells.items():
            ws[f"{letter}{FIRST_ROW + i}"] = value
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


GATE = {"A": 1, "B": "GV-101", "C": 2, "D": "Gate", "E": "8in", "I": 500, "K": 100, "M": "Thrust Base - Threaded",
        "N": 40, "O": 30, "Q": 60, "S": 20, "U": 20}
