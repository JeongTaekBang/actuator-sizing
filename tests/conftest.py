from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import FIRST_ROW, SAFETY_FIELDS, SAFETY_TITLE, SETTINGS_SHEET, template_bytes
from sizing.project import ENV_HOME
from sizing.service import ENV_MASTER

EXAMPLE_MASTER = Path(__file__).parent / "fixtures" / "master"  # 시험으로 검증한 예제 원본 (사람이 채우는 master/와 따로)
BACKDATA_MASTER = Path(__file__).parent / "fixtures" / "master_backdata"  # MA01–06 토크표 · 삼보 기어 52종 · 가격을 넣은 고정본 (2026-12-05)


@pytest.fixture
def anyio_backend() -> str:
    """비동기 시험(화면 user_simulation)은 anyio 플러그인의 asyncio로 돈다."""
    return "asyncio"


@pytest.fixture(autouse=True)
def app_home(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """불러온 기록·프로젝트 파일은 시험마다 임시 폴더에 둔다 (실제 %LOCALAPPDATA%를 건드리지 않는다)."""
    home = tmp_path / "home"
    monkeypatch.setenv(ENV_HOME, str(home))
    monkeypatch.setenv(ENV_MASTER, str(EXAMPLE_MASTER))  # 시험은 master/가 아니라 고정한 예제 원본을 본다
    return home


def batch_bytes(lines: list[dict], settings: dict | None = None, safety: dict | None = None) -> bytes:
    """입력 엑셀(양식)을 채워 만든다. lines: 열 글자 → 값(A–V 밸브 값, BH–BW 줄 설정). settings: Settings 시트의 설정 이름 → Value.
    safety: (turn, duty) → (Seating, Modulating, Included)."""
    wb = load_workbook(BytesIO(template_bytes()))
    ws = wb["Table"]
    for i, cells in enumerate(lines):
        for letter, value in cells.items():
            ws[f"{letter}{FIRST_ROW + i}"] = value
    st = wb[SETTINGS_SHEET]
    rows = {st[f"A{r}"].value: r for r in range(1, st.max_row + 1)}
    for label, value in (settings or {}).items():
        st[f"B{rows[label]}"] = value
    for r in range(rows[SAFETY_TITLE], st.max_row + 1):
        for j, value in enumerate((safety or {}).get((st[f"A{r}"].value, st[f"B{r}"].value), ())[:len(SAFETY_FIELDS)]):
            st.cell(row=r, column=3 + j, value=value)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


GATE = {"A": 1, "B": "GV-101", "C": 2, "D": "Gate", "E": "8in", "I": 500, "K": 100, "M": "Thrust Base - Threaded",
        "N": 40, "O": 30, "Q": 60, "S": 20, "U": 20}
