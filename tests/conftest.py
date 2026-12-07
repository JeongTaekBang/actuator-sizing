from functools import lru_cache
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import (
    FIRST_ROW, HEADER_ROW, LINE_COLUMNS, SAFETY_FIELDS, SAFETY_TITLE, SETTINGS_SHEET, STEM_COLUMNS, VALVES_SHEET,
    add_settings_sheet, new_table_sheet, template_bytes, unit_label,
)
from sizing.domain.requirement import Units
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


@lru_cache(maxsize=1)
def table_form() -> bytes:
    """SST 모양의 빈 입력 파일 — 시트 Table(SST Batch 표 A–BC + 줄 설정 머리 BH–BW + 스템 머리 BX–BY) + 시트 Settings.
    옛 입력 양식의 꼴이다(지금 양식은 시트 Valves — `valves_bytes`). 이 꼴로 된 파일도 그대로 읽으므로 시험은 열 글자로 채운다."""
    units = Units()
    wb, ws = new_table_sheet(units)
    for col in LINE_COLUMNS + STEM_COLUMNS:
        ws[f"{col.letter}{HEADER_ROW}"] = unit_label(col, units)
    add_settings_sheet(wb, units)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _fill_settings(wb, settings: dict | None, safety: dict | None) -> bytes:
    """Settings 시트의 Value 칸과 안전율 표를 채우고 파일로 돌려준다."""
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


def valves_bytes(lines: list[dict], settings: dict | None = None, safety: dict | None = None) -> bytes:
    """입력 양식(시트 Valves)을 채워 만든다. lines: 머리 이름 → 값 — 양식에 없는 이름은 오른쪽에 열을 더한다("Voltage [V]"),
    이름에 단위를 적으면 머리 글의 단위가 바뀐다("Valve required torque [kgf.m]"). settings: Settings 시트의 이름 → Value
    (견적 머리말 Quote Number · Customer …도 여기다). safety: `batch_bytes`와 같다."""
    from tools.make_templates import fill_valves
    wb = load_workbook(BytesIO(template_bytes()))
    fill_valves(wb[VALVES_SHEET], lines)
    return _fill_settings(wb, settings, safety)


def batch_bytes(lines: list[dict], settings: dict | None = None, safety: dict | None = None) -> bytes:
    """SST 모양 입력 파일을 채워 만든다. lines: 열 글자 → 값(A–V 밸브 값, BH–BW 줄 설정, BX–BY 스템). settings: Settings 시트의
    설정 이름 → Value. safety: (turn, duty) → (Seating, Modulating, Included)."""
    wb = load_workbook(BytesIO(table_form()))
    ws = wb["Table"]
    for i, cells in enumerate(lines):
        for letter, value in cells.items():
            ws[f"{letter}{FIRST_ROW + i}"] = value
    return _fill_settings(wb, settings, safety)


GATE = {"A": 1, "B": "GV-101", "C": 2, "D": "Gate", "E": "8in", "I": 500, "K": 100, "M": "Thrust Base - Threaded",
        "N": 40, "O": 30, "Q": 60, "S": 20, "U": 20}
