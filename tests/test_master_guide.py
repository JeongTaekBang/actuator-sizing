"""원본 안내 문서(docs/MASTER_GUIDE.md)가 원본 정의 · 경고 이름과 어긋나지 않는지 본다 — 열을 더하거나 이름을 바꾸면 여기서 걸린다.

문서의 글(뜻 · 쓰이는 곳 · 비어 있으면)은 사람이 쓴다. 시험은 빠진 열 · 없는 열 · 틀린 이름만 잡는다."""

from __future__ import annotations

import re
from pathlib import Path

from sizing.domain.evaluation import WARNING_NAMES
from sizing.master.schema import WORKBOOKS

GUIDE = (Path(__file__).resolve().parents[1] / "docs" / "MASTER_GUIDE.md").read_text(encoding="utf-8")
SHEETS = {s.name: s for book in WORKBOOKS for s in book.sheets}
COLUMNS = {c.key for s in SHEETS.values() for c in s.columns}


def _section(number: int) -> str:
    """`## n.`으로 시작하는 절의 글 (다음 `## ` 앞까지)."""
    return re.search(rf"^## {number}\. .*?(?=^## |\Z)", GUIDE, re.M | re.S).group(0)


def _first_cells(text: str) -> list[str]:
    """표의 값 행마다 첫 칸 (머리 행 · 구분 행은 뺀다)."""
    return [line.split("|")[1].strip() for line in text.splitlines() if line.startswith("|")][2:]


def test_section_4_lists_every_sheet_and_column_of_the_schema_in_order() -> None:
    """4절의 시트 · 열이 정의와 같다(차례까지 — 엑셀의 열 차례다). 굵은 열은 그 시트의 키다."""
    parts = re.split(r"^### (\w+)\n", _section(4), flags=re.M)
    listed = dict(zip(parts[1::2], parts[2::2]))
    assert list(listed) == list(SHEETS)
    for name, sheet in SHEETS.items():
        cells = _first_cells(listed[name])
        assert [c.strip("*`") for c in cells] == list(sheet.keys), name
        assert tuple(c.strip("*`") for c in cells if c.startswith("**")) == sheet.key, name


def test_section_3_has_a_row_for_every_warning_name() -> None:
    """3.3절의 표에 경고 이름이 모두 있다 — 화면의 Warnings 보기와 같은 차례로."""
    table = re.search(r"^### 3\.3 .*?(?=^### |\Z)", _section(3), re.M | re.S).group(0)
    assert _first_cells(table) == list(WARNING_NAMES)


def test_the_columns_the_guide_names_exist() -> None:
    """글 속의 `시트.열`과 `열_이름`은 정의에 있는 이름이다 — 없는 열을 채우라고 안내하지 않는다."""
    qualified = [(s, c) for s, c in re.findall(r"`(\w+)\.(\w+)`", GUIDE) if s in SHEETS]
    bare = set(re.findall(r"`([a-z]+(?:_[a-z0-9]+)+)`", GUIDE))
    assert len(qualified) > 50 and len(bare) > 30
    assert [f"{s}.{c}" for s, c in qualified if c not in SHEETS[s].keys] == []
    assert bare - COLUMNS == set()
