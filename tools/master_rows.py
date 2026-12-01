"""원본 엑셀(master/configuration.xlsx)의 시트에 값을 옮겨 넣는 도구들이 같이 쓰는 것.

- 도구마다 자기 행만 바꾼다. 다른 도구가 넣은 행(다른 계열 · 다른 기어)은 그대로 둔다.
  - `upsert`: 키가 같은 행만 바꾸거나 더한다 (Sources · Options · Flanges · Conflicts 같은 공유 시트).
  - `replace_owned`: 이 도구의 행(owned)을 모두 빼고 새 행을 넣는다 (계열 · 크기 단위 시트).
- 읽기 오류가 있는 시트는 쓰지 않는다. 빈 표로 읽고 쓰면 값을 잃는다.
"""

from __future__ import annotations

import sys
from collections.abc import Callable
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from sizing.master.writer import write_rows  # noqa: E402

MASTER = ROOT / "master" / "configuration.xlsx"


def current_rows(sheet: schema.Sheet, path: Path = MASTER) -> list[dict]:
    """원본 시트의 행. 시트에 읽기 오류가 있으면 멈춘다(빈 표로 읽고 덮어쓰면 값을 잃는다)."""
    loaded = read_workbook(path, schema.CONFIGURATION)
    errors = [str(e) for e in loaded.errors if e.sheet == sheet.name]
    if errors:
        raise RuntimeError(f"{sheet.name} 읽기 오류 — 쓰지 않는다:\n" + "\n".join(errors))
    return loaded.table(sheet.name).rows


def _key(sheet: schema.Sheet, row: dict) -> tuple:
    return tuple(row[k] for k in sheet.key)


def _write(sheet: schema.Sheet, keyed: dict[tuple, dict], new_count: int, path: Path) -> None:
    write_rows(path, sheet, list(keyed.values()))
    print(f"씀: {sheet.name} {len(keyed)}행 (이 도구 {new_count}행)")


def upsert(sheet: schema.Sheet, new: list[dict], path: Path = MASTER) -> None:
    """시트의 다른 행은 두고, 키가 같은 행만 바꾸거나 더한다."""
    keyed = {_key(sheet, r): r for r in current_rows(sheet, path)}
    for r in new:
        keyed[_key(sheet, r)] = {c: r.get(c) for c in sheet.keys}
    _write(sheet, keyed, len(new), path)


def replace_owned(sheet: schema.Sheet, new: list[dict], owned: Callable[[dict], bool], path: Path = MASTER) -> None:
    """이 도구의 행(owned가 참인 행)을 모두 빼고 새 행을 넣는다. 다른 행은 그대로 둔다.
    새 행은 이 도구의 행이 처음 있던 자리에 넣는다(없으면 끝) — 다시 돌려도 시트의 행 순서가 바뀌지 않는다."""
    for r in new:
        if not owned(r):
            raise ValueError(f"{sheet.name}: 이 도구의 행이 아닌 것을 쓰려 한다 — {_key(sheet, r)}")
    rows = current_rows(sheet, path)
    at = next((i for i, r in enumerate(rows) if owned(r)), len(rows))
    fresh = [{c: r.get(c) for c in sheet.keys} for r in new]
    ordered = [r for r in rows[:at] if not owned(r)] + fresh + [r for r in rows[at:] if not owned(r)]
    keyed: dict[tuple, dict] = {}
    for r in ordered:
        keyed[_key(sheet, r)] = r
    _write(sheet, keyed, len(new), path)
