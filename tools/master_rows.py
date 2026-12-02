"""원본 엑셀(master/*.xlsx)의 시트에 값을 옮겨 넣는 도구들이 같이 쓰는 것.

- 도구마다 자기 행만 바꾼다. 다른 도구가 넣은 행(다른 계열 · 다른 기어)은 그대로 둔다.
  - `upsert`: 키가 같은 행만 바꾸거나 더한다 (Sources · Options · Flanges · Conflicts 같은 공유 시트, 가격 시트).
  - `replace_owned`: 이 도구의 행(owned)을 새 행으로 바꾼다 (계열 · 크기 단위 시트). 새 행은 이 도구의 행이 처음 있던
    자리에 둔다 — 다시 돌려도 시트의 행 순서가 바뀌지 않는다.
- 손 값을 지킨다 — NOAH · 삼보 회신을 손으로 넣은 뒤 도구를 다시 돌려도(--force) 지워지지 않게 (리뷰 반영 2026-12-02):
  - 도구 값이 빈 칸(None)이면 원본에 있는 값을 둔다.
  - 정한 충돌(Conflicts status = decided)은 다시 열지 않는다.
  - 이 도구의 행이라도 도구가 만들지 않는 행(손으로 더한 행 · 옛 행)은 지우지 않고 알린다. 필요 없으면 손으로 지운다.
  - 도구 값으로 바뀐 칸은 찍는다. 0단계 변경 기록에도 보이므로 [불러오기] 전에 확인한다.
- 읽기 오류가 있는 시트는 쓰지 않는다. 빈 표로 읽고 쓰면 값을 잃는다.
"""

from __future__ import annotations

import sys
from collections.abc import Callable
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from sizing.master.writer import write_rows  # noqa: E402

MASTER_DIR = ROOT / "master"
MASTER = MASTER_DIR / "sizing.xlsx"  # 사이징 원본 (액추에이터 · 기어박스) — 다른 원본의 시트는 path_of가 찾는다
DECIDED = "decided"
SHOWN = 50  # 찍는 줄 수


def stop_v1_tool(tool: str) -> None:
    """원본이 v2(사이징 · 구성 · 가격 세 파일)로 바뀌었다(2026-12-02). v1 시트 · 열을 쓰는 도구는 v2로 고칠 때까지(P3)
    돌지 않는다 — v2 시트에 v1 행을 쓰면 키(크기 + 플랜지)가 비거나 열이 어긋나 원본을 망친다."""
    raise SystemExit(f"{tool}: 원본이 v2로 바뀌었다 — 이 도구는 v2로 고친 뒤(P3) 쓴다 (docs/DESIGN.md '객체지향 재구성')")


def _book(sheet: schema.Sheet) -> schema.Workbook:
    return next(b for b in schema.WORKBOOKS if any(s.name == sheet.name for s in b.sheets))


def path_of(sheet: schema.Sheet) -> Path:
    """시트가 든 원본 파일 (sizing.xlsx · configuration.xlsx · prices.xlsx)."""
    return MASTER_DIR / _book(sheet).filename


def current_rows(sheet: schema.Sheet, path: Path | None = None) -> list[dict]:
    """원본 시트의 행. 시트에 읽기 오류가 있으면 멈춘다(빈 표로 읽고 덮어쓰면 값을 잃는다)."""
    path = path or path_of(sheet)
    loaded = read_workbook(path, _book(sheet))
    errors = [str(e) for e in loaded.errors if e.sheet == sheet.name]
    if errors:
        raise RuntimeError(f"{sheet.name} 읽기 오류 — 쓰지 않는다:\n" + "\n".join(errors))
    return loaded.table(sheet.name).rows


def _key(sheet: schema.Sheet, row: dict) -> tuple:
    return tuple(row[k] for k in sheet.key)


def _show(key: tuple) -> str:
    return " | ".join(str(k) for k in key)


def _same(a: Any, b: Any) -> bool:
    norm = (lambda v: tuple(v) if isinstance(v, list) else v)
    return norm(a) == norm(b)


def _merge(sheet: schema.Sheet, old: dict | None, new: dict) -> tuple[dict, list[str]]:
    """도구의 새 행에 원본의 손 값을 지킨다. 돌려주는 것: (쓸 행, 알릴 말)."""
    if old is None:
        return new, []
    out, said = dict(new), []
    for c in sheet.keys:
        if out.get(c) is None and old.get(c) is not None:
            out[c] = old[c]
            said.append(f"{c} 지킴 = {old[c]} (도구 값이 비었다)")
        elif old.get(c) is not None and not _same(out.get(c), old.get(c)):
            said.append(f"{c}: {old[c]} → {out[c]}")
    if sheet.name == schema.CONFLICTS.name and old.get("status") == DECIDED:
        out["status"], out["decided"] = old.get("status"), old.get("decided")
        said = [s for s in said if not s.startswith(("status", "decided"))] + ["정한 충돌 — 다시 열지 않았다"]
    return out, said


def _write(sheet: schema.Sheet, keyed: dict[tuple, dict], new_count: int, path: Path, said: list[str]) -> None:
    write_rows(path, sheet, list(keyed.values()))
    print(f"씀: {sheet.name} {len(keyed)}행 (이 도구 {new_count}행)")
    for line in said[:SHOWN]:
        print(f"  {line}")
    if len(said) > SHOWN:
        print(f"  … {len(said) - SHOWN}건 더")


def upsert(sheet: schema.Sheet, new: list[dict], path: Path | None = None) -> None:
    """시트의 다른 행은 두고, 키가 같은 행은 손 값을 지키며 바꾸고, 없는 행은 더한다."""
    path = path or path_of(sheet)
    keyed = {_key(sheet, r): r for r in current_rows(sheet, path)}
    said: list[str] = []
    for r in new:
        k = _key(sheet, r)
        keyed[k], notes = _merge(sheet, keyed.get(k), {c: r.get(c) for c in sheet.keys})
        said += [f"{_show(k)}: {n}" for n in notes]
    _write(sheet, keyed, len(new), path, said)


def replace_owned(sheet: schema.Sheet, new: list[dict], owned: Callable[[dict], bool], path: Path | None = None) -> None:
    """이 도구의 행(owned가 참인 행)을 새 행으로 바꾼다(손 값은 지킨다). 다른 행은 그대로 둔다.
    새 행은 이 도구의 행이 처음 있던 자리에 넣는다(없으면 끝) — 다시 돌려도 시트의 행 순서가 바뀌지 않는다.
    이 도구의 행인데 새 행에 없는 것(손으로 더한 행 · 옛 행)은 지우지 않고 그 뒤에 두며 알린다."""
    path = path or path_of(sheet)
    for r in new:
        if not owned(r):
            raise ValueError(f"{sheet.name}: 이 도구의 행이 아닌 것을 쓰려 한다 — {_key(sheet, r)}")
    rows = current_rows(sheet, path)
    old = {_key(sheet, r): r for r in rows}
    at = next((i for i, r in enumerate(rows) if owned(r)), len(rows))
    fresh, said = [], []
    for r in new:
        k = _key(sheet, r)
        row, notes = _merge(sheet, old.get(k), {c: r.get(c) for c in sheet.keys})
        fresh.append(row)
        said += [f"{_show(k)}: {n}" for n in notes]
    made = {_key(sheet, r) for r in fresh}
    left = [r for r in rows if owned(r) and _key(sheet, r) not in made]
    said += [f"{_show(_key(sheet, r))}: 도구가 만들지 않는 행 — 지우지 않았다 (필요 없으면 손으로 지운다)" for r in left]
    ordered = [r for r in rows[:at] if not owned(r)] + fresh + left + [r for r in rows[at:] if not owned(r)]
    keyed: dict[tuple, dict] = {}
    for r in ordered:
        keyed[_key(sheet, r)] = r
    _write(sheet, keyed, len(new), path, said)
