"""원본 엑셀(master/*.xlsx)의 시트에 값을 옮겨 넣는 도구들이 같이 쓰는 것 — 행 바꾸기와 도구의 틀(`MasterTool`).

- 도구 하나 = `MasterTool` 하위 클래스 하나(MA · MS · 웜 · 베벨 · 가격). 도구는 "어느 시트에 어떤 행을 쓰는가"(tables)와
  "어느 행이 자기 것인가"(owned)만 정한다. 건너뛰기 · 손 값 지키기 · 열 끼우기 · 원본 폴더(--master)는 틀이 한다.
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

import argparse
import sys
from abc import ABC, abstractmethod
from collections.abc import Callable
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from sizing.master.writer import sync_header, write_rows  # noqa: E402

MASTER_DIR = ROOT / "master"
DECIDED = "decided"
SHOWN = 50  # 찍는 줄 수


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


Rows = list[dict[str, Any]]


class MasterTool(ABC):
    """원본에 값을 옮기는 도구 하나. 하위 클래스는 `tables`(쓸 시트와 행, 쓰는 순서대로)와 `owned`(자기 행)만 정한다.

    - 자기 행: `owned(sheet)`가 함수면 그 행이 이 도구의 것이다(계열 · 크기 · 기어 종류 시트) → `replace_owned`.
      None이면 공유 시트(Sources · Conflicts · Options · 가격 …)라 이 도구가 쓰는 키의 행만 자기 것이다 → `upsert`.
    - 자기 행이 이미 있는 시트는 --force 없이 건너뛴다(손으로 고친 원본을 지우지 않게). --force여도 손 값은 지킨다.
    - 쓰기 전에 시트 머리를 정의에 맞춘다(`sync_header` — 정의에 새로 생긴 열을 제자리에 끼운다).
    - 읽기 오류가 있는 시트는 쓰지 않고 알린 뒤 다음 시트로 간다. 하나라도 그랬으면 끝에 1을 돌려준다.
    - 원본 폴더는 --master로 바꾼다 — 사본에 --force로 돌려 바뀐 칸을 보는 점검(tests/test_tools.py).
    """

    def __init__(self, master_dir: Path = MASTER_DIR, force: bool = False) -> None:
        self.master_dir = Path(master_dir)
        self.force = force
        self.failed = False

    @abstractmethod
    def tables(self) -> list[tuple[schema.Sheet, Rows]]:
        """쓸 시트와 행 — 쓰는 순서대로. 행 순서는 시트에 놓일 순서다."""

    def owned(self, sheet: schema.Sheet) -> Callable[[dict], bool] | None:
        """이 도구의 행을 가리는 함수. None = 공유 시트(키로 바꾼다)."""
        return None

    def path(self, sheet: schema.Sheet) -> Path:
        return self.master_dir / _book(sheet).filename

    def current(self, sheet: schema.Sheet) -> Rows:
        return current_rows(sheet, self.path(sheet))

    def write(self, sheet: schema.Sheet, rows: Rows) -> None:
        path = self.path(sheet)
        owned = self.owned(sheet)
        keys = {_key(sheet, r) for r in rows}
        try:
            added = sync_header(path, sheet)
            if added:
                print(f"{sheet.name} 열을 끼웠다: {added}")
            mine = [r for r in self.current(sheet) if (owned(r) if owned else _key(sheet, r) in keys)]
        except (RuntimeError, ValueError) as err:  # 정의에 없는 열 · 읽기 오류 — 빈 표로 읽고 쓰면 값을 잃는다
            print(f"쓰지 않는다: {sheet.name} — {err}")
            self.failed = True
            return
        if mine and not self.force:
            print(f"값이 있어 건너뜀: {sheet.name} (이 도구의 행 {len(mine)}개) — 다시 쓰려면 --force")
            return
        if owned is None:
            upsert(sheet, rows, path)
        else:
            replace_owned(sheet, rows, owned, path)

    def run(self) -> int:
        for sheet, rows in self.tables():
            self.write(sheet, rows)
        return 1 if self.failed else 0

    @classmethod
    def add_arguments(cls, parser: argparse.ArgumentParser) -> None:
        """도구만의 인자 (예: 가격 --only)."""

    @classmethod
    def from_args(cls, args: argparse.Namespace) -> MasterTool:
        return cls(args.master, args.force)

    @classmethod
    def main(cls, argv: list[str] | None = None, doc: str | None = None) -> int:
        parser = argparse.ArgumentParser(description=(doc or cls.__doc__ or "").strip().splitlines()[0])
        parser.add_argument("--force", action="store_true", help="이 도구의 행이 이미 있어도 다시 쓴다 (손 값은 지킨다)")
        parser.add_argument("--master", type=Path, default=MASTER_DIR, help="원본 폴더 (기본: 저장소 master/)")
        cls.add_arguments(parser)
        return cls.from_args(parser.parse_args(argv)).run()
