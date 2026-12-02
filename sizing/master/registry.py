"""불러온 기록과 변경 기록 — SST Data Admin의 EcmTableChanges(New · Modified · Deleted)처럼 시트(카드)마다 본다.

- 기록 폴더: `%LOCALAPPDATA%\\actuator-sizing\\master\\` (환경 변수 `ACTUATOR_SIZING_HOME`이 바꾼다 — 시험).
  OneDrive 밖에 둬서 동기화 잠금을 피한다.
- `state.json`: 원본 파일마다 경로 · 파일 해시 · 불러온 시각 · 시트별 내용 해시와 행 수.
- `snapshots/<workbook>.json`: 불러온 순간의 값. 다음에 원본이 바뀌면 칸 단위로 비교한다.
- 해시가 같으면 다음 실행 때 자동으로 ✓이다. 다르면 ⚠와 바뀐 칸을 보이고, 사용자가 [불러오기]를 누르면 새 기록이 된다.
- 원본 구조가 바뀌면(v1 configuration.xlsx 한 파일 → v2 사이징 · 구성 · 가격) 옛 승인본을 새 구조로 옮겨(migrations/v2.py)
  칸 단위로 비교한다. 구조만 바뀌었으면 '값 변경 0칸'이다. [불러오기]를 한 번 받으면 새 구조(layout)로 적는다.
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from sizing.domain.values import NA
from sizing.master.reader import LoadedWorkbook, Table, to_json_value
from sizing.master.schema import NOT_APPLICABLE

ENV_HOME = "ACTUATOR_SIZING_HOME"


def home() -> Path:
    base = os.environ.get(ENV_HOME) or os.path.join(os.environ.get("LOCALAPPDATA", str(Path.home())), "actuator-sizing")
    return Path(base)


def _dir() -> Path:
    d = home() / "master"
    (d / "snapshots").mkdir(parents=True, exist_ok=True)
    return d


@dataclass(frozen=True)
class CellChange:
    column: str
    before: Any
    after: Any


@dataclass
class RowChange:
    kind: str  # "New" | "Modified" | "Deleted"
    key: tuple[Any, ...]
    cells: list[CellChange] = field(default_factory=list)


@dataclass
class SheetStatus:
    name: str
    rows: int
    state: str  # "same" | "changed" | "new"
    changes: list[RowChange] = field(default_factory=list)

    def counts(self) -> dict[str, int]:
        out = {"New": 0, "Modified": 0, "Deleted": 0}
        for c in self.changes:
            out[c.kind] += 1
        return out


@dataclass
class WorkbookStatus:
    workbook: str
    path: str
    file_sha256: str
    accepted_at: str | None
    sheets: list[SheetStatus]
    errors: int
    layout_from: int | None = None  # 옛 승인본이 다른 구조(v1)였다 — 그 값을 새 구조로 옮겨 비교했다

    @property
    def state(self) -> str:
        """✓ 불러옴 · ⚠ 원본이 바뀜(또는 처음) · ✗ 오류."""
        if self.errors:
            return "✗"
        if self.accepted_at is None or any(s.state != "same" for s in self.sheets):
            return "⚠"
        return "✓"


def _json_rows(table: Table) -> list[dict[str, Any]]:
    return [{k: to_json_value(v) for k, v in r.items()} for r in table.rows]


def diff_rows(key_cols: tuple[str, ...], before: list[dict[str, Any]], after: list[dict[str, Any]]) -> list[RowChange]:
    """키로 맞춰 새 행 · 바뀐 칸 · 지운 행을 찾는다. 값은 JSON 꼴(N/A 문자열, 목록)로 비교한다."""
    def index(rows: list[dict[str, Any]]) -> dict[tuple[Any, ...], dict[str, Any]]:
        return {tuple(json.dumps(r.get(k), ensure_ascii=False) for k in key_cols): r for r in rows}

    old, new = index(before), index(after)
    changes: list[RowChange] = []
    for k, row in new.items():
        label = tuple(row.get(c) for c in key_cols)
        if k not in old:
            changes.append(RowChange("New", label))
            continue
        cells = [CellChange(c, old[k].get(c), v) for c, v in row.items() if old[k].get(c) != v]
        if cells:
            changes.append(RowChange("Modified", label, cells))
    for k, row in old.items():
        if k not in new:
            changes.append(RowChange("Deleted", tuple(row.get(c) for c in key_cols)))
    return changes


def _load_state() -> dict[str, Any]:
    path = _dir() / "state.json"
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}


def _write_json(path: Path, data: Any) -> None:
    tmp = path.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, path)


def _typed(value: Any) -> Any:
    """스냅숏(JSON 꼴) 값을 읽은 값 꼴로 되돌린다: 'N/A' → NA, 목록 → 튜플 (to_json_value의 반대)."""
    if value == NOT_APPLICABLE:
        return NA
    return tuple(value) if isinstance(value, list) else value


_MOVED: dict[tuple[str, int, int], dict[str, dict[str, list[dict[str, Any]]]] | None] = {}


def _v1_baseline(state: dict[str, Any]) -> dict[str, dict[str, list[dict[str, Any]]]] | None:
    """옛 승인본이 v1(configuration.xlsx 한 파일)이면 그 값을 v2(sizing · configuration)로 옮긴다 — 구조만 바뀌고
    값은 그대로인지 칸 단위로 비교하려고. 옮길 수 없으면(깨진 · 아주 옛 스냅숏) None — 그러면 '처음'으로 본다.
    0단계 화면이 자주 부르므로 스냅숏 파일(경로 · 크기 · 시각)마다 한 번만 옮긴다."""
    from sizing.master.migrations.v2 import MigrationError, translate  # 옮기기는 구조가 바뀔 때만 쓴다

    rec = state.get("configuration")
    path = _dir() / "snapshots" / "configuration.json"
    if not rec or rec.get("layout", 1) >= 2 or not path.exists():
        return None
    st = path.stat()
    stamp = (str(path), st.st_size, st.st_mtime_ns)
    if stamp not in _MOVED:
        try:
            old = json.loads(path.read_text(encoding="utf-8"))
            v1 = {sheet: [{k: _typed(v) for k, v in r.items()} for r in rows] for sheet, rows in old.items()}
            out, _ = translate(v1)
            _MOVED[stamp] = {book: {sheet: [{k: to_json_value(v) for k, v in r.items()} for r in rows]
                                    for sheet, rows in sheets.items()} for book, sheets in out.items()}
        except (MigrationError, KeyError, TypeError, ValueError, AttributeError):
            _MOVED[stamp] = None
    return _MOVED[stamp]


def status(loaded: LoadedWorkbook) -> WorkbookStatus:
    """지금 원본을 지난번 불러온 기록과 비교한다. 구조가 바뀌었으면(v1 → v2) 옛 승인본을 새 구조로 옮겨 비교하고,
    [불러오기]를 한 번 받을 때까지 ⚠로 둔다."""
    name = loaded.book.name
    state = _load_state()
    record = state.get(name)
    layout_from = None
    baseline = None
    if loaded.book.layout >= 2 and (record is None or record.get("layout", 1) < loaded.book.layout):
        moved = _v1_baseline(state)
        if moved is not None and name in moved:
            baseline, layout_from = moved[name], 1
    if baseline is not None:
        sheets = []
        for sheet in loaded.book.sheets:
            table = loaded.tables[sheet.name]
            changes = diff_rows(sheet.key, baseline.get(sheet.name, []), _json_rows(table))
            sheets.append(SheetStatus(sheet.name, len(table.rows), "changed" if changes else "same", changes))
        return WorkbookStatus(name, str(loaded.path), loaded.file_sha256, None, sheets, len(loaded.errors), layout_from)
    snap_path = _dir() / "snapshots" / f"{name}.json"
    snapshot = json.loads(snap_path.read_text(encoding="utf-8")) if record and snap_path.exists() else {}
    sheets: list[SheetStatus] = []
    for sheet in loaded.book.sheets:
        table = loaded.tables[sheet.name]
        rec = (record or {}).get("sheets", {}).get(sheet.name)
        if rec is None:
            sheets.append(SheetStatus(sheet.name, len(table.rows), "new"))
            continue
        if rec["sha256"] == table.sha256:
            sheets.append(SheetStatus(sheet.name, len(table.rows), "same"))
            continue
        changes = diff_rows(sheet.key, snapshot.get(sheet.name, []), _json_rows(table))
        sheets.append(SheetStatus(sheet.name, len(table.rows), "changed", changes))
    return WorkbookStatus(name, str(loaded.path), loaded.file_sha256, (record or {}).get("accepted_at"), sheets,
                          len(loaded.errors))


def accept(*books: LoadedWorkbook) -> None:
    """지금 원본(들)을 불러온 기록으로 남긴다. 하나라도 오류가 있으면 아무것도 남기지 않는다.

    state.json은 끝에 한 번만 쓴다 — 함께 받아들인 원본들이 한 기록이 되고, 같은 파일을 잇달아 바꿔치기하다가
    Windows에서 검사 프로그램이 방금 쓴 파일을 잡고 있는 사이 막히는 일(PermissionError, 2026-12-02 시험에서 한 번)도 줄인다."""
    bad = [lw for lw in books if lw.errors]
    if bad:
        raise ValueError(", ".join(f"{lw.book.filename}: 오류 {len(lw.errors)}개" for lw in bad) + " — 고친 뒤 불러온다")
    state = _load_state()
    now = datetime.now().isoformat(timespec="seconds")
    for loaded in books:
        name = loaded.book.name
        state[name] = {
            "path": str(loaded.path),
            "file_sha256": loaded.file_sha256,
            "accepted_at": now,
            "layout": loaded.book.layout,
            "sheets": {n: {"sha256": t.sha256, "rows": len(t.rows)} for n, t in loaded.tables.items()},
        }
        _write_json(_dir() / "snapshots" / f"{name}.json", {n: _json_rows(t) for n, t in loaded.tables.items()})
    _write_json(_dir() / "state.json", state)
