r"""원본 구조 옮기기 v1 → v2 — configuration.xlsx(시트 14개) → sizing.xlsx(사이징) + configuration.xlsx(구성).

    python -X utf8 tools/migrate_master.py --check    # 옮긴 결과와 장부를 output/migrations/에 만든다 (원본은 그대로)
    python -X utf8 tools/migrate_master.py --write    # --check 뒤 원본이 그대로면 master/에 쓴다 (사본은 master/_backup/)

- 값이 있는 칸마다 장부에 처분을 적는다(옮김 · 합침 · 계산으로 대체 · 구조상 N/A · 규칙으로). 빠지거나 겹치면 멈춘다.
- --write는 --check가 본 원본(sha256)과 지금 원본이 같을 때만 쓴다. 이미 v2면 쓰지 않는다. Excel을 닫고 돌린다.
- 쓴 뒤 v2 정의로 다시 읽어 읽기 오류가 0이고 값이 옮긴 결과와 같은지 본다.
- prices.xlsx는 바꾸지 않는다.
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema_v2 as v2  # noqa: E402
from sizing.master.migrations import schema_v1 as v1s  # noqa: E402
from sizing.master.migrations.v2 import Ledger, MigrationError, translate  # noqa: E402
from sizing.master.reader import file_sha256, read_workbook, to_json_value  # noqa: E402
from sizing.master.writer import backup  # noqa: E402
from tools.make_master_templates import build  # noqa: E402

BOOKS = {"sizing": v2.SIZING, "configuration": v2.CONFIGURATION}


def read_v1(master: Path) -> dict[str, list[dict]]:
    """master/configuration.xlsx를 v1 정의로 읽는다. 읽기 오류가 있으면(이미 v2 · 깨짐) 멈춘다."""
    loaded = read_workbook(master / "configuration.xlsx", v1s.CONFIGURATION)
    if loaded.errors:
        if not read_workbook(master / "configuration.xlsx", v2.CONFIGURATION).errors:
            raise MigrationError("configuration.xlsx가 이미 v2다 — 옮길 것이 없다")
        raise MigrationError("configuration.xlsx를 v1으로 읽지 못했다:\n" + "\n".join(str(e) for e in loaded.errors[:10]))
    return {n: t.rows for n, t in loaded.tables.items()}


def _write_ledger(path: Path, led: Ledger) -> None:
    with open(path, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["sheet", "row_key", "column", "disposition", "target"])
        w.writerows(led.entries)
        for a in led.added:
            w.writerow(["", "", "", "새로 생김", a])


def _same(written: dict[str, list[dict]], loaded, book) -> list[str]:
    """쓴 파일을 다시 읽은 값이 옮긴 결과와 같은지 (JSON 꼴로 비교)."""
    diffs = []
    for sheet in book.sheets:
        want = [{k: to_json_value(r.get(k)) for k in sheet.keys} for r in written.get(sheet.name, [])]
        got = [{k: to_json_value(r.get(k)) for k in sheet.keys} for r in loaded.tables[sheet.name].rows]
        if want != got:
            diffs.append(f"{book.filename} {sheet.name}: 다시 읽은 값이 다르다")
    return diffs


def check(master: Path, out: Path) -> dict:
    v1 = read_v1(master)
    tables, led = translate(v1)
    out.mkdir(parents=True, exist_ok=True)
    for name, book in BOOKS.items():
        build(book, out / book.filename, tables[name])
    _write_ledger(out / "ledger.csv", led)
    problems = []
    for name, book in BOOKS.items():
        loaded = read_workbook(out / book.filename, book)
        problems += [str(e) for e in loaded.errors] + _same(tables[name], loaded, book)
    summary = {"source": str(master / "configuration.xlsx"), "sha256": file_sha256(master / "configuration.xlsx"),
               "cells": len(led.entries), "dispositions": dict(led.counts()), "added": led.added,
               "rows": {f"{BOOKS[n].filename} {s}": len(rows) for n, sheets in tables.items() for s, rows in sheets.items()},
               "problems": problems}
    (out / "check.json").write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    return summary


def write(master: Path, checked: Path) -> dict:
    summary = json.loads((checked / "check.json").read_text(encoding="utf-8"))
    if summary["problems"]:
        raise MigrationError("--check에 문제가 있었다 — 먼저 고친다")
    if file_sha256(master / "configuration.xlsx") != summary["sha256"]:
        raise MigrationError("--check 뒤 configuration.xlsx가 바뀌었다 — --check를 다시 돌린다")
    if (master / "sizing.xlsx").exists():
        raise MigrationError("master/sizing.xlsx가 이미 있다 — 이미 옮겼거나 손으로 만든 파일이다")
    v1 = read_v1(master)
    tables, _ = translate(v1)
    backup(master / "configuration.xlsx")
    for name in ("sizing", "configuration"):
        book = BOOKS[name]
        target = master / book.filename
        tmp = target.with_name(f".{target.stem}.tmp{target.suffix}")
        try:
            build(book, tmp, tables[name])
            os.replace(tmp, target)
        finally:
            tmp.unlink(missing_ok=True)
    problems = []
    for name, book in BOOKS.items():
        loaded = read_workbook(master / book.filename, book)
        problems += [str(e) for e in loaded.errors] + _same(tables[name], loaded, book)
    if problems:
        raise MigrationError("쓴 원본을 다시 읽은 값이 다르다 — master/_backup/의 사본으로 되돌린다:\n" + "\n".join(problems))
    return {"written": [str(master / b.filename) for b in BOOKS.values()], "cells": summary["cells"]}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--check", action="store_true")
    group.add_argument("--write", action="store_true")
    parser.add_argument("--master", type=Path, default=ROOT / "master")
    parser.add_argument("--out", type=Path, default=ROOT / "output" / "migrations" / "v2")
    args = parser.parse_args(argv)
    try:
        if args.check:
            s = check(args.master, args.out)
            print(f"장부: 칸 {s['cells']} — {s['dispositions']}")
            print("새로 생김:", *s["added"], sep="\n  ")
            print("행:", s["rows"])
            print(f"결과: {args.out} (sizing.xlsx · configuration.xlsx · ledger.csv · check.json)")
            if s["problems"]:
                print("문제:", *s["problems"], sep="\n  ")
                return 1
            return 0
        s = write(args.master, args.out)
        print("썼다:", *s["written"], sep="\n  ")
        return 0
    except MigrationError as err:
        print(f"멈춤: {err}")
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
