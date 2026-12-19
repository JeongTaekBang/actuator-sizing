"""명령줄 — 화면 없이 입력 엑셀 한 파일 → 데이터시트 [+ 견적서]. 화면과 같은 창구(`sizing.service`)만 부른다.

    python -m sizing run INPUT.xlsx [-o OUT.xlsx] [--quotation [FILE]] [--master DIR] [--force]   읽기 → Match → 데이터시트 [+ 견적서]
    python -m sizing template [-o PATH] [--force]                           빈 입력 양식을 쓴다
    python -m sizing check [--master DIR]                                   원본의 오류 · 경고 · 빈 칸

`run`은 입력 파일을 고치지 않고 프로젝트 파일도 쓰지 않는다. 출력 기본값은 `<입력>_datasheet.xlsx`이고, 이미 있으면 `--force`가
있어야 덮는다. 입력 · 원본에 오류가 있거나 밸브 줄이 하나도 없으면 아무것도 쓰지 않고 종료 코드 1을 낸다(맞는 것이 없는 줄은
오류가 아니라 결과다).
`--quotation`을 붙이면 견적서(1쪽 견적서 + 상세, 양식 templates/quotation.xlsx)도 쓴다 — 기본값 `<입력>_quotation.xlsx`.
견적서를 만들 수 없으면(맞는 조합이 있는 줄이 없다 · 양식이 틀렸다) 데이터시트도 쓰지 않는다. 두 파일의 내용을 다 만들고,
이미 있는 파일을 쓸 수 있는지(엑셀에서 열려 있지 않은지) 본 뒤에, 임시 이름으로 모두 쓰고 제 이름으로 바꾼다.
뒤 파일 교체가 실패하면 앞 파일을 원상 복구한다. 복구까지 실패한 경우에는 남은 파일과 백업 위치를 알린다.
`run --quotation INPUT.xlsx`처럼 입력 파일을 뒤에 적어도 된다(그 파일이 입력이고 견적서는 기본 이름이다).
끌어다 놓기는 `run_sizing.bat`이 `run`을 부른다.
"""

from __future__ import annotations

import argparse
import os
import shutil
import sys
import tempfile
from collections import Counter
from contextlib import suppress
from itertools import groupby
from pathlib import Path

from sizing.service import SizingSession
from sizing.service.master import BLANK_USES

TEMPLATE_NAME = "valve_input.xlsx"
# check가 빈 칸을 나눠 적는 말 — 그 열을 어디에 쓰는가 (session.blank_cells의 use, 순서는 서비스가 정한다)
BLANK_TITLES = dict(zip(BLANK_USES, ("판정에 쓰는 열", "결과에 표시만 하는 열", "현재 읽지 않는 열")))


def _master_problems(session: SizingSession) -> list[str]:
    """원본의 오류 — 파일마다 한 줄씩."""
    return [f"{wb['workbook']}: {err}" for wb in session.master_status() for err in wb["errors"]]


def _locked(path: Path) -> str | None:
    """이미 있는 파일을 쓸 수 없는 까닭(엑셀에서 열려 있다 · 폴더다 …) — 쓸 수 있으면 None. 파일은 바꾸지 않는다."""
    if not path.exists():
        return None
    try:
        with open(path, "ab"):
            return None
    except OSError as err:
        return f"{path} — 저장 불가 ({err.strerror or err}). 엑셀에서 열려 있으면 닫기"


def _write(path: Path, content: bytes, force: bool) -> str | None:
    """파일을 쓴다. 이미 있는데 --force가 없으면 쓰지 않고 이유를 돌려준다."""
    if path.exists() and not force:
        return f"{path} — 이미 있음. 덮어쓰려면 --force 추가"
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(content)
    except OSError as err:
        return f"{path} — 저장 불가 ({err.strerror or err}). 엑셀에서 열려 있으면 닫기"
    return None


def _write_all(files: list[tuple[Path, bytes]]) -> str | None:
    """같은 폴더에서 파일마다 교체한다. 뒤 파일이 실패하면 교체한 것만 거꾸로 되돌린다."""
    staged: list[tuple[Path, Path, Path | None]] = []
    replaced: list[tuple[Path, Path | None]] = []
    temporary: set[Path] = set()
    made: set[Path] = set()

    def temp(path: Path) -> Path:
        with tempfile.NamedTemporaryFile(dir=path.parent, suffix=".tmp", delete=False) as f:
            tmp = Path(f.name)
            temporary.add(tmp)
        return tmp

    try:
        for i, (path, content) in enumerate(files):
            made.update(p for p in (path.parent, *path.parent.parents) if not p.exists())
            path.parent.mkdir(parents=True, exist_ok=True)
            tmp = temp(path)
            tmp.write_bytes(content)
            # 마지막 교체가 성공하면 더 할 일이 없다. 그 앞의 기존 파일만 보관한다.
            backup = temp(path) if i < len(files) - 1 and path.exists() else None
            if backup is not None:
                shutil.copy2(path, backup)
            staged.append((tmp, path, backup))
        for tmp, path, backup in staged:
            os.replace(tmp, path)
            replaced.append((path, backup))
    except OSError as err:
        failure = f"{path} — 저장 불가 ({err.strerror or err}). 엑셀에서 열려 있으면 닫기"
        remaining = []
        for target, backup in reversed(replaced):
            try:
                if backup is None:
                    target.unlink(missing_ok=True)
                else:
                    os.replace(backup, target)
            except OSError as restore:
                if backup is not None:
                    temporary.discard(backup)
                where = f" — 이전 파일 백업: {backup}" if backup else " — 새 파일 남음"
                remaining.append(f"{target} 복구 실패 ({restore.strerror or restore}){where}")
        return "\n".join([failure, *(remaining or ["저장한 파일 없음"])])
    finally:
        for tmp in temporary:
            with suppress(OSError):
                tmp.unlink(missing_ok=True)
        for folder in sorted(made, key=lambda p: len(p.parts), reverse=True):
            with suppress(OSError):
                folder.rmdir()  # 이번에 만든 빈 폴더만 지워진다
    return None


def run(args: argparse.Namespace) -> int:
    source = Path(args.input)
    if not source.is_file():
        print(f"입력 파일 없음: {source}")
        return 1
    out = Path(args.output) if args.output else source.with_name(f"{source.stem}_datasheet.xlsx")
    quote = None if args.quotation is None else Path(args.quotation or source.with_name(f"{source.stem}_quotation.xlsx"))
    outputs = [p for p in (out, quote) if p]
    if any(p.resolve() == source.resolve() for p in outputs):
        print("출력 파일이 입력 파일과 같음 — 입력 파일은 수정하지 않음. 다른 이름 지정 필요")
        return 1
    if quote and quote.resolve() == out.resolve():
        print("견적서 파일이 데이터시트 파일과 같음 — 다른 이름 지정 필요")
        return 1
    for p in outputs:
        if p.exists() and not args.force:
            print(f"{p} — 이미 있음. 덮어쓰려면 --force 추가")
            return 1

    session = SizingSession(master_dir=args.master, persist=False)
    problems = _master_problems(session)
    if problems:
        print("마스터 데이터에 오류 있음 — 수정한 뒤 다시 실행 (python -m sizing check):")
        print("\n".join(f"  {p}" for p in problems))
        return 1
    try:
        notes = session.import_batch_path(str(source))
    except Exception as err:  # noqa: BLE001 — 엑셀이 아니거나 입력 양식 · SST Batch 표가 아닌 파일
        print(f"{source.name} — 읽을 수 없음: {err}")
        return 1
    errors = session.project.batch_errors
    for note in notes:
        print(f"  {'오류' if note in errors else '알림'}  {note}")
    if errors:
        print(f"{source.name}에 수정할 항목 {len(errors)}개 — 엑셀을 수정한 뒤 다시 실행. 저장한 파일 없음")
        return 1
    if not session.project.lines:  # 빈 데이터시트를 쓰고 성공으로 끝나지 않는다
        print(f"{source.name}에 밸브 줄 없음 — 제목 행 아래부터 밸브 값 입력. 저장한 파일 없음")
        return 1
    blocked = session.match_blocked()
    if blocked:
        print(blocked)
        return 1
    session.match()

    lines = session.result_lines()
    print(f"{source.name} — {len(lines)} lines")
    for ln in lines:
        print(f"  Line {ln['line_id']:<4} {ln['valve_tag']:<16} {ln['status']:<10} {ln['matching_result']}")
        for w in ln["warnings"]:
            print(f"      {w}")
    counts = Counter(ln["status"] for ln in lines)
    print("  " + " · ".join(f"{status} {n}" for status, n in counts.items()))
    quotation = None
    if quote:
        try:
            quotation = session.quotation()
        except ValueError as err:
            print(f"견적서를 만들 수 없음: {err}. 저장한 파일 없음")
            return 1
    files = [("Datasheet", out, session.datasheet(), session.datasheet_notes())]
    if quote and quotation:
        files.append(("Quotation", quote, quotation, session.quotation_notes()))
    locked = [why for _, path, _, _ in files if (why := _locked(path))]
    if locked:
        print(*locked, "저장한 파일 없음", sep="\n")
        return 1
    failed = _write_all([(path, content) for _, path, content, _ in files])
    if failed:
        print(failed)
        return 1
    for title, path, _, file_notes in files:
        for note in file_notes:
            print(f"  알림  {note}")
        print(f"{title} → {path}")
    return 0


def template(args: argparse.Namespace) -> int:
    out = Path(args.output) if args.output else Path(TEMPLATE_NAME)
    failed = _write(out, SizingSession.batch_template(), args.force)
    print(failed or f"Input template → {out}")
    return 1 if failed else 0


def check(args: argparse.Namespace) -> int:
    session = SizingSession(master_dir=args.master, persist=False)
    errors = 0
    for wb in session.master_status():
        print(f"{wb['state']} {wb['workbook']} — {wb['title']}  ({wb['path']})")
        if wb["about"]:
            print(f"    {wb['about']}")
        if wb["sheets"]:
            print("    " + " · ".join(f"{s['name']} {s['rows']}" for s in wb["sheets"]))
        for err in wb["errors"]:
            print(f"    오류  {err}")
        for warn in wb["warnings"]:
            print(f"    경고  {warn}")
        errors += len(wb["errors"])
    blanks = session.blank_cells()
    if blanks:
        print(f"빈 칸(미확인) {sum(c['count'] for c in blanks)}개 — 시트.열  개수  (행)")
        for use, group in groupby(blanks, key=lambda c: c["use"]):      # 판정에 쓰는 열이 먼저 온다 (session.blank_cells의 순서)
            cells = list(group)
            print(f"  {BLANK_TITLES[use]} {sum(c['count'] for c in cells)}개")
            for cell in cells:
                print(f"    {cell['sheet']}.{cell['column']}  {cell['count']}  ({cell['keys']})")
    print(f"오류 {errors}개" if errors else "오류 없음")
    return 1 if errors else 0


def parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog="python -m sizing", description="NOAH MA·MS + Sambo gearbox sizing — Excel in, datasheet (and quotation) out.")
    sub = p.add_subparsers(dest="command", required=True)
    r = sub.add_parser("run", help="size an input Excel file and write the datasheet")
    r.add_argument("input", nargs="?", help="input Excel file (templates/valve_input.xlsx, filled in)")
    r.add_argument("-o", "--output", help="datasheet file (default: <input>_datasheet.xlsx next to the input)")
    r.add_argument("--quotation", nargs="?", const="", metavar="FILE",
                   help="also write the quotation: 1-page quote + detail sheet (default: <input>_quotation.xlsx next to the input)")
    r.add_argument("--master", help="master data folder (default: master/)")
    r.add_argument("--force", action="store_true", help="overwrite the output files if they exist")
    r.set_defaults(func=run)
    t = sub.add_parser("template", help="write a blank input template")
    t.add_argument("-o", "--output", help=f"file to write (default: {TEMPLATE_NAME} in the current folder)")
    t.add_argument("--force", action="store_true", help="overwrite the file if it exists")
    t.set_defaults(func=template)
    c = sub.add_parser("check", help="check the master data: errors, warnings, blank cells")
    c.add_argument("--master", help="master data folder (default: master/)")
    c.set_defaults(func=check)
    return p


def main(argv: list[str] | None = None) -> int:
    for stream in (sys.stdout, sys.stderr):  # 한글 · 기호(⚠ ✓)가 콘솔 코드 페이지에서 깨지지 않게
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="replace")
    p = parser()
    args = p.parse_args(argv)
    if args.command == "run" and args.input is None:
        if not args.quotation:
            p.error("run: the input Excel file is required")
        args.input, args.quotation = args.quotation, ""  # `run --quotation INPUT.xlsx` — 뒤에 적은 파일이 입력이다
    return args.func(args)
