"""사이징 명령줄 — 밸브 데이터 엑셀(또는 프로젝트 파일)을 읽어 결과 워크북을 새 파일로 쓴다.

사용:
    python -X utf8 size.py <밸브 데이터.xlsx | 프로젝트.json> [--settings 설정.json] [--out 결과.xlsx]
- 엑셀은 읽기만 한다. 옛 프로젝트 워크북이면 Project 시트를 일반 설정으로 읽는다.
- --settings: 일반 설정(키 → 값, 화면의 일반 설정과 같은 키)을 JSON으로 덮어쓴다.
- --out이 없으면 입력 옆에 '<이름>_result.xlsx'를 쓴다.
끝나면 [오류]·[확인] 요약을 보이고, [오류]나 독립 검증 불충족이 있으면 종료 코드 1이다([확인]만 있으면 0).
"""
from __future__ import annotations

import argparse
import json
import sys
from collections import Counter
from pathlib import Path

from sizing.domain.status import Status
from sizing.repository import CatalogError
from sizing.service import SessionError, SizingSession, WorkbookLocked


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="NOAH 액추에이터 사이징")
    ap.add_argument("input", type=Path, help="밸브 데이터 엑셀(.xlsx) 또는 프로젝트 파일(.json)")
    ap.add_argument("--settings", type=Path, default=None, help="일반 설정 JSON (키 → 값)")
    ap.add_argument("--out", type=Path, default=None, help="결과 워크북 (기본: 입력 옆 <이름>_result.xlsx)")
    args = ap.parse_args(argv)
    sess = SizingSession()
    try:
        if args.input.suffix.lower() == ".json":
            sess.open_project(args.input)
        else:
            print(sess.import_path(args.input))
        if args.settings:
            sess.set_settings(json.loads(args.settings.read_text(encoding="utf-8-sig")))
        sels = sess.run()
    except (CatalogError, SessionError) as e:
        print(e)
        return 1
    loaded = sess.loaded
    count = Counter(s.status for s in sels)
    print(f"태그 {len(sels)}개: " + ", ".join(f"{st} {count[st]}" for st in Status if count[st]))
    for line in loaded.errors + loaded.warnings:
        print(line)
    failed_verify = [(sels[i].tag.tag, v) for i, v in sess.verifications.items() if not v.passed]
    for tag, v in failed_verify:
        print(f"[오류] 독립 검증 불충족: {tag} {v.selection} — " + "; ".join(f"{c.name}: {c.detail}" for c in v.failed))
    out = args.out or args.input.with_name(f"{args.input.stem}_result.xlsx")
    try:
        sess.export_results(out)
    except (WorkbookLocked, PermissionError) as e:
        print(e)
        return 1
    print(f"결과 워크북을 썼다: {out}")
    unverified = count[Status.UNVERIFIED] + count[Status.CLARIFY] + count[Status.DEVIATION]
    if unverified:
        print(f"[확인 필요] ⚠·❓·△ 태그 {unverified}개 — 결과 '선정' 시트의 '문제·확인 사항' 열을 본다")
    return 1 if (loaded.errors or failed_verify) else 0


if __name__ == "__main__":
    sys.exit(main())
