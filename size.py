"""사이징 명령줄 — 프로젝트 워크북을 읽어 선정·검증 결과 시트를 쓴다.

사용:
    python -X utf8 size.py <프로젝트 워크북.xlsx> [--out 결과.xlsx]
--out이 없으면 같은 파일에 결과 시트(선정·검증·대안·빈 칸·가격)를 다시 쓴다. 입력 시트는 건드리지 않는다.
끝나면 [오류]·[확인 필요] 요약을 다시 보이고, 오류가 있으면 종료 코드 1이다.
"""
from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

from sizing.domain.status import Status
from sizing.repository import CatalogError
from sizing.service import SizingSession, SourceChanged


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="NOAH 액추에이터 사이징")
    ap.add_argument("workbook", type=Path)
    ap.add_argument("--out", type=Path, default=None, help="결과를 다른 파일에 저장")
    args = ap.parse_args(argv)
    sess = SizingSession(args.workbook)
    try:
        loaded = sess.load()
        sels = sess.run()
    except CatalogError as e:
        print(e)
        return 1
    count = Counter(s.status for s in sels)
    print(f"태그 {len(sels)}개: " + ", ".join(f"{st} {count[st]}" for st in Status if count[st]))
    for e in loaded.errors:
        print(e)
    failed_verify = [(sels[i].tag.tag, v) for i, v in sess.verifications.items() if not v.passed]
    for tag, v in failed_verify:
        print(f"[오류] 독립 검증 불충족: {tag} {v.selection} — " + "; ".join(f"{c.name}: {c.detail}" for c in v.failed))
    try:
        out = sess.save(args.out)
    except (PermissionError, SourceChanged) as e:
        print(e)
        return 1
    print(f"결과 시트를 썼다: {out}")
    unverified = count[Status.UNVERIFIED] + count[Status.CLARIFY] + count[Status.DEVIATION]
    if unverified:
        print(f"[확인 필요] ⚠·❓·△ 태그 {unverified}개 — 결과 '선정' 시트의 '문제·확인 사항' 열을 본다")
    return 1 if (loaded.errors or failed_verify) else 0


if __name__ == "__main__":
    sys.exit(main())
