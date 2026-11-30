"""빈 칸 보고서 — 모델 정보 테이블·가격 표를 색칠한 워크북과 부서별 요청 시트를 만든다.

- 표마다 시트 하나. 칸 색: 채움(흰색) / 빈 칸은 _schema.csv의 제공 부서 색 / N/A(해당 없음)는 회색 글자 /
  conflicts.csv에 걸린 칸은 빨강. 계산 필수(use=calc) 빈 칸은 굵은 테두리.
- 부서별 요청 시트(NOAH 기술 요청, NOAH 영업 요청, 삼보 요청, RCK 내부): 빈 칸만 모아 표·행·열·설명·단위·용도를
  적는다. 상대 부서에 그대로 보낼 수 있다. ICO 보충표(MA·MS·기어박스 단가)는 NOAH 영업 요청에 들어간다.
- 출처 충돌 시트: conflicts.csv의 open 항목.
칸 상태와 그리기는 sizing/output/catalog_status.py에 있다(화면 탭 5도 같은 것을 쓴다).

사용: python -X utf8 gaps.py [--out output/catalog_status_YYMMDD.xlsx]
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

from sizing.output.catalog_status import DEPTS, TABLE_KEYS, build  # noqa: F401 (시험이 gaps.build·DEPTS·TABLE_KEYS를 쓴다)
from sizing.repository import CatalogRepository

ROOT = Path(__file__).resolve().parent


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="모델 정보 테이블 빈 칸 보고서")
    ap.add_argument("--out", type=Path,
                    default=ROOT / "output" / f"catalog_status_{dt.date.today().strftime('%y%m%d')}.xlsx")
    a = ap.parse_args(argv)
    wb, stats = build(CatalogRepository())
    a.out.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb.save(a.out)
    except PermissionError:
        print(f"[오류] 파일이 열려 있다: {a.out}")
        return 1
    for t, (n, b) in stats["tables"].items():
        print(f"{t}: {n}행, 빈 칸 {b}")
    print("부서별 요청:", ", ".join(f"{d} {n}칸" for d, n in stats["requests"].items()))
    print(f"출처 충돌 {stats['conflicts']}건")
    print("저장:", a.out)
    return 0


if __name__ == "__main__":
    sys.exit(main())
