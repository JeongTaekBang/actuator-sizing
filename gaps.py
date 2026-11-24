"""빈 칸 보고서 — 모델 정보 테이블을 색칠한 워크북과 부서별 요청 시트를 만든다.

- 표마다 시트 하나. 칸 색: 채움(흰색) / 빈 칸은 _schema.csv의 제공 부서 색 / N/A(해당 없음)는 회색 글자 /
  conflicts.csv에 걸린 칸은 빨강. 계산 필수(use=calc) 빈 칸은 굵은 테두리.
- 부서별 요청 시트(NOAH 기술 요청, NOAH 영업 요청, 삼보 요청, RCK 내부): 빈 칸만 모아 표·행·열·설명·단위·용도를
  적는다. 상대 부서에 그대로 보낼 수 있다.
- 출처 충돌 시트: conflicts.csv의 open 항목.

사용: python -X utf8 gaps.py [--out output/catalog_status_YYMMDD.xlsx]
"""
from __future__ import annotations

import argparse
import datetime as dt
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from sizing import palette
from sizing.repository import CatalogRepository

ROOT = Path(__file__).resolve().parent
TABLE_KEYS = {
    "actuator_na": ["code"], "actuator_sa": ["code", "type"], "actuator_ma": ["model", "motor_kw", "hz", "rpm"],
    "actuator_ma_base": ["model", "flange"], "electrical": ["code", "type", "voltage_v", "phase"],
    "options": ["code", "option"], "enclosure": ["group"], "flanges": ["standard", "flange"],
}
DEPTS = ["NOAH 기술", "NOAH 영업", "삼보", "RCK 내부"]
BOLD = Side(style="medium", color="C00000")


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def build(repo: CatalogRepository) -> tuple[openpyxl.Workbook, dict]:
    raw = repo.raw_tables()
    schema = repo.schema
    conflicts = [c for c in repo._conflicts() if c.status == "open"]
    conf = {(c.table, k, col) for c in conflicts for k in c.keys for col in c.columns}
    wb = openpyxl.Workbook()
    legend = wb.active
    legend.title = "범례"
    rows = [("상태", "색", "뜻"), ("채움", palette.FILLED, "카탈로그·제조사 문서 값 (행의 *_source 열이 출처)")]
    rows += [(f"{d} 요청", palette.PROVIDER[d], "빈 칸 — 이 부서가 채울 값") for d in DEPTS]
    rows += [("출처 충돌", palette.CONFLICT, "문서끼리 값이 다르다 (출처 충돌 시트)"),
             ("계산 필수 빈 칸", "FFFFFF", "굵은 빨간 테두리 — 이 칸이 비면 그 모델은 사이징할 수 없다"),
             ("N/A", "FFFFFF", "회색 글자 — 해당 없음(그 모델에 없다). 빈 칸과 다르다")]
    for r, (a, color, c) in enumerate(rows, 1):
        legend.cell(r, 1, a).font = Font(bold=(r == 1))
        if r == 1:
            legend.cell(r, 2, color).font = Font(bold=True)
        else:
            legend.cell(r, 2, " ").fill = fill(color)
        legend.cell(r, 3, c).font = Font(bold=(r == 1))
    legend.column_dimensions["A"].width = 18
    legend.column_dimensions["C"].width = 70
    legend.cell(len(rows) + 2, 1, f"만든 날 {dt.date.today().isoformat()} · 원본 data/catalog/*.csv · gaps.py")

    requests = {d: [] for d in DEPTS}
    stats = {}
    for table, keys in TABLE_KEYS.items():
        data = raw[table]
        cols = list(schema.cols[table].keys())
        ws = wb.create_sheet(table)
        for i, col in enumerate(cols, 1):
            c = ws.cell(1, i, col)
            c.font = Font(bold=True)
            ws.cell(2, i, schema.cols[table][col].description).font = Font(italic=True, color="666666")
            ws.column_dimensions[get_column_letter(i)].width = max(10, min(28, len(col) + 4))
        blanks = 0
        for r, row in enumerate(data, 3):
            key = " ".join(str(row.get(k, "")) for k in keys).strip()
            keyset = {row.get(keys[0], ""), key, "*"}
            for i, col in enumerate(cols, 1):
                v = row.get(col, "")
                cell = ws.cell(r, i, v)
                sc = schema.cols[table][col]
                if any((table, k, col) in conf for k in keyset):
                    cell.fill = fill(palette.CONFLICT)
                elif v == "":
                    if sc.use in ("key", "meta"):
                        continue
                    prov = sc.provider if sc.provider in palette.PROVIDER else None
                    if prov:
                        cell.fill = fill(palette.PROVIDER[prov])
                        requests[prov].append((table, key, col, sc.description, sc.unit, sc.use))
                        blanks += 1
                    if sc.use == "calc":
                        cell.border = Border(left=BOLD, right=BOLD, top=BOLD, bottom=BOLD)
                elif v.upper() == "N/A":
                    cell.font = Font(color=palette.NOT_APPLICABLE_FONT)
        ws.freeze_panes = "B3"
        stats[table] = (len(data), blanks)

    for d in DEPTS:
        ws = wb.create_sheet(f"{d} 요청")
        hdr = ["표", "행", "열", "설명", "단위", "용도", "답 (채워 주세요)", "근거 문서·쪽"]
        for i, h in enumerate(hdr, 1):
            c = ws.cell(1, i, h)
            c.font = Font(bold=True)
            c.fill = fill(palette.PROVIDER[d])
        use_txt = {"calc": "계산 필수", "check": "점검", "display": "견적서 표시"}
        for r, item in enumerate(sorted(requests[d], key=lambda x: (x[5] != "calc", x[0], x[1])), 2):
            t, k, col, desc, unit, use = item
            for i, v in enumerate((t, k, col, desc, unit, use_txt.get(use, use)), 1):
                ws.cell(r, i, v)
        for col, w in zip("ABCDEFGH", (16, 28, 22, 34, 8, 10, 18, 24)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"

    ws = wb.create_sheet("출처 충돌")
    hdr = ["표", "행", "열", "값 A", "출처 A", "값 B", "출처 B", "결정할 부서", "비고"]
    for i, h in enumerate(hdr, 1):
        ws.cell(1, i, h).font = Font(bold=True)
        ws.cell(1, i).fill = fill(palette.CONFLICT)
    for r, c in enumerate(conflicts, 2):
        for i, v in enumerate(("|".join([c.table]), "|".join(c.keys), "|".join(c.columns), c.value_a, c.source_a,
                               c.value_b, c.source_b, c.decide_by, c.note), 1):
            ws.cell(r, i, v)
    for col, w in zip("ABCDEFGHI", (16, 24, 18, 24, 34, 24, 34, 12, 60)):
        ws.column_dimensions[col].width = w
    return wb, {"tables": stats, "requests": {d: len(v) for d, v in requests.items()}, "conflicts": len(conflicts)}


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
