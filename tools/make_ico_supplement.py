"""ICO 보충표(data/pricing/ico_supplement.csv)의 키를 만든다 — ICO 가격표에 없는 MA·MS·기어박스.

가격은 비워 둔다(NOAH 영업 요청, 빈 칸 보고서의 "NOAH 영업 요청" 시트에 들어간다).
이미 있는 행(회신으로 채운 가격·출처·비고)은 그대로 두고 없는 키만 더한다. 표에서 사라진 키도 지우지 않고 알린다.
- MA: data/catalog/actuator_ma.csv의 모델 × kW (2026-11-30 사용자 결정: 단가를 모델 × kW로 받는다)
- MS: po_domestic 주문 실적의 모델 (MS 표는 4단계). kW는 비우고 note에 주문 kW를 적는다
- 기어박스: po_domestic 주문 실적의 삼보 표기(SBWG·SB-)를 그대로. note에 주문 건수
주문 실적은 키를 고르는 데만 쓰고 값 칸에는 넣지 않는다(CLAUDE.md 데이터 규칙). DB는 읽기 전용으로 연다.

사용: python -X utf8 tools/make_ico_supplement.py [--db <noah_data.db>]
"""
from __future__ import annotations

import argparse
import csv
import sys
from collections import Counter, defaultdict
from contextlib import closing
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from sizing.repository import (DB_DEFAULT, EXCLUDED_SO_STATUSES, HistoryRepository,  # noqa: E402
                               read_csv)

OUT = ROOT / "data" / "pricing" / "ico_supplement.csv"
FIELDS = ["key", "family", "model", "motor_kw", "price_krw", "source", "note"]


def ma_rows() -> list[dict]:
    combos = sorted({(r["model"], float(r["motor_kw"])) for r in read_csv(ROOT / "data" / "catalog" / "actuator_ma.csv")})
    return [{"key": f"{m} {kw:g}kW", "family": "MA", "model": m, "motor_kw": f"{kw:g}", "price_krw": "", "source": "",
             "note": "키: actuator_ma.csv 모델 × kW (Rev G)"} for m, kw in combos]


def _kw(text: str) -> float:
    try:
        return float(text)
    except ValueError:
        return float("inf")


def order_rows(db: Path) -> list[dict]:
    with closing(HistoryRepository(db).connect()) as con:
        recs = con.execute('SELECT "Model", "Motor(kW)", "Gearbox model", "Status" FROM po_domestic').fetchall()
    ms_kw: dict[str, Counter] = defaultdict(Counter)
    gears: Counter = Counter()
    for model, kw, gear, status in recs:
        if str(status or "").strip() in EXCLUDED_SO_STATUSES:
            continue
        m = "".join(str(model or "").upper().split())
        if m.startswith("MS"):
            ms_kw[m][str(kw or "").upper().replace("KW", "").strip()] += 1
        g = " ".join(str(gear or "").upper().split())
        if g.startswith(("SBWG", "SB-")):          # 삼보 표기만 (기어박스는 삼보다, docs/DESIGN.md)
            gears[g] += 1
    out = []
    for m in sorted(ms_kw):
        kws = "·".join(sorted({k for k in ms_kw[m] if k}, key=_kw))
        out.append({"key": m, "family": "MS", "model": m, "motor_kw": "", "price_krw": "", "source": "",
                    "note": f"주문 실적 po_domestic {sum(ms_kw[m].values())}건 (주문 kW {kws}). "
                            "MS 표는 4단계 — kW별 단가면 행을 나눠 주세요"})
    for g in sorted(gears):
        out.append({"key": g, "family": "GEARBOX", "model": g, "motor_kw": "N/A", "price_krw": "", "source": "",
                    "note": f"주문 실적 po_domestic {gears[g]}건 (주문 표기 그대로)"})
    return out


def merge(existing: list[dict], generated: list[dict]) -> tuple[list[dict], list[str], list[str]]:
    have = {r["key"] for r in existing}
    added = [g for g in generated if g["key"] not in have]
    gone = sorted(have - {g["key"] for g in generated})
    return list(existing) + added, [a["key"] for a in added], gone


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="ICO 보충표 키 만들기")
    ap.add_argument("--db", type=Path, default=DB_DEFAULT)
    ap.add_argument("--out", type=Path, default=OUT)
    a = ap.parse_args(argv)
    existing = read_csv(a.out) if a.out.exists() else []
    rows, added, gone = merge(existing, ma_rows() + order_rows(a.db))
    with a.out.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FIELDS, lineterminator="\n")
        w.writeheader()
        w.writerows(rows)
    print(f"{len(rows)}행 ({len(added)}행 추가) → {a.out}")
    for k in added:
        print("  +", k)
    if gone:
        print(f"[확인 필요] 표·주문 실적에 없는 키 {len(gone)}개 (지우지 않았다): {', '.join(gone)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
