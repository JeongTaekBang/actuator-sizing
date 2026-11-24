"""ICO 가격표를 스냅샷으로 뽑는다: data/pricing/ico_<연도>.csv + .meta.json

ICO 시트(긴 형식: Model | Option | Price | Remarks)를 그대로 옮긴다. 스냅샷을 쓰는 이유:
- 견적에 쓴 가격표 버전을 기록해 두면, 다음 해 가격표가 나와도 옛 견적을 다시 만들 수 있다.
- 원본 엑셀이 바뀌면 sha256이 달라지므로 언제 다시 뽑아야 하는지 알 수 있다.

status: PRICE(가격 있음) | N/A(안 됨) | FREE(포함, 0원) | INCL(0원 + 다른 비고) | BASE(모델 기본가 행)
가격 유효기간 2026-01-01 ~ 2026-12-31: 볼트 Noah ICO 가격표와 옵션.md (2026 가격표, ex-works Seoul packed, 세금 별도)

사용: python -X utf8 tools/import_ico_prices.py [NOAH_SO_PO_DN.xlsx 경로] [--year 2026]
"""
from __future__ import annotations

import csv
import datetime as dt
import hashlib
import json
import sys
from pathlib import Path

import openpyxl

DEFAULT_SRC = Path(
    r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION\NOAH_SO_PO_DN.xlsx"
)
OUT_DIR = Path(__file__).resolve().parents[1] / "data" / "pricing"


def main(src: Path, year: int) -> None:
    digest = hashlib.sha256(src.read_bytes()).hexdigest()
    ws = openpyxl.load_workbook(src, read_only=True, data_only=True)["ICO"]
    rows = list(ws.iter_rows(values_only=True))
    assert rows[0][:4] == ("Model", "Option", "Price", "Remarks"), rows[0]
    out = []
    for model, option, price, remark, *_ in rows[1:]:
        if not model or not option:
            continue
        model, option = str(model).strip(), str(option).strip()
        rem = "" if remark in (None, "") else str(remark).strip()
        p = None if price in (None, "") else float(price)
        if option == model:
            status = "BASE"
        elif rem.upper() == "N/A":
            status = "N/A"
        elif rem.upper() == "FREE":
            status = "FREE"
        elif p and p > 0:
            status = "PRICE"
        else:
            status = "INCL"
        out.append({"model": model, "option": option, "price_krw": "" if p is None else ("%g" % p),
                    "status": status, "remark": rem})
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    csv_path = OUT_DIR / f"ico_{year}.csv"
    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["model", "option", "price_krw", "status", "remark"])
        w.writeheader()
        w.writerows(out)
    meta = {
        "name": f"NOAH ICO {year}",
        "currency": "KRW",
        "valid_from": f"{year}-01-01",
        "valid_to": f"{year}-12-31",
        "basis": "ex-works Seoul packed, 세금 별도 (볼트 Noah ICO 가격표와 옵션.md)",
        "source_path": str(src),
        "source_sheet": "ICO",
        "source_sha256": digest,
        "imported_on": dt.date.today().isoformat(),
        "rows": len(out),
    }
    (OUT_DIR / f"ico_{year}.meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"{len(out)} rows -> {csv_path}")
    print(json.dumps(meta, ensure_ascii=False))


if __name__ == "__main__":
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    year = 2026
    if "--year" in sys.argv:
        year = int(sys.argv[sys.argv.index("--year") + 1])
        args = [a for a in args if a != str(year)]
    main(Path(args[0]) if args else DEFAULT_SRC, year)
