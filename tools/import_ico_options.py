"""ICO 가격표의 옵션 가능 여부를 data/catalog/options.csv로 뽑는다.

가격은 옮기지 않는다(가격은 ③ 가격 테이블, 2단계). 여기서는 "이 모델에 이 옵션이 되는가"만 본다.
- Remarks가 N/A          → N (안 된다)
- Remarks가 FREE         → FREE (값 없이 포함)
- 가격 > 0               → Y (된다, 추가 금액)
- 가격 0 + 다른 Remarks  → INCL (이미 들어 있다. 예: SA005X의 EXP)

대상: NA·SA (ICO 시트에 옵션 표가 있는 계열). MA·MS는 ICO에 옵션 표가 없어 만들지 않는다.

사용: python -X utf8 tools/import_ico_options.py [NOAH_SO_PO_DN.xlsx 경로]
"""
from __future__ import annotations

import csv
import datetime as dt
import sys
from pathlib import Path

import openpyxl

DEFAULT_SRC = Path(
    r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION\NOAH_SO_PO_DN.xlsx"
)
OUT = Path(__file__).resolve().parents[1] / "data" / "catalog" / "options.csv"
FAMILIES = ("NA", "SA")


def main(src: Path) -> None:
    ws = openpyxl.load_workbook(src, read_only=True, data_only=True)["ICO"]
    rows = list(ws.iter_rows(values_only=True))
    assert rows[0][:4] == ("Model", "Option", "Price", "Remarks"), rows[0]
    today = dt.date.today().isoformat()
    source = f"NOAH_SO_PO_DN.xlsx ICO 시트 (2026 가격표, {today} 조회)"
    out = []
    for model, option, price, remark, *_ in rows[1:]:
        if not model or not str(model).startswith(FAMILIES) or not option:
            continue
        model, option = str(model).strip(), str(option).strip()
        if option == model:  # 기본가 행
            continue
        rem = str(remark).strip() if remark not in (None, "") else ""
        if rem.upper() == "N/A":
            avail = "N"
        elif rem.upper() == "FREE":
            avail = "FREE"
        elif price not in (None, "") and float(price) > 0:
            avail = "Y"
        else:
            avail = "INCL"
        out.append({"code": model, "option": option, "available": avail, "source": source,
                    "note": rem if avail in ("INCL",) else ""})
    with OUT.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=["code", "option", "available", "source", "note"])
        w.writeheader()
        w.writerows(out)
    print(f"{len(out)} rows, models={sorted({r['code'] for r in out})} -> {OUT}")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SRC)
