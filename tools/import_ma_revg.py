"""MA 토크표(Rev G)를 data/catalog/actuator_ma.csv로 뽑는다.

원본: NOAH "TORQUE TABLE 2024.08.19 Rev G" (견적에 쓰는 상향 토크표).
- 시트 `Table 1 (2)`: 모델(MA001~MA022)마다 MAX Torque / RATED Torque / MAX ft-lbf 세 행.
- 열은 rpm 쌍(50 Hz / 60 Hz)마다 kgf·m 열과 N·m 열. 120.5/146, 166/201.5 rpm 쌍은 N·m 열만 있다.
- 값이 비었거나 0이면 그 kW·rpm 조합은 없다(행을 만들지 않는다).
- 한 rpm 쌍의 토크는 50 Hz rpm과 60 Hz rpm에 같은 값이다. 그래서 Hz마다 한 행씩 만든다.

같은 문서의 `Table 1` 시트(MAX만 있음)와 MAX 값이 같은지도 확인한다.

사용: python -X utf8 tools/import_ma_revg.py [Rev G xlsx 경로]
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

import openpyxl

DEFAULT_SRC = Path(
    r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION"
    r"\Archived\3PST\야탑 미팅-20251216\111\24.08.19_MA Series 토크상향 테이블(제출용).xlsx"
)
OUT = Path(__file__).resolve().parents[1] / "data" / "catalog" / "actuator_ma.csv"
SOURCE = "NOAH MA TORQUE TABLE 2024.08.19 Rev G (Table 1 (2))"

# rpm 쌍 → N·m 값이 있는 열
NM_COLS = ["F", "H", "J", "L", "N", "P", "R", "T", "U", "V"]


def parse_rpm_pair(text: str) -> tuple[float, float]:
    a, b = (s.strip() for s in str(text).split("/"))
    return float(a), float(b)


def num(v) -> float | None:
    if v in (None, "", 0, 0.0):
        return None
    return float(v)


def main(src: Path) -> None:
    wb = openpyxl.load_workbook(src, data_only=True)
    ws = wb["Table 1 (2)"]
    title = " ".join(str(ws["A1"].value or "").split())
    rev = " ".join(str(ws["A2"].value or "").split())
    rpm_pairs = {c: parse_rpm_pair(ws[f"{c}5"].value) for c in NM_COLS}

    rows = []
    model = None
    r = 7
    while r <= ws.max_row:
        code = ws[f"A{r}"].value
        if not code:
            r += 1
            continue
        if ws[f"B{r}"].value:
            model = str(ws[f"B{r}"].value).strip()
        kw = float(ws[f"C{r}"].value)
        assert ws[f"D{r}"].value.strip().upper() == "MAX TORQUE", (r, ws[f"D{r}"].value)
        assert ws[f"D{r+1}"].value.strip().upper() == "RATED TORQUE", (r + 1, ws[f"D{r+1}"].value)
        for c in NM_COLS:
            mx = num(ws[f"{c}{r}"].value)
            if mx is None:
                continue
            rated = num(ws[f"{c}{r+1}"].value)
            rpm50, rpm60 = rpm_pairs[c]
            for hz, rpm in ((50, rpm50), (60, rpm60)):
                rows.append({
                    "model": model, "revg_code": str(code).strip(), "motor_kw": kw, "phase": "3",
                    "hz": hz, "rpm": rpm, "max_torque_nm": mx,
                    "rated_torque_nm": "" if rated is None else rated,
                    "torque_source": SOURCE, "note": "",
                })
        r += 3

    # 같은 문서 Table 1 시트의 MAX와 대조
    t1 = wb["Table 1"]
    t1_max = {}
    for rr in range(7, t1.max_row + 1):
        code = t1[f"A{rr}"].value
        if not code:
            continue
        for c in NM_COLS:
            v = num(t1[f"{c}{rr}"].value)
            if v is not None:
                t1_max[(str(code).strip(), c)] = v
    mismatch = []
    for row in rows:
        c = next(k for k, (a, b) in rpm_pairs.items() if row["rpm"] in (a, b))
        v = t1_max.get((row["revg_code"], c))
        if v != row["max_torque_nm"]:
            mismatch.append((row["revg_code"], row["rpm"], row["max_torque_nm"], v))

    def fmt(x):
        return ("%g" % x) if isinstance(x, float) else x

    with OUT.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        for row in rows:
            w.writerow({k: fmt(v) for k, v in row.items()})
    print(f"{title} | {rev}")
    print(f"rows={len(rows)} models={sorted({r['model'] for r in rows})} -> {OUT}")
    print("Table 1 vs Table 1 (2) MAX 불일치:", mismatch or "없음")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SRC)
