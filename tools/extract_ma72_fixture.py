"""견적서 양식-2(NOAH 25-2633, Nairyah BOP MOV)의 72개 태그를 벤치마크 고정 데이터로 뽑는다.

- tests/fixtures/ma72_input.csv   : 입력 열 (프로젝트 워크북 Multi-turn 시트와 같은 머리글)
- tests/fixtures/ma72_expected.csv: NOAH 실선정 (Model, kW, RPM, turns, 작동시간, 토크 kg·m, 설정 %)
원본은 읽기만 한다. 한 번 뽑아 두면 테스트가 원본 파일에 기대지 않는다.

사용: python -X utf8 tools/extract_ma72_fixture.py [양식-2 경로]
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from sizing import workbook_schema as W  # noqa: E402

DEFAULT_SRC = Path(
    r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION"
    r"\Archived\3PST\노아 견적서 양식\견적서 양식-2.xlsm"
)
OUT = ROOT / "tests" / "fixtures"
# 양식-2 Quotation 시트 열 → 입력 내부 이름
COLS = {"A": "ser", "B": "tag", "C": "pattern", "D": "type", "E": "class", "F": "size", "G": "lift", "H": "dp",
        "I": "temp", "J": "stem_dia", "K": "threads", "L": "pitch", "M": "start", "N": "rising", "O": "thrust_kgf",
        "P": "torque_kgm", "S": "op_time", "T": "mode", "AC": "qty"}


def main(src: Path) -> None:
    ws = openpyxl.load_workbook(src, data_only=True)["Quotation"]
    label = {k: h for h, k in W.MT_COLUMNS}
    inputs, expected = [], []
    for r in range(14, 86):
        row = {}
        for col, key in COLS.items():
            v = ws[f"{col}{r}"].value
            if isinstance(v, str):
                v = " ".join(v.split())
            row[label[key]] = "" if v is None else v
        inputs.append(row)
        expected.append({
            "Tag No": row["Tag No"], "row": r, "model": ws[f"U{r}"].value, "motor_kw": ws[f"V{r}"].value,
            "rpm": ws[f"W{r}"].value, "turns": round(ws[f"X{r}"].value, 4), "op_time_s": round(ws[f"Y{r}"].value, 3),
            "torque_kgm": round(ws[f"Z{r}"].value, 4), "setting_pct": round(ws[f"AA{r}"].value * 100),
            "source": "견적서 양식-2.xlsm Quotation (NOAH 25-2633)",
        })
    OUT.mkdir(parents=True, exist_ok=True)
    with (OUT / "ma72_input.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=[label[k] for k in COLS.values()])
        w.writeheader()
        w.writerows(inputs)
    with (OUT / "ma72_expected.csv").open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(expected[0].keys()))
        w.writeheader()
        w.writerows(expected)
    print(f"{len(inputs)} tags -> {OUT}")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SRC)
