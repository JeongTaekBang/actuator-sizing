"""NOAH 견적서 양식-2(Quotation 시트)의 MA 직결 선정을 인수 시험 자료로 뽑는다 (2단계, 원본은 읽기만).

원본: `<NOAH>\\Archived\\3PST\\노아 견적서 양식\\견적서 양식-2.xlsm` 시트 `Quotation`, 11–12행 머리글, 14행부터 태그.
가격·고객 정보는 옮기지 않는다. 밸브 입력과 NOAH가 고른 모델·kW·rpm·설정만 옮긴다.

    python -X utf8 tools/extract_form2_fixture.py   → tests/fixtures/form2_ma.csv
"""

from __future__ import annotations

import csv
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE = Path(r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION\Archived\3PST\노아 견적서 양식\견적서 양식-2.xlsm")
OUT = ROOT / "tests" / "fixtures" / "form2_ma.csv"

# 열 글자 → 이름 (12행 머리글)
COLUMNS = {
    "A": "ser_no", "B": "tag", "D": "valve_type", "E": "class", "F": "size_dn", "G": "lift_mm", "J": "stem_dia_mm",
    "L": "pitch_mm", "M": "start", "N": "rising_rotating", "O": "thrust_kgf", "P": "torque_kgm",
    "S": "required_time", "T": "mode", "U": "noah_model", "V": "noah_kw", "W": "noah_rpm", "X": "noah_turns",
    "Y": "noah_time_s", "Z": "noah_torque_kgm", "AA": "noah_setting",
}


def main() -> int:
    wb = load_workbook(SOURCE, read_only=True, data_only=True)
    ws = wb["Quotation"]
    letters = list(COLUMNS)
    idx = {k: i for i, k in enumerate(_letters_upto(max(letters, key=_col_index)))}
    rows = []
    for r in ws.iter_rows(min_row=14, values_only=True):
        if r[0] is None or not str(r[0]).strip():
            break
        rows.append({COLUMNS[k]: r[idx[k]] for k in letters})
    wb.close()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    with open(OUT, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(COLUMNS.values()))
        w.writeheader()
        w.writerows(rows)
    print(f"{len(rows)}줄 → {OUT}")
    return 0


def _col_index(letter: str) -> int:
    n = 0
    for ch in letter:
        n = n * 26 + ord(ch) - 64
    return n


def _letters_upto(last: str) -> list[str]:
    out = []
    for i in range(1, _col_index(last) + 1):
        s, n = "", i
        while n:
            n, rem = divmod(n - 1, 26)
            s = chr(65 + rem) + s
        out.append(s)
    return out


def parse_time(text: str) -> tuple[float | None, float | None]:
    """'< 30' → (None, 30), '20~40' → (20, 40), '30' → (30, 30)."""
    s = str(text or "").replace(" ", "")
    if not s:
        return None, None
    if s.startswith("<"):
        return None, float(s[1:])
    m = re.match(r"^([\d.]+)[~\-]([\d.]+)$", s)
    if m:
        return float(m.group(1)), float(m.group(2))
    return float(s), float(s)


if __name__ == "__main__":
    sys.exit(main())
