"""에스제이브이 수원 EPC(버터플라이 15대, MA + 삼보 웜기어)의 NOAH 최종 선정을 인수 시험 자료로 뽑는다 (3단계, 원본은 읽기만).

원본(볼트): `1_Projects\\수원 EPC\\에스제이브이\\에스제이브이_수원 EPC_발주 정리_1125.xlsx` 시트 `에스제이브이 수원 EPC_ITEM LIST`
(12–13행 머리글, 15행부터 태그). 이 파일은 정의 이름이 깨져 있어(#N/A 인쇄 제목) 이름 읽기를 건너뛰고 연다.
전원 440 VAC 3상 60 Hz, 비방폭 IP68, 사이드 핸들 (같은 파일 Summary·Price table 주석). 가격은 옮기지 않는다.

    python -X utf8 tools/extract_sjv_fixture.py   → tests/fixtures/sjv_worm.csv
"""

from __future__ import annotations

import csv
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.reader import workbook as _wb

ROOT = Path(__file__).resolve().parents[1]
SOURCE = Path(r"C:\rotork-work\1_Projects\수원 EPC\에스제이브이\에스제이브이_수원 EPC_발주 정리_1125.xlsx")
SHEET = "에스제이브이 수원 EPC_ITEM LIST"
OUT = ROOT / "tests" / "fixtures" / "sjv_worm.csv"

# 13행 머리글 순서 (0부터): 1 TAG · 2 Type · 3 Class · 4 Size · 5 Torque · 6 기존 시간 · 7 변경 시간 · 8 MODE · 9 Model · 10 kW ·
# 11 RPM · 14 Actuator torque · 15 Setting % · 17 Gear type · 18 Gear model · 19 Ratio · 20 Final op time · 21 MA
FIELDS = {"tag": 1, "valve_type": 2, "class": 3, "size_dn": 4, "torque_nm": 5, "time_original": 6, "time_changed": 7,
          "mode": 8, "noah_model": 9, "noah_kw": 10, "noah_rpm": 11, "noah_setting": 15, "noah_gearbox": 18,
          "noah_time_s": 20}


def main() -> int:
    original = _wb.WorkbookParser.assign_names
    _wb.WorkbookParser.assign_names = lambda self: None  # 깨진 정의 이름을 건너뛴다 (읽기만)
    try:
        wb = load_workbook(SOURCE, read_only=True, data_only=True)
    finally:
        _wb.WorkbookParser.assign_names = original
    rows = []
    for r in wb[SHEET].iter_rows(min_row=15, values_only=True):
        if not r[1]:
            break
        rows.append({k: (str(r[i]).strip() if isinstance(r[i], str) else r[i]) for k, i in FIELDS.items()})
    wb.close()
    with open(OUT, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(FIELDS))
        w.writeheader()
        w.writerows(rows)
    print(f"{len(rows)}줄 → {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
