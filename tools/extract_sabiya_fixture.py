r"""삼신 SABIYA2 MOV(NOAH 수주 L252016, 2025-11-05)의 NOAH 최종 선정을 인수 시험 자료로 뽑는다 (4단계, 원본은 읽기만).

원본: `<NOAH>\Archived\3PST\야탑 미팅-20251216\111\참고\L252016_삼신_SABIYA_1105.xlsx`
- 시트 `ITEM LIST` = NOAH ACTUATOR SELECTION DATA SHEET (NOAH 25-168, R18 ASDS 변경). 12–13행 머리글, 15행부터 46줄.
- 같은 파일 `Summary`(수주 물량 92대)와 `수주서`가 이 선정과 같다. 조건(Summary 주석): AC 415 V 3상 50 Hz,
  비방폭 IP68, "토크 추가 마진 적용 안함", 작동시간 2" 이하 인칭 15~25초 · 그 외 10~120초.
- 밸브 값은 SF 넣기 전 값(Thrust kgf · Torque kg·m)을 옮긴다. NOAH 표는 둘 다 × 1.5를 했다. 가격은 옮기지 않는다.

    python -X utf8 tools/extract_sabiya_fixture.py   → tests/fixtures/sabiya_ma.csv
"""

from __future__ import annotations

import csv
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

ROOT = Path(__file__).resolve().parents[1]
SOURCE = Path(r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION\Archived\3PST"
              r"\야탑 미팅-20251216\111\참고\L252016_삼신_SABIYA_1105.xlsx")
SHEET = "ITEM LIST"
FIRST_ROW = 15
OUT = ROOT / "tests" / "fixtures" / "sabiya_ma.csv"

# 12–13행 머리글 (열 문자)
FIELDS = {"ser_no": "A", "tag": "B", "valve_type": "D", "class": "E", "size": "F", "lift_mm": "G", "stem_dia_mm": "J",
          "thread": "K", "pitch_mm": "L", "start": "M", "thrust_kgf": "O", "torque_kgm": "P", "required_time": "T",
          "mode": "U", "noah_model": "Y", "noah_kw": "Z", "noah_rpm": "AA", "noah_turns": "AB", "noah_time_s": "AC",
          "noah_torque_kgm": "AD", "noah_setting": "AE", "noah_gear_type": "AG", "noah_gearbox": "AH", "noah_ratio": "AI",
          "noah_final_time_s": "AJ", "noah_ma": "AK"}


def main() -> int:
    wb = load_workbook(SOURCE, read_only=True, data_only=True)
    idx = {k: column_index_from_string(c) - 1 for k, c in FIELDS.items()}
    rows = []
    for r in wb[SHEET].iter_rows(min_row=FIRST_ROW, max_col=max(idx.values()) + 1, values_only=True):
        if r[idx["ser_no"]] in (None, ""):
            break
        rows.append({k: (str(r[i]).strip() if isinstance(r[i], str) else r[i]) for k, i in idx.items()})
    wb.close()
    with open(OUT, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(FIELDS))
        w.writeheader()
        w.writerows(rows)
    print(f"{len(rows)}줄 → {OUT}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
