"""입력 양식 파일을 쓴다 — `templates/sst_batch_input.xlsx`(빈 양식)와 `templates/example_batch.xlsx`(지어낸 예시 세 줄).

빈 양식은 `sizing.batch.template_bytes()` 그대로다(앱의 양식 받기 · `python -m sizing template`과 같다). 예시는 직결 · 웜 · 베벨이
한 번씩 나오게 지어낸 값이다 — 실주문 · 실견적 값이 아니다. 양식이 바뀌면 다시 돌려 두 파일을 같이 고친다(시험이 견준다).

    python -X utf8 tools/make_templates.py
"""

from __future__ import annotations

import sys
from io import BytesIO
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.batch import FIRST_ROW, SETTINGS_SHEET, SHEET, template_bytes  # noqa: E402

TEMPLATES = ROOT / "templates"
BLANK, EXAMPLE = "sst_batch_input.xlsx", "example_batch.xlsx"

EXAMPLE_HEADER = {"D2": "EXAMPLE", "I2": "Example customer", "I3": "Invented lines — direct, worm, bevel"}
EXAMPLE_SETTINGS = {"Voltage [V]": 380, "Frequency [Hz]": 60, "Time − [%]": 50, "Time + [%]": 50}
# 열 글자 → 값. BH = Turn type, BU = Requires gearbox (줄 설정 — 그 줄만 다른 조건)
EXAMPLE_LINES = (
    {"A": 1, "B": "EXAMPLE-1", "C": 2, "D": "Gate", "E": "DN100", "F": "150", "I": 250, "K": 60, "M": "Thrust Base - Threaded",
     "N": 30, "O": 40, "Q": 60},
    {"A": 2, "B": "EXAMPLE-2", "C": 1, "D": "Butterfly", "E": "DN300", "F": "150", "I": 800, "Q": 30, "BH": "Part"},
    {"A": 3, "B": "EXAMPLE-3", "C": 1, "D": "Gate", "E": "DN400", "F": "600", "I": 2500, "K": 300, "M": "Thrust Base - Threaded",
     "N": 60, "O": 80, "Q": 180, "BU": "Yes"},
)


def example_bytes() -> bytes:
    wb = load_workbook(BytesIO(template_bytes()))
    ws = wb[SHEET]
    for ref, value in EXAMPLE_HEADER.items():
        ws[ref] = value
    for i, cells in enumerate(EXAMPLE_LINES):
        for letter, value in cells.items():
            ws[f"{letter}{FIRST_ROW + i}"] = value
    st = wb[SETTINGS_SHEET]
    rows = {st[f"A{r}"].value: r for r in range(1, st.max_row + 1)}
    for label, value in EXAMPLE_SETTINGS.items():
        st[f"B{rows[label]}"] = value
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def main() -> int:
    TEMPLATES.mkdir(exist_ok=True)
    (TEMPLATES / BLANK).write_bytes(template_bytes())
    (TEMPLATES / EXAMPLE).write_bytes(example_bytes())
    print(f"{TEMPLATES / BLANK}\n{TEMPLATES / EXAMPLE}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
