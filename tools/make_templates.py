"""입력 양식 파일을 쓴다 — `templates/valve_input.xlsx`(빈 양식)와 `templates/example_batch.xlsx`(지어낸 예시 세 줄).

빈 양식은 `sizing.batch.template_bytes()` 그대로다(앱의 양식 받기 · `python -m sizing template`과 같다). 예시는 직결 · 웜 · 베벨이
한 번씩 나오게 지어낸 값이다 — 실주문 · 실견적 값이 아니다. 양식이 바뀌면 다시 돌려 두 파일을 같이 고친다(시험이 비교한다).

    python -X utf8 tools/make_templates.py
"""

from __future__ import annotations

import sys
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.batch import LINE_FILL, SETTINGS_SHEET, TEMPLATE_HEAD_ROW, VALVES_SHEET, template_bytes  # noqa: E402

TEMPLATES = ROOT / "templates"
BLANK, EXAMPLE = "valve_input.xlsx", "example_batch.xlsx"

# Settings 시트의 이름 → Value (견적 머리말 + 배치 공통 조건)
EXAMPLE_SETTINGS = {"Quote Number": "EXAMPLE", "Customer": "Example customer", "Description": "Invented lines — direct, worm, bevel",
                    "Voltage [V]": 380, "Frequency [Hz]": 60, "Time − [%]": 50, "Time + [%]": 50}
# 머리 이름 → 값. 첫 줄은 Turns를 비우고 Stroke length ÷ (Stem pitch × Stem starts)로 내게 했다(240 ÷ 6 = 40).
# MAST는 첫 줄에만 적었다 — 비워 둔 줄은 비교하지 않는다.
# Requires gearbox는 양식에 없는 열이다 — 그 줄만 다른 조건은 설정 이름으로 열을 더해 적는다.
EXAMPLE_LINES = (
    {"Valve tag": "EXAMPLE-1", "Quantity": 2, "Type": "Gate", "Size": "DN100", "Class": "150", "Valve required torque": 250,
     "Valve required thrust": 60, "MAST torque": 600, "MAST thrust": 150, "Coupling dimension": 30, "Stroke length": 240,
     "Stem pitch": 6, "Stem starts": 1, "Stroke time": 60},
    {"Valve tag": "EXAMPLE-2", "Quantity": 1, "Type": "Butterfly", "Size": "DN300", "Class": "150", "Turn type": "Part",
     "Valve required torque": 800, "Stroke time": 30},
    {"Valve tag": "EXAMPLE-3", "Quantity": 1, "Type": "Gate", "Size": "DN400", "Class": "600", "Valve required torque": 2500,
     "Valve required thrust": 300, "Coupling dimension": 60, "Turns": 80, "Stroke time": 180, "Requires gearbox": "Yes"},
)


def _plain(head: Any) -> str:
    """머리 글에서 단위 꼬리를 뗀 이름 — "Valve required torque [Nm]" → "Valve required torque"."""
    return str(head).partition("[")[0].strip()


def fill_valves(ws: Any, lines: list[dict[str, Any]] | tuple[dict[str, Any], ...]) -> None:
    """빈 양식의 시트 Valves에 값을 채운다. lines: 머리 이름 → 값. 양식에 없는 이름은 오른쪽에 열을 더한다. 이름에 단위를 적으면
    ("Valve required torque [kgf.m]" · "Voltage [V]") 머리 글이 그 이름이 된다 — 단위는 머리 글로 읽는다."""
    at = {_plain(c.value): c.column for c in ws[TEMPLATE_HEAD_ROW] if c.value is not None}
    for i, cells in enumerate(lines):
        for name, value in cells.items():
            if _plain(name) not in at:
                at[_plain(name)] = max(at.values()) + 1
                head = ws.cell(row=TEMPLATE_HEAD_ROW, column=at[_plain(name)], value=name)
                head.font, head.fill, head.alignment = Font(bold=True), LINE_FILL, Alignment(wrap_text=True, vertical="top")
                ws.column_dimensions[head.column_letter].width = 16.7
            elif "[" in name:
                ws.cell(row=TEMPLATE_HEAD_ROW, column=at[_plain(name)], value=name)
            ws.cell(row=TEMPLATE_HEAD_ROW + 1 + i, column=at[_plain(name)], value=value)


def example_bytes() -> bytes:
    wb = load_workbook(BytesIO(template_bytes()))
    fill_valves(wb[VALVES_SHEET], EXAMPLE_LINES)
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
