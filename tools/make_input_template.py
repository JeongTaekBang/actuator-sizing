"""밸브 데이터 입력 빈 양식(templates/valve_input.xlsx)을 만든다.

엑셀은 밸브 데이터를 들여오는 데만 쓴다(2026-12-01 사용자 결정). 양식에는 Part-turn·Multi-turn 시트의 필수 열
(workbook_schema.TEMPLATE)과 설명 시트만 둔다. 전원·SF·계열 같은 설정은 화면의 [1 일반 설정]에서 정한다.
열 정의는 sizing/workbook_schema.py 한 곳에서 가져온다. 양식을 고치려면 그 파일을 고치고 이 도구를 다시 돈다.
사용: python -X utf8 tools/make_input_template.py [--out 경로]
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path
from typing import Mapping, Sequence

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from sizing import palette  # noqa: E402
from sizing import workbook_schema as W  # noqa: E402

OUT = ROOT / "templates" / "valve_input.xlsx"


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def build(columns: Mapping[str, Sequence[str]] | None = None) -> openpyxl.Workbook:
    """빈 양식. columns: 종류(PT·MT) → 내부 이름 목록(기본 W.TEMPLATE). fixture 도구가 선택 열을 더할 때 쓴다."""
    columns = columns or W.TEMPLATE
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for kind in ("PT", "MT"):
        header = dict((k, h) for h, k in W.COLUMNS[kind])
        keys = [k for k in columns[kind] if k in header]
        s = wb.create_sheet(W.SHEET_OF_KIND[kind])
        for i, key in enumerate(keys, 1):
            h = header[key]
            c = s.cell(1, i, h)
            c.font = Font(bold=True)
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.fill = fill(palette.HEADER_INPUT)
            s.column_dimensions[get_column_letter(i)].width = 13 if len(h) < 14 else 17
        s.row_dimensions[1].height = 45
        s.freeze_panes = "B2"

        def add_list(key, choices):
            if key not in keys:
                return
            dv = DataValidation(type="list", formula1='"' + ",".join(x or " " for x in choices) + '"', allow_blank=True)
            s.add_data_validation(dv)
            col = get_column_letter(keys.index(key) + 1)
            dv.add(f"{col}2:{col}1000")
        add_list("mode", W.MODE_CHOICES)
        add_list("stem_type", W.STEM_TYPES)
        add_list("fail", [x for x in W.FAIL_CHOICES if x])

    g = wb.create_sheet("설명")
    optional = {kind: [h for h, k in W.COLUMNS[kind] if k not in W.TEMPLATE[kind]] for kind in ("PT", "MT")}
    lines = [
        "밸브 데이터 입력 양식 — Part-turn·Multi-turn 시트에 밸브 데이터만 적는다. 화면(run_app.bat)의 [2 밸브 입력]에서 가져온다.",
        "시트가 분류한다: Part-turn 시트 = 90° 밸브(Ball·Butterfly·Plug), Multi-turn 시트 = 나사 스템 밸브(Gate·Globe).",
        "전원·주파수·IP·방폭·SF·마진·액추에이터 계열은 화면 [1 일반 설정]에서 정한다. 줄마다 다르면 화면의 '구성' 열에 적는다.",
        "Part-turn 토크는 N·m로 적는다. Multi-turn은 견적서 양식-2와 같이 Torque kg·m, Thrust kgf로 적는다.",
        "요구 작동시간: '< 15'(상한), '30'(목표, ± 허용범위), '20~40'(범위).",
        "MODE: ON-OFF / INCHING / MODULATING. Fail Action: 비우면 요구 없음, LAST / F/C / F/O.",
        "꼭 있어야 하는 머리글은 Tag No와 토크 열이다. 열 순서는 바꿔도 된다(머리글로 찾는다).",
        "선택 열 — 아래 머리글을 그대로 덧붙이면 읽는다.",
        "  Part-turn: " + ", ".join(optional["PT"]),
        "  Multi-turn: " + ", ".join(optional["MT"]),
        "도구는 이 엑셀을 다시 쓰지 않는다. 고른 모델·단가는 프로젝트 파일에 남고, 결과 워크북은 화면에서 받는다.",
    ]
    for i, line in enumerate(lines, 1):
        g.cell(i, 1, line)
    g.column_dimensions["A"].width = 130
    return wb


def write_rows(wb: openpyxl.Workbook, kind: str, rows: Sequence[Mapping]) -> None:
    """시트에 줄을 채운다. 줄은 {내부 이름: 값}. 머리글로 열을 찾는다(fixture 도구·시험이 쓴다)."""
    ws = wb[W.SHEET_OF_KIND[kind]]
    header = [c.value for c in ws[1]]
    name = {k: h for h, k in W.COLUMNS[kind]}
    for r, row in enumerate(rows, start=2):
        for key, v in row.items():
            ws.cell(r, header.index(name[key]) + 1, v)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=OUT)
    a = ap.parse_args(argv)
    a.out.parent.mkdir(parents=True, exist_ok=True)
    build().save(a.out)
    print("저장:", a.out)


if __name__ == "__main__":
    main()
