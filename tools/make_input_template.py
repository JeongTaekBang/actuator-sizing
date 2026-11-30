"""빈 프로젝트 워크북 양식(templates/project_input.xlsx)을 만든다.

열 정의는 sizing/workbook_schema.py 한 곳에서 가져온다. 양식을 고치려면 그 파일을 고치고 이 도구를 다시 돈다.
사용: python -X utf8 tools/make_input_template.py [--out 경로] [--fill-csv 입력.csv --sheet Multi-turn]
--fill-csv: 같은 머리글의 CSV를 시트에 채운다(벤치마크 fixture로 시험 워크북을 만들 때).
"""
from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from sizing import palette  # noqa: E402
from sizing import workbook_schema as W  # noqa: E402


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def build(project_values: dict | None = None) -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = W.SHEET_PROJECT
    ws.append(["항목", "값", "설명"])
    for c in ws[1]:
        c.font = Font(bold=True)
        c.fill = fill(palette.HEADER_INPUT)
    for label, key, default, help_ in W.PROJECT_FIELDS:
        v = (project_values or {}).get(key, default)
        ws.append([label, v if v != "" else None, help_])
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 70
    keys = [k for _l, k, _d, _h in W.PROJECT_FIELDS]
    for key, choices in (("mt_preset", W.PRESETS_MT), ("pt_preset", W.PRESETS_PT)):
        dv = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(f"B{keys.index(key) + 2}")

    for name, cols in ((W.SHEET_MT, W.MT_COLUMNS), (W.SHEET_PT, W.PT_COLUMNS)):
        s = wb.create_sheet(name)
        for i, (h, key) in enumerate(cols, 1):
            c = s.cell(1, i, h)
            c.font = Font(bold=True)
            c.alignment = Alignment(wrap_text=True, vertical="center")
            c.fill = fill(palette.HEADER_DECISION if h.startswith("[결정]") else palette.HEADER_INPUT)
            s.column_dimensions[get_column_letter(i)].width = 13 if len(h) < 14 else 16
        s.row_dimensions[1].height = 45
        s.freeze_panes = "C2"
        keys_ = [k for _h, k in cols]
        def add_list(key, choices):
            dv = DataValidation(type="list", formula1='"' + ",".join(x or " " for x in choices) + '"', allow_blank=True)
            s.add_data_validation(dv)
            col = get_column_letter(keys_.index(key) + 1)
            dv.add(f"{col}2:{col}1000")
        add_list("mode", W.MODE_CHOICES)
        if "stem_type" in keys_:
            add_list("stem_type", W.STEM_TYPES)
        if "fail" in keys_:
            add_list("fail", [x for x in W.FAIL_CHOICES if x])

    g = wb.create_sheet("설명")
    lines = [
        "프로젝트 워크북 — 입력 시트(Project, Multi-turn, Part-turn)를 채우고 size.py로 돌린다.",
        "도구는 입력 시트와 '[결정]' 열만 읽는다. 결과 시트(선정·검증·대안·빈 칸)는 매번 새로 쓴다.",
        "Multi-turn 시트의 앞 18열은 견적서 양식-2의 ACTUATOR SELECTION DATA SHEET 입력 칸과 같다 (kgf, kg·m).",
        "밸브 Type으로 part-turn·multi-turn이 갈린다: Ball·Butterfly·Plug → Part-turn, Gate·Globe → Multi-turn.",
        "요구 작동시간: '< 15'(상한), '30'(목표, ± 허용범위), '20~40'(범위).",
        "사이징 상수: 기본은 '미지정'(SF를 더하지 않는다, 전동 가이드 p.55). 'NOAH MOV 관행' = SF 1.5, 토크 마진 10%,",
        "  설정 토크 5% 올림, 작동시간 여유 10% (양식-2 72개 태그 재계산, 확인필요).",
        "부족 허용오차 (%): 기본 0(엄격). 넣으면 출력이 기준보다 그 비율 안으로 모자라도 ⚠ 확인필요로 받는다(0~5%).",
        "  NOAH는 1% 안쪽 부족을 받아 준 적이 있다(Flomatic NA028 실제 SF 1.29를 SF 1.3으로). 독립 검증도 같은 값을 쓴다.",
        "[결정] Selected Model: 대안 가운데 고를 때 '대안' 시트의 후보 이름을 그대로 적는다. 비우면 1순위.",
        "결과에는 ICO 원가가 들어 있다. 결과 시트를 고객에게 보내지 않는다.",
    ]
    for i, l in enumerate(lines, 1):
        g.cell(i, 1, l)
    g.column_dimensions["A"].width = 120
    return wb


def fill_from_csv(wb, csv_path: Path, sheet: str):
    ws = wb[sheet]
    header = [c.value for c in ws[1]]
    with csv_path.open(encoding="utf-8-sig", newline="") as f:
        for r, row in enumerate(csv.DictReader(f), start=2):
            for k, v in row.items():
                if k in header and v != "":
                    try:
                        val = float(v) if v.replace(".", "", 1).lstrip("-").isdigit() else v
                    except ValueError:
                        val = v
                    ws.cell(r, header.index(k) + 1, val)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", type=Path, default=ROOT / "templates" / "project_input.xlsx")
    ap.add_argument("--fill-csv", type=Path)
    ap.add_argument("--sheet", default=W.SHEET_MT)
    ap.add_argument("--set", nargs="*", default=[], help="Project 값: key=value")
    a = ap.parse_args(argv)
    values = dict(x.split("=", 1) for x in a.set)
    wb = build(values)
    if a.fill_csv:
        fill_from_csv(wb, a.fill_csv, a.sheet)
    a.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(a.out)
    print("저장:", a.out)


if __name__ == "__main__":
    main()
