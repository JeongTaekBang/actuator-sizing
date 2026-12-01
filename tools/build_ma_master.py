"""MA 값을 원문서에서 master/configuration.xlsx로 옮긴다 (2단계, 처음 한 번).

- ActuatorSpeeds: Rev G 토크 상향표 엑셀(`Table 1 (2)`)을 기계로 읽는다. `Table 1`의 MAX 값과 칸마다 맞는지 확인한다.
  같은 칸(회전수 쌍)의 토크는 50 Hz·60 Hz에 같이 쓰인다(표 머리 "50 / 60").
- Sources · ActuatorRanges: 이 파일에 적은 값.
- PDF 표(카탈로그)는 두 번 옮겨 적어 대조한 기록 `master/sources/*.csv`에서 읽는다.

값이 이미 있는 시트는 덮어쓰지 않는다(사용자가 고친 원본을 지우지 않기 위해서다). 다시 만들려면 --force.

    python -X utf8 tools/build_ma_master.py [--force]
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from sizing.master.writer import write_rows  # noqa: E402

NOAH = Path(r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION")
MEETING = NOAH / "Archived" / "3PST" / "야탑 미팅-20251216" / "111"
REVG = MEETING / "24.08.19_MA Series 토크상향 테이블(제출용).xlsx"
MASTER = ROOT / "master" / "configuration.xlsx"

SOURCES = [
    {"source_id": "MA-KR-2025", "title": "NOAH MA Series Catalogue (Korean) 저용량", "kind": "catalogue",
     "path": str(MEETING / "참고" / "MA Series Catalogue (Korean)_저용량.pdf"), "date": "2025-02-28",
     "note": "PDF 텍스트 층이 깨져 쪽 이미지로 읽는다. PDF p.4 = 인쇄 06–07쪽(표준 사양·토크 테이블)"},
    {"source_id": "REVG-2024", "title": "MA Series 토크상향 테이블 (제출용) Rev G", "kind": "table",
     "path": str(REVG), "date": "2024-08-19",
     "note": "시트 Table 1(MAX)·Table 1 (2)(MAX·RATED·ft-lbf). MA 카탈로그 2025 토크표와 같다"},
    {"source_id": "GECK-A", "title": "GECK-Ver.A 종합 카탈로그 (국)", "kind": "catalogue",
     "path": str(MEETING / "참고" / "GECK-Ver.A_종합 카탈로그 (국).pdf"), "date": None,
     "note": "MA p.6–9, MS p.11. p.6 토크표는 Rev G 이전 판(회전수 격자가 다르다)"},
    {"source_id": "NOAH-BACK-2024", "title": "NOAH 견적 워크북 BACK DATA (TORQUE · 기어박스 · 가격)", "kind": "quote",
     "path": r"C:\rotork-work\1_Projects\수원 EPC\에스제이브이\견적\Origin_세진밸브 확인 1R_0922.xlsm", "date": "2024-02-15",
     "note": "볼트 사본, 읽기만. 시트 TORQUE BACK DATA · 기어박스 BACK DATA · 가격 BACK DATA"},
    {"source_id": "ISG-2026", "title": "Rotork Inside Sales Guide for Electric Powered Actuators PUB000-120-00 Issue 01/26",
     "kind": "guide", "path": r"C:\rotork-work\Attachments\PUB000-120-00_0126 Rotork Inside Sales Guide for Electric Powered Actuators.pdf",
     "date": "2026-01", "note": "사이징 규칙 근거. Appendix 4 = AX2009 RQM (docs/rqm.md)"},
    {"source_id": "SST-2026-12", "title": "Rotork Sizing & Selection (sst.rotork.com) 화면·HAR", "kind": "sst",
     "path": "https://sst.rotork.com/electric-standard-sizing", "date": "2026-12-01", "note": "docs/sst.md"},
]

RANGES = [
    {"range": "MA", "name_external": "Noah MA", "turn_type": "Multi-turn",
     "description": "NOAH 다회전 전동 액추에이터 MA01–MA06 (Rev G 코드 MA001–MA022)", "source": "MA-KR-2025 p.4"},
]

PAIR = re.compile(r"^\s*([\d.]+)\s*/\s*([\d.]+)\s*$")


def _num(v):
    if v is None or (isinstance(v, str) and not v.strip()):
        return None
    return float(v)


def read_revg(path: Path = REVG) -> list[dict]:
    """Rev G 표를 ActuatorSpeeds 행으로 바꾼다. 값이 없는 칸(0 또는 빈 칸)은 그 속도가 없다는 뜻이라 행을 만들지 않는다."""
    wb = load_workbook(path, read_only=True, data_only=True)
    grid = [list(r) for r in wb["Table 1 (2)"].iter_rows(values_only=True)]
    check = [list(r) for r in wb["Table 1"].iter_rows(values_only=True)]
    wb.close()
    rpm_row = next(i for i, r in enumerate(grid) if r[2] == "RPM")
    unit_row = rpm_row + 1
    pairs = {j: tuple(float(x) for x in PAIR.match(str(v)).groups())
             for j, v in enumerate(grid[rpm_row]) if v and PAIR.match(str(v))}
    assert all(grid[unit_row][j] == "Nm" for j in pairs), "회전수 쌍 아래 단위가 Nm가 아니다"
    max_by_code = {}
    for r in check:
        if len(r) > 3 and r[3] == "MAX Torque":
            max_by_code[r[0]] = r
    rows: list[dict] = []
    model = None
    i = unit_row + 1
    while i < len(grid):
        r = grid[i]
        if len(r) > 3 and r[3] == "MAX Torque":
            code, model = r[0], (r[1] or model)
            kw = float(r[2])
            rated = grid[i + 1]
            assert rated[3] == "RATED Torque", f"{code}: RATED 행이 MAX 다음에 없다"
            for j, (rpm50, rpm60) in pairs.items():
                mx = _num(r[j])
                if not mx:
                    continue
                other = _num(max_by_code[code][j]) if j < len(max_by_code[code]) else None
                assert other == mx, f"{code} 열 {j}: Table 1 {other} ≠ Table 1 (2) {mx}"
                rt = _num(rated[j])
                for hz, rpm in (("50", rpm50), ("60", rpm60)):
                    rows.append({
                        "size": model, "phase": "3", "motor_kw": kw, "frequency_hz": hz, "rpm": rpm,
                        "max_torque_nm": mx, "rated_torque_nm": rt if rt else None,
                        "torque_source": f"REVG-2024 Table 1 (2) {i + 1}행", "note": f"Rev G 코드 {code}",
                    })
            i += 3
            continue
        i += 1
    return rows


def _write(sheet: schema.Sheet, rows: list[dict], force: bool) -> None:
    current = read_workbook(MASTER, schema.CONFIGURATION).table(sheet.name)
    if current.rows and not force:
        print(f"값이 있어 건너뜀: {sheet.name} ({len(current.rows)}행) — 다시 쓰려면 --force")
        return
    write_rows(MASTER, sheet, rows)
    print(f"씀: {sheet.name} {len(rows)}행")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args(argv)
    _write(schema.SOURCES, SOURCES, args.force)
    _write(schema.ACTUATOR_RANGES, RANGES, args.force)
    _write(schema.ACTUATOR_SPEEDS, read_revg(), args.force)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
