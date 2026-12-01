"""part-turn 시험 입력(tests/fixtures/part_turn_project.xlsx + part_turn_settings.json)을 정답 CSV에서 만든다.

원본은 tests/fixtures/part_turn_golden.csv 하나다(볼트 케이스 노트의 실선정 사례와 반례). 이 도구는 그 CSV를
밸브 데이터 양식(Part-turn 시트)으로 옮길 뿐 값을 바꾸지 않는다. 사례마다 다른 전원·방폭·IP는 구성 열
(전원·방폭·IP)에 적는다(화면 '구성' 열과 같다).
- 일반 설정(part_turn_settings.json): Part-turn SF 1.3. 정답 CSV에서 SF가 빈 두 건(MRC UK KITZ, Flomatic 24in)은
  SF 1.3이 된다. 두 건 모두 결과는 같다. MRC UK는 NA019가 플랜지(F07·F10)로 빠지고, 24in은 SF 없이도
  NA350 3,500 N·m를 넘는다. tests/test_size_cli.py가 이 입력의 선정과 벤치마크(메모리 경로)의 선정이 같은지 본다.
- 정답 CSV에 SA 실선정 사례는 없다. SA 규칙은 tests/test_checks.py가 본다.

사용: python -X utf8 tools/make_part_turn_fixture.py
"""
from __future__ import annotations

import argparse
import csv
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from sizing import workbook_schema as W  # noqa: E402
from tools.make_input_template import build, write_rows  # noqa: E402

GOLDEN = ROOT / "tests" / "fixtures" / "part_turn_golden.csv"
OUT = ROOT / "tests" / "fixtures" / "part_turn_project.xlsx"      # 일반 설정은 옆의 part_turn_settings.json
SETTINGS ={"customer": "(벤치마크) part-turn 정답 사례", "subject": "part_turn_golden.csv", "quote_ref": "벤치마크",
            "hz": 60, "pt_sf": 1.3}
NUMERIC = {"torque_nm", "stem_mm"}
COLUMNS = {"PT": W.TEMPLATE["PT"] + ("power", "ex", "ip"), "MT": W.TEMPLATE["MT"]}


def rows_from_golden(path: Path = GOLDEN) -> list[dict]:
    """정답 CSV 한 줄 → Part-turn 시트 한 줄 (내부 이름 → 값)."""
    with path.open(encoding="utf-8-sig", newline="") as f:
        golden = list(csv.DictReader(f))
    out = []
    for g in golden:
        remark = f"{g['kind']}: {g['source']}"
        if not g["sf"]:
            remark += f" / 정답 CSV는 SF 빈 칸, 일반 설정은 Part-turn SF {SETTINGS['pt_sf']}"
        row = {
            "tag": g["case"], "type": g["valve_type"], "size": g["size"], "torque_nm": g["torque_nm"],
            "op_time": g["op_time"], "mode": g["mode"], "flange": g["flange"], "stem_type": g["stem_type"],
            "stem_mm": g["stem_mm"], "fail": g["fail"], "qty": 1, "power": g["power"], "ex": g["ex"], "ip": g["ip"],
            "remark": remark,
        }
        out.append({k: (float(v) if k in NUMERIC and v != "" else v) for k, v in row.items() if v != ""})
    return out


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="part-turn 시험 입력 만들기")
    ap.add_argument("--out", type=Path, default=OUT)
    a = ap.parse_args(argv)
    wb = build(COLUMNS)
    rows = rows_from_golden()
    write_rows(wb, "PT", rows)
    a.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(a.out)
    settings_out = a.out.with_name(a.out.stem.replace("_project", "") + "_settings.json")
    settings_out.write_text(json.dumps(SETTINGS, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    print(f"{len(rows)}줄 → {a.out}, 일반 설정 → {settings_out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
