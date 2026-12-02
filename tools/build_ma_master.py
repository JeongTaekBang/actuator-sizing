"""MA 값을 원문서에서 master/configuration.xlsx로 옮긴다 (2단계, 처음 한 번).

- ActuatorSpeeds: Rev G 토크 상향표 엑셀(`Table 1 (2)`)을 기계로 읽는다. `Table 1`의 MAX 값과 칸마다 맞는지 확인한다.
  같은 칸(회전수 쌍)의 토크는 50 Hz·60 Hz에 같이 쓰인다(표 머리 "50 / 60").
- Sources · ActuatorRanges: 이 파일에 적은 값.
- PDF 표(카탈로그)는 두 번 옮겨 적어 대조한 기록 `master/sources/*.csv`에서 읽는다.

MA 행이 이미 있는 시트는 덮어쓰지 않는다(사용자가 고친 원본을 지우지 않기 위해서다). 다시 만들려면 --force.
--force여도 MA 행만 바꾼다 — 다른 계열(MS)·기어 행은 그대로 둔다(tools/master_rows.py).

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

from sizing.domain.values import NA  # noqa: E402
from sizing.master import schema  # noqa: E402
from tools.master_rows import current_rows, replace_owned, stop_v1_tool, upsert  # noqa: E402

NOAH = Path(r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION")
MEETING = NOAH / "Archived" / "3PST" / "야탑 미팅-20251216" / "111"
REVG = MEETING / "24.08.19_MA Series 토크상향 테이블(제출용).xlsx"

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


SRC = ROOT / "master" / "sources" / "ma_2025"
MA_SPEC = "MA-KR-2025 p.4"
MA_BASE = "MA-KR-2025 p.9 (= GECK-A p.7)"


def _csv(name: str) -> list[dict]:
    import csv
    with open(SRC / name, encoding="utf-8") as f:
        return list(csv.DictReader(f))


def actuators() -> list[dict]:
    flanges: dict[str, list[str]] = {}
    for r in _csv("ma_base_catalogue.csv"):
        flanges.setdefault(r["model"], []).append(r["flange_iso5210"])
    return [{"size": size, "range": "MA", "flanges": tuple(fl), "mount_source": MA_BASE,
             "duty_rating": "S2-15분 (ON-OFF), S4-35% 최대토크 대비 50% (MODULATING)", "enclosure_std": "IP68",
             "ambient_min_c": -20, "ambient_max_c": 70, "weight_kg": None, "spec_source": MA_SPEC,
             "note": "무게는 MA 카탈로그·GECK에 없다 (NOAH 기술)"} for size, fl in flanges.items()]


def couplings() -> list[dict]:
    rows = []
    # 표 열 순서: Non-Thrust 최대사이즈(Key) | 최대토크 | 트러스트 최대사이즈(Screw) | 최대 추력 → 최대토크는 Non-Thrust,
    # 최대 추력은 Thrust 베이스의 값으로 읽는다. Thrust 베이스의 토크 한도는 문서에 없다(빈 칸 = 미확인).
    for r in _csv("ma_base_catalogue.csv"):
        common = {"owner": r["model"], "flange": r["flange_iso5210"], "source": MA_BASE}
        rows.append({"coupling": f"{r['model']} {r['flange_iso5210']} THRUST", "coupling_type": "thrust",
                     "max_dim_mm": float(r["thrust_max_size_screw"]), "min_dim_mm": None, "key_or_thread": "Screw",
                     "max_torque_nm": None, "max_thrust_kn": float(r["max_thrust_kn"]),
                     "note": "Thrust 베이스 최대 토크는 문서에 없다 (NOAH 기술). 표의 최대토크 열은 Non-Thrust(Key) 옆 값이다. "
                             "단서: 양식-2(NOAH 25-2633)는 MA01 0.4kW 150 N·m·MA02 2.2kW 540 N·m를 Thrust 베이스로 골랐다",
                     **common})
        rows.append({"coupling": f"{r['model']} {r['flange_iso5210']} NON-THRUST", "coupling_type": "non-thrust",
                     "max_dim_mm": float(r["nonthrust_max_size_key"]), "min_dim_mm": None, "key_or_thread": "Key",
                     "max_torque_nm": float(r["max_torque_nm"]), "max_thrust_kn": "N/A",
                     "note": "최대토크는 표에서 Non-Thrust(Key) 바로 옆 열이다", **common})
    return rows


def handwheels() -> list[dict]:
    rows = []
    for r in _csv("ma_base_geck_handle.csv"):
        rows.append({"size": r["model"], "hw_type": "side", "standard": "Y", "ratio": float(r["side_handle_ratio"].split(":")[0]),
                     "diameter_mm": None, "source": "GECK-A p.7", "note": "사이드 핸들 = 표준(⊛). 지름은 문서에 없다"})
        if r["top_handle_ratio"] != "-":
            rows.append({"size": r["model"], "hw_type": "top", "standard": "N", "ratio": float(r["top_handle_ratio"].split(":")[0]),
                         "diameter_mm": None, "source": "GECK-A p.7; MA-KR-2025 p.4", "note": "MA01·02만 탑 핸들"})
    return rows


OPTIONS = [
    ("EXP", "enclosure", "내압방폭", "Ex d IIC T4 — S2 15분 정격", "GECK-A p.6"),
    ("PCU", "control", "비례제어 (PCU)", "입력 DC 4–20 mA 등에 비례해 위치 제어, 출력 4–20 mA. 최대 토크의 50% 미만으로 선정",
     "MA-KR-2025 p.6; GECK-A p.6"),
    ("CPT", "signal", "개도 발신 (CPT)", "현재 위치를 DC 4–20 mA로 출력", "MA-KR-2025 p.6; GECK-A p.6"),
    ("MODBUS", "fieldbus", "Modbus RTU", "Redundant line 옵션", "MA-KR-2025 p.7"),
    ("PROFIBUS", "fieldbus", "Profibus DP-V0", "Redundant line 옵션", "MA-KR-2025 p.7"),
    ("FF", "fieldbus", "Foundation Fieldbus", None, "MA-KR-2025 p.7"),
    ("HART", "fieldbus", "HART", None, "MA-KR-2025 p.7"),
    ("INCHING", "control", "인칭 (INCHING)", "가격표에만 있다 — 기능 설명은 문서에 없다", "NOAH-BACK-2024 가격 BACK DATA"),
    ("MECH-IND", "indicator", "기계식 개도계 (Mechanical Indicator)", None, "NOAH-BACK-2024 가격 BACK DATA"),
    ("TCB", "mechanical", "완충 베이스 (Thrust Compensation Base)",
     "스프링으로 축방향 하중을 상쇄. 권장: Globe 300 mm/min 이상, Gate 600 mm/min 이상", "MA-KR-2025 p.9"),
    ("LOW-40", "enclosure", "저온 −40 ℃", None, MA_SPEC),
    ("LOW-60", "enclosure", "저온 −60 ℃", None, MA_SPEC),
    ("HV600", "power", "고전압 500–600 VAC", None, MA_SPEC),
    ("EPOXY", "coating", "에폭시 도장", None, MA_SPEC),
    ("ENTRY-4", "other", "전선 인입구 4-PF1\" · 1-PF1 1/2\" (또는 NPT·M25 같은 꼴)", None, MA_SPEC + "; GECK-A p.7"),
]
CONDITIONS = {"EXP": "S2-15분 정격", "PCU": "최대 토크의 50% 미만으로 선정", "HV600": "500~600VAC",
              "TCB": "Globe 300 mm/min 이상, Gate 600 mm/min 이상 권장"}


def options() -> list[dict]:
    return [{"option": c, "group": g, "name_ko": n, "description": d, "source": s} for c, g, n, d, s in OPTIONS]


def availability(sizes: list[str]) -> list[dict]:
    return [{"size": size, "option": c, "available": "Y", "condition": CONDITIONS.get(c), "source": s,
             "note": "계열 전체에 적힌 옵션 — 크기별 제한은 문서에 없다"} for size in sizes for c, _g, _n, _d, s in OPTIONS]


def supplies() -> list[dict]:
    rows = []
    for v in (220, 230, 240, 380, 400, 415, 440, 460, 480):
        for hz in ("50", "60"):
            rows.append({"range": "MA", "voltage_v": v, "phase": "3", "frequency_hz": hz, "availability": "표준", "option": NA,
                         "source": MA_SPEC})
    for v in (500, 525, 550, 575, 600):
        for hz in ("50", "60"):
            rows.append({"range": "MA", "voltage_v": v, "phase": "3", "frequency_hz": hz, "availability": "옵션", "option": "HV600",
                         "source": MA_SPEC, "note": "카탈로그는 '500 ~ 600VAC' 범위로 적었다 — 사이 값을 행으로 나눴다 (HV600 옵션)"})
    return rows


ISO5210 = [("F05", 20, 10), ("F07", 40, 20), ("F10", 100, 40), ("F12", 250, 70), ("F14", 400, 100), ("F16", 700, 150),
           ("F25", 1200, 200), ("F30", 2500, 325), ("F35", 5000, 700), ("F40", 10000, 1100), ("F48", 20000, 2000),
           ("F60", 40000, 4000)]


def flanges() -> list[dict]:
    pcd = {r["flange_iso5210"]: (float(r["pcd"].lstrip("Ø")), r["tap"]) for r in _csv("ma_base_catalogue.csv")}
    return [{"standard": "ISO5210", "flange": f, "max_torque_nm": t, "max_thrust_kn": k,
             "pcd_mm": pcd.get(f, (None, None))[0], "bolts": pcd.get(f, (None, None))[1],
             "source": "ISG-2026 p.88" + ("; P.C.D·볼트 " + MA_BASE if f in pcd else "")} for f, t, k in ISO5210]


CONFLICTS = [
    {"sheet": "ActuatorSpeeds", "row_key": "*", "column": "max_torque_nm",
     "value_a": "Rev G 2024-08-19 = MA 카탈로그 2025 p.4 (189칸 같음)", "source_a": "REVG-2024; MA-KR-2025 p.4",
     "value_b": "회전수 격자(16.0/19.2 …)와 값이 다른 이전 판", "source_b": "GECK-A p.6", "status": "decided",
     "decided": "현행 문서(MA 카탈로그 2025-02-28 · Rev G)를 쓴다 — 문서 날짜 기준, 사용자 확인 2026-12-01"},
    {"sheet": "Actuators", "row_key": "*", "column": "duty_rating",
     "value_a": "S2-15분 (ON-OFF), S4-35% (MODULATING)", "source_a": MA_SPEC, "value_b": "S2 30분", "source_b": "GECK-A p.6",
     "status": "decided", "decided": "MA 카탈로그 2025를 쓴다 — 문서 날짜 기준, 사용자 확인 2026-12-01"},
    {"sheet": "PowerSupplies", "row_key": "MA|500|3|*", "column": "availability",
     "value_a": "옵션 (500~600VAC)", "source_a": MA_SPEC, "value_b": "표준 (220~500VAC), 옵션 525~600VAC", "source_b": "GECK-A p.6",
     "status": "decided", "decided": "MA 카탈로그 2025를 쓴다 — 문서 날짜 기준, 사용자 확인 2026-12-01"},
]


def _is_ma(*fields: str):
    """이 도구의 행: 계열이 MA이거나 크기·붙는 곳이 MA로 시작한다."""
    return lambda r: any(str(r.get(f) or "").startswith("MA") for f in fields)


OWNED = {  # 시트 → 이 도구의 행. 없으면 공유 시트(키로 바꾼다)
    "ActuatorRanges": _is_ma("range"), "ActuatorSpeeds": _is_ma("size"), "Actuators": _is_ma("size"),
    "Couplings": _is_ma("owner"), "ManualHandwheels": _is_ma("size"), "OptionAvailability": _is_ma("size"),
    "PowerSupplies": _is_ma("range"),
}


def _write(sheet: schema.Sheet, rows: list[dict], force: bool) -> None:
    owned = OWNED.get(sheet.name)
    current = [r for r in current_rows(sheet) if owned is None or owned(r)]
    if current and not force:
        print(f"값이 있어 건너뜀: {sheet.name} ({len(current)}행) — 다시 쓰려면 --force")
        return
    if owned is None:
        upsert(sheet, rows)
    else:
        replace_owned(sheet, rows, owned)


def main(argv: list[str] | None = None) -> int:
    stop_v1_tool("build_ma_master")
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args(argv)
    acts = actuators()
    _write(schema.SOURCES, SOURCES, args.force)
    _write(schema.ACTUATOR_RANGES, RANGES, args.force)
    _write(schema.ACTUATOR_SPEEDS, read_revg(), args.force)
    _write(schema.ACTUATORS, acts, args.force)
    _write(schema.COUPLINGS, couplings(), args.force)
    _write(schema.MANUAL_HANDWHEELS, handwheels(), args.force)
    _write(schema.OPTIONS, options(), args.force)
    _write(schema.OPTION_AVAILABILITY, availability([a["size"] for a in acts]), args.force)
    _write(schema.POWER_SUPPLIES, supplies(), args.force)
    _write(schema.FLANGES, flanges(), args.force)
    _write(schema.CONFLICTS, CONFLICTS, args.force)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
