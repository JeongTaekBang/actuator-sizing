"""시험 도우미 — 태그와 점검 문맥을 짧게 만든다. 값은 원래 단위(N·m, kg·m, kgf, mm)로 받는다."""
from __future__ import annotations

import csv
import json
from pathlib import Path

from sizing.domain.checks import CheckContext
from sizing.domain.drive import DirectDrive
from sizing.domain.project import (POLICY_UNSPECIFIED, Decision, ExReq, Motion, OpTimeReq, PowerSupply, Requirement,
                                   Stem, Valve, ValveTag, parse_control)
from sizing.domain.quantity import Thrust, Torque

ROOT = Path(__file__).resolve().parents[1]
FIX = ROOT / "tests" / "fixtures"


def read_rows(path: Path) -> list[dict]:
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def find(catalog, label: str, hz: int = 60):
    """표의 한 행을 라벨로 찾는다: 'NA028', 'SA005L PCU', 'MA02 1.5kW 19rpm' (MA는 hz도 맞춘다)."""
    hits = [a for a in catalog.part_turn if a.label == label]
    hits += [a for a in catalog.multi_turn if a.label == label and a.hz == hz]
    assert len(hits) == 1, f"'{label}' ({hz} Hz): {len(hits)}행"
    return hits[0]


def pt_tag(torque_nm, *, valve="BALL", flange=None, stem_type=None, stem_mm=None, angle=90.0, op_time=None,
           mode="ON-OFF", power=None, ip=None, ex=None, fail="NONE", control=None, mast_nm=None,
           ambient=(None, None), selected=None, tag="T-1") -> ValveTag:
    v = Valve(valve, Motion.PART_TURN, "", "", flange, Stem(stem_type, stem_mm), angle_deg=angle)
    req = Requirement(Torque(torque_nm) if torque_nm is not None else None, None, OpTimeReq.parse(op_time), mode,
                      PowerSupply.parse(power), ip, ExReq.parse(ex), ambient[0], ambient[1], parse_control(control),
                      fail, Torque(mast_nm) if mast_nm else None)
    return ValveTag(2, "Part-turn", tag, 1, v, req, Decision(selected))


def mt_tag(torque_kgm, *, valve="GATE", thrust_kgf=None, lift_mm=None, pitch_mm=None, starts=1, turns=None,
           stem_mm=None, rising=True, flange=None, op_time=None, mode="ON-OFF", power=None, ex=None, fail="NONE",
           control=None, mast_kgm=None, selected=None, tag="T-1") -> ValveTag:
    stem = Stem("THREAD", stem_mm, None, pitch_mm, starts, rising)
    v = Valve(valve, Motion.MULTI_TURN, "", "", flange, stem, lift_mm, turns)
    req = Requirement(Torque.from_kgm(torque_kgm) if torque_kgm is not None else None,
                      Thrust.from_kgf(thrust_kgf) if thrust_kgf else None, OpTimeReq.parse(op_time), mode,
                      PowerSupply.parse(power), None, ExReq.parse(ex), None, None, parse_control(control), fail,
                      Torque.from_kgm(mast_kgm) if mast_kgm else None)
    return ValveTag(2, "Multi-turn", tag, 1, v, req, Decision(selected))


def context(catalog, tag: ValveTag, actuator, policy=POLICY_UNSPECIFIED, hz: int = 60) -> CheckContext:
    return CheckContext(tag, DirectDrive(actuator), policy, hz, catalog, tag.req.power)


def selection_sheet(path) -> dict[str, dict]:
    """결과 워크북 '선정' 시트 → 태그 → {열 이름: 값} (머리글 4행, 값 5행부터)."""
    import openpyxl
    ws = openpyxl.load_workbook(path)["선정"]
    header = [c.value for c in ws[4]]
    out = {}
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row[0] is None:
            continue
        rec = dict(zip(header, row))
        out[rec["Tag No"]] = rec
    return out


def fixture_settings(name: str) -> dict:
    """밸브 엑셀 fixture 옆의 일반 설정 JSON (part_turn_project.xlsx → part_turn_settings.json). 없으면 빈 dict."""
    p = FIX / (Path(name).stem.replace("_project", "").replace("_valves", "") + "_settings.json")
    return json.loads(p.read_text(encoding="utf-8-sig")) if p.exists() else {}


def load_fixture(name: str):
    """밸브 엑셀 fixture를 가져오기와 같은 길로 읽는다: 엑셀 줄 + (옛 워크북이면) Project 시트 + 옆의 설정 JSON."""
    from sizing.project_parse import default_settings, load_project
    from sizing.repository import ValveWorkbook
    imp = ValveWorkbook.read(FIX / name)
    settings = {**default_settings(), **imp.settings, **fixture_settings(name)}
    return load_project(settings, imp.records, imp.decisions)


# ---------------------------------------------------------------- 시험용 판매 DB (noah_data.db so_domestic의 일부 열)
SO_COLUMNS = ["SO_ID", "Line item", "PO receipt date", "Customer name", "Item name", "Item qty", "Sales Unit Price",
              "Status", "Order type", "Currency", "OS name"]
SALES = [
    ("SOD-2026-0001", "1", "2026-03-02 00:00:00", "주식회사 삼신", "NA028", "2", "470000", "출고 완료", "Product Sales", "KRW", "Noah NA"),
    ("SOD-2026-0002", "1", "2026-06-10 00:00:00", "(주)다른회사", "NA-028 (17*17mm)", "5", "455000", "출고 완료",
     "Product Sales", "KRW", "Noah NA"),
    ("SOD-2026-0003", "2", "2026-07-01 00:00:00", "지콘(주)", "NA028 + BFV 100A", "1", "900000", "미출고",
     "Product Sales", "KRW", "Noah NA"),                                                    # 밸브 포함 → 요약에서 뺀다
    ("SOD-2026-0004", "1", "2026-08-01 00:00:00", "취소한 곳", "NA028", "1", "300000", "Cancelled", "Product Sales", "KRW", "Noah NA"),
    ("SOD-2026-0005", "1", "2026-08-02 00:00:00", "보류한 곳", "NA028", "1", "300000", "Hold", "Product Sales", "KRW", "Noah NA"),
    ("SOD-2026-0006", "1", "2026-08-03 00:00:00", "서비스", "NA028", "1", "300000", "출고 완료", "Service", "KRW", "Noah NA"),
    ("SOD-2026-0007", "1", "2026-08-04 00:00:00", "잘못 적은 통화", "NA028", "1", "300000", "출고 완료", "Product Sales", "SA", "Noah NA"),
    ("SOD-2026-0008", "1", "2026-08-05 00:00:00", "단가 없음", "NA028", "1", "", "출고 완료", "Product Sales", "KRW", "Noah NA"),
    ("SOD-2026-0009", "1", "2026-09-01 00:00:00", "우리금속", "SA05X-DA", "3", "600000", "출고 완료", "Product Sales", "KRW", "SA"),
    ("SOD-2026-0010", "1", "2026-09-02 00:00:00", "우리금속", "MA01_0.2kW_34RPM", "4", "1500000", "출고 완료",
     "Product Sales", "KRW", "MA"),
    ("SOD-2026-0011", "1", "2026-09-03 00:00:00", "우리금속", "MA02/0.75kW/43RPM/ON-OFF/SBWG-04-1SM", "1", "2600000",
     "출고 완료", "Product Sales", "KRW", "MA"),                                         # 기어 포함
    ("SOD-2026-0012", "1", "2026-10-01 00:00:00", "  주식회사   삼신 ", "NA015", "1", "390000", "미출고", "Product Sales",
     "KRW", "Noah NA"),
    ("SOD-2026-0013", "1", "2026-10-02 00:00:00", "부품 고객", "부싱 별각 17*17 (NA015용)", "1", "20000", "출고 완료",
     "Product Sales", "KRW", "Electric Spares"),                                  # 스페어 → 뺀다
]


def make_sales_db(path: Path, rows=SALES, synced: str = "2026-11-30T08:00:44.876582") -> Path:
    """so_domestic·_sync_meta만 든 작은 SQLite (시험이 실제 noah_data.db에 기대지 않게)."""
    import sqlite3
    from contextlib import closing
    with closing(sqlite3.connect(path)) as con:
        con.execute("CREATE TABLE so_domestic (" + ", ".join(f'"{c}" TEXT' for c in SO_COLUMNS) + ")")
        con.executemany(f"INSERT INTO so_domestic VALUES ({', '.join('?' * len(SO_COLUMNS))})", rows)
        con.execute("CREATE TABLE _sync_meta (table_name TEXT, last_sync TEXT, row_count INTEGER)")
        con.execute("INSERT INTO _sync_meta VALUES ('so_domestic', ?, ?)", (synced, len(rows)))
        con.commit()
    return Path(path)
