"""에스제이브이 수원 EPC 견적(버터플라이 15대, MA + 삼보 웜기어)을 시험 입력으로 옮긴다 — 원본은 읽기만 한다.

원본 (볼트 C:\\rotork-work\\1_Projects\\수원 EPC\\에스제이브이):
- 견적\\Origin_세진밸브 확인 1R_0922.xlsm — 'Quotation'(원 견적), 'Quotation-1R 확인_0922 (2)'(1R, 열이 3칸 앞으로 당겨졌다)
- 에스제이브이_수원 EPC_발주 정리_1125.xlsx — 'ITEM LIST'(NOAH 최종 발주 정리)
만드는 것 (tests/fixtures):
- sjv_valves.xlsx: 밸브 데이터 양식(Part-turn 시트) 15줄 — Tag, Q'ty, Type, Size, Class, Torque (N.m), 작동시간(견적 기준 10~120),
  MODE, Remark(변경 요구 40~120). 가격 열은 옮기지 않는다.
- sjv_settings.json: 일반 설정 — 440V 3상 60Hz, IP68(발주 정리 Note), 계열 MA+웜기어, SF 1.0(견적 'Torque X1'), 토크 마진 10%
  (견적 '10% 토크 마진'), 설정 토크 단위 5%.
- sjv_noah.csv: 태그마다 NOAH 선정 — 최종(발주 정리)·1R·원 견적의 모델·kW·rpm·기어박스·설정 %와 원 견적의 액추에이터 토크
  칸(AB, 손으로 덮어쓴 칸 확인용). 원본 경로·시트·sha256을 함께 적는다.
사용: python -X utf8 tools/extract_sjv_fixture.py
"""
from __future__ import annotations

import csv
import hashlib
import json
import sys
import warnings
from pathlib import Path

import openpyxl
from openpyxl.reader import workbook as _wbr

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from sizing import workbook_schema as W  # noqa: E402
from tools.make_input_template import build, write_rows  # noqa: E402

SRC = Path(r"C:\rotork-work\1_Projects\수원 EPC\에스제이브이")
QUOTE = SRC / "견적" / "Origin_세진밸브 확인 1R_0922.xlsm"
ORDER = SRC / "에스제이브이_수원 EPC_발주 정리_1125.xlsx"
FIX = ROOT / "tests" / "fixtures"
ROWS = range(15, 30)
SETTINGS = {"customer": "에스제이브이", "subject": "수원 EPC 버터플라이 밸브 MOV", "power": "440V 3상 60Hz", "hz": 60,
            "ip": "IP68", "pt_families": "MA+WORM", "pt_sf": 1.0, "pt_margin": 10, "pt_step": 5}
CHANGED = "변경 요구 작동시간 40~120초 (NOAH 비고: 승인 도서 때 실제 설계 데이터로 다시 본다. 견적은 10~120초 기준)"


def _sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def _text(v) -> str:
    return " ".join(str(v).split()) if v is not None else ""


def _load(p: Path):
    warnings.filterwarnings("ignore")
    _wbr.WorkbookParser.assign_names = lambda self: None       # 발주 정리 파일의 깨진 인쇄 제목 이름(#N/A)을 건너뛴다
    return openpyxl.load_workbook(p, data_only=True, read_only=True)


def main() -> int:
    q = _load(QUOTE)
    orig, r1 = q["Quotation"], q["Quotation-1R 확인_0922 (2)"]
    order = _load(ORDER)["에스제이브이 수원 EPC_ITEM LIST"]

    o = {r: {c: orig[f"{c}{r}"].value for c in ("B", "C", "D", "E", "O", "Q", "R", "S", "W", "X", "Y", "AB", "AC", "AF")}
         for r in ROWS}
    one = {r: {c: r1[f"{c}{r}"].value for c in ("B", "T", "U", "V", "Z", "AC")} for r in ROWS}
    fin = {r: {c: order[f"{c}{r}"].value for c in ("B", "J", "K", "L", "P", "S")} for r in ROWS}

    lines, noah = [], []
    for r in ROWS:
        v, a, f = o[r], one[r], fin[r]
        tag = _text(v["B"])
        assert tag == _text(a["B"]) == _text(f["B"]), (r, tag, a["B"], f["B"])
        lines.append({"tag": tag, "qty": 1, "type": _text(v["C"]), "size": _text(v["E"]), "torque_nm": v["O"],
                      "op_time": _text(v["Q"]).replace(" ", ""), "mode": _text(v["S"]), "remark": CHANGED,
                      "class": _text(v["D"])})
        noah.append({
            "tag": tag, "quote_row": r, "torque_nm": v["O"], "mode": _text(v["S"]),
            "final_model": f["J"], "final_kw": f["K"], "final_rpm": f["L"], "final_gearbox": f["S"],
            "final_setting_pct": round(f["P"] * 100, 2),
            "r1_model": a["T"], "r1_kw": a["U"], "r1_rpm": a["V"], "r1_gearbox": a["AC"],
            "r1_setting_pct": round(a["Z"] * 100, 2),
            "orig_model": v["W"], "orig_kw": v["X"], "orig_rpm": v["Y"], "orig_gearbox": v["AF"],
            "orig_setting_pct": round(v["AC"] * 100, 2), "orig_actuator_torque_nm": v["AB"],
            "op_time_changed": _text(v["R"]).replace(" ", ""),
        })
    wb = build({"PT": W.TEMPLATE["PT"] + ("class",), "MT": W.TEMPLATE["MT"]})
    write_rows(wb, "PT", lines)
    wb.save(FIX / "sjv_valves.xlsx")
    (FIX / "sjv_settings.json").write_text(json.dumps(SETTINGS, ensure_ascii=False, indent=1) + "\n", encoding="utf-8")
    src = f"{QUOTE.name} sha256 {_sha(QUOTE)[:12]} / {ORDER.name} sha256 {_sha(ORDER)[:12]}"
    with (FIX / "sjv_noah.csv").open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=list(noah[0]) + ["source"], lineterminator="\n")
        w.writeheader()
        for row in noah:
            w.writerow({**row, "source": "최종 = 발주 정리 1125 ITEM LIST, 1R = Quotation-1R 확인_0922 (2), "
                                         f"원 견적 = Quotation ({src})"})
    print(f"{len(lines)}줄 → {FIX / 'sjv_valves.xlsx'}, sjv_settings.json, sjv_noah.csv")
    return 0


if __name__ == "__main__":
    sys.exit(main())
