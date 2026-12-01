"""MA·MS 가격을 NOAH 견적 워크북의 `가격 BACK DATA` 시트에서 master/prices.xlsx로 옮긴다 (2단계, 처음 한 번).

원본(볼트, 읽기만): `1_Projects\\수원 EPC\\에스제이브이\\견적\\Origin_세진밸브 확인 1R_0922.xlsm`, 시트 날짜 Feb_15_2024.
- 액추에이터: D열 모델 · E열 Motor Rating(kW) · F열 PRICE
- 옵션: D열 이름. INCHING은 가격이 E열(100,000)과 H열(120,000 = 1.2배)에 있다 — 100,000을 넣고 메모에 적는다.
  PCU · MODULATING은 F열 200,000(같은 값). Mechanical Indicator는 오른쪽 표(모델별).
- 기어박스: GEAR BOX 표의 삼보 웜(SBWG, 3단계)과 베벨(SB-V, 4단계). F열 원가와 "기어박스 20% UP" 배율(1.2).

값이 이미 있는 시트는 덮어쓰지 않는다. 다시 만들려면 --force. 한 시트만 다시 쓰려면 --only 시트이름.

    python -X utf8 tools/build_prices.py [--force] [--only GearboxPrices]
"""

from __future__ import annotations

import argparse
import hashlib
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from tools.master_rows import upsert  # noqa: E402

SOURCE = Path(r"C:\rotork-work\1_Projects\수원 EPC\에스제이브이\견적\Origin_세진밸브 확인 1R_0922.xlsm")
SHEET = "가격 BACK DATA"
MASTER = ROOT / "master" / "prices.xlsx"
SRC_ID = "NOAH-BACK-2024 가격 BACK DATA"


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def read_back_data(path: Path = SOURCE) -> dict[str, list[dict]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    grid = [list(r) for r in wb[SHEET].iter_rows(values_only=True)]
    wb.close()
    stamp = next((str(v) for r in grid for v in r if isinstance(v, str) and v.startswith("Feb_")), None)
    actuators, options, gearboxes = [], [], []
    markup = next((_num(r[j + 1]) for r in grid for j, v in enumerate(r[:-1]) if v == "기어박스 20% UP" and _num(r[j + 1])), None)
    if markup is None:  # 라벨 아래 칸에 1.2가 있는 꼴
        for i, r in enumerate(grid[:-1]):
            for j, v in enumerate(r):
                if v == "기어박스 20% UP" and j < len(grid[i + 1]) and _num(grid[i + 1][j]):
                    markup = _num(grid[i + 1][j])
    section = None
    for i, r in enumerate(grid, start=1):
        r = r + [None] * (10 - len(r))
        if r[1] in ("ACTUATOR", "OPTION", "GEAR BOX"):
            section = r[1]
        name = r[3]
        if section == "ACTUATOR" and isinstance(name, str) and name.startswith(("MA", "MS")):
            kw = _num(r[4])
            if kw is not None:
                price = _num(r[5])
                actuators.append({"size": name, "motor_kw": kw, "price_krw": price, "source": f"{SRC_ID} {i}행",
                                  "note": None if price is not None else "가격 칸이 비었다 (NOAH 영업)"})
        elif section == "OPTION" and name in ("INCHING", "PCU"):
            if name == "INCHING" and not any(o["option"] == "INCHING" for o in options):
                options.append({"option": "INCHING", "size": "*", "price_krw": _num(r[4]), "source": f"{SRC_ID} {i}행",
                                "note": f"가격이 E열({_num(r[4]):,.0f})과 H열({_num(r[7]):,.0f} = 1.2배)에 있다 — E열 값을 넣었다, 확인필요"})
            if name == "PCU":
                options.append({"option": "PCU", "size": "*", "price_krw": _num(r[5]), "source": f"{SRC_ID} {i}행",
                                "note": "BACK DATA의 MODULATING도 같은 값(200,000)"})
        if section == "GEAR BOX" and isinstance(name, str) and name.startswith(("SBWG", "SB-V")):
            cost, up = _num(r[5]), _num(r[6])
            gearboxes.append({"gearbox": name, "cost_krw": cost, "markup": markup, "source": f"{SRC_ID} {i}행",
                              "note": (f"시트의 '기어박스 20% UP' 칸 {up:,.0f}원" if up else None)})
        for j, v in enumerate(r):
            if isinstance(v, str) and v.startswith("Mechanical Indicat") and j > 0 and isinstance(r[j - 1], str):
                options.append({"option": "MECH-IND", "size": r[j - 1], "price_krw": _num(r[j + 1]) if j + 1 < len(r) else None,
                                "source": f"{SRC_ID} {i}행", "note": None})
    meta = [
        {"item": "name", "value": "NOAH 견적 워크북 가격 BACK DATA"},
        {"item": "currency", "value": "KRW"},
        {"item": "date", "value": stamp, "note": "시트 머리의 날짜"},
        {"item": "basis", "value": None, "note": "원가인지 판매가인지 문서에 없다 (NOAH 영업 확인)"},
        {"item": "source_file", "value": str(path)},
        {"item": "sha256", "value": hashlib.sha256(path.read_bytes()).hexdigest()},
    ]
    customers = [{"customer": "*", "multiplier": 1.25, "source": "사용자 결정 2026-11-24 (기본 배수 1.25)",
                  "note": "ICO 원가 기준으로 정한 기본값 — BACK DATA 가격에도 쓸지 확인필요"}]
    return {"Meta": meta, "ActuatorPrices": actuators, "OptionPrices": options, "GearboxPrices": gearboxes, "Customers": customers}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--force", action="store_true")
    parser.add_argument("--only", choices=[s.name for s in schema.PRICES.sheets])
    args = parser.parse_args(argv)
    data = read_back_data()
    current = read_workbook(MASTER, schema.PRICES)
    failed = False
    for name, rows in data.items():
        if args.only and name != args.only:
            continue
        sheet = schema.PRICES.sheet(name)
        errors = [str(e) for e in current.errors if e.sheet == name]
        if errors:  # 머리글이 깨진 시트는 빈 표로 읽힌다 — 그대로 쓰면 손 값을 잃는다
            print(f"읽기 오류가 있어 쓰지 않는다: {name}\n  " + "\n  ".join(errors))
            failed = True
            continue
        if current.table(name).rows and not args.force:
            print(f"값이 있어 건너뜀: {name} — 다시 쓰려면 --force")
            continue
        upsert(sheet, rows, MASTER)  # 손으로 더한 행 · 손 값은 지킨다 (tools/master_rows.py)
    return 1 if failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
