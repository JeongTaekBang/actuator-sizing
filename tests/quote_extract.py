"""실견적 시트에서 예제 줄을 뽑는다 → tests/fixtures/quotes/lines.csv. 예제는 시험에서만 쓴다.

원문(NOAH "ACTUATOR SELECTION DATA SHEET" · "Pricing Schedule")은 저장소 밖 업무 폴더에 있고 읽기만 한다.
원문이 있는 PC에서 손으로 돌린다: `python -X utf8 -m tests.quote_extract` (`--summary`는 CSV를 쓰지 않고 수만 찍는다).
시험은 CSV만 읽는다 — 원문이 없어도 돈다.

뽑는 것: 밸브 값(토크 · 추력 · 스템 · 요구 시간 · MODE)과 NOAH가 고른 조합(모델 · kW · rpm · 문서에 적힌 정격 토크 · 설정 % · 기어).
뽑지 않는 것: 가격 열, 담당자 이름. 같은 값 + 같은 선정인 줄은 하나로 묶고 줄 수(lines)를 적는다 — row · tag는 그 가운데 첫 줄이다.
값은 적힌 그대로다(단위 · 배수 · 요구 시간 글). 엔진에 넣는 꼴로 바꾸는 것은 `tests/quote_lines_all.py`가 한다.
"""

from __future__ import annotations

import csv
import sys
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

REPO = Path(__file__).resolve().parents[1]
SOURCES = REPO.parent                                   # 업무 폴더 — 읽기만 한다
LINES_CSV = REPO / "tests" / "fixtures" / "quotes" / "lines.csv"

FIELDS = ("doc", "row", "lines", "tag", "turn", "valve_type", "valve_class", "size", "size_unit",
          "torque", "torque_unit", "thrust", "thrust_unit", "margin", "required_time", "time_per_inch_s", "mode",
          "stem_mm", "pitch_mm", "starts", "lift_mm", "rising", "turns", "volts", "hz", "supply",
          "model", "kw", "rpm", "rated", "setting", "gear", "gear_ratio", "op_time_s")
SAME = tuple(f for f in FIELDS if f not in ("row", "lines", "tag"))   # 이 칸이 모두 같으면 같은 줄이다
PART_TURN = ("BUTTERFLY", "BALL", "PLUG", "DAMPER")                    # 밸브 종류로 본 part-turn


@dataclass(frozen=True)
class Sheet:
    """견적 시트 하나 — 어디에 무엇이 적혀 있는가. 열 번호는 1부터다."""
    doc: str                      # CSV의 doc
    path: str                     # 업무 폴더 기준
    sheet: str
    first_row: int                # 첫 줄 (머리 행 다음)
    cols: dict[str, int]          # 칸 이름 → 열 번호
    margin: float = 1.5           # 문서의 배수 열 ("Torque X1.5", "Safty Factor (1.3)")
    torque_unit: str = "kgf.m"
    thrust_unit: str = "kgf"
    size_unit: str = "DN"
    volts: float | None = None    # 문서 · 주문에 적힌 전압 (없으면 빈 칸)
    hz: str = "60"
    supply: str = "rpm"           # 전원을 읽은 곳: order = 주문, example = 기존 예제의 조건, rpm = 선정 rpm의 계열(주파수만)


MEETING = r"Archived\3PST\야탑 미팅-20251216\111"
FORMS = r"Archived\3PST\노아 견적서 양식"
# 삼신 양식(ACTUATOR SELECTION DATA SHEET)은 열 차례가 같고, 문서마다 몇 칸씩 밀려 있다
SHEETS = (
    Sheet("양식-2", FORMS + r"\견적서 양식-2.xlsm", "Quotation", 14,
          dict(tag=2, type=4, cls=5, size=6, lift=7, stem=10, pitch=12, start=13, rising=14, thrust=15, torque=16, time=19,
               mode=20, model=21, kw=22, rpm=23, turns=24, op_time=25, rated=26, setting=27),
          volts=380.0, supply="example"),
    Sheet("양식-1", FORMS + r"\견적서 양식-1.xlsx", "Price table (Rumah)", 14,
          dict(tag=2, type=5, cls=6, size=7, stem=13, pitch=15, start=16, lift=17, thrust=18, torque=20, time=22,
               model=23, kw=24, rpm=25, mode=26, turns=29, op_time=30, gear=34, ratio=35, rated=37),
          torque_unit="Nm", thrust_unit="N", size_unit="in"),
    Sheet("SABIYA", MEETING + r"\참고\L252016_삼신_SABIYA_1105.xlsx", "ITEM LIST", 15,
          dict(tag=2, type=4, cls=5, size=6, lift=7, stem=10, pitch=12, start=13, rising=14, thrust=15, torque=16, time=20,
               mode=21, hint=24, model=25, kw=26, rpm=27, turns=28, op_time=29, rated=30, setting=31, gear=34, ratio=35,
               final_time=36),
          size_unit="in", volts=415.0, hz="50", supply="example"),
    Sheet("광양", MEETING + r"\참고\L252016_삼신_SABIYA_1105.xlsx", "롯데 광양바이오매스 상세사양", 11,
          dict(tag=2, type=4, cls=5, size=6, lift=7, stem=10, pitch=13, start=14, rising=15, thrust=16, torque=17, time=25,
               model=26, kw=27, rpm=28, turns=29, op_time=30, rated=31, setting=32, mode=34, gear=36, ratio=38, final_time=40),
          margin=1.3),
    Sheet("Hajar", MEETING + r"\삼신_2690호_Hajar STG_1215.xlsm", "Quotation", 14,
          dict(tag=2, type=4, cls=5, size=6, lift=7, stem=10, pitch=12, start=13, rising=14, thrust=15, torque=16, time=20,
               mode=21, hint=24, model=25, kw=26, rpm=27, turns=28, op_time=29, rated=30, setting=31, gear=34, ratio=35,
               final_time=36)),
    Sheet("고성", MEETING + r"\4.ORIGIN 견적서_삼신955-21R호_고성천연가스_CASTING_1014 2025.xlsm", "21R Quotation ", 14,
          dict(tag=3, type=5, cls=6, size=7, lift=8, stem=11, pitch=13, start=14, rising=15, thrust=16, torque=17, time=20,
               mode=21, hint=24, model=25, kw=26, rpm=27, turns=28, op_time=29, rated=30, setting=31, gear=34, ratio=35,
               final_time=36),
          volts=460.0, supply="order"),
    Sheet("공주", MEETING + r"\복사본 1872-15R호_스템커버 및 밸브 정보 확인_대우건설_공주 천연가스_0704 2025 PCD 선송부_10.29.xlsx",
          "15R QUOTATION", 20,
          dict(tag=3, type=5, cls=6, size=7, lift=8, stem=11, pitch=13, start=14, rising=15, thrust=16, torque=17, time=20,
               mode=28, model=29, kw=30, rpm=31, turns=32, op_time=33, rated=34, setting=35, gear=38, ratio=39, final_time=40)),
    Sheet("수원 HRSG", r"Adhoc\삼신_수원 HRSG_발주 정리_1124.xlsx", "삼신 수원 HRSG_ITEM LIST", 13,
          dict(tag=3, type=5, cls=6, size=7, lift=8, stem=11, pitch=13, start=14, rising=15, thrust=16, torque=17, time=20,
               mode=21, model=22, kw=23, rpm=24, turns=25, op_time=26, rated=27, setting=28)),
    Sheet("묘도", r"temp\PMS_SP2602-005C.xlsx", "Price table", 14,
          dict(tag=2, type=3, cls=4, size=5, torque=14, time=16, model=17, kw=18, rpm=19, mode=20, turns=21, op_time=22,
               gear=24, ratio=25),
          margin=1.3, torque_unit="Nm", thrust_unit="", size_unit="in", volts=380.0, supply="order"),
)


def number(v: Any) -> float | None:
    """숫자 칸 — 글로 적힌 숫자("19")도 받는다. 숫자가 아니면 None."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except ValueError:
        return None


def text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return " ".join(str(v).split())


def tidy(x: float | None) -> str:
    """CSV에 적는 숫자 — 소수 6자리까지, 정수면 정수로."""
    if x is None:
        return ""
    x = round(x, 6)
    return str(int(x)) if x == int(x) else repr(x)


def read(sheet: Sheet) -> tuple[list[dict[str, str]], Counter]:
    """시트의 줄 — 번호가 있는 행만. 선정(Model)이 없는 줄은 세기만 한다."""
    wb = load_workbook(SOURCES / sheet.path, read_only=True, data_only=True)
    ws = wb[sheet.sheet]
    last = max(sheet.cols.values())
    rows, seen = [], Counter()
    for r, values in enumerate(ws.iter_rows(min_row=sheet.first_row, max_col=last, values_only=True), start=sheet.first_row):
        if number(values[0]) is None:
            continue
        cell = {name: values[col - 1] for name, col in sheet.cols.items()}
        model = text(cell.get("model")).upper().replace(" ", "")
        if not model.startswith(("MA", "MS")):
            seen["선정 없음"] += 1
            continue
        gear = text(cell.get("gear"))
        gear = "" if gear in ("", "0", "-") else gear
        kind = text(cell.get("type")).upper()
        quarter = text(cell.get("turns")).upper() == "Q/T" or any(k in kind for k in PART_TURN)
        row = {
            "doc": sheet.doc, "row": str(r), "lines": "1", "tag": text(cell.get("tag")),
            "turn": "part" if quarter else "multi", "valve_type": text(cell.get("type")), "valve_class": text(cell.get("cls")),
            "size": text(cell.get("size")), "size_unit": sheet.size_unit,
            "torque_unit": sheet.torque_unit, "thrust_unit": sheet.thrust_unit, "margin": tidy(sheet.margin),
            "required_time": text(cell.get("time")), "mode": text(cell.get("mode")).upper().replace("/", "-"),
            "rising": text(cell.get("rising")).replace(" ", ""),
            "volts": tidy(sheet.volts), "hz": sheet.hz, "supply": sheet.supply, "model": model, "gear": gear,
        }
        numbers = {"torque": "torque", "thrust": "thrust", "time_per_inch_s": "hint", "stem_mm": "stem", "pitch_mm": "pitch",
                   "starts": "start", "lift_mm": "lift", "turns": "turns", "kw": "kw", "rpm": "rpm", "rated": "rated", "setting": "setting",
                   "gear_ratio": "ratio"}
        for field, name in numbers.items():
            row[field] = tidy(number(cell.get(name)))
        row["gear_ratio"] = row["gear_ratio"] if gear else ""
        row["op_time_s"] = tidy(number(cell.get("final_time")) if gear and number(cell.get("final_time")) else number(cell.get("op_time")))
        rows.append(row)
        seen["줄"] += 1
    wb.close()
    return rows, seen


def merged(rows: list[dict[str, str]]) -> list[dict[str, str]]:
    """같은 값 + 같은 선정은 한 줄 — 첫 줄을 남기고 줄 수를 센다."""
    first: dict[tuple[str, ...], dict[str, str]] = {}
    for row in rows:
        key = tuple(row[f] for f in SAME)
        if key in first:
            first[key]["lines"] = str(int(first[key]["lines"]) + 1)
        else:
            first[key] = dict(row)
    return list(first.values())


def main(argv: list[str]) -> None:
    out: list[dict[str, str]] = []
    for sheet in SHEETS:
        rows, seen = read(sheet)
        kept = merged(rows)
        out += kept
        sizes = Counter(r["model"] for r in rows)
        kinds = Counter("worm" if r["gear"].startswith("SBWG") else "bevel" if r["gear"] else "direct" for r in rows)
        print(f"{sheet.doc}: {seen['줄']}줄 (선정 없는 줄 {seen['선정 없음']}) → 서로 다른 줄 {len(kept)} | "
              f"{dict(sorted(sizes.items()))} | {dict(kinds)}")
        if "--summary" in argv:
            for field in ("turn", "valve_type", "required_time", "mode", "rising", "rpm", "kw", "gear"):
                print(f"   {field}: {dict(Counter(r[field] for r in rows).most_common(14))}")
            blank = {f: sum(1 for r in rows if r[f] == "") for f in ("torque", "thrust", "stem_mm", "turns", "setting", "op_time_s")}
            print(f"   빈 칸: {blank}")
    print(f"모두 {sum(int(r['lines']) for r in out)}줄 → 서로 다른 줄 {len(out)}")
    if "--summary" in argv:
        return
    LINES_CSV.parent.mkdir(parents=True, exist_ok=True)
    with LINES_CSV.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDS, lineterminator="\n")
        writer.writeheader()
        writer.writerows(out)
    print(f"→ {LINES_CSV.relative_to(REPO)}")


if __name__ == "__main__":
    main(sys.argv[1:])
