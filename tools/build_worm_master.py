"""삼보 웜기어(SBWG) 값을 master/configuration.xlsx의 Gearboxes 시트로 옮긴다 (3단계, 처음 한 번).

- 값: 삼보산업 카다로그 2020 기술 자료(p.194–202)를 두 번 옮겨 적은 기록 `master/sources/sambo_2020/worm_technical_data.csv`.
- 대조: NOAH 견적 워크북 `기어박스 BACK DATA`(볼트, 읽기만)의 웜 행마다 비 · 최대 출력 · MA · 최대 입력 · Turns to close가
  카탈로그와 같아야 한다. 하나라도 다르면 멈춘다.
- 넣는 기어: NOAH가 쓰는 이름만 넣는다. BACK DATA 웜 행 + 가격 BACK DATA(`master/prices.xlsx` GearboxPrices)에만 있는 이름이다.
  NOAH 이름 = 카탈로그 모델 + "M". M은 카탈로그 p.103 "M·O·V OPTION"(전동 액추에이터 입력 플랜지)으로 읽었다 — 삼보 확인필요.
  카탈로그에도 DC → DCM 꼴이 있다(p.194–201).
- 빈 칸으로 두는 것 (카탈로그에 없다): 입력 플랜지·축(M·O·V 치수표가 없다), 무게(수동 조작 선정표 p.103·105 값만 있어
  메모에 적는다), 외함 등급. 웜의 최대 추력은 N/A.
- 선정표(p.103·105)와 기술 자료가 다른 칸은 Conflicts에 open으로 적는다. 값 칸은 기술 자료를 쓴다.
- Combinations는 비워 둔다: 어느 MA가 어느 SBWG 입력에 맞는지 문서에 없다 → 엔진이 조합마다 ⚠ "미확인 (삼보)".

값이 이미 있는 시트는 덮어쓰지 않는다. 다시 만들려면 --force. Sources · Conflicts는 이 도구의 행만 넣거나 바꾼다.

    python -X utf8 tools/build_worm_master.py [--force]
"""

from __future__ import annotations

import argparse
import csv
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.domain.values import NA  # noqa: E402
from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from sizing.master.writer import write_rows  # noqa: E402

NOAH = Path(r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION")
CATALOGUE = NOAH / "Archived" / "3PST" / "야탑 미팅-20251216" / "111" / "삼보산업 카다로그 2020.pdf"
BACK = Path(r"C:\rotork-work\1_Projects\수원 EPC\에스제이브이\견적\Origin_세진밸브 확인 1R_0922.xlsm")
BACK_SHEET = "기어박스 BACK DATA"
SRC = ROOT / "master" / "sources" / "sambo_2020"
MASTER = ROOT / "master" / "configuration.xlsx"
PRICES = ROOT / "master" / "prices.xlsx"
SRC_ID = "SAMBO-2020"

SOURCE_ROW = {
    "source_id": SRC_ID, "title": "삼보산업 카다로그 2020 (웜기어 SBWG)", "kind": "catalogue", "path": str(CATALOGUE), "date": "2020",
    "note": "글자가 벡터 윤곽이라 텍스트 층이 없다 — 쪽 이미지로 두 번 읽고 글리프로 대조했다(master/sources/sambo_2020). "
            "기술 자료 p.194–202, 치수 p.102·104, 수동 조작 선정표 p.103·105. "
            "Remark(p.194–205): 최대 출력 토크에 안전율이 들어 있다, 비·베이스 사양은 바뀔 수 있다",
}

RATIO = re.compile(r"^\s*([\d.]+)\s*:\s*1\s*$")
BORE = re.compile(r"^\s*([\d.]+)\s*\(\s*([\dxX]+)\s*\)\s*$")
FLANGE = re.compile(r"F-(\d+)")


def _csv(name: str) -> list[dict]:
    with open(SRC / name, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def ratio(text: str) -> float:
    m = RATIO.match(text)
    if not m:
        raise ValueError(f"비 꼴이 아니다: {text!r}")
    return float(m.group(1))


def bore(text: str) -> tuple[float, str]:
    """'80 (22x14)' → (80.0, '22x14'): 보어 최대(스템 최대) mm와 키."""
    m = BORE.match(text)
    if not m:
        raise ValueError(f"보어 꼴이 아니다: {text!r}")
    return float(m.group(1)), m.group(2)


def flanges(text: str) -> tuple[str, ...]:
    """'F-25, (F-20) / F-16 (OPTION)' → ('F25', 'F20', 'F16'). 인쇄 순서대로, 표준(/ 앞)과 옵션(/ 뒤)을 모두 넣는다."""
    out: list[str] = []
    for n in FLANGE.findall(text):
        f = f"F{int(n):02d}"
        if f not in out:
            out.append(f)
    return tuple(out)


def read_back_data(path: Path = BACK) -> dict[str, dict]:
    """BACK DATA 웜 행: 이름 → {ratio, max_output_nm, mech_advantage, max_input_nm, turns_to_close, row}."""
    wb = load_workbook(path, read_only=True, data_only=True)
    out: dict[str, dict] = {}
    for i, r in enumerate(wb[BACK_SHEET].iter_rows(values_only=True), start=1):
        r = list(r) + [None] * (12 - len(r))
        if r[11] == "WORM" and isinstance(r[2], str) and r[2].startswith("SBWG"):
            out[r[2]] = {"ratio": r[3], "max_output_nm": r[6], "mech_advantage": r[7], "max_input_nm": r[8],
                         "turns_to_close": r[10], "row": i}
    wb.close()
    return out


def price_names(path: Path = PRICES) -> list[str]:
    return [r["gearbox"] for r in read_workbook(path, schema.PRICES).table("GearboxPrices").rows
            if str(r["gearbox"]).startswith("SBWG")]


def catalogue_model(name: str) -> str:
    if not name.endswith("M"):
        raise ValueError(f"{name}: NOAH 웜 이름이 M으로 끝나지 않는다")
    return name[:-1]


def _same(a: float, b: float) -> bool:
    return abs(float(a) - float(b)) <= 1e-9 * max(1.0, abs(float(b)))


def gearboxes(back: dict[str, dict], priced: list[str]) -> list[dict]:
    tech = {r["model"]: r for r in _csv("worm_technical_data.csv")}
    weight = {r["MODEL"]: r["WEIGHT/Kg"] for r in _csv("worm_selection_p103.csv") + _csv("worm_selection_p105.csv")}
    weight_page = {r["MODEL"]: "p.103" for r in _csv("worm_selection_p103.csv")} | {
        r["MODEL"]: "p.105" for r in _csv("worm_selection_p105.csv")}
    names = list(back) + [n for n in priced if n not in back]
    rows = []
    for name in names:
        model = catalogue_model(name)
        t = tech.get(model)
        if t is None:
            raise ValueError(f"{name}: 카탈로그 기술 자료에 {model}이 없다")
        values = {"ratio": ratio(t["ratio"]), "max_output_nm": float(t["max_output_nm"]),
                  "mech_advantage": float(t["mech_advantage"]), "max_input_nm": float(t["max_input_nm"]),
                  "turns_to_close": float(t["turns_to_close"])}
        perf = f"{SRC_ID} p.{t['page']}"
        if name in back:
            b = back[name]
            diff = [k for k, v in values.items() if not _same(b[k], v)]
            if diff:
                raise ValueError(f"{name}: BACK DATA {b['row']}행과 카탈로그 p.{t['page']}가 다르다 — {diff}")
            perf += f"; NOAH-BACK-2024 기어박스 BACK DATA {b['row']}행 (같음)"
        bore_mm, key = bore(t["bore_max"])
        w = weight.get(model)
        printed = t["mounting_flange"]
        how = [w for w, on in (("/ 앞 표준, 뒤 옵션", "/" in printed), ("괄호 뜻 미확인", "(F-" in printed)) if on]
        note = [f"카탈로그 모델 {model} (+M = M·O·V 입력 플랜지로 읽었다, 삼보 확인)",
                f"출력 플랜지 인쇄 '{printed}'" + (f" ({', '.join(how)})" if how else ""), f"보어 키 {key}"]
        if w:
            note.append(f"무게: 수동 조작 선정표 {w} kg ({weight_page[model]}) — M·O·V 무게는 문서에 없다")
        rows.append({
            "gearbox": name, "maker": "삼보산업", "series": "SBWG", "gear_type": "worm",
            "ratio": values["ratio"], "mech_advantage": values["mech_advantage"],
            "max_input_torque_nm": values["max_input_nm"], "max_output_torque_nm": values["max_output_nm"],
            "max_thrust_kn": NA, "turns_to_close": values["turns_to_close"], "perf_source": perf,
            "input_flange": None, "input_shaft": None, "output_flanges": flanges(t["mounting_flange"]),
            "bore_max_mm": bore_mm, "weight_kg": None, "ip": None, "mount_source": f"{SRC_ID} p.{t['page']}",
            "note": ". ".join(note),
        })
    return rows


def conflicts(rows: list[dict]) -> list[dict]:
    """선정표(p.103·105)와 기술 자료(p.194–202)가 다른 칸 — 값 칸은 기술 자료를 썼다."""
    chart = {r["MODEL"]: (r, "p.103") for r in _csv("worm_selection_p103.csv")} | {
        r["MODEL"]: (r, "p.105") for r in _csv("worm_selection_p105.csv")}
    out = []
    for g in rows:
        model = catalogue_model(g["gearbox"])
        if model not in chart:
            continue
        c, page = chart[model]
        tech_page = g["mount_source"].split()[-1]
        pairs = [
            ("output_flanges", set(g["output_flanges"]), set(flanges(c["BASE MOUNTING OPTION & STANDARD"])),
             lambda: "|".join(g["output_flanges"]), c["BASE MOUNTING OPTION & STANDARD"]),
            ("bore_max_mm", g["bore_max_mm"], bore(c["MAX. STEM ACCEPTANCE"])[0], lambda: f"{g['bore_max_mm']:g}",
             c["MAX. STEM ACCEPTANCE"]),
            ("ratio", g["ratio"], ratio(c["GEAR RATIO"]), lambda: f"{g['ratio']:g}", c["GEAR RATIO"]),
            ("max_output_torque_nm", g["max_output_torque_nm"], float(c["MAX. TORQUE CAPACITY/N-m"]),
             lambda: f"{g['max_output_torque_nm']:g}", c["MAX. TORQUE CAPACITY/N-m"]),
        ]
        for column, a, b, shown, printed in pairs:
            if a != b:
                out.append({"sheet": "Gearboxes", "row_key": g["gearbox"], "column": column,
                            "value_a": shown(), "source_a": f"{SRC_ID} {tech_page} (기술 자료)",
                            "value_b": printed, "source_b": f"{SRC_ID} {page} (수동 조작 선정표)", "status": "open",
                            "decided": None, "note": "값 칸은 기술 자료를 썼다 — 삼보 확인"})
    return out


def _upsert(sheet: schema.Sheet, new: list[dict]) -> None:
    """시트의 다른 행은 두고, 키가 같은 행만 바꾸거나 더한다."""
    current = read_workbook(MASTER, schema.CONFIGURATION).table(sheet.name).rows
    keyed = {tuple(r[k] for k in sheet.key): r for r in current}
    for r in new:
        keyed[tuple(r[k] for k in sheet.key)] = {c: r.get(c) for c in sheet.keys}
    write_rows(MASTER, sheet, list(keyed.values()))
    print(f"씀: {sheet.name} {len(keyed)}행 (이 도구 {len(new)}행)")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args(argv)
    rows = gearboxes(read_back_data(), price_names())
    current = read_workbook(MASTER, schema.CONFIGURATION).table("Gearboxes").rows
    if current and not args.force:
        print(f"값이 있어 건너뜀: Gearboxes ({len(current)}행) — 다시 쓰려면 --force")
        return 0
    write_rows(MASTER, schema.GEARBOXES, rows)
    print(f"씀: Gearboxes {len(rows)}행")
    _upsert(schema.SOURCES, [SOURCE_ROW])
    _upsert(schema.CONFLICTS, conflicts(rows))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
