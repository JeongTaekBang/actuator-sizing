"""삼보 웜기어(SBWG) 값을 master/configuration.xlsx의 Gearboxes 시트로 옮긴다 (3단계, 처음 한 번).

- 값: 삼보산업 카다로그 2020 기술 자료(p.194–202)를 두 번 옮겨 적은 기록 `master/sources/sambo_2020/worm_technical_data.csv`.
- 대조: NOAH 견적 워크북 `기어박스 BACK DATA`(볼트, 읽기만)의 웜 행마다 비 · 최대 출력 · MA · 최대 입력 · Turns to close가
  카탈로그와 같아야 한다. 하나라도 다르면 멈춘다.
- 넣는 기어: NOAH가 쓰는 이름만 넣는다. BACK DATA 웜 행 + 가격 BACK DATA(`master/prices.xlsx` GearboxPrices)에만 있는 이름이다.
  NOAH 이름 = 카탈로그 모델 + "M". M은 카탈로그 p.103 "M·O·V OPTION"(전동 액추에이터 입력 플랜지)으로 읽었다 — 삼보 확인필요.
  카탈로그에도 DC → DCM 꼴이 있다(p.194–201).
- 빈 칸으로 두는 것 (카탈로그에 없다): 입력 플랜지·축(M·O·V 치수표가 없다), 무게(수동 조작 선정표 p.103·105 값만 있어
  메모에 적는다), 외함 등급. 웜의 최대 추력과 나사 스템 최대(stem_max_mm)는 N/A.
- 선정표(p.103·105)와 기술 자료가 다른 칸은 Conflicts에 open으로 적는다. 값 칸은 기술 자료를 쓴다.
- Combinations는 비워 둔다: 어느 MA가 어느 SBWG 입력에 맞는지 문서에 없다 → 엔진이 조합마다 ⚠ "미확인 (삼보)".

웜 행이 이미 있으면 건너뛴다. 다시 만들려면 --force. 어느 시트든 이 도구의 행만 넣거나 바꾸고 다른 행(베벨 등)은 둔다.
공통 부분(출처 행, BACK DATA 읽기, 행 바꾸기)은 tools/sambo.py에 있다.

    python -X utf8 tools/build_worm_master.py [--force]
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.domain.values import NA  # noqa: E402
from sizing.master import schema  # noqa: E402
from tools.master_rows import stop_v1_tool  # noqa: E402
from tools.sambo import (  # noqa: E402
    SOURCE_ROW, SRC_ID, bore, catalogue_model, check_back, current_rows, flange_note, flanges, price_names, ratio,
    read_back_data, read_csv, upsert,
)


def gearboxes(back: dict[str, dict], priced: list[str]) -> list[dict]:
    tech = {r["model"]: r for r in read_csv("worm_technical_data.csv")}
    weight = {r["MODEL"]: r["WEIGHT/Kg"] for r in read_csv("worm_selection_p103.csv") + read_csv("worm_selection_p105.csv")}
    weight_page = {r["MODEL"]: "p.103" for r in read_csv("worm_selection_p103.csv")} | {
        r["MODEL"]: "p.105" for r in read_csv("worm_selection_p105.csv")}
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
            perf += "; " + check_back(name, values, back, f"p.{t['page']}")
        bore_mm, key = bore(t["bore_max"])
        w = weight.get(model)
        note = [f"카탈로그 모델 {model} (+M = M·O·V 입력 플랜지로 읽었다, 삼보 확인)", flange_note(t["mounting_flange"]),
                f"보어 키 {key}"]
        if w:
            note.append(f"무게: 수동 조작 선정표 {w} kg ({weight_page[model]}) — M·O·V 무게는 문서에 없다")
        rows.append({
            "gearbox": name, "maker": "삼보산업", "series": "SBWG", "gear_type": "worm",
            "ratio": values["ratio"], "mech_advantage": values["mech_advantage"],
            "max_input_torque_nm": values["max_input_nm"], "max_output_torque_nm": values["max_output_nm"],
            "max_thrust_kn": NA, "turns_to_close": values["turns_to_close"], "perf_source": perf,
            "input_flange": None, "input_shaft": None, "output_flanges": flanges(t["mounting_flange"]),
            "bore_max_mm": bore_mm, "stem_max_mm": NA, "weight_kg": None, "ip": None, "mount_source": f"{SRC_ID} p.{t['page']}",
            "note": ". ".join(note),
        })
    return rows


def conflicts(rows: list[dict]) -> list[dict]:
    """선정표(p.103·105)와 기술 자료(p.194–202)가 다른 칸 — 값 칸은 기술 자료를 썼다."""
    chart = {r["MODEL"]: (r, "p.103") for r in read_csv("worm_selection_p103.csv")} | {
        r["MODEL"]: (r, "p.105") for r in read_csv("worm_selection_p105.csv")}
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


def main(argv: list[str] | None = None) -> int:
    stop_v1_tool("build_worm_master")
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args(argv)
    rows = gearboxes(read_back_data("WORM"), price_names("SBWG"))
    existing = [r for r in current_rows(schema.GEARBOXES) if r.get("gear_type") == "worm"]
    if existing and not args.force:
        print(f"값이 있어 건너뜀: Gearboxes 웜 {len(existing)}행 — 다시 쓰려면 --force")
        return 0
    upsert(schema.GEARBOXES, rows)
    upsert(schema.SOURCES, [SOURCE_ROW])
    upsert(schema.CONFLICTS, conflicts(rows))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
