"""삼보 베벨기어(SB-V · SB-V-H) 값을 master/configuration.xlsx의 Gearboxes 시트로 옮긴다 (4단계, 처음 한 번).

- 값: 삼보산업 카다로그 2020 기술 자료(p.184–191)를 두 번 옮겨 적은 기록 `master/sources/sambo_2020/bevel_technical_data.csv`.
- 대조 1: NOAH 견적 워크북 `기어박스 BACK DATA`(볼트, 읽기만)의 베벨 행마다 비 · 최대 추력 · 최대 출력 · MA · 최대 입력이
  카탈로그와 같아야 한다. 다르면 멈춘다. 알고 있는 차이(KNOWN_BACK_DIFF)만 넘기고 Conflicts에 적는다.
- 대조 2: 카탈로그에만 있는 칸(TW · KEY · 플랜지)과 비는 직접 읽은 기록 `bevel_base_direct.csv`(NOAH가 쓰는 23종)와
  같아야 한다. 다르면 멈춘다.
- 넣는 기어: NOAH가 쓰는 이름만 넣는다. BACK DATA 베벨 행 + 가격 BACK DATA(`master/prices.xlsx` GearboxPrices)에만 있는 이름이다.
  NOAH 이름 = 카탈로그 모델 + "M" (웜과 같은 꼴, M = M·O·V 입력 플랜지로 읽었다 — p.29 "M·O·V OPTION", 삼보 확인필요).
- 계열: 표준 V 시리즈(STANDARD TYPE-A, p.28)는 SB-V, 고추력 V-H 시리즈(STANDARD TYPE-E, p.52, 모델 끝 H)는 SB-VH.
- 스템·보어: 기술 자료 Bore Diameter (Stem, Max)의 TW → stem_max_mm(나사 스템, rising stem), KEY → bore_max_mm(키 보어).
  키 크기는 메모에 적는다.
- 외함 등급: p.29(V)·p.53(V-H) Feature "completely O-Ring sealed … meet Ip67 class" → IP67. (웜 쪽 p.103·105에는 이 문구가 없다)
- 빈 칸으로 두는 것 (카탈로그에 없다): 입력 플랜지·축(M·O·V 치수표가 없다), 무게(수동 조작 선정표 p.29·53 값만 있어
  메모에 적는다). 베벨의 Turns to close는 N/A(회전수는 밸브 turns × 비).
- 선정표(p.29·53)와 기술 자료가 다른 칸은 Conflicts에 open으로 적는다. 값 칸은 기술 자료를 쓴다.
- Combinations는 비워 둔다: 어느 MA가 어느 SB-V 입력에 맞는지 문서에 없다 → 엔진이 조합마다 ⚠ "미확인 (삼보)".
- 처음 돌릴 때 Gearboxes 시트에 stem_max_mm 열이 없으면 제자리에 끼운다(writer.sync_header).

베벨 행이 이미 있으면 건너뛴다. 다시 만들려면 --force. 어느 시트든 이 도구의 행만 넣거나 바꾸고 다른 행(웜 등)은 둔다.

    python -X utf8 tools/build_bevel_master.py [--force]
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.domain.values import NA  # noqa: E402
from sizing.master import schema  # noqa: E402
from sizing.master.writer import sync_header  # noqa: E402
from tools.master_rows import stop_v1_tool  # noqa: E402
from tools.sambo import (  # noqa: E402
    MASTER, SOURCE_ROW, SRC_ID, bore, catalogue_model, check_back, current_rows, flange_note, flanges, price_names, ratio,
    read_back_data, read_csv, upsert,
)

TECH = "bevel_technical_data.csv"
DIRECT = "bevel_base_direct.csv"
CHARTS = (("bevel_selection_p029.csv", "p.29"), ("bevel_selection_p053.csv", "p.53"))
# BACK DATA와 카탈로그가 다른 것으로 이미 확인한 칸 — 값 칸은 카탈로그 인쇄값을 쓰고 Conflicts에 open으로 적는다
KNOWN_BACK_DIFF = {"SB-V5HM": {"ratio": "BACK DATA 6.56은 카탈로그 6.55556:1을 소수 둘째 자리로 반올림한 것으로 보인다 (NOAH 확인)"}}


def _squash(text: str) -> str:
    return re.sub(r"\s+", "", str(text)).lower()


def check_direct(tech: dict[str, dict]) -> None:
    """서브에이전트가 옮겨 적은 기술 자료와 직접 읽은 기록(NOAH 23종)이 비 · TW · KEY · 플랜지에서 같아야 한다.
    빈칸과 x/X 대소문자는 보지 않는다(직접 읽기는 낮은 배율이라 대소문자를 가리지 못했다)."""
    for d in read_csv(DIRECT):
        t = tech.get(d["model"])
        if t is None:
            raise ValueError(f"{d['model']}: 기술 자료 옮겨 적기에 없다")
        diff = [k for k in ("page", "ratio", "bore_tw", "bore_key", "mounting_flange") if _squash(t[k]) != _squash(d[k])]
        if diff:
            raise ValueError(f"{d['model']}: 직접 읽기와 다르다 — " + ", ".join(f"{k} {t[k]!r} ≠ {d[k]!r}" for k in diff))


def column(row: dict, *needles: str) -> str:
    """선정표 머리글(인쇄 그대로 '/'로 이은 것)에서 needles를 모두 담은 열 이름 하나."""
    found = [k for k in row if k and all(n.lower() in k.lower() for n in needles)]
    if len(found) != 1:
        raise KeyError(f"선정표 열을 하나로 못 찾았다: {needles} → {found}")
    return found[0]


def charts() -> dict[str, tuple[dict, str]]:
    """수동 조작 선정표: 모델 → (행, 쪽)."""
    out: dict[str, tuple[dict, str]] = {}
    for name, page in CHARTS:
        for r in read_csv(name):
            out[r[column(r, "MODEL")]] = (r, page)
    return out


def series(model: str) -> str:
    return "SB-VH" if model.endswith("H") else "SB-V"


FEATURE_PAGE = {"SB-V": 29, "SB-VH": 53}  # "completely O-Ring sealed … meet Ip67 class"


def gearboxes(back: dict[str, dict], priced: list[str]) -> list[dict]:
    tech = {r["model"]: r for r in read_csv(TECH)}
    check_direct(tech)
    chart = charts()
    names = list(back) + [n for n in priced if n not in back]
    rows = []
    for name in names:
        model = catalogue_model(name)
        t = tech.get(model)
        if t is None:
            raise ValueError(f"{name}: 카탈로그 기술 자료에 {model}이 없다")
        values = {"ratio": ratio(t["ratio"]), "max_thrust_kn": float(t["max_thrust_kn"]), "max_output_nm": float(t["max_output_nm"]),
                  "mech_advantage": float(t["mech_advantage"]), "max_input_nm": float(t["max_input_nm"])}
        perf = f"{SRC_ID} p.{t['page']}"
        if name in back:
            perf += "; " + check_back(name, values, back, f"p.{t['page']}", frozenset(KNOWN_BACK_DIFF.get(name, {})))
        key_mm, key = bore(t["bore_key"])
        note = [f"카탈로그 모델 {model} (+M = M·O·V 입력 플랜지로 읽었다, 삼보 확인)", flange_note(t["mounting_flange"]),
                f"KEY 보어 키 {key}", "MA는 카탈로그에 ±10%로 인쇄돼 있다"]
        if model in chart:
            c, page = chart[model]
            note.append(f"무게: 수동 조작 선정표 {c[column(c, 'WEIGHT')]} kg ({page}) — M·O·V 무게는 문서에 없다")
        rows.append({
            "gearbox": name, "maker": "삼보산업", "series": series(model), "gear_type": "bevel",
            "ratio": values["ratio"], "mech_advantage": values["mech_advantage"],
            "max_input_torque_nm": values["max_input_nm"], "max_output_torque_nm": values["max_output_nm"],
            "max_thrust_kn": values["max_thrust_kn"], "turns_to_close": NA, "perf_source": perf,
            "input_flange": None, "input_shaft": None, "output_flanges": flanges(t["mounting_flange"]),
            "bore_max_mm": key_mm, "stem_max_mm": float(t["bore_tw"]), "weight_kg": None, "ip": "IP67",
            "mount_source": f"{SRC_ID} p.{t['page']}; 외함 p.{FEATURE_PAGE[series(model)]} Feature", "note": ". ".join(note),
        })
    return rows


def back_conflicts(rows: list[dict], back: dict[str, dict]) -> list[dict]:
    """BACK DATA와 카탈로그가 다른 칸(KNOWN_BACK_DIFF) — 값 칸은 카탈로그 인쇄값을 썼다."""
    tech = {r["model"]: r for r in read_csv(TECH)}
    out = []
    for g in rows:
        for col, why in KNOWN_BACK_DIFF.get(g["gearbox"], {}).items():
            t, b = tech[catalogue_model(g["gearbox"])], back[g["gearbox"]]
            out.append({"sheet": "Gearboxes", "row_key": g["gearbox"], "column": col,
                        "value_a": t[col], "source_a": f"{SRC_ID} p.{t['page']} (기술 자료)",
                        "value_b": f"{b[col]:g}", "source_b": f"NOAH-BACK-2024 기어박스 BACK DATA {b['row']}행", "status": "open",
                        "decided": None, "note": f"값 칸은 카탈로그 인쇄값을 썼다 — {why}"})
    return out


def conflicts(rows: list[dict]) -> list[dict]:
    """선정표(p.29·53)와 기술 자료(p.184–191)가 다른 칸 — 값 칸은 기술 자료를 썼다."""
    chart = charts()
    out = []
    for g in rows:
        model = catalogue_model(g["gearbox"])
        if model not in chart:
            continue
        c, page = chart[model]
        tech_page = g["mount_source"].split(";")[0].split()[-1]
        flange_col, tw_col, key_col = column(c, "BASE MOUNTING"), column(c, "TW"), column(c, "KEY")
        ratio_col, thrust_col, torque_col = column(c, "RATIO"), column(c, "THRUST", "KN"), column(c, "TORQUE", "N-m")
        pairs = [
            ("output_flanges", set(g["output_flanges"]), set(flanges(c[flange_col])), "|".join(g["output_flanges"]), c[flange_col]),
            ("stem_max_mm", g["stem_max_mm"], float(c[tw_col]), f"{g['stem_max_mm']:g}", c[tw_col]),
            ("bore_max_mm", g["bore_max_mm"], bore(c[key_col])[0], f"{g['bore_max_mm']:g}", c[key_col]),
            ("ratio", g["ratio"], ratio(c[ratio_col]), f"{g['ratio']:g}", c[ratio_col]),
            ("max_thrust_kn", g["max_thrust_kn"], float(c[thrust_col]), f"{g['max_thrust_kn']:g}", c[thrust_col]),
            ("max_output_torque_nm", g["max_output_torque_nm"], float(c[torque_col]), f"{g['max_output_torque_nm']:g}", c[torque_col]),
        ]
        for col, a, b, shown, printed in pairs:
            if a != b:
                out.append({"sheet": "Gearboxes", "row_key": g["gearbox"], "column": col,
                            "value_a": shown, "source_a": f"{SRC_ID} {tech_page} (기술 자료)",
                            "value_b": printed, "source_b": f"{SRC_ID} {page} (수동 조작 선정표)", "status": "open",
                            "decided": None, "note": "값 칸은 기술 자료를 썼다 — 삼보 확인"})
    return out


def merged(rows: list[dict]) -> list[dict]:
    """Conflicts 키(시트 · 행 · 열)가 같은 행을 하나로 잇는다 — 같은 칸이 두 문서(BACK DATA · 선정표)와 다를 때."""
    out: dict[tuple, dict] = {}
    for r in rows:
        k = (r["sheet"], r["row_key"], r["column"])
        if k not in out:
            out[k] = dict(r)
            continue
        o = out[k]
        for col in ("value_b", "source_b", "note"):
            if r[col] and r[col] not in str(o[col]):
                o[col] = f"{o[col]} · {r[col]}"
    return list(out.values())


def main(argv: list[str] | None = None) -> int:
    stop_v1_tool("build_bevel_master")
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--force", action="store_true")
    args = parser.parse_args(argv)
    added = sync_header(MASTER, schema.GEARBOXES)
    if added:
        print(f"Gearboxes 열을 끼웠다: {added}")
    back = read_back_data("BEVEL")
    rows = gearboxes(back, price_names("SB-V"))
    existing = [r for r in current_rows(schema.GEARBOXES) if r.get("gear_type") == "bevel"]
    if existing and not args.force:
        print(f"값이 있어 건너뜀: Gearboxes 베벨 {len(existing)}행 — 다시 쓰려면 --force")
        return 0
    upsert(schema.GEARBOXES, rows)
    upsert(schema.SOURCES, [SOURCE_ROW])
    upsert(schema.CONFLICTS, merged(back_conflicts(rows, back) + conflicts(rows)))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
