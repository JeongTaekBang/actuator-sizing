"""삼보 기어박스 값을 원본 엑셀로 옮기는 도구(build_worm_master · build_bevel_master)가 같이 쓰는 것.

- 원문서(읽기만): 삼보산업 카다로그 2020, NOAH 견적 워크북 `기어박스 BACK DATA`.
- 옮겨 적은 기록: `master/sources/sambo_2020/`.
- 시트를 바꿀 때는 그 도구의 행만 넣거나 바꾸고 다른 행은 둔다(`upsert`). 읽기 오류가 있는 시트는 쓰지 않는다.
"""

from __future__ import annotations

import csv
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
CATALOGUE = NOAH / "Archived" / "3PST" / "야탑 미팅-20251216" / "111" / "삼보산업 카다로그 2020.pdf"
BACK = Path(r"C:\rotork-work\1_Projects\수원 EPC\에스제이브이\견적\Origin_세진밸브 확인 1R_0922.xlsm")
BACK_SHEET = "기어박스 BACK DATA"
SRC = ROOT / "master" / "sources" / "sambo_2020"
MASTER = ROOT / "master" / "configuration.xlsx"
PRICES = ROOT / "master" / "prices.xlsx"
SRC_ID = "SAMBO-2020"

SOURCE_ROW = {
    "source_id": SRC_ID, "title": "삼보산업 카다로그 2020 (베벨 SB-V · 웜 SBWG)", "kind": "catalogue", "path": str(CATALOGUE),
    "date": "2020",
    "note": "글자가 벡터 윤곽이라 텍스트 층이 없다 — 쪽 이미지로 두 번 읽고 글리프로 대조했다(master/sources/sambo_2020). "
            "베벨: 기술 자료 p.184–191, 치수 p.28(V)·52(V-H), 수동 조작 선정표 p.29·53. "
            "웜: 기술 자료 p.194–202, 치수 p.102·104, 수동 조작 선정표 p.103·105. "
            "Remark(기술 자료 모든 쪽): 최대 출력 토크에 안전율이 들어 있다, 비·베이스 사양은 바뀔 수 있다",
}

RATIO = re.compile(r"^\s*([\d.]+)\s*:\s*1\s*$")
BORE = re.compile(r"^\s*([\d.]+)\s*\(\s*([\dxX]+)\s*\)\s*$")
FLANGE = re.compile(r"F-(\d+)")


def read_csv(name: str) -> list[dict]:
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


def flange_note(printed: str) -> str:
    how = [w for w, on in (("/ 앞 표준, 뒤 옵션", "/" in printed), ("괄호 뜻 미확인", "(F-" in printed)) if on]
    return f"출력 플랜지 인쇄 '{printed}'" + (f" ({', '.join(how)})" if how else "")


def catalogue_model(name: str) -> str:
    """NOAH 이름 → 카탈로그 모델: 끝의 M을 뗀다(SBWG-35-1SM → SBWG-35-1S, SB-V2HM → SB-V2H)."""
    if not name.endswith("M"):
        raise ValueError(f"{name}: NOAH 기어 이름이 M으로 끝나지 않는다")
    return name[:-1]


def same(a: float, b: float) -> bool:
    return abs(float(a) - float(b)) <= 1e-9 * max(1.0, abs(float(b)))


def read_back_data(kind: str, path: Path = BACK) -> dict[str, dict]:
    """BACK DATA에서 L열 형식이 kind('WORM' · 'BEVEL')인 행: 이름 → {ratio, max_thrust_kn, max_output_nm,
    mech_advantage, max_input_nm, turns_to_close, row}. 열: C 모델 · D 비 · E 최대 추력 · G 최대 출력(N·m) · H MA ·
    I 최대 입력(N·m) · K Turns to close · L 형식."""
    prefix = {"WORM": "SBWG", "BEVEL": "SB-V"}[kind]
    wb = load_workbook(path, read_only=True, data_only=True)
    out: dict[str, dict] = {}
    for i, r in enumerate(wb[BACK_SHEET].iter_rows(values_only=True), start=1):
        r = list(r) + [None] * (12 - len(r))
        if r[11] == kind and isinstance(r[2], str) and r[2].startswith(prefix):
            out[r[2]] = {"ratio": r[3], "max_thrust_kn": r[4], "max_output_nm": r[6], "mech_advantage": r[7],
                         "max_input_nm": r[8], "turns_to_close": r[10], "row": i}
    wb.close()
    return out


def price_names(prefix: str, path: Path = PRICES) -> list[str]:
    return [r["gearbox"] for r in read_workbook(path, schema.PRICES).table("GearboxPrices").rows
            if str(r["gearbox"]).startswith(prefix)]


def check_back(name: str, values: dict[str, float], back: dict[str, dict], page: str,
               known: frozenset[str] = frozenset()) -> str:
    """카탈로그 값이 BACK DATA 행과 칸마다 같아야 한다. 다르면 멈춘다 — 이미 알고 Conflicts에 적는 칸(known)만 넘긴다.
    출처 문구를 돌려준다."""
    b = back[name]
    diff = [k for k, v in values.items() if not same(b[k], v)]
    unexpected = [k for k in diff if k not in known]
    if unexpected:
        raise ValueError(f"{name}: BACK DATA {b['row']}행과 카탈로그 {page}가 다르다 — "
                         + ", ".join(f"{k} {b[k]} ≠ {values[k]}" for k in unexpected))
    if diff:
        return f"NOAH-BACK-2024 기어박스 BACK DATA {b['row']}행 ({', '.join(diff)}만 다름 — Conflicts)"
    return f"NOAH-BACK-2024 기어박스 BACK DATA {b['row']}행 (같음)"


def current_rows(sheet: schema.Sheet) -> list[dict]:
    """원본 시트의 행. 시트에 읽기 오류가 있으면 멈춘다(빈 표로 읽고 덮어쓰면 값을 잃는다)."""
    loaded = read_workbook(MASTER, schema.CONFIGURATION)
    errors = [str(e) for e in loaded.errors if e.sheet == sheet.name]
    if errors:
        raise RuntimeError(f"{sheet.name} 읽기 오류 — 쓰지 않는다:\n" + "\n".join(errors))
    return loaded.table(sheet.name).rows


def upsert(sheet: schema.Sheet, new: list[dict]) -> None:
    """시트의 다른 행은 두고, 키가 같은 행만 바꾸거나 더한다."""
    keyed = {tuple(r[k] for k in sheet.key): r for r in current_rows(sheet)}
    for r in new:
        keyed[tuple(r[k] for k in sheet.key)] = {c: r.get(c) for c in sheet.keys}
    write_rows(MASTER, sheet, list(keyed.values()))
    print(f"씀: {sheet.name} {len(keyed)}행 (이 도구 {len(new)}행)")
