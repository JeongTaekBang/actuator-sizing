"""쪽 이미지에서 옮겨 적은 NA·SA 표를 GECK PDF 텍스트 층과 칸마다 대조한다.

옮겨 적기의 두 번째 확인이다(첫 번째는 사람이 쪽 이미지를 읽은 것). 텍스트 층은 순서가 뒤섞여
있지만 단어마다 좌표가 있으므로, 표 영역의 단어를 줄(y)별로 묶고 x 순서로 읽는다.

pymupdf가 필요하다(env rotork-work). 실행 의존성이 아니라 데이터 점검 도구다.
사용: python -X utf8 tools/verify_geck.py [GECK pdf 경로]
"""
from __future__ import annotations

import csv
import sys
from pathlib import Path

import pymupdf

ROOT = Path(__file__).resolve().parents[1]
CAT = ROOT / "data" / "catalog"
DEFAULT_PDF = Path(
    r"C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION"
    r"\Archived\3PST\야탑 미팅-20251216\111\참고\GECK-Ver.A_종합 카탈로그 (국).pdf"
)
DASHES = {"–", "-", "—", "−"}


def read_csv(name):
    with (CAT / name).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, ))


def rows_by_y(page, clip, tol=3.0):
    """clip은 화면(회전 적용 후) 좌표다. GECK 쪽은 /Rotate 90이라 단어 좌표를 화면 좌표로 바꿔 거른다."""
    m = page.rotation_matrix
    words = []
    for w in page.get_text("words"):
        r = pymupdf.Rect(w[:4]) * m
        if clip.contains(pymupdf.Point((r.x0 + r.x1) / 2, (r.y0 + r.y1) / 2)):
            words.append((r.x0, r.y0, r.x1, r.y1, w[4]))
    words.sort(key=lambda w: ((w[1] + w[3]) / 2, w[0]))
    lines, cur, cy = [], [], None
    for w in words:
        y = (w[1] + w[3]) / 2
        if cy is None or abs(y - cy) <= tol:
            cur.append(w)
            cy = y if cy is None else (cy + y) / 2
        else:
            lines.append(sorted(cur, key=lambda w: w[0]))
            cur, cy = [w], y
    if cur:
        lines.append(sorted(cur, key=lambda w: w[0]))
    return [[w[4] for w in ln] for ln in lines]


def norm(tok: str) -> str:
    tok = tok.strip()
    if tok in DASHES:
        return "–"
    try:
        return "%g" % float(tok)
    except ValueError:
        return tok


def check(label, expected, actual):
    exp = [norm(str(x)) for x in expected]
    act = [norm(x) for x in actual]
    ok = exp == act
    if not ok:
        print(f"  [불일치] {label}\n    표   : {exp}\n    텍스트: {act}")
    return ok


def main(pdf: Path) -> int:
    doc = pymupdf.open(pdf)
    k = 72 / 110  # 좌표는 110 dpi 화면 픽셀 기준으로 잡았다
    bad = 0

    # --- NA (p.18 제원) ---
    na = {r["code"]: r for r in read_csv("actuator_na.csv")}
    el = read_csv("electrical.csv")
    cur = {}
    for r in el:
        if r["code"].startswith("NA") and not (r["voltage_v"] == "24" and r["phase"] == "1"):
            cur.setdefault(r["code"], {})[(r["voltage_v"], r["phase"])] = r
    lines = rows_by_y(doc[17], pymupdf.Rect(700 * k, 230 * k, 1270 * k, 435 * k))
    seen = 0
    for ln in lines:
        if not ln or ln[0] not in na:
            continue
        code, r = ln[0], na[ln[0]]
        c = cur[code]
        def a(v, ph):
            x = c[(v, ph)]
            return x["rated_current_a"] if x["available"] != "N" else "–"
        exp = [r["torque_kgm"], r["torque_nm"], r["op_time_50hz_s"], r["op_time_60hz_s"],
               a("12", "DC"), a("24", "DC"), a("110", "1"), a("220", "1"), a("230", "1"), a("380", "3"), a("440", "3"),
               "–" if r["motor_w_dc"] == "N/A" else r["motor_w_dc"], r["motor_w_ac"], r["insulation_class"],
               r["s4_pct"], r["stem_key_max_mm"], r["handwheel_turns"], r["weight_kg"]]
        bad += not check(code, exp, ln[1:])
        seen += 1
    print(f"NA: {seen}/{len(na)}줄 대조")
    bad += seen != len(na)

    # --- SA (p.13 제원) ---
    sa = read_csv("actuator_sa.csv")
    sa_cur = {}
    for r in el:
        if r["code"].startswith("SA") and r["voltage_v"] != "230":
            sa_cur.setdefault((r["code"], r["type"]), {})[(r["voltage_v"], r["phase"])] = r
    alias = {"SA009": "SA009S", "SA05X": "SA005X", "SA09X": "SA009X"}
    lines = rows_by_y(doc[12], pymupdf.Rect(700 * k, 625 * k, 1160 * k, 835 * k), tol=4)
    # 한 줄의 앞쪽 라벨: [모델] 타입 ... (SA005L·SA009L의 두 번째 줄은 모델 칸이 병합돼 없다)
    last_model, seen = None, 0
    types = {"ON-OFF", "ON–OFF", "ON/OFF", "PCU", "SCP", "EXP"}
    for ln in lines:
        toks = [t for t in ln]
        if not toks:
            continue
        if toks[0].startswith("SA"):
            last_model = alias.get(toks[0], toks[0])
            toks = toks[1:]
        if not toks or toks[0] not in types or last_model is None:
            continue
        typ = {"ON–OFF": "ON-OFF", "ON/OFF": "ON-OFF"}.get(toks[0], toks[0])
        nums = []
        for t in toks[1:]:
            if norm(t) == "–" or norm(t)[0].isdigit():
                nums.append(t)
            else:
                break
        row = next((r for r in sa if r["code"] == last_model and r["type"] == typ), None)
        if row is None:
            print(f"  [표에 없음] {last_model} {typ}")
            bad += 1
            continue
        c = sa_cur[(last_model, typ)]
        def a(v, ph):
            x = c[(v, ph)]
            return x["rated_current_a"] if x["available"] != "N" else "–"
        exp = [row["torque_kgm"], row["torque_nm"], row["op_time_60hz_s"], row["op_time_50hz_s"], row["motor_w"],
               a("24", "1"), a("110", "1"), a("220", "1"), a("24", "DC"), row["duty_s2_min"],
               row["handwheel_turns"], row["weight_kg"]]
        bad += not check(f"{last_model} {typ}", exp, nums[: len(exp)])
        seen += 1
    if seen == 0:
        # SA 제원 표의 숫자는 텍스트 층에 없다(벡터 글자). 같은 카탈로그를 따로 옮겨 적은
        # data/sources/noah_torque_tables.md의 SA 표와 대조한다(독립된 두 번째 옮겨 적기).
        print("SA: 텍스트 층에 숫자가 없어 noah_torque_tables.md SA 표(독립 옮겨 적기)와 대조")
        md = (ROOT / "data" / "sources" / "noah_torque_tables.md").read_text(encoding="utf-8")
        md_rows = {}
        for line in md.splitlines():
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if len(cells) >= 14 and cells[0].startswith("SA") and cells[1] not in ("Type", "--------"):
                code = alias.get(cells[0], cells[0])
                typ = {"ON/OFF": "ON-OFF"}.get(cells[1], cells[1])
                md_rows[(code, typ)] = cells[2:14]
        for row in sa:
            key = (row["code"], row["type"])
            c = sa_cur[key]
            def a(v, ph):
                x = c[(v, ph)]
                return x["rated_current_a"] if x["available"] != "N" else "–"
            exp = [row["torque_kgm"], row["torque_nm"], row["op_time_60hz_s"], row["op_time_50hz_s"], row["motor_w"],
                   a("24", "1"), a("110", "1"), a("220", "1"), a("24", "DC"), row["duty_s2_min"],
                   row["handwheel_turns"], row["weight_kg"]]
            if key not in md_rows:
                print(f"  [md에 없음] {key}")
                bad += 1
                continue
            bad += not check(f"{key[0]} {key[1]}", exp, md_rows[key])
            seen += 1
    print(f"SA: {seen}/{len(sa)}줄 대조")
    bad += seen != len(sa)
    print("결과:", "모두 일치" if bad == 0 else f"문제 {bad}건")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_PDF))
