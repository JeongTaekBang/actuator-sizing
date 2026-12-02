"""NOAH 기술 · NOAH 영업 · 삼보에 보낼 확인 요청의 엑셀 회신 양식을 만든다 (docs/requests/2026-12-02_확인요청.md와 함께 보낸다).

- 받는 곳마다 파일을 따로 만든다. 삼보 양식에는 NOAH 가격 · 고객 프로젝트를 넣지 않는다.
- 크기 · 기어 이름 · 알고 있는 값은 원본(master/*.xlsx)과 NOAH 견적 워크북 TORQUE BACK DATA(읽기만)에서 읽어 미리 채운다.
  회신 칸은 비워 둔다. 회신을 받으면 원본에 옮기는 도구로 넣는다.
- 출력: `output/requests/` (git 밖 — 다시 만들 수 있다).

    python -X utf8 tools/make_request_forms.py
"""

from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.domain.catalog import Catalog, fmt  # noqa: E402
from sizing.domain.values import known  # noqa: E402
from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from tools.master_rows import stop_v1_tool  # noqa: E402
from tools.sambo import BACK, catalogue_model  # noqa: E402

OUT = ROOT / "output" / "requests"
DATE = "2026-12-02"
GIVEN = PatternFill("solid", fgColor="F2F2F2")      # 알고 있는 값 (미리 채움)
ANSWER = PatternFill("solid", fgColor="FFF2CC")     # 회신 칸
HEAD = PatternFill("solid", fgColor="DDEBF7")
LEGEND = "빈 칸 = 모름 · N/A = 해당 없음 · 0 = 실제 0. 노란 칸에 적어 주십시오. 회색 칸은 저희가 문서에서 읽은 값입니다 — 다르면 고쳐 주십시오."


def _sheet(wb: Workbook, title: str, note: str, given: list[str], answer: list[str], rows: list[list], widths: dict[int, int] | None = None):
    ws = wb.create_sheet(title)
    heads = given + answer
    ws.cell(row=1, column=1, value=note).font = Font(bold=True)
    ws.cell(row=2, column=1, value=LEGEND).font = Font(italic=True, color="595959", size=9)
    for j, h in enumerate(heads, start=1):
        c = ws.cell(row=4, column=j, value=h)
        c.font, c.fill = Font(bold=True), HEAD
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[get_column_letter(j)].width = (widths or {}).get(j, max(10, min(28, len(h) + 4)))
    for i, r in enumerate(rows, start=5):
        for j in range(1, len(heads) + 1):
            v = r[j - 1] if j - 1 < len(r) else None
            c = ws.cell(row=i, column=j, value=v)
            c.fill = GIVEN if j <= len(given) else ANSWER
    ws.row_dimensions[4].height = 45
    ws.freeze_panes = ws.cell(row=5, column=2)
    return ws


def _catalog() -> Catalog:
    conf = read_workbook(ROOT / "master" / "configuration.xlsx", schema.CONFIGURATION)
    if conf.errors:
        raise RuntimeError("원본 읽기 오류 — 0단계에서 고친 뒤 다시 만든다")
    return Catalog({n: t.rows for n, t in conf.tables.items()})


def _ms_back_data() -> list[list]:
    """NOAH 견적 워크북 TORQUE BACK DATA의 MS 행 (B·C 크기, D kW, E 50 Hz, F 60 Hz, H 최대 토크 N·m). '-'는 그 속도가 없다."""
    wb = load_workbook(BACK, read_only=True, data_only=True)
    rows = []
    for i, r in enumerate(wb["TORQUE BACK DATA"].iter_rows(values_only=True), start=1):
        r = list(r) + [None] * 9
        if isinstance(r[2], str) and r[2].startswith("MS") and isinstance(r[7], (int, float)):
            rows.append([r[2], "3 (적혀 있지 않음)", r[3], None, r[4], r[5], r[7], None, None, f"TORQUE BACK DATA 2024-02-15 {i}행"])
    wb.close()
    return rows


def noah_tech(cat: Catalog) -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)
    base = []
    for cp in sorted((c for c in cat.couplings if c.coupling_type == "non-thrust"), key=lambda c: (c.owner, c.flange)):
        thrust = next((t for t in cat.couplings if t.owner == cp.owner and t.flange == cp.flange and t.coupling_type == "thrust"), None)
        base.append([cp.owner, cp.flange, cp.max_dim_mm, cp.max_torque_nm, thrust.max_dim_mm if thrust else None,
                     thrust.max_thrust_kn if thrust else None, cp.source])
    base.append(["MS01", "F10", 22, "삼상 70 / 단상 40", 32, 40, "GECK-A p.11"])
    base += [[s, None, None, None, None, None, "문서 없음"] for s in ("MS02", "MS03", "MS04")]
    _sheet(wb, "1_베이스", "질문 A-1·A-2·E-2: 베이스 · 부싱. '최대토크' 열의 뜻과 베이스별 한도를 적어 주십시오.",
           ["크기", "플랜지 (ISO 5210)", "Non-Thrust 최대 (Key, mm)", "표의 최대토크 (N·m)", "Thrust 최대 (Screw, mm)",
            "최대 추력 (kN)", "출처"],
           ["'최대토크' 열의 뜻 (1 Non-Thrust 한도 / 2 Thrust 한도 / 3 액추에이터 최대)", "Non-Thrust 베이스 최대 토크 (N·m)",
            "Thrust 베이스 최대 토크 (N·m)", "Thrust 베이스 최대 추력 (kN)", "비고"], base)

    sizes = sorted(cat.actuators) + ["MS01", "MS02", "MS03", "MS04"]
    gears = [[g.name, "웜" if g.gear_type == "worm" else "베벨", g.series, ", ".join(g.output_flanges)] for g in cat.gearboxes.values()]
    _sheet(wb, "2_기어조합", "질문 C: 액추에이터 베이스(행 머리 = 기어)와 삼보 기어 'M' 입력이 맞으면 Y, 안 맞으면 N, "
           "어댑터 · 플레이트가 필요하면 그 내용을 적어 주십시오.",
           ["삼보 기어 (NOAH 품명)", "형식", "계열", "출력 플랜지"], sizes, gears, {1: 18})

    _sheet(wb, "3_MS토크", "질문 E-1: MS 최신 토크표. 회색 줄은 견적 워크북 TORQUE BACK DATA(2024-02-15) 값입니다. "
           "맞으면 두고, 다르면 고치고, 단상 · BLDC · 50 Hz 줄을 더해 주십시오.",
           ["크기", "상", "kW", "모터 (유도 · BLDC)", "50 Hz rpm", "60 Hz rpm", "최대 토크 (N·m)", "정격 토크 (N·m)",
            "듀티", "출처"],
           ["맞음 / 고침", "비고"], _ms_back_data() + [[None] * 10 for _ in range(20)])

    _sheet(wb, "4_MA기타", "질문 D: 문서에 없는 MA 사양.",
           ["크기"], ["무게 (kg)", "starts/hour (ON-OFF)", "starts/hour (MODULATING)", "사이드 핸들 지름 (mm)",
                      "탑 핸들 지름 (mm)", "비고"], [[s] for s in sorted(cat.actuators)])
    return wb


def noah_sales(cat: Catalog) -> Workbook:
    prices = read_workbook(ROOT / "master" / "prices.xlsx", schema.PRICES)
    act = {(r["size"], r["motor_kw"]): r["price_krw"] for r in prices.table("ActuatorPrices").rows}
    gear = {r["gearbox"]: r["cost_krw"] for r in prices.table("GearboxPrices").rows}
    rows: list[list] = [
        ["가격 BACK DATA (2024-02-15)의 기준", "원가 / 판매가 / 그 밖 — 문서에 없다"],
        ["더 새 가격표", "있으면 날짜와 파일"],
        ["INCHING 옵션", "E열 100,000원과 H열 120,000원(= E × 1.2)이 같이 있다"],
        ["기어박스 배율 '20% UP' (× 1.2)", "삼보 원가 × 1.2 — 지금도 쓰는가"],
    ]
    for (size, kw) in (("MS02", 2.2), ("MS03", 2.2), ("MS03", 3.7), ("MS03", 5.5)):
        rows.append([f"{size} {fmt(kw)} kW", "가격 칸이 비었다" if (size, kw) in act and act[(size, kw)] is None else "행이 없다"])
    rows += [["MS04 5.5 kW", "행이 없다"], ["MS04 7.5 kW", "행이 없다"], ["MS01 단상 0.55 kW", "행이 없다"],
             ["MS01 BLDC 0.3 kW · 0.5 kW", "행이 없다"]]
    rows += [[g, "원가 칸이 비었다" if g in gear else "행이 없다"] for g in cat.gearboxes if not known(gear.get(g))]
    wb = Workbook()
    wb.remove(wb.active)
    _sheet(wb, "가격", "질문 1–4: 가격 기준과 빈 가격.", ["항목", "지금 상태"],
           ["회신 값 (원)", "원가 / 판매가", "기준일", "비고"], rows, {1: 32, 2: 40})
    return wb


def sambo(cat: Catalog) -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)
    rows = []
    for g in cat.gearboxes.values():
        bore = (f"KEY {fmt(g.bore_max_mm)}" + (f" · TW {fmt(g.stem_max_mm)}" if known(g.stem_max_mm) else "")) if known(g.bore_max_mm) else None
        page = (g.mount_source or "").split(";")[0].replace("SAMBO-2020", "").strip()  # 내부 출처 id는 빼고 쪽만
        rows.append([g.name, catalogue_model(g.name), "웜" if g.gear_type == "worm" else "베벨", ", ".join(g.output_flanges), bore, page])
    _sheet(wb, "1_MOV입력", "질문 1–3: 전동 액추에이터용 입력(M·O·V). 품명 끝 'M'의 뜻과 기어별 입력 플랜지 · 축 · 무게 · IP를 적어 주십시오.",
           ["품명", "카탈로그 모델", "형식", "출력 플랜지 (카탈로그)", "보어 (mm)", "카탈로그 쪽"],
           ["'M' = M·O·V 맞음? (Y/N)", "입력 플랜지 (ISO 5210)", "입력축 지름 (mm)", "키 (mm)", "M·O·V 무게 (kg)",
            "IP 등급", "방폭 지역 사용 (Y/N)", "비고"], rows, {1: 16, 2: 16, 6: 22})
    checks = [
        ["p.197 · p.103 · p.105", "SBWG-05 출력 플랜지", "기술 자료: F-30 / F-25 (OPTION)", "선정표: (F-20), F-25, F-30"],
        ["p.194–202 · p.184–191", "플랜지 표기 '(F-20)' 괄호의 뜻", "예: SBWG-35 'F-25, (F-20) / F-16 (OPTION)'", "예: SB-V2 '(F-20) / F-14, F-16 (OPTION)'"],
        ["p.187 · p.53", "SB-V5H 기어비", "기술 자료: 6.55556:1", "선정표: 6.56:1"],
        ["p.187 · p.29 · p.28", "SB-V5 출력 플랜지", "기술 자료: F-35 / F-30, F-25 (OPTION)", "선정표: F-25, F-30, F-35, F-40 · 치수표: F-40"],
        ["p.185 · p.28", "SB-V2 표준 플랜지", "기술 자료: (F-20) / F-14, F-16 (OPTION)", "치수표: F-16 / (F-20)"],
        ["Remark (모든 기술 자료)", "최대 출력 토크에 들어 있는 안전율", "Max Output Torque includes safety factor", "크기는?"],
        ["p.184–191 열 머리", "기계적 이득(MA) ±10%", "사이징에 쓸 값", "하한(90%)으로 봐야 하는지"],
        ["Remark", "비 · 베이스 사양 변경", "2020 카탈로그 이후 바뀐 사양", "최신 카탈로그가 있으면"],
        ["p.187", "SB-V5H-1SDT S 비", "S-580.31:1", "SB-V5H-1SD는 80.31:1"],
        ["p.186", "SB-V35-1ST S 입력 토크", "243.1 N·m", "SB-V35-1S는 230.2 N·m"],
        ["p.185", "SB-V3(H)-1SDT S 비", "S-32.08:1", "-1SD는 32.1:1"],
        ["p.195", "SBWG-02TM-1S 품명", "다른 크기는 ...MT-1S", "오타인지"],
        ["p.202 · p.103", "SBWG-13 보어", "기술 자료: 450 (100x50)", "선정표: 420 (100X50)"],
    ]
    _sheet(wb, "2_카탈로그확인", "질문 4–6: 카탈로그 2020에서 쪽끼리 다르거나 뜻을 모르는 칸.",
           ["쪽", "항목", "값 A", "값 B"], ["회신", "비고"], checks, {1: 20, 2: 28, 3: 34, 4: 34, 5: 30})
    return wb


def main() -> int:
    stop_v1_tool("make_request_forms")
    cat = _catalog()
    OUT.mkdir(parents=True, exist_ok=True)
    for name, wb in ((f"{DATE}_NOAH기술_회신양식.xlsx", noah_tech(cat)), (f"{DATE}_NOAH영업_회신양식.xlsx", noah_sales(cat)),
                     (f"{DATE}_삼보_회신양식.xlsx", sambo(cat))):
        wb.save(OUT / name)
        print(f"만듦: {OUT / name} ({', '.join(wb.sheetnames)})")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
