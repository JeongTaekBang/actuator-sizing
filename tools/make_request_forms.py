r"""NOAH 기술 · NOAH 영업 · 삼보에 보낼 확인 요청의 엑셀 회신 양식을 원본 정의(sizing/master/schema.py)로 만든다.

docs/requests/2026-12-02_확인요청.md의 메일과 함께 보낸다. 받는 곳마다 파일 하나다.
- **원본 시트 꼴 시트**: 시트 이름 · 1행 열 키 · 3행부터의 행이 원본(master/*.xlsx)과 같다. 2행은 설명 · 단위 · 허용값이다.
  - 노란 칸 = 받는 곳이 채울 칸 — 원본에서 빈 칸(미확인)이고 그 열의 채울 곳(schema provider)이 받는 곳인 칸, 그리고
    더할 행의 비어 있는 키. 회색 = 알고 있는 값. N/A = 해당 없음(그 종류에 없는 열 포함 — 예: 웜기어의 최대 추력).
  - 회신을 받으면 시트 · 행 키 · 열 키가 원본과 같으므로 노란 칸을 원본의 같은 칸으로 옮기고, 그 열 묶음의 *_source에
    회신을 출처로 적는다(Sources에 회신 행을 더한다).
- **질문 시트**: 칸 하나로 답할 수 없는 질문(뜻 · 기준 · 짝).
- 삼보 양식에는 NOAH 가격 · 고객 프로젝트 · 내부 출처를 넣지 않는다 — 출처 열을 빼고, 메모 열은 비운 회신 칸(비고)으로 둔다.
- 원본은 읽기만 한다. MS 토크표 줄은 NOAH 견적 워크북 TORQUE BACK DATA(읽기만)에서 미리 채운다.
- 출력: output/requests/ (git 밖 — 다시 만들 수 있다).

    python -X utf8 tools/make_request_forms.py [--master DIR] [--out DIR]
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Iterable
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.domain.values import NA, known  # noqa: E402
from sizing.master import schema  # noqa: E402
from sizing.master.reader import read_workbook  # noqa: E402
from sizing.master.writer import add_validations, excel_value  # noqa: E402
from tools.sambo import BACK  # noqa: E402

OUT = ROOT / "output" / "requests"
DATE = "2026-12-02"  # 요청 메일 초안(docs/requests/2026-12-02_확인요청.md)의 날짜 — 파일 이름에 쓴다
GIVEN = PatternFill("solid", fgColor="F2F2F2")           # 알고 있는 값
ANSWER = PatternFill("solid", fgColor="FFF2CC")          # 채울 칸
NOT_APPLICABLE = PatternFill("solid", fgColor="D9D9D9")  # 해당 없음
HEAD = PatternFill("solid", fgColor="DDEBF7")
LEGEND = ("노란 칸 = 적어 주십시오 · 회색 = 저희가 문서에서 읽은 값(다르면 고쳐 주십시오) · 진한 회색 N/A = 해당 없음. "
          "모르면 비워 두십시오 — 빈 칸 = 모름, N/A = 해당 없음, 0 = 실제 0.")
Row = dict[str, Any]


class Master:
    """원본 세 파일 (읽기만). 읽기 오류가 있으면 양식을 만들지 않는다 — 빈 표로 만든 양식은 틀린 질문이 된다."""

    def __init__(self, folder: Path) -> None:
        self.books = {b.name: read_workbook(Path(folder) / b.filename, b) for b in schema.WORKBOOKS}
        bad = [f"{lw.book.filename}: {e}" for lw in self.books.values() for e in lw.errors]
        if bad:
            raise RuntimeError("원본 읽기 오류 — 0단계에서 고친 뒤 다시 만든다:\n" + "\n".join(bad[:10]))

    def rows(self, sheet: schema.Sheet) -> list[Row]:
        return next(lw.tables[sheet.name].rows for lw in self.books.values() if sheet.name in lw.tables)


# ── 시트 만들기 ──────────────────────────────────────────────────

def _label(col: schema.Column) -> str:
    """2행 설명: 설명 (단위) — 허용값 [그 종류만]."""
    out = col.label + (f" ({col.unit})" if col.unit else "")
    if col.allowed:
        out += " — " + " / ".join(col.allowed)
    if col.applies_to:
        out += f" [{' · '.join(col.applies_to)}만]"
    return out


def schema_sheet(wb: Workbook, sheet: schema.Sheet, rows: Iterable[Row], provider: str, external: bool = False) -> None:
    """원본 시트 꼴 — 1행 열 키 · 2행 설명 · 3행부터 행(원본 순서). provider가 채울 빈 칸과 더할 행의 빈 키가 노란 칸이다.
    external(삼보): 출처 열을 빼고 메모 열을 비운 회신 칸(비고)으로 둔다."""
    cols = [c for c in sheet.columns if not (external and c.use == "meta" and c.key != "note")]
    ws = wb.create_sheet(sheet.name)
    for j, col in enumerate(cols, start=1):
        head = ws.cell(row=schema.HEADER_ROW, column=j, value=col.key)
        head.font, head.fill = Font(bold=True), HEAD
        label = "비고 (회신)" if external and col.key == "note" else _label(col)
        cell = ws.cell(row=schema.LABEL_ROW, column=j, value=label)
        cell.font, cell.alignment = Font(italic=True, color="595959", size=9), Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[get_column_letter(j)].width = max(10, min(32, len(col.key) + 4))
    for i, row in enumerate(rows, start=schema.FIRST_DATA_ROW):
        for j, col in enumerate(cols, start=1):
            other_kind = bool(col.applies_to and sheet.kind_column and row.get(sheet.kind_column) not in col.applies_to)
            value = NA if other_kind else None if external and col.key == "note" else row.get(col.key)
            cell = ws.cell(row=i, column=j, value=excel_value(value))
            asked = col.provider == provider or col.use == "key" or (external and col.key == "note")
            cell.fill = NOT_APPLICABLE if value is NA else ANSWER if value is None and asked else GIVEN
            if col.use == "key":
                cell.font = Font(bold=True)
    add_validations(ws, sheet, cols)
    ws.row_dimensions[schema.LABEL_ROW].height = 60
    ws.freeze_panes = ws.cell(row=schema.FIRST_DATA_ROW, column=len(sheet.key) + 1)


def question_sheet(wb: Workbook, title: str, note: str, given: list[str], answer: list[str], rows: list[list],
                   widths: dict[int, int] | None = None) -> None:
    """질문 시트 — 회색 열(알고 있는 것) 다음에 노란 열(회신)."""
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
            c = ws.cell(row=i, column=j, value=r[j - 1] if j - 1 < len(r) else None)
            c.fill = GIVEN if j <= len(given) else ANSWER
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[4].height = 45
    ws.freeze_panes = ws.cell(row=5, column=2)


def readme(wb: Workbook, to: str, sheets: list[tuple[str, str]]) -> None:
    ws = wb.active
    ws.title = "README"
    lines = [(f"확인 요청 회신 양식 — {to} ({DATE}, 로토크콘트롤즈코리아)", Font(bold=True, size=13)), ("", None),
             (LEGEND, None),
             ("시트 이름 · 1행 열 이름은 저희 원본 표와 같습니다. 열 이름과 줄 순서는 바꾸지 말아 주십시오(줄을 더하는 것은 괜찮습니다).",
              None), ("", None), ("시트", Font(bold=True))]
    lines += [(f"{name} — {what}", None) for name, what in sheets]
    for i, (value, font) in enumerate(lines, start=1):
        cell = ws.cell(row=i, column=1, value=value)
        if font:
            cell.font = font
    ws.column_dimensions["A"].width = 140


# ── NOAH 기술 ───────────────────────────────────────────────────

MS_MODELS = [  # MS는 원본에 모델 행이 아직 없다 — 크기만 알고, MS01은 GECK-A p.11 베이스 표를 미리 채운다
    {"size": "MS01", "flange": "F10", "range": "MS", "key_bore_max_mm": 22, "thrust_stem_max_mm": 32, "thrust_max_kn": 40,
     "base_source": "GECK-A p.11",
     "note": "GECK-A p.11 베이스 표 최대 토크: 삼상 70 · 단상 40 N·m (같은 쪽 토크표 최대값과 같다 — 질문 A-1)"},
    *({"size": s, "range": "MS"} for s in ("MS02", "MS03", "MS04")),
]
SPARE_ROWS = 20  # 더할 줄 (단상 · BLDC · 50 Hz)


def ms_speeds(path: Path = BACK) -> list[Row]:
    """NOAH 견적 워크북 TORQUE BACK DATA의 MS 행 → ActuatorSpeeds 꼴 (B·C 크기, D kW, E 50 Hz rpm, F 60 Hz rpm,
    H 최대 토크 N·m). 상은 적혀 있지 않아 비워 둔다(노란 칸). '-'는 그 속도가 없다."""
    wb = load_workbook(path, read_only=True, data_only=True)
    rows = []
    for i, r in enumerate(wb["TORQUE BACK DATA"].iter_rows(values_only=True), start=1):
        r = list(r) + [None] * 9
        if not (isinstance(r[2], str) and r[2].startswith("MS") and isinstance(r[7], (int, float))):
            continue
        for hz, rpm in (("50", r[4]), ("60", r[5])):
            if isinstance(rpm, (int, float)):
                rows.append({"size": r[2], "phase": None, "motor_kw": r[3], "frequency_hz": hz, "rpm": rpm,
                             "max_torque_nm": r[7], "rated_torque_nm": None,
                             "source": f"NOAH-BACK-2024 TORQUE BACK DATA {i}행",
                             "note": "상이 적혀 있지 않다 — 삼상이면 3"})
    wb.close()
    return rows


def noah_tech(m: Master) -> Workbook:
    wb = Workbook()
    readme(wb, "NOAH 기술", [
        ("Actuators", "모델(크기 + 출력 플랜지)마다 한 줄. 베이스 한도(질문 A-1) · 무게 · starts/hour · 핸들 지름(D-1) · MS 사양(E-2)"),
        ("ActuatorSpeeds", "MS 토크표(E-1). 회색 줄은 견적 워크북 TORQUE BACK DATA 값 — 맞으면 두고, 다르면 고치고, "
                           "단상 · BLDC · 50 Hz 줄을 더해 주십시오"),
        ("기어조합", "액추에이터 베이스와 삼보 기어 'M' 입력의 짝(C-1)"),
        ("질문", "칸 하나로 답하기 어려운 질문(A-1 · A-3 · D-1 · E-2)"),
    ])
    schema_sheet(wb, schema.ACTUATORS, m.rows(schema.ACTUATORS) + MS_MODELS, schema.NOAH_TECH)
    schema_sheet(wb, schema.ACTUATOR_SPEEDS, ms_speeds() + [{} for _ in range(SPARE_ROWS)], schema.NOAH_TECH)
    sizes = list(dict.fromkeys(r["size"] for r in m.rows(schema.ACTUATORS))) + ["MS01", "MS02", "MS03", "MS04"]
    gears = [[g["gearbox"], "웜" if g["gear_type"] == "worm" else "베벨", g["series"], ", ".join(g["output_flanges"] or ())]
             for g in m.rows(schema.GEARBOXES)]
    question_sheet(wb, "기어조합", "질문 C-1: 액추에이터 베이스(열 머리 = 크기)와 삼보 기어 'M' 입력이 맞으면 Y, 안 맞으면 N, "
                   "어댑터 · 플레이트가 필요하면 그 내용을 적어 주십시오.",
                   ["삼보 기어 (NOAH 품명)", "형식", "계열", "출력 플랜지"], sizes, gears, {1: 18})
    question_sheet(wb, "질문", "칸 하나로 답하기 어려운 질문입니다. 메일 본문의 같은 번호를 봐 주십시오.",
                   ["번호", "질문", "참고"], ["회신"], [
                       ["A-1", "베이스 표 '최대토크' 열의 뜻 (MA 카탈로그 2025 p.9 = GECK-Ver.A p.7)",
                        "① Non-Thrust(Key) 베이스의 한도 ② Thrust 베이스의 한도 ③ 이전 판 액추에이터 최대 토크. "
                        "베이스마다 Rev G 토크에서 쓸 수 있는 한도는 Actuators 시트 key_max_torque_nm · thrust_max_torque_nm에"],
                       ["A-3", "MA의 stall 토크 — 모터 최대 토크의 몇 배입니까?",
                        "MAST(밸브 허용 토크)와 비교합니다. Rotork 가이드 p.56–57은 지능형 1.5배, 비지능형 2배를 씁니다"],
                       ["D-1", "starts/hour가 ON-OFF와 MODULATING에서 다르면 크기마다 둘 다",
                        "Actuators 시트 max_starts_per_hour에는 ON-OFF 값을 적어 주십시오"],
                       ["E-2", "MS 옵션 가능 여부", "예: 단상에서 PCU · CPT를 뺀다(GECK-Ver.A p.11 주석)"],
                   ], {1: 8, 2: 50, 3: 70, 4: 50})
    return wb


# ── NOAH 영업 ───────────────────────────────────────────────────

MS_PRICES_ASKED = [  # 원본에 행이 없는 MS 가격 — 견적에서 본 크기 · 출력 (값은 문서에 없다)
    ("MS04", 5.5, None), ("MS04", 7.5, None), ("MS01", 0.55, "단상"), ("MS01", 0.3, "BLDC"), ("MS01", 0.5, "BLDC"),
]
RULE_KO = {"duty=Modulating": "MODULATING 듀티", "enclosure=Explosionproof": "방폭 요구", "supply=option": "옵션 전압(500–600 V)"}


def noah_sales(m: Master) -> Workbook:
    wb = Workbook()
    readme(wb, "NOAH 영업", [
        ("ActuatorPrices", "빈 액추에이터 가격 (크기 × 모터 출력)"),
        ("GearboxPrices", "가격이 없는 삼보 기어 (원가 · 배율)"),
        ("OptionPrices", "가격이 없는 옵션 (size * = 모든 크기)"),
        ("질문", "가격 기준"),
    ])
    prices = m.rows(schema.ACTUATOR_PRICES)
    have = {(r["size"], r["motor_kw"]) for r in prices}
    speeds = list(dict.fromkeys((s["size"], s["motor_kw"]) for s in m.rows(schema.ACTUATOR_SPEEDS)))
    rows = [r for r in prices if not known(r["price_krw"])]
    rows += [{"size": s, "motor_kw": kw, "note": "토크표에 있는데 가격 행이 없다"} for s, kw in speeds if (s, kw) not in have]
    rows += [{"size": s, "motor_kw": kw, "note": f"{what} — 견적에서 본 출력, 문서에 없다" if what else None}
             for s, kw, what in MS_PRICES_ASKED if (s, kw) not in have]
    schema_sheet(wb, schema.ACTUATOR_PRICES, rows, schema.NOAH_SALES)

    gear_prices = {r["gearbox"]: r for r in m.rows(schema.GEARBOX_PRICES)}
    rows = [{"gearbox": g["gearbox"]} if g["gearbox"] not in gear_prices else gear_prices[g["gearbox"]]
            for g in m.rows(schema.GEARBOXES)]
    schema_sheet(wb, schema.GEARBOX_PRICES, [r for r in rows if not (known(r.get("cost_krw")) and known(r.get("markup")))],
                 schema.NOAH_SALES)

    priced = {r["option"] for r in m.rows(schema.OPTION_PRICES)}
    ruled = {r["option"]: r["when"] for r in m.rows(schema.OPTION_RULES)}
    rows = [{"option": o["option"], "size": "*",
             "note": f"{RULE_KO.get(ruled[o['option']], ruled[o['option']])}에 붙는 옵션" if o["option"] in ruled else None}
            for o in m.rows(schema.OPTIONS) if o["option"] not in priced]
    schema_sheet(wb, schema.OPTION_PRICES, rows, schema.NOAH_SALES)

    question_sheet(wb, "질문", "질문 1–3: 가격 기준.", ["번호", "항목", "지금 상태"], ["회신", "비고"], [
        ["1", "가격 BACK DATA (2024-02-15)의 기준", "원가 / 판매가 / 그 밖 — 문서에 없다"],
        ["1", "더 새 가격표", "있으면 날짜와 파일"],
        ["2", "INCHING 옵션", "E열 100,000원과 H열 120,000원(= E × 1.2)이 같이 있다"],
        ["3", "기어박스 배율 '20% UP' (× 1.2)", "삼보 원가 × 1.2 — 지금도 쓰는가"],
    ], {1: 6, 2: 32, 3: 44, 4: 30, 5: 30})
    return wb


# ── 삼보 ────────────────────────────────────────────────────────

CATALOGUE_CHECKS = [
    ["p.197 · p.103 · p.105", "SBWG-05 출력 플랜지", "기술 자료: F-30 / F-25 (OPTION)", "선정표: (F-20), F-25, F-30"],
    ["p.194–202 · p.184–191", "플랜지 표기 '(F-20)' 괄호의 뜻", "예: SBWG-35 'F-25, (F-20) / F-16 (OPTION)'",
     "예: SB-V2 '(F-20) / F-14, F-16 (OPTION)'"],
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


def sambo(m: Master) -> Workbook:
    wb = Workbook()
    readme(wb, "삼보산업", [
        ("Gearboxes", "기어마다 한 줄 — 품명은 카탈로그 모델 + 'M'(예: SBWG-35-1SM = SBWG-35-1S + M). "
                      "M·O·V(전동 액추에이터 입력) 사양: 입력 플랜지(ISO 5210) · 입력축 지름 · 최대 입력 회전수 · 무게 · IP. "
                      "입력축 키 · 방폭 · 어댑터는 비고에 적어 주십시오"),
        ("카탈로그확인", "카탈로그 2020에서 쪽끼리 다르거나 뜻을 모르는 칸 (질문 4–6)"),
        ("질문", "품명 끝 'M'의 뜻 (질문 1)"),
    ])
    schema_sheet(wb, schema.GEARBOXES, m.rows(schema.GEARBOXES), schema.SAMBO, external=True)
    question_sheet(wb, "카탈로그확인", "질문 4–6: 카탈로그 2020에서 쪽끼리 다르거나 뜻을 모르는 칸.",
                   ["쪽", "항목", "값 A", "값 B"], ["회신", "비고"], CATALOGUE_CHECKS, {1: 20, 2: 28, 3: 34, 4: 34, 5: 30})
    question_sheet(wb, "질문", "질문 1.", ["번호", "질문", "참고"], ["회신"], [
        ["1", "NOAH가 주문하는 품명 끝 'M'(SBWG-35-1SM, SB-V2HM)이 카탈로그 p.29 · 103의 M·O·V 옵션입니까?",
         "M·O·V = 전동 액추에이터 입력 플랜지로 읽었습니다"],
    ], {1: 6, 2: 70, 3: 50, 4: 40})
    return wb


def build(master: Path, out: Path) -> list[Path]:
    m = Master(master)
    out.mkdir(parents=True, exist_ok=True)
    made = []
    for name, wb in ((f"{DATE}_NOAH기술_회신양식.xlsx", noah_tech(m)), (f"{DATE}_NOAH영업_회신양식.xlsx", noah_sales(m)),
                     (f"{DATE}_삼보_회신양식.xlsx", sambo(m))):
        wb.save(out / name)
        made.append(out / name)
        print(f"만듦: {out / name} ({', '.join(wb.sheetnames)})")
    return made


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    parser.add_argument("--master", type=Path, default=ROOT / "master", help="원본 폴더 (기본: 저장소 master/)")
    parser.add_argument("--out", type=Path, default=OUT, help="양식을 둘 폴더 (기본: output/requests/)")
    args = parser.parse_args(argv)
    build(args.master, args.out)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
