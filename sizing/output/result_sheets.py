"""⑤ 결과 워크북 — `선정`·`검증`·`대안`·`빈 칸`·`가격` 시트를 새 파일로 쓴다 (내보내기).

밸브 데이터 엑셀에는 쓰지 않는다(2026-12-01 사용자 결정: 엑셀은 밸브 데이터 입력에만). 도구는 결과 워크북을 다시 읽지 않는다.
결과에는 ICO 원가·고객 배수·과거 판매가가 들어가므로 맨 위에 "내부용"을 적는다.
값과 문장은 content.py가 만들고(화면과 같다), 여기서는 엑셀에 그리기만 한다.
"""
from __future__ import annotations

import io

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .. import palette
from .. import workbook_schema as W
from ..domain.status import Status
from .content import (PRICE_COLUMNS, SELECTION_COLUMNS, PriceSheet, ResultRow, fmt, nearest_rejected, price_values,
                      selection_values, summary_text)
from .explain import build_explanation

BANNER = "내부용 — ICO 원가가 들어 있다. 고객에게 보내지 않는다."
PRICE_BANNER = "내부용 — ICO 원가·고객 배수·과거 판매가가 들어 있다. 고객에게 보내지 않는다."

__all__ = ["BANNER", "PRICE_BANNER", "ResultRow", "write_results", "results_workbook_bytes"]


def _fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def _banner(ws, text=BANNER):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, color="C00000")


def write_results(wb, rows: list[ResultRow], project, catalog_note: str = "", prices: PriceSheet | None = None) -> None:
    for name in W.RESULT_SHEETS:
        if name in wb.sheetnames:
            del wb[name]
    _sheet_selection(wb, rows, project, catalog_note)
    _sheet_trace(wb, rows)
    _sheet_alternatives(wb, rows)
    _sheet_missing(wb, rows)
    _sheet_price(wb, prices)


def results_workbook_bytes(rows: list[ResultRow], project, catalog_note: str = "",
                           prices: PriceSheet | None = None) -> bytes:
    """결과 워크북(새 파일) — 결과 시트 다섯만 든다."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_results(wb, rows, project, catalog_note, prices)
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()


SEL_WIDTHS = [10, 5, 18, 12, 14, 22, 14, 9, 7, 9, 10, 10, 10, 11, 12, 9, 7, 24, 13, 12, 70, 6]


def _sheet_selection(wb, rows, project, catalog_note):
    ws = wb.create_sheet("선정")
    _banner(ws)
    pol_mt, pol_pt = project.policy_multi, project.policy_part

    def tol(p):
        return f", 부족 허용오차 {p.shortfall_tol * 100:g}%" if p.shortfall_tol else ""

    fams = ", ".join(sorted(project.pt_families))
    ws["A2"] = (f"사이징 상수 — Multi-turn: {pol_mt.name} (SF {pol_mt.sf or '미지정'}, 마진 {pol_mt.torque_margin:.0%}, "
                f"작동시간 여유 {pol_mt.op_time_margin:.0%}{tol(pol_mt)}) / "
                f"Part-turn [{fams}]: {pol_pt.name} (SF {pol_pt.sf or '미지정'}, 마진 {pol_pt.torque_margin:.0%}"
                + (f", 설정 단위 {pol_pt.setting_step:.0%}" if pol_pt.setting_step else "") + f"{tol(pol_pt)}). "
                + catalog_note)
    hdr = 4
    for i, (h, w) in enumerate(zip(SELECTION_COLUMNS, SEL_WIDTHS), 1):
        c = ws.cell(hdr, i, h)
        c.font = Font(bold=True)
        c.fill = _fill(palette.HEADER_RESULT)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    problems_col = SELECTION_COLUMNS.index("문제·확인 사항") + 1
    cost_col = SELECTION_COLUMNS.index("ICO 원가 (KRW)") + 1
    r = hdr + 1
    for rr in rows:
        values = selection_values(rr)
        for i, v in enumerate(values, 1):
            c = ws.cell(r, i, v)
            c.alignment = Alignment(wrap_text=(i == problems_col), vertical="top")
        ws.cell(r, 5).fill = _fill(palette.STATUS[rr.selection.status])
        if values[cost_col - 1] is not None:
            ws.cell(r, cost_col).number_format = "#,##0"
        r += 1
    ws.freeze_panes = ws.cell(hdr + 1, 4)


def _sheet_trace(wb, rows):
    """검증 시트 = 산출 근거 (화면 탭 3 상세와 같은 내용, explain.py): 변수(입력·설정·모델 값과 역할) → 계산 단계 →
    본품 + 구성 → 왜 이 모델인가 → 점검표 행별 판정 → 독립 검증 → 탈락 후보."""
    ws = wb.create_sheet("검증")
    _banner(ws)
    ws["A2"] = ("태그마다 선정에 쓴 값이 어디서 왔고(입력·설정·모델 표) 무슨 역할을 하는지, 계산 단계를 식·숫자·출처와 함께 "
                "적는다. 손으로 따라 계산할 수 있다.")
    for col, w in zip("ABCDEF", (16, 24, 22, 58, 26, 60)):
        ws.column_dimensions[col].width = w
    bold = Font(bold=True)
    r = 4
    for rr in rows:
        s = rr.selection
        ws.cell(r, 1, f"{s.tag.tag} ({s.tag.sheet} {s.tag.line}행)").font = bold
        ws.cell(r, 2, s.best.label if s.best else "선정 없음").font = bold
        ws.cell(r, 3, str(s.status)).fill = _fill(palette.STATUS[s.status])
        r += 1
        ex = build_explanation(s)
        if ex:
            for v in ex.variables:
                vals = (f"변수 · {v.group}", v.name, v.value + (f" {v.flag}" if v.flag else ""), v.where, v.role)
                for i, x in enumerate(vals, 2):
                    ws.cell(r, i, x)
                r += 1
            for st in ex.steps:
                vals = (f"단계 {st.no}", st.title, f"{st.formula}  ⇒  {st.calc}" if st.formula else st.calc,
                        f"{st.result} {st.verdict}".strip(), st.role + (f" [{st.source}]" if st.source else ""))
                for i, x in enumerate(vals, 2):
                    ws.cell(r, i, x)
                r += 1
            for line in ex.config:
                ws.cell(r, 2, "본품 + 구성")
                ws.cell(r, 4, line)
                r += 1
            for line in ex.why:
                ws.cell(r, 2, "왜 이 모델인가")
                ws.cell(r, 4, line)
                r += 1
        if s.best:
            for v in s.best.verdicts:
                ws.cell(r, 2, f"점검 · {v.row.label}")
                ws.cell(r, 3, str(v.status)).fill = _fill(palette.STATUS[v.status])
                ws.cell(r, 4, v.message)
                ws.cell(r, 6, v.source)
                r += 1
        if rr.verify is not None:
            ws.cell(r, 2, "독립 검증")
            ws.cell(r, 4, "; ".join(f"{c.name} {c.result} ({c.detail})" for c in rr.verify.checks))
            r += 1
        for c, why in nearest_rejected(s, 3):
            ws.cell(r, 2, "탈락 후보")
            ws.cell(r, 4, f"{c.label}: {why.row.item} — {why.message}" if why else c.label)
            r += 1
        r += 1


def _sheet_alternatives(wb, rows):
    ws = wb.create_sheet("대안")
    _banner(ws)
    hdr = ["Tag No", "순위", "후보", "판정", "출력 토크 (kg.m)", "작동시간 (s)", "필요 옵션", "ICO 원가 (KRW)", "문제·확인 사항"]
    for i, h in enumerate(hdr, 1):
        c = ws.cell(3, i, h)
        c.font = Font(bold=True)
        c.fill = _fill(palette.HEADER_RESULT)
    for col, w in zip("ABCDEFGHI", (18, 5, 24, 14, 10, 10, 24, 13, 80)):
        ws.column_dimensions[col].width = w
    r = 4
    for rr in rows:
        s = rr.selection
        cands = ([s.best] if s.best else []) + list(s.alternatives[:9])
        for n, c in enumerate(cands, 1):
            cap = c.data("capacity")
            vals = [s.tag.tag, n, c.label, str(c.status), fmt(cap.kgm, 2) if cap else None,
                    fmt(c.data("op_time_s")), ", ".join(c.needs_options),
                    c.cost.total if c.cost else None,
                    "; ".join(f"{v.status.icon} {v.row.item}: {v.message}" for v in c.problems)]
            for i, v in enumerate(vals, 1):
                ws.cell(r, i, v)
            ws.cell(r, 4).fill = _fill(palette.STATUS[c.status])
            r += 1


def _sheet_missing(wb, rows):
    ws = wb.create_sheet("빈 칸")
    ws["A1"] = "선정에 걸린 모델 정보 테이블의 빈 칸 (제공 부서별). 전체 목록은 gaps.py 보고서."
    hdr = ["제공 부서", "표", "행", "열", "걸린 태그 수"]
    for i, h in enumerate(hdr, 1):
        ws.cell(3, i, h).font = Font(bold=True)
    agg = {}
    for rr in rows:
        b = rr.selection.best
        if not b:
            continue
        for m in b.missing:
            agg[(m.provider, m.table, m.key, m.column)] = agg.get((m.provider, m.table, m.key, m.column), 0) + 1
    r = 4
    for (prov, table, key, col), n in sorted(agg.items()):
        for i, v in enumerate((prov or "—", table, key, col, n), 1):
            ws.cell(r, i, v)
        if prov in palette.PROVIDER:
            ws.cell(r, 1).fill = _fill(palette.PROVIDER[prov])
        r += 1
    for col, w in zip("ABCDE", (12, 16, 28, 22, 10)):
        ws.column_dimensions[col].width = w


PRICE_WIDTHS = [10, 5, 18, 22, 6, 13, 6, 13, 18, 13, 24, 13, 28, 18, 13, 15, 8, 8, 60]
_MONEY = {"ICO 원가 (KRW)", "제안가 (KRW)", "같은 구성 최근가 (KRW)", "같은 고객 같은 구성 최근가 (KRW)", "최종 단가 (KRW)",
          "금액 (KRW)"}


def _sheet_price(wb, prices: PriceSheet | None):
    """가격 시트 — ICO 원가, 고객 배수, 제안가, 과거 판매가, 사용자가 정한 최종 단가, 합계·마진."""
    ws = wb.create_sheet("가격")
    _banner(ws, PRICE_BANNER)
    header = prices.header if prices else ["가격 정보 없음"]
    for i, line in enumerate(header, 2):
        ws.cell(i, 1, line)
    hdr = len(header) + 3
    for i, (h, w) in enumerate(zip(PRICE_COLUMNS, PRICE_WIDTHS), 1):
        c = ws.cell(hdr, i, h)
        c.font = Font(bold=True)
        c.fill = _fill(palette.HEADER_DECISION if h == "최종 단가 (KRW)" else palette.HEADER_RESULT)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    if prices is None:
        return
    money_cols = [i for i, h in enumerate(PRICE_COLUMNS, 1) if h in _MONEY]
    pct_col = PRICE_COLUMNS.index("마진율") + 1
    notes_col = PRICE_COLUMNS.index("확인 사항") + 1
    r = hdr + 1
    for p in prices.summary.lines:
        for i, v in enumerate(price_values(p), 1):
            c = ws.cell(r, i, v)
            c.alignment = Alignment(wrap_text=(i == notes_col), vertical="top")
        for i in money_cols:
            ws.cell(r, i).number_format = "#,##0"
        ws.cell(r, pct_col).number_format = "0.0%"
        r += 1
    sm = prices.summary
    total = {"Tag No": "합계", "Q'ty": sm.qty, "금액 (KRW)": sm.amount_total,
             "최종/ICO": (round(sm.ratio, 3) if sm.ratio is not None else None),
             "마진율": (round(sm.margin, 4) if sm.margin is not None else None), "확인 사항": summary_text(sm)}
    for i, h in enumerate(PRICE_COLUMNS, 1):
        if h in total:
            c = ws.cell(r, i, total[h])
            c.font = Font(bold=True)
    ws.cell(r, PRICE_COLUMNS.index("금액 (KRW)") + 1).number_format = "#,##0"
    ws.cell(r, pct_col).number_format = "0.0%"
    ws.freeze_panes = ws.cell(hdr + 1, 4)
