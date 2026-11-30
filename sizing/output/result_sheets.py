"""⑤ 결과 시트 — 프로젝트 워크북에 `선정`·`검증`·`대안`·`빈 칸` 시트를 새로 쓴다.

입력 시트는 건드리지 않는다. 결과 시트는 매번 지우고 다시 쓰며, 도구가 다시 읽지 않는다.
결과에는 ICO 원가가 들어가므로 맨 위에 "내부용 — 고객 송부 금지"를 적는다.
"""
from __future__ import annotations

from dataclasses import dataclass

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .. import palette
from .. import workbook_schema as W
from ..domain.checklist import ChecklistRow
from ..domain.project import Motion
from ..domain.status import Status
from ..domain.verifier import VerifyResult

BANNER = "내부용 — ICO 원가가 들어 있다. 고객에게 보내지 않는다."


def _fill(hex_):
    return PatternFill("solid", fgColor=hex_)


@dataclass
class ResultRow:
    selection: object          # engine.Selection
    verify: VerifyResult | None
    errors: list[str]


def _fmt(x, nd=1):
    return None if x is None else round(x, nd)


def write_results(wb, rows: list[ResultRow], project, catalog_note: str = "") -> None:
    for name in W.RESULT_SHEETS:
        if name in wb.sheetnames:
            del wb[name]
    _sheet_selection(wb, rows, project, catalog_note)
    _sheet_trace(wb, rows)
    _sheet_alternatives(wb, rows)
    _sheet_missing(wb, rows)


SEL_COLS = [
    ("시트", 10), ("행", 5), ("Tag No", 18), ("Type", 12), ("판정", 14),
    ("Model", 22), ("Motor Power (kW)", 9), ("RPM", 7), ("Number of Turn", 9), ("Operating Time (sec)", 10),
    ("Torque (kg.m)", 10), ("OUTPUT SETTING TORQUE (%)", 10), ("OUTPUT SETTING TORQUE (kg.m)", 11),
    ("출력 플랜지", 9), ("실제 SF", 7), ("필요 옵션", 24), ("ICO 원가 (KRW)", 13), ("독립 검증", 12),
    ("문제·확인 사항", 70), ("대안 수", 6),
]


def _sheet_selection(wb, rows, project, catalog_note):
    ws = wb.create_sheet("선정")
    ws["A1"] = BANNER
    ws["A1"].font = Font(bold=True, color="C00000")
    pol_mt, pol_pt = project.policy_multi, project.policy_part

    def tol(p):
        return f", 부족 허용오차 {p.shortfall_tol * 100:g}%" if p.shortfall_tol else ""

    ws["A2"] = (f"사이징 상수 — Multi-turn: {pol_mt.name} (SF {pol_mt.sf or '미지정'}, 마진 {pol_mt.torque_margin:.0%}, "
                f"작동시간 여유 {pol_mt.op_time_margin:.0%}{tol(pol_mt)}) / "
                f"Part-turn: {pol_pt.name} (SF {pol_pt.sf or '미지정'}{tol(pol_pt)}). " + catalog_note)
    hdr = 4
    for i, (h, w) in enumerate(SEL_COLS, 1):
        c = ws.cell(hdr, i, h)
        c.font = Font(bold=True)
        c.fill = _fill(palette.HEADER_RESULT)
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(i)].width = w
    r = hdr + 1
    for rr in rows:
        s = rr.selection
        t = s.tag
        b = s.best
        a = b.drive.actuator if b else None
        mt = t.motion is Motion.MULTI_TURN
        cap = b.data("capacity") if b else None
        ratio = b.data("setting_ratio") if b else None
        st = s.status
        probs = []
        if rr.errors:
            probs += rr.errors
        probs += list(s.input_errors) + list(s.notes)
        if b:
            probs += [f"{v.status.icon} {v.row.item}: {v.message}" for v in b.problems]
        if b is None and not s.input_errors:
            reasons = {}
            for c in s.rejected:
                for v in c.verdicts:
                    if v.status is Status.FAIL:
                        reasons[v.row.item] = reasons.get(v.row.item, 0) + 1
            probs.append("맞는 모델 없음 — 탈락 사유: " + ", ".join(f"{k} {n}개" for k, n in reasons.items()))
            for c, why in _nearest_rejected(s, 1):
                probs.append(f"가장 가까운 후보 {c.label}: " + (f"{why.row.item} — {why.message}" if why else "불가"))
        vtxt = ""
        if rr.verify is not None:
            vtxt = "통과" if rr.verify.passed and not rr.verify.unknown else (
                "불충족" if not rr.verify.passed else "통과(미확인 있음)")
            if not rr.verify.passed:
                probs += [f"❌ 검증 {c.name}: {c.detail}" for c in rr.verify.failed]
        values = [
            t.sheet, t.line, t.tag, t.valve.kind, str(st),
            b.label if b else None,
            (a.motor_kw if mt and a else None), (a.rpm if mt and a else None),
            _fmt(t.valve.turns, 2) if mt else None, _fmt(b.data("op_time_s")) if b else None,
            _fmt(cap.kgm, 2) if cap else None,
            (round(ratio * 100) if ratio is not None else None),
            (_fmt(b.data("setting_torque").kgm, 2) if b and b.data("setting_torque") else None),
            ("/".join(b.drive.output_flanges(t.valve) or ()) if b else None),
            (_fmt(b.data("actual_sf"), 2) if b else None),
            (", ".join(b.needs_options) if b else None),
            (b.cost.total if b and b.cost else None),
            vtxt,
            "\n".join(probs),
            len(s.alternatives),
        ]
        for i, v in enumerate(values, 1):
            c = ws.cell(r, i, v)
            c.alignment = Alignment(wrap_text=(i == 19), vertical="top")
        ws.cell(r, 5).fill = _fill(palette.STATUS[st])
        if values[16] is not None:
            ws.cell(r, 17).number_format = "#,##0"
        r += 1
    ws.freeze_panes = ws.cell(hdr + 1, 4)


def _sheet_trace(wb, rows):
    ws = wb.create_sheet("검증")
    ws["A1"] = BANNER
    ws["A1"].font = Font(bold=True, color="C00000")
    ws["A2"] = "태그마다 선정에 쓴 숫자를 공식·입력·출처와 함께 적는다. 손으로 따라 계산할 수 있다."
    for col, w in zip("ABCDEF", (18, 26, 14, 60, 22, 60)):
        ws.column_dimensions[col].width = w
    r = 4
    for rr in rows:
        s = rr.selection
        ws.cell(r, 1, f"{s.tag.tag} ({s.tag.sheet} {s.tag.line}행)").font = Font(bold=True)
        ws.cell(r, 2, s.best.label if s.best else "선정 없음").font = Font(bold=True)
        ws.cell(r, 3, str(s.status)).fill = _fill(palette.STATUS[s.status])
        r += 1
        if s.best:
            for v in s.best.verdicts:
                ws.cell(r, 2, v.row.label)
                ws.cell(r, 3, str(v.status)).fill = _fill(palette.STATUS[v.status])
                ws.cell(r, 4, v.message)
                ws.cell(r, 6, v.source)
                r += 1
                for tl in v.trace:
                    ws.cell(r, 4, f"  {tl.label}: {tl.expr}")
                    ws.cell(r, 5, tl.result)
                    ws.cell(r, 6, tl.source)
                    r += 1
            if s.best.cost:
                lines = ", ".join(f"{l.item} {('미확인' if l.price is None else f'{l.price:,.0f}')}" for l in s.best.cost.lines)
                ws.cell(r, 2, "ICO 원가")
                ws.cell(r, 4, f"{lines} = {s.best.cost.total:,.0f}" if s.best.cost.total is not None else f"{lines} (합계 미확인)")
                ws.cell(r, 6, s.best.cost.book)
                r += 1
        if rr.verify is not None:
            ws.cell(r, 2, "독립 검증")
            ws.cell(r, 4, "; ".join(f"{c.name} {c.result} ({c.detail})" for c in rr.verify.checks))
            r += 1
        for c, why in _nearest_rejected(s, 3):
            ws.cell(r, 2, "탈락 후보")
            ws.cell(r, 4, f"{c.label}: {why.row.item} — {why.message}" if why else c.label)
            r += 1
        r += 1


def _nearest_rejected(s, n: int):
    """탈락한 후보 가운데 출력 토크가 가장 가까운(최적안보다 작은) n개와 그 첫 불가 사유."""
    best_cap = s.best.data("capacity") if s.best else None
    near = [c for c in s.rejected if c.data("capacity") is not None
            and (best_cap is None or c.data("capacity").nm <= best_cap.nm)]
    near.sort(key=lambda c: -c.data("capacity").nm)
    return [(c, next((v for v in c.verdicts if v.status is Status.FAIL), None)) for c in near[:n]]


def _sheet_alternatives(wb, rows):
    ws = wb.create_sheet("대안")
    ws["A1"] = BANNER
    ws["A1"].font = Font(bold=True, color="C00000")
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
            vals = [s.tag.tag, n, c.label, str(c.status), _fmt(cap.kgm, 2) if cap else None,
                    _fmt(c.data("op_time_s")), ", ".join(c.needs_options),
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
            c = ws.cell(r, i, v)
        if prov in palette.PROVIDER:
            ws.cell(r, 1).fill = _fill(palette.PROVIDER[prov])
        r += 1
    for col, w in zip("ABCDE", (12, 16, 28, 22, 10)):
        ws.column_dimensions[col].width = w
