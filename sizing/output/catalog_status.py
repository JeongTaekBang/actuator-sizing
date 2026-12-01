"""⑤ 모델 정보 테이블 상태 — 빈 칸을 제공 부서 색으로 칠한 표, 부서별 요청 목록, 출처 충돌.

칸 상태는 `collect`가 한 번 정하고, 엑셀 렌더러(`render`, gaps.py)와 화면 탭 5가 같이 쓴다.
- 채움(흰색) / 빈 칸은 _schema.csv의 제공 부서 색 / N/A(해당 없음)는 회색 글자 / conflicts.csv에 걸린 칸은 빨강.
- 계산 필수(use=calc) 빈 칸은 굵은 테두리. 이 칸이 비면 그 모델은 사이징할 수 없다.
- 가격 표(ico_supplement·customer_terms)도 같은 규칙이다. 보충표의 가격 빈 칸은 "NOAH 영업 요청"에 들어간다.
- 부서별 요청 시트(NOAH 기술·NOAH 영업·삼보·RCK 내부)는 빈 칸만 모은다. 상대 부서에 그대로 보낼 수 있다.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field

from .. import palette

TABLE_KEYS = {
    "actuator_na": ["code"], "actuator_sa": ["code", "type"], "actuator_ma": ["model", "motor_kw", "hz", "rpm"],
    "actuator_ma_base": ["model", "flange"], "electrical": ["code", "type", "voltage_v", "phase"],
    "options": ["code", "option"], "enclosure": ["group"], "flanges": ["standard", "flange"],
    "gearbox_worm": ["code"],
    "ico_supplement": ["key"], "customer_terms": ["customer"],
}
PRICE_TABLES = ("ico_supplement", "customer_terms")
DEPTS = ["NOAH 기술", "NOAH 영업", "삼보", "RCK 내부"]
USE_TEXT = {"calc": "계산 필수", "check": "점검", "display": "견적서 표시", "price": "가격"}


@dataclass(frozen=True)
class Cell:
    value: str
    state: str              # filled | blank(부서 없음) | request(부서 요청) | na | conflict
    provider: str = ""      # request일 때 채울 부서
    calc: bool = False      # 계산 필수 빈 칸

    @property
    def fill(self) -> str | None:
        """칸 배경색 (palette.py — 엑셀과 화면이 같은 색)."""
        if self.state == "conflict":
            return palette.CONFLICT
        if self.state == "request":
            return palette.PROVIDER[self.provider]
        return None

    @property
    def font(self) -> str | None:
        return palette.NOT_APPLICABLE_FONT if self.state == "na" else None


@dataclass(frozen=True)
class Request:
    table: str
    key: str
    column: str
    description: str
    unit: str
    use: str


@dataclass
class TableStatus:
    table: str
    columns: list[str]
    descriptions: list[str]
    keys: list[str]
    rows: list[list[Cell]]

    @property
    def blanks(self) -> int:
        return sum(1 for row in self.rows for c in row if c.state == "request")


@dataclass
class CatalogStatus:
    tables: dict[str, TableStatus]
    requests: dict[str, list[Request]]
    conflicts: list = field(default_factory=list)

    @property
    def stats(self) -> dict:
        return {"tables": {t: (len(s.rows), s.blanks) for t, s in self.tables.items()},
                "requests": {d: len(v) for d, v in self.requests.items()}, "conflicts": len(self.conflicts)}


def legend() -> list[tuple[str, str, str]]:
    """(상태, 색, 뜻)"""
    rows = [("채움", palette.FILLED, "카탈로그·제조사 문서 값 (행의 *_source 열이 출처)")]
    rows += [(f"{d} 요청", palette.PROVIDER[d], "빈 칸 — 이 부서가 채울 값") for d in DEPTS]
    rows += [("출처 충돌", palette.CONFLICT, "문서끼리 값이 다르다 (출처 충돌 시트)"),
             ("계산 필수 빈 칸", "FFFFFF", "굵은 빨간 테두리(화면은 ‼) — 이 칸이 비면 그 모델은 사이징할 수 없다"),
             ("N/A", "FFFFFF", "회색 글자 — 해당 없음(그 모델에 없다). 빈 칸과 다르다")]
    return rows


def collect(repo) -> CatalogStatus:
    """repo: CatalogRepository (가격 표는 repo.prices에서 읽는다)."""
    raw = {**repo.raw_tables(), **repo.prices.raw_tables()}
    schema = repo.schema
    conflicts = [c for c in repo._conflicts() if c.status == "open"]
    conf = {(c.table, k, col) for c in conflicts for k in c.keys for col in c.columns}
    requests: dict[str, list[Request]] = {d: [] for d in DEPTS}
    tables = {}
    for table, keys in TABLE_KEYS.items():
        spec = schema.cols[table]
        cols = list(spec.keys())
        st = TableStatus(table, cols, [spec[c].description for c in cols], [], [])
        for row in raw[table]:
            key = " ".join(str(row.get(k, "")) for k in keys).strip()
            keyset = {row.get(keys[0], ""), key, "*"}
            cells = []
            for col in cols:
                v = row.get(col, "")
                sc = spec[col]
                if any((table, k, col) in conf for k in keyset):
                    cells.append(Cell(v, "conflict"))
                elif v == "":
                    if sc.use in ("key", "meta"):
                        cells.append(Cell(v, "blank"))
                        continue
                    prov = sc.provider if sc.provider in palette.PROVIDER else ""
                    cells.append(Cell(v, "request" if prov else "blank", prov, sc.use == "calc"))
                    if prov:
                        requests[prov].append(Request(table, key, col, sc.description, sc.unit, sc.use))
                elif v.upper() == "N/A":
                    cells.append(Cell(v, "na"))
                else:
                    cells.append(Cell(v, "filled"))
            st.keys.append(key)
            st.rows.append(cells)
        tables[table] = st
    for d in DEPTS:
        requests[d].sort(key=lambda x: (x.use != "calc", x.table, x.key))
    return CatalogStatus(tables, requests, conflicts)


def render(status: CatalogStatus):
    """색칠된 모델 정보 워크북: 범례, 표마다 시트, 부서별 요청 시트, 출처 충돌 시트."""
    import openpyxl
    from openpyxl.styles import Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    def fill(hex_):
        return PatternFill("solid", fgColor=hex_)

    bold_side = Side(style="medium", color="C00000")
    wb = openpyxl.Workbook()
    lg = wb.active
    lg.title = "범례"
    rows = [("상태", "색", "뜻")] + legend()
    for r, (a, color, c) in enumerate(rows, 1):
        lg.cell(r, 1, a).font = Font(bold=(r == 1))
        if r == 1:
            lg.cell(r, 2, color).font = Font(bold=True)
        else:
            lg.cell(r, 2, " ").fill = fill(color)
        lg.cell(r, 3, c).font = Font(bold=(r == 1))
    lg.column_dimensions["A"].width = 18
    lg.column_dimensions["C"].width = 70
    lg.cell(len(rows) + 2, 1, f"만든 날 {dt.date.today().isoformat()} · 원본 data/catalog/*.csv, data/pricing/*.csv · gaps.py")

    for table, st in status.tables.items():
        ws = wb.create_sheet(table)
        for i, (col, desc) in enumerate(zip(st.columns, st.descriptions), 1):
            ws.cell(1, i, col).font = Font(bold=True)
            ws.cell(2, i, desc).font = Font(italic=True, color="666666")
            ws.column_dimensions[get_column_letter(i)].width = max(10, min(28, len(col) + 4))
        for r, cells in enumerate(st.rows, 3):
            for i, c in enumerate(cells, 1):
                cell = ws.cell(r, i, c.value)
                if c.fill:
                    cell.fill = fill(c.fill)
                if c.calc:
                    cell.border = Border(left=bold_side, right=bold_side, top=bold_side, bottom=bold_side)
                if c.font:
                    cell.font = Font(color=c.font)
        ws.freeze_panes = "B3"

    for d in DEPTS:
        ws = wb.create_sheet(f"{d} 요청")
        hdr = ["표", "행", "열", "설명", "단위", "용도", "답 (채워 주세요)", "근거 문서·쪽"]
        for i, h in enumerate(hdr, 1):
            c = ws.cell(1, i, h)
            c.font = Font(bold=True)
            c.fill = fill(palette.PROVIDER[d])
        for r, q in enumerate(status.requests[d], 2):
            for i, v in enumerate((q.table, q.key, q.column, q.description, q.unit, USE_TEXT.get(q.use, q.use)), 1):
                ws.cell(r, i, v)
        for col, w in zip("ABCDEFGH", (16, 28, 22, 34, 8, 10, 18, 24)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"

    ws = wb.create_sheet("출처 충돌")
    hdr = ["표", "행", "열", "값 A", "출처 A", "값 B", "출처 B", "결정할 부서", "비고"]
    for i, h in enumerate(hdr, 1):
        ws.cell(1, i, h).font = Font(bold=True)
        ws.cell(1, i).fill = fill(palette.CONFLICT)
    for r, c in enumerate(status.conflicts, 2):
        for i, v in enumerate((c.table, "|".join(c.keys), "|".join(c.columns), c.value_a, c.source_a,
                               c.value_b, c.source_b, c.decide_by, c.note), 1):
            ws.cell(r, i, v)
    for col, w in zip("ABCDEFGHI", (16, 24, 18, 24, 34, 24, 34, 12, 60)):
        ws.column_dimensions[col].width = w
    return wb


def render_bytes(status: CatalogStatus) -> bytes:
    import io
    bio = io.BytesIO()
    render(status).save(bio)
    return bio.getvalue()


def build(repo):
    """gaps.py 호환: (워크북, 통계)."""
    status = collect(repo)
    return render(status), status.stats
