"""원본(사이징 · 가격) — 읽기 · 점검 · 엔진이 쓰는 객체 (화면 Data Admin, 명령줄 check).

- 읽기 오류가 없는 원본만 객체가 된다: 사이징 → Catalog(엔진) · OptionCatalog(Product options), 가격 → PriceBook.
- 점검(sizing/master/checks.py): 부모 행이 없는 자식 행은 오류([Match]를 막는다), 그 밖은 경고. 빈 칸은 시트 · 열별로 센다.
- 원본은 읽을 때마다 전부 점검한다 — 따로 "불러오기"를 하지 않는다. 읽은 뒤 엑셀 파일이 바뀌면(고친 시각 · 크기) 다시 읽으라고 알린다.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import OptionCatalog
from sizing.domain.pricing import PriceBook
from sizing.domain.values import known
from sizing.master import checks
from sizing.master.reader import LoadedWorkbook, read_workbook
from sizing.master.schema import DISPLAY, RULE, UNREAD, WORKBOOKS

PRICE_LIST = ("name", "date", "currency")  # prices.xlsx Meta — 어느 가격표인가
# 빈 칸을 나눠 보이는 순서와 화면 글 — 그 열을 어디에 쓰는가 (schema.Column.use)
BLANK_USES = {RULE: "Sizing", DISPLAY: "Display only", UNREAD: "Not read"}


class MasterData:
    """원본 폴더 하나. read()가 다시 읽고 객체를 새로 만든다."""

    books = WORKBOOKS  # 사이징(sizing.xlsx) · 가격(prices.xlsx)

    def __init__(self, folder: Path) -> None:
        self.folder = Path(folder)
        self.loaded: dict[str, LoadedWorkbook] = {}
        self.catalog: Catalog | None = None
        self.options: OptionCatalog | None = None
        self.prices: PriceBook | None = None
        self.read()

    def read(self) -> None:
        self.loaded = {b.name: read_workbook(self.folder / b.filename, b) for b in self.books
                       if (self.folder / b.filename).exists()}
        # 시트 · 원본 사이 점검 (관계 · 값 규칙) — 오류는 [Match]를 막는다
        for name, issues in checks.check(self.loaded).items():
            self.loaded[name].issues.extend(issues)
        rows = {n: {s: t.rows for s, t in lw.tables.items()} for n, lw in self.loaded.items() if not lw.errors}
        self.catalog = Catalog(rows["sizing"]) if "sizing" in rows else None
        self.options = OptionCatalog(rows["sizing"]) if "sizing" in rows else None
        self.prices = PriceBook(rows["prices"]) if "prices" in rows else None

    def price_list(self) -> str:
        """어느 가격표인가 — prices.xlsx Meta의 이름 · 날짜 · 통화 한 줄. 가격 원본을 못 읽었으면 빈 글자."""
        meta = self.prices.meta if self.prices else {}
        parts = [str(meta[k]) for k in PRICE_LIST if known(meta.get(k))]
        return "Price list: " + " · ".join(parts) if parts else ""

    def status(self) -> list[dict[str, Any]]:
        """원본마다 ✓(읽었고 오류 없음) · ⚠(읽은 뒤 파일이 바뀌었다) · ✗(오류 · 파일 없음), 시트별 행 수, 점검 오류 · 경고.
        about = 그 원본을 한 줄로 (가격 원본: 어느 가격표인가)."""
        out = []
        for book in self.books:
            path = self.folder / book.filename
            lw = self.loaded.get(book.name)
            if lw is None:
                out.append({"workbook": book.filename, "title": book.title, "state": "✗", "path": str(path), "changed": path.exists(),
                            "about": "", "errors": ["파일이 없다"], "warnings": [], "sheets": []})
                continue
            out.append({
                "workbook": book.filename, "title": book.title, "path": str(lw.path), "changed": lw.stale,
                "state": "✗" if lw.errors else ("⚠" if lw.stale else "✓"),
                "about": self.price_list() if book.name == "prices" else "",
                "errors": [str(e) for e in lw.errors],
                "warnings": [str(i) for i in lw.issues if i.level == checks.WARN],
                "sheets": [{"name": s.name, "rows": len(lw.tables[s.name].rows)} for s in book.sheets],
            })
        return out

    def blank_cells(self) -> list[dict[str, Any]]:
        """빈 칸(미확인) — 시트 · 열별 개수와 그 행(앞 몇 개), 그 열의 쓰임(use · 화면 글 used_for). 판정에 쓰는 열이 먼저,
        결과에 보이기만 하는 열, 지금 읽지 않는 열의 순서다 — 채우면 ⚠ 미확인 판정이 줄어드는 것은 앞의 것이다."""
        order = list(BLANK_USES)
        cells = sorted(checks.blanks(self.loaded.values()), key=lambda c: order.index(c.use))   # 같은 쓰임 안에서는 시트 · 열 순서 그대로
        return [{"sheet": c.sheet, "column": c.column, "count": c.count, "keys": ", ".join(c.keys), "use": c.use,
                 "used_for": BLANK_USES[c.use]} for c in cells]

    @property
    def ready(self) -> bool:
        """원본을 모두 읽었고 오류가 없다."""
        return len(self.loaded) == len(self.books) and not any(lw.errors for lw in self.loaded.values())

    def changed_files(self) -> list[str]:
        """읽은 뒤 바뀐 원본 파일 — 다시 읽기 전에는 옛 값으로 계산하게 된다."""
        return [s["workbook"] for s in self.status() if s["changed"]]
