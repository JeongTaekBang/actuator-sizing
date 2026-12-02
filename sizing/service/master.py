"""원본 세 파일(사이징 · 구성 · 가격) — 읽기 · 점검 · 불러온 기록 · 엔진이 쓰는 객체 (0단계 데이터, SST Data Admin).

- 읽기 오류가 없는 원본만 객체가 된다: 사이징 → Catalog(엔진), 구성 → OptionCatalog(구성 단계), 가격 → PriceBook.
- 점검(sizing/master/checks.py): 같은 원본 안의 끊긴 관계는 오류(불러오기를 막는다), 그 밖은 경고. 빈 칸은 채울 곳별로 센다.
- [불러오기]는 원본 셋을 한 기록으로 적는다 — 하나라도 오류가 있으면 아무것도 적지 않는다.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import OptionCatalog
from sizing.domain.pricing import PriceBook
from sizing.master import checks, registry
from sizing.master.reader import LoadedWorkbook, read_workbook
from sizing.master.schema import WORKBOOKS


class MasterData:
    """원본 폴더 하나. read()가 다시 읽고 객체를 새로 만든다."""

    books = WORKBOOKS  # 사이징(sizing.xlsx) · 구성(configuration.xlsx) · 가격(prices.xlsx)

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
        # 시트 · 원본 사이 점검 (참조 · 값 규칙) — 오류는 불러오기를 막는다
        for name, issues in checks.check(self.loaded).items():
            self.loaded[name].issues.extend(issues)
        rows = {n: {s: t.rows for s, t in lw.tables.items()} for n, lw in self.loaded.items() if not lw.errors}
        self.catalog = Catalog(rows["sizing"]) if "sizing" in rows else None
        self.options = OptionCatalog(rows["configuration"]) if "configuration" in rows else None
        self.prices = PriceBook(rows["prices"]) if "prices" in rows else None

    def status(self) -> list[dict[str, Any]]:
        """원본마다 ✓ · ⚠ · ✗, 시트별 행 수 · 지난번과의 변경 기록, 구조 v1→v2 비교, 점검 경고."""
        out = []
        for book in self.books:
            lw = self.loaded.get(book.name)
            if lw is None:
                out.append({"workbook": book.filename, "title": book.title, "state": "✗", "path": str(self.folder / book.filename),
                            "errors": ["파일이 없다"], "sheets": [], "accepted_at": None})
                continue
            st = registry.status(lw)
            out.append({
                "workbook": book.filename, "title": book.title, "state": st.state, "path": st.path,
                "sha256": st.file_sha256[:12], "accepted_at": st.accepted_at, "errors": [str(e) for e in lw.errors],
                "layout_from": st.layout_from, "layout": book.layout,
                "changed_cells": sum(len(c.cells) for s in st.sheets for c in s.changes),
                "changed_rows": sum(1 for s in st.sheets for c in s.changes if c.kind != "Modified"),
                "warnings": [str(i) for i in lw.issues if i.level == checks.WARN],
                "sheets": [{"name": s.name, "card": book.sheet(s.name).card, "rows": s.rows, "state": s.state, **s.counts(),
                            "changes": [{"kind": c.kind, "key": " | ".join(str(k) for k in c.key),
                                         "cells": "; ".join(f"{x.column}: {x.before} → {x.after}" for x in c.cells)}
                                        for c in s.changes]}
                           for s in st.sheets],
            })
        return out

    def blank_cells(self) -> list[dict[str, Any]]:
        """채울 곳별 빈 칸(미확인) — NOAH 기술 · NOAH 영업 · 삼보에 물을 것."""
        return [{"provider": g.provider, "count": g.count,
                 "cells": [{"sheet": c.sheet, "column": c.column, "count": c.count, "keys": ", ".join(c.keys)} for c in g.cells]}
                for g in checks.blanks(self.loaded.values())]

    def accept(self) -> None:
        """원본들을 함께 받아들인다 — 하나라도 오류가 있으면 아무것도 적지 않는다(반쯤 받아들인 기록이 남지 않게)."""
        bad = [f"{lw.book.filename} 오류 {len(lw.errors)}개" for lw in self.loaded.values() if lw.errors]
        if bad:
            raise ValueError(", ".join(bad) + " — 고친 뒤 불러온다")
        registry.accept(*self.loaded.values())  # 기록(state.json)은 한 번에 쓴다

    @property
    def ready(self) -> bool:
        return len(self.loaded) == len(self.books) and all(s["state"] == "✓" for s in self.status())
