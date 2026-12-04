"""원본(사이징 · 구성 · 가격) — 읽기 · 점검 · 엔진이 쓰는 객체 (화면 Data Admin).

- 읽기 오류가 없는 원본만 객체가 된다: 사이징 → Catalog(엔진), 구성 → OptionCatalog(구성 단계), 가격 → PriceBook.
- 점검(sizing/master/checks.py): 같은 원본 안의 끊긴 관계는 오류([Match]를 막는다), 그 밖은 경고. 빈 칸은 채울 곳별로 센다.
- 원본은 읽을 때마다 전부 점검한다 — 따로 "불러오기"를 하지 않는다. 읽은 뒤 엑셀 파일이 바뀌면(고친 시각 · 크기) 다시 읽으라고 알린다.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import OptionCatalog
from sizing.domain.pricing import PriceBook
from sizing.master import checks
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
        # 시트 · 원본 사이 점검 (참조 · 값 규칙) — 오류는 [Match]를 막는다
        for name, issues in checks.check(self.loaded).items():
            self.loaded[name].issues.extend(issues)
        rows = {n: {s: t.rows for s, t in lw.tables.items()} for n, lw in self.loaded.items() if not lw.errors}
        self.catalog = Catalog(rows["sizing"]) if "sizing" in rows else None
        self.options = OptionCatalog(rows["configuration"]) if "configuration" in rows else None
        self.prices = PriceBook(rows["prices"]) if "prices" in rows else None

    def status(self) -> list[dict[str, Any]]:
        """원본마다 ✓(읽었고 오류 없음) · ⚠(읽은 뒤 파일이 바뀌었다) · ✗(오류 · 파일 없음), 시트별 행 수, 점검 오류 · 경고."""
        out = []
        for book in self.books:
            path = self.folder / book.filename
            lw = self.loaded.get(book.name)
            if lw is None:
                out.append({"workbook": book.filename, "title": book.title, "state": "✗", "path": str(path), "changed": path.exists(),
                            "errors": ["파일이 없다"], "warnings": [], "sheets": []})
                continue
            out.append({
                "workbook": book.filename, "title": book.title, "path": str(lw.path), "changed": lw.stale,
                "state": "✗" if lw.errors else ("⚠" if lw.stale else "✓"),
                "errors": [str(e) for e in lw.errors],
                "warnings": [str(i) for i in lw.issues if i.level == checks.WARN],
                "sheets": [{"name": s.name, "rows": len(lw.tables[s.name].rows)} for s in book.sheets],
            })
        return out

    def blank_cells(self) -> list[dict[str, Any]]:
        """채울 곳별 빈 칸(미확인) — NOAH 기술 · NOAH 영업 · 삼보에 물을 것."""
        return [{"provider": g.provider, "count": g.count,
                 "cells": [{"sheet": c.sheet, "column": c.column, "count": c.count, "keys": ", ".join(c.keys)} for c in g.cells]}
                for g in checks.blanks(self.loaded.values())]

    @property
    def ready(self) -> bool:
        """원본을 모두 읽었고 오류가 없다."""
        return len(self.loaded) == len(self.books) and not any(lw.errors for lw in self.loaded.values())

    def changed_files(self) -> list[str]:
        """읽은 뒤 바뀐 원본 파일 — 다시 읽기 전에는 옛 값으로 계산하게 된다."""
        return [s["workbook"] for s in self.status() if s["changed"]]
