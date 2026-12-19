"""세션 조각 6 — 결과물: 데이터시트 · 견적서.

내용은 `sizing/output/content.py`가 만들고 엑셀은 렌더러(datasheet · quotation)가 쓴다. 여기서는 낼 수 있는지 보고 줄을 모아 넘긴다.
"""

from __future__ import annotations

from datetime import date

from sizing.output.content import quotation_options
from sizing.output.datasheet import datasheet_bytes
from sizing.output.quotation import FORM_NAME, quotation_bytes
from sizing.project import DEFAULT_NAME
from sizing.service import views
from sizing.service.session_product import SessionProduct
from sizing.service.session_state import default_templates_dir


def _listed(line_ids: list[str], shown: int = 10) -> str:
    """알림에 적는 줄 번호 — "Line 3, 5, 7". 많으면 앞의 몇 개와 개수."""
    more = f" … ({len(line_ids)}줄)" if len(line_ids) > shown else ""
    return "Line " + ", ".join(line_ids[:shown]) + more


class SessionDocuments(SessionProduct):
    """데이터시트(SST Batch 양식)와 견적서(1쪽 견적서 + 상세)."""

    # ── 데이터시트 ──
    def _unsized(self) -> list[str]:
        """[Match]를 돌리지 않은 줄 — Match 전이거나, 줄 · Batch settings · 원본이 바뀌어 결과를 지운 줄."""
        return [ln.line_id for ln in self.project.lines if ln.line_id not in self.results]

    def datasheet_notes(self) -> list[str]:
        """데이터시트를 내면서 알릴 것 — [Match]를 돌리지 않은 줄은 Output 칸이 빈 채로 나간다(SST의 Capture 상태)."""
        unsized = self._unsized()
        return [f"Match를 실행하지 않은 줄({_listed(unsized)})은 Output 칸이 빈 채로 출력됨 — [Match] 먼저 실행"] if unsized else []

    def datasheet(self) -> bytes:
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        return datasheet_bytes(items, self.project.settings.units, self.project.header)

    # ── 견적서 (1쪽 견적서 + 상세) ──
    def quotation_blocked(self) -> str | None:
        """견적서를 만들 수 없는 까닭 (없으면 None) — 양식 파일이 없다 · 사이징된 줄이 없다 · 모든 줄이 No match다 ·
        [Match]를 돌리지 않은 줄이 있다 · Quantity가 빈 줄이 있다(사용자 결정 2026-12-05). 안 돌린 줄을 "No match"로,
        빈 수량을 0원으로 내보내지 않는다. 원본이 바뀌면 다시 읽고 사이징할 때까지 막는다."""
        if changed := self._master_changed():
            return f"{changed}. 다시 읽은 뒤 [Match] 실행"
        form = default_templates_dir() / FORM_NAME
        if not form.is_file():
            return f"견적서 양식 없음: {form}"
        unsized = self._unsized()
        if not any(self.chosen(ln.line_id) for ln in self.project.lines):
            if unsized or not self.project.lines:
                return "사이징된 줄 없음 — [Match] 먼저 실행"
            return f"조건에 맞는 조합이 있는 줄 없음 (모든 줄이 {views.NO_MATCH}) — 견적서에 포함할 줄 없음"
        if unsized:
            return f"Match를 실행하지 않은 줄 있음 ({_listed(unsized)}) — [Match] 먼저 실행"
        blank = [ln.line_id for ln in self.project.lines if ln.quantity is None]
        if blank:
            return f"Quantity가 빈 줄 있음 ({_listed(blank)}) — 수량 입력 필요"
        return None

    def _option_names(self) -> dict[str, str | None]:
        """옵션 코드 → 이름 (원본 Options의 차례)."""
        return {o.code: o.name for o in self.configurator().catalog.options.values()}

    def quotation_notes(self) -> list[str]:
        """견적서를 내면서 알릴 것 — 단가 없이 실리는 줄(맞는 것이 없다 · 물건 값이 빠졌다)과 옵션(옵션 값이 빠졌다). 빼지는 않는다."""
        notes = []
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        for item in items:
            ln, quote = item.line, item.quote
            who = f"Line {ln.line_id}" + (f" {ln.valve_tag}" if ln.valve_tag else "")
            if item.match is None:
                notes.append(f"{who}: {views.NO_MATCH if item.sized else views.NOT_SIZED} — 단가 없이 포함됨")
            elif quote is None or quote.base_price is None:
                missing = ", ".join(p.item for p in quote.cost.lines if not p.option and p.price_krw is None) if quote else ""
                why = missing or (quote.multiplier_from if quote and quote.multiplier is None else "")
                notes.append(f"{who}: 가격 없음{f' ({why})' if why else ''} — 단가 빈 칸으로 포함됨")
        for row in quotation_options(items, self._option_names()):
            if row["unit_price"] is None:
                notes.append(f"Option {row['code']}: 가격 없음 — OPTION PRICE에 단가 빈 칸으로 포함됨 (Line {row['lines']})")
        return notes

    def quotation(self, today: date | None = None) -> bytes:
        """견적서 파일 — 양식(templates/quotation.xlsx)에 줄마다 고른 조합과 물건 값을, 1쪽의 OPTION PRICE 줄에 옵션 값을 채운다
        (값 = 원가 × 고객 배수). 만들 수 없으면(quotation_blocked) · 양식이 틀렸으면(TemplateError) ValueError다."""
        blocked = self.quotation_blocked()
        if blocked:
            raise ValueError(blocked)
        items = [self.sheet_line(ln.line_id) for ln in self.project.lines]
        name = None if self.project.name == DEFAULT_NAME else self.project.name  # 이름을 주지 않은 배치의 자리 표시는 싣지 않는다
        header = {**self.project.header, "description": self.project.header.get("description") or name}
        return quotation_bytes(items, self.project.settings.units, header, self._option_names(),
                               default_templates_dir() / FORM_NAME, today or date.today())
