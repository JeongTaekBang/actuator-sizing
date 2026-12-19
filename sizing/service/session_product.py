"""세션 조각 5 — 구성(Configuration: Product options · Options) · 최종 모델 · 가격(Price).

고른 조합에 옵션 · 핸들을 붙여 최종 모델(FinalModel)과 가격(Quote)을 낸다. 판단은 구성(Configurator) · 가격(PriceBook)이 한다.
"""

from __future__ import annotations

from typing import Any

from sizing.domain.configuration import Configurator, FinalModel, OptionCatalog, OptionChoice
from sizing.domain.pricing import PriceBook, Quote
from sizing.output.content import SheetLine
from sizing.service.session_match import SessionMatch


class SessionProduct(SessionMatch):
    """옵션 · 핸들 고르기와 최종 모델 · 가격 · 결과물에 실을 한 줄."""

    # ── Configuration — Product options · Options ──
    def configurator(self) -> Configurator:
        return Configurator(self.options or OptionCatalog({}), self.prices or PriceBook({}))

    def option_choices(self, line_id: str) -> list[OptionChoice]:
        m = self.chosen(line_id)
        return self.configurator().choices(m, self.requirement(line_id)) if m else []

    def _auto_options(self, line_id: str) -> set[str]:
        """자동 옵션 — 그 줄의 Control type 카드 + 요구가 붙이는 옵션(Options.added_when). 줄 · 조합이 바뀌면 같이 바뀐다."""
        return self.configurator().defaults(self.requirement(line_id), self.chosen(line_id))

    def selected_options(self, line_id: str) -> set[str]:
        """고른 옵션 = (자동 옵션 − 사람이 뺀 것) ∪ 사람이 더한 것. 자동 옵션은 늘 지금의 요구로 다시 계산한다 — 옵션을 한 번
        누른 뒤에 Duty를 Modulating으로 바꿔도 PCU가 붙는다. v2 파일의 목록(고른 옵션 전체)은 그 목록 그대로다."""
        stored = self.project.options.get(line_id)
        if isinstance(stored, list):
            return set(stored)
        auto = self._auto_options(line_id)
        return (auto - set(stored["remove"])) | set(stored["add"]) if stored else auto

    def set_options(self, line_id: str, codes: set[str]) -> None:
        """그 줄의 옵션을 codes로 한다 — 자동 옵션과 비교해 더한 것 · 뺀 것만 적어 둔다(같으면 적지 않는다)."""
        self._store_options(line_id, set(codes) - self._auto_options(line_id), self._auto_options(line_id) - set(codes))
        self._changed()

    def _store_options(self, line_id: str, add: set[str], remove: set[str]) -> None:
        self._selection_undo.pop(line_id, None)
        if add or remove:
            self.project.options[line_id] = {"add": sorted(add), "remove": sorted(remove)}
        else:
            self.project.options.pop(line_id, None)

    def apply_options_to_all(self, line_id: str) -> None:
        """[Apply to all] — 그 줄에서 사람이 더한 것 · 뺀 것을 Matching result가 있는 다른 줄에도 옮긴다. 줄마다의 자동 옵션
        (그 줄의 요구가 붙이는 PCU · EXP · HV600)은 그대로다 — 한 줄의 옵션 목록으로 다른 줄의 것을 덮지 않는다."""
        auto, chosen = self._auto_options(line_id), self.selected_options(line_id)
        add, remove = chosen - auto, auto - chosen
        for ln in self.project.lines:
            if self.chosen(ln.line_id):
                self._store_options(ln.line_id, add, remove)
        self._changed()

    def set_handwheel(self, line_id: str, hw_type: str | None) -> None:
        """Actuator handwheel — 표준 핸들을 고르면 기록하지 않는다(기본이 표준이다)."""
        m = self.chosen(line_id)
        standard = next((h.hw_type for h in m.model.handwheels if h.standard), None) if m else None
        self._selection_undo.pop(line_id, None)
        if hw_type and hw_type != standard:
            self.project.handwheels[line_id] = hw_type
        else:
            self.project.handwheels.pop(line_id, None)
        self._changed()

    def set_flange(self, line_id: str, flange: str | None) -> None:
        """Flange — 고른 조합의 출력 플랜지를 바꾼다(기어가 내는 플랜지 가운데서). 기본 플랜지를 고르면 기록하지 않는다.
        그 조합이 내지 않는 플랜지이거나 줄의 Flange로 정해진 줄이면 ValueError."""
        m = self._picked(line_id)
        choices = {o.name: o for o in m.flange_choices} if m else {}
        if flange and flange not in choices:
            raise ValueError(f"Line {line_id}: 이 조합에서 선택할 수 있는 플랜지가 아님 — {flange}")
        self._selection_undo.pop(line_id, None)
        if flange and not choices[flange].default:
            self.project.flanges[line_id] = flange
        else:
            self.project.flanges.pop(line_id, None)
        self._changed()

    # ── 최종 모델 · 가격 ──
    def final(self, line_id: str) -> FinalModel | None:
        m = self.chosen(line_id)
        if not m:
            return None
        return self.configurator().final(m, self.requirement(line_id), self.selected_options(line_id),
                                         self.project.handwheels.get(line_id))

    def quote(self, line_id: str) -> Quote | None:
        """견적 한 줄 — 최종 원가 × 고객 배수 = 제안가, × 수량 = 금액."""
        f = self.final(line_id)
        return self._quote(f, self._line(line_id).quantity) if f else None

    def _quote(self, f: FinalModel, quantity: float | None) -> Quote:
        if not self.prices:
            return Quote(f.cost, None, "가격표 없음", quantity)
        return self.prices.quote(f.cost, self.project.customer, quantity)

    def proposal(self, line_id: str) -> dict[str, Any]:
        """Item name(구성의 결과 · 문제)과 Price — 원가 줄 · 원가 합계 · 고객 배수 · 제안가 · 수량 · 금액."""
        f = self.final(line_id)
        if not f:
            return {}
        q = self._quote(f, self._line(line_id).quantity)
        return {"name": f.name, "problems": list(f.problems), "missing": list(f.cost.missing),
                "lines": [{"item": p.item, "price": p.price_krw, "note": p.note or ""} for p in f.cost.lines],
                "total": f.cost.total, "multiplier": q.multiplier, "multiplier_from": q.multiplier_from,
                "proposal": q.unit_price, "quantity": q.quantity, "amount": q.amount}

    def sheet_line(self, line_id: str) -> SheetLine:
        line, m = self._line(line_id), self.chosen(line_id)
        f = self.final(line_id) if m else None
        return SheetLine(line, self.requirement(line_id), m, f, self._quote(f, line.quantity) if f else None,
                         sized=line_id in self.results)
