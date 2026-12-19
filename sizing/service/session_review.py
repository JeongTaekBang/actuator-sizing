"""선정 검토 — 계산 결과를 바꾸지 않고 후보를 비교한다. 확인한 변경만 한 번에 저장한다."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

from sizing.domain.pricing import Quote
from sizing.domain.status import Status
from sizing.output.content import match_row
from sizing.project import PER_LINE
from sizing.service import views
from sizing.service.session_screen import SessionScreen


def _delta(after: float | None, before: float | None) -> float | None:
    return None if after is None or before is None else after - before


def _missing_prices(quote: Quote) -> list[str]:
    missing = quote.cost.missing
    if quote.multiplier is None:
        missing.append(quote.multiplier_from)
    return missing


class SessionReview(SessionScreen):
    """검토 목록 · 후보 비교 · 선택 전후의 구성. 실제 판정과 순위는 Match에서 온다."""

    def review_lines(self) -> list[dict[str, Any]]:
        """같은 경고가 여럿인 줄도 한 번만 센다. 기술 판정과 구성 · 견적 확인 항목은 구분한다."""
        rows = []
        for line in self.project.lines:
            i = line.line_id
            item = self.sheet_line(i)
            m, q = item.match, item.quote
            status = self.line_status(i)
            checks = views.line_warnings(self.results.get(i), m)
            warnings = {col.header: checks[col.field][1] for col in views.WARNING_COLUMNS
                        if col.field in checks and checks[col.field][0] is not Status.OK}
            notes = list(item.final.problems) if item.final else []
            if line.quantity is None:
                notes.append("수량 미입력")
            price_missing = bool(m and (not q or q.unit_price is None))
            if price_missing:
                missing = ", ".join(_missing_prices(q)) if q else ""
                notes.append("단가 미확인" + (f" · {missing}" if missing else ""))
            technical = status != Status.OK.text or bool(warnings)
            rows.append({"id": i, "tag": line.valve_tag, "type": line.valve_type, "size": line.valve_size,
                         "status": status, "tone": views.TONES.get(status), "warnings": warnings, "notes": notes,
                         "attention": technical or bool(notes), "technical": technical,
                         "price_missing": price_missing, "quantity_missing": line.quantity is None,
                         "model": m.name if m else "", "time": match_row(m, self.settings.units)["stroke_time"] if m else None,
                         "need": self.settings.units.rounded("torque", item.req.required_seating_torque_nm)})
        return rows

    def review_candidates(self, line_id: str, query: str = "", *, tied: bool = False, ok: bool = False,
                          same_gear: bool = False, nearest: bool = False) -> list[dict[str, Any]]:
        """더 비교할 후보를 찾는다. 기본 순서는 Matched 그대로다. 검색과 정렬은 원래 결과를 건드리지 않는다."""
        current = self.chosen(line_id)
        if current is None:
            return []
        words = query.casefold().split()
        matches = [m for m in self.results[line_id].matches
                   if m.label != current.label and (not tied or m.rank == current.rank)
                   and (not ok or m.status is Status.OK) and (not same_gear or m.gearbox == current.gearbox)
                   and (not words or all(word in m.name.casefold() for word in words))]
        target = self._line(line_id).required_stroke_time_s
        if nearest and target is not None:
            matches.sort(key=lambda m: abs(m.performance.stroke_time - target)
                         if m.performance.stroke_time is not None else float("inf"))
        return [{"key": m.label, "name": m.name, "rank": m.rank, "status": m.status.text,
                 "time": round(m.performance.stroke_time, 1) if m.performance.stroke_time is not None else None} for m in matches]

    def review_line(self, line_id: str, preview: str | None = None) -> dict[str, Any]:
        """현재 고른 플랜지로 재평가한 조합 + 대안 두 개. 먼저 동순위 OK를 찾고 나머지 자리는 순위대로 채운다."""
        req, units = self.requirement(line_id), self.settings.units
        current = self.chosen(line_id)
        result = self.results.get(line_id)
        history = self._selection_undo.get(line_id, [])
        data = {"torque_unit": units.label("torque"), "force_unit": units.label("force"),
                "target": req.line.required_stroke_time_s, "window": req.stroke_time_window,
                "thrust": units.rounded("force", req.required_seating_thrust_kn, 3),
                "total": len(result.matches) if result else 0, "candidates": [],
                "change": history[-1]["summary"] if history else ""}
        if not current:
            data["rejected"] = views.rejected_rows(result)
            return data

        alternatives = [m for m in result.matches if m.label != current.label]
        if preview == current.label:
            focus = current
        elif preview:
            focus = self._candidate(line_id, preview)
        else:
            focus = next((m for m in alternatives if m.rank == current.rank and m.status is Status.OK),
                         alternatives[0] if alternatives else current)
        picked = alternatives[:2]
        if focus is not current and not any(m is focus for m in picked):
            picked[-1] = focus
        data["preview"] = focus.label
        data["tied"] = 1 + sum(m.rank == current.rank for m in alternatives)
        current_time = match_row(current, units)["stroke_time"]
        for m in (current, *picked):
            row = match_row(m, units)
            row.update(tone=views.TONES.get(m.status.text), warnings=list(dict.fromkeys(c.name for c in m.warnings)),
                       checks=[f"{c.name} · {c.status.text}　{c.message}" for c in m.checks],
                       margin=units.rounded("torque", _delta(m.performance.rated_torque, req.required_seating_torque_nm)),
                       torque_delta=units.rounded("torque", _delta(m.performance.rated_torque, current.performance.rated_torque)),
                       time_delta=_delta(row["stroke_time"], current_time))
            data["candidates"].append(row)
        return data

    def selection_preview(self, line_id: str, key: str, *, keep_options: bool = True) -> dict[str, Any]:
        """변경할 조합의 자동 옵션부터 다시 구한다. 수동 추가는 새 모델에 가능한 것만, 수동 제외는 자동 옵션에만 적용한다."""
        m = self._candidate(line_id, key)
        old = self.chosen(line_id)
        if not old or old.label == key:
            raise ValueError("현재 선정과 다른 후보 선택 필요")
        config, req = self.configurator(), self.requirement(line_id)
        auto = config.defaults(req, m)
        before = self.selected_options(line_id)
        previous = self._auto_options(line_id)
        added, removed = before - previous, previous - before
        unavailable = {o for o in added if config.catalog.availability(o, m.model) != "Y"}
        options = (auto | (added - unavailable)) - removed if keep_options else auto
        final = config.final(m, req, options)
        return {"old": old.name, "new": m.name, "before": sorted(before), "after": sorted(options),
                "added": sorted(added), "removed": sorted(removed), "unavailable": sorted(unavailable),
                "handwheel": self.project.handwheels.get(line_id), "flange": self.project.flanges.get(line_id),
                "warnings": [f"{c.name}　{c.message}" for c in m.warnings], "problems": final.problems,
                "missing": _missing_prices(self._quote(final, req.line.quantity)),
                "overrides": {"add": sorted(options - auto), "remove": sorted(auto - options)}}

    def _check_selection(self, revision: tuple[int, int]) -> None:
        if revision != self.batch_revision or self.matching:
            raise ValueError("배치 변경 또는 Match 실행 중 — 선정 검토 다시 열기")
        if blocked := self.match_blocked():
            raise ValueError(blocked)

    def _save_selection(self, line_id: str, selection: dict[str, Any]) -> dict[str, Any]:
        """줄 입력과 다른 줄은 손대지 않는다. 중간에 초기화된 상태를 자동 저장하지 않는다.
        저장에 실패하면 값과 변경 번호(batch_revision)를 모두 되돌린다."""
        p = self.project
        before = {name: deepcopy(getattr(p, name)[line_id]) for name in PER_LINE
                  if name != "inputs" and line_id in getattr(p, name)}

        def put(values: dict[str, Any]) -> None:
            p.forget([line_id], keep=("inputs",))
            for name, value in values.items():
                getattr(p, name)[line_id] = value

        put(selection)
        edits = self._edits
        try:
            self._changed()
        except Exception:
            put(before)
            self._edits = edits   # 되돌렸으니 바뀐 것이 없다 — 화면이 다른 창의 변경으로 읽지 않고, 같은 창에서 다시 적용할 수 있다
            raise
        return before

    def apply_selection(self, line_id: str, key: str, revision: tuple[int, int], *, keep_options: bool = True, reason: str = "") -> None:
        """검토한 후보를 적용한다. 세션에만 실행 취소용 변경 전 값과 선정 사유를 남긴다."""
        self._check_selection(revision)
        plan = self.selection_preview(line_id, key, keep_options=keep_options)
        selection: dict[str, Any] = {"choices": key}
        if any(plan["overrides"].values()):
            selection["options"] = plan["overrides"]
        before = self._save_selection(line_id, selection)
        summary = f"{plan['old']} → {plan['new']}" + (f" · {reason.strip()}" if reason.strip() else "")
        self._selection_undo.setdefault(line_id, []).append({"before": before, "summary": summary})

    def undo_selection(self, line_id: str, revision: tuple[int, int]) -> None:
        """같은 줄의 마지막 변경만 되돌린다. 재계산 · 줄 입력 · 구성 변경 시 그 줄의 기록은 폐기한다."""
        self._check_selection(revision)
        changes = self._selection_undo.get(line_id)
        if not changes:
            raise ValueError("실행 취소할 선정 변경 없음")
        self._save_selection(line_id, changes[-1]["before"])
        changes.pop()
