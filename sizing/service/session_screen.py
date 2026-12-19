"""세션 조각 7 — 화면이 그리는 내용 (Batch 격자 · 고른 줄의 아래 패널).

화면(app/batch.py · app/line_panel.py)은 격자 열(grid_columns) · 줄(batch_rows) · 고른 줄의 입력 폼(input_form) · 탭 내용(line_detail)을
받아 그리기만 한다. 내용의 꼴은 `views.py`가 정한다. 격자를 엑셀로 내보내는 것(grid_export)도 여기다 — 화면이 그리는 것과 같은 열 · 줄을 쓴다.
"""

from __future__ import annotations

from collections.abc import Iterable
from typing import Any

from sizing.domain.configuration import option_title
from sizing.domain.requirement import DUTIES, ENCLOSURES, FREQUENCIES, PHASES, REQUIRES_GEARBOX, TURN_TYPES, ValveLine
from sizing.master.schema import OPTION_GROUPS
from sizing.output.content import output_values
from sizing.output.grid_sheet import grid_sheet_bytes
from sizing.service import views
from sizing.service.session_documents import SessionDocuments


class SessionScreen(SessionDocuments):
    """격자 열 · 줄 · 상태 수 · 입력 폼 · 탭 내용 — 화면이 그대로 보인다."""

    # ── Batch 격자 ──
    def _choices(self) -> dict[str, Any]:
        """고르는 칸의 고를 값 — 허용값과 원본에서 온다 (격자 열 · 입력 폼이 같이 쓴다)."""
        c = self.settings_choices()
        return {"turn_type": list(TURN_TYPES), "duty": list(DUTIES), "phase": list(PHASES), "frequency_hz": list(FREQUENCIES),
                "requires_gearbox": list(REQUIRES_GEARBOX), "enclosure_type": list(ENCLOSURES), "output_flange": c["flanges"],
                "actuator_ranges": c["ranges"], "gearbox_ranges": c["gearbox_ranges"], "option_cards": c["option_cards"]}

    def grid_columns(self, view: str) -> list[dict[str, Any]]:
        """Batch 격자 열 — 그 열 보기(Input · Result · Warnings · All)에 보이는 것. pinned = 어느 보기에서나 왼쪽에 고정해 보이는 열.
        Warnings 보기의 열(kind = warning)은 경고 이름마다 하나다 — 칸은 판정 아이콘, 사유 글은 줄의 `_why`에 있다."""
        if view not in views.VIEWS:
            raise ValueError(f"열 보기가 아님: {view}")
        choices, units = self._choices(), self.settings.units
        return [{"field": col.field, "header": col.title(units), "name": col.full_name(units), "group": col.group,
                 "kind": col.kind, "editor": col.editor, "pinned": col.pinned,
                 "choices": choices.get(col.field, []) if col.editor == "choice" else []}
                for col in views.GRID_COLUMNS if col.shown_in(view)]

    def matched_columns(self) -> list[tuple[str, str]]:
        """Matched(대안) 격자의 (칸, 머리) — 단위가 있는 열은 Batch 단위를 붙인다."""
        return views.matched_columns(self.settings.units)

    def _default_ranges(self) -> tuple[str, ...]:
        return self.catalog.default_ranges() if self.catalog else ()

    def _batch_row(self, line: ValveLine) -> dict[str, Any]:
        i = line.line_id
        item = self.sheet_line(i)
        return views.batch_row(line, item.req.settings, self.project.inputs.get(i, {}), self.results.get(i),
                               item if item.match else None, item.quote, self.line_status(i), self.is_alternative(i),
                               self._default_ranges())

    def batch_rows(self) -> list[dict[str, Any]]:
        """Batch 격자 줄 — 밸브 값 · 그 줄의 설정(물려받은 값 또는 덮어쓴 값, _overridden) · 상태 · 결과."""
        return [self._batch_row(ln) for ln in self.project.lines]

    def status_counts(self) -> list[dict[str, Any]]:
        """줄 상태별 개수(상태 · 개수 · 색조) — 화면의 개수 칩."""
        return views.status_counts([self.line_status(ln.line_id) for ln in self.project.lines])

    def warning_counts(self, rows: list[dict[str, Any]] | None = None) -> list[dict[str, Any]]:
        """경고 이름마다 그 경고가 있는 줄 수(이름 · 개수) — 있는 것만. rows = 이미 받아 둔 batch_rows()(없으면 새로 만든다)."""
        return views.warning_counts(self.batch_rows() if rows is None else rows)

    def grid_export(self, view: str, hidden: Iterable[str] = ()) -> bytes:
        """Batch 격자를 엑셀로 — 그 열 보기의 열에서 hidden(화면의 [Columns]에서 숨긴 열)을 뺀 것 × 모든 줄. 왼쪽 고정 열은 늘 실린다.
        값 · 표시는 화면의 격자 그대로다(grid_columns · batch_rows) — Match하지 않은 줄 · No match 줄도 그대로 실린다.
        경고 열이 실리면 칸의 사유 글을 둘째 시트에 적는다. SST 양식이 아니다(SST Batch 표는 datasheet)."""
        hidden = set(hidden)
        columns = [c for c in self.grid_columns(view) if c["pinned"] or c["field"] not in hidden]
        rows = self.batch_rows()
        return grid_sheet_bytes(view, columns, rows, views.warning_reasons(columns, rows))

    def defaults_summary(self) -> str:
        """Batch defaults 한 줄 요약 — 모든 줄이 물려받는 값과 Batch 단위."""
        return views.defaults_summary(self.settings)

    # ── 고른 줄의 아래 패널 ──
    def input_form(self, line_id: str) -> list[dict[str, Any]]:
        """고른 줄의 입력 폼 — 묶음(Valve · Torque & thrust · Stroke · Duty & power supply · Selection · Safety factors)마다 칸.
        칸을 고치면 격자와 같이 edit_cell을 부른다(검증이 한 곳)."""
        return views.input_form(self._batch_row(self._line(line_id)), self.settings_for(line_id), self.settings.units,
                                self._choices(), self._default_ranges())

    def line_detail(self, line_id: str) -> dict[str, Any]:
        """고른 줄의 탭에 보이는 것 — 상태(와 색조) · Matched(대안) · Rejected · 성능 패널 넷 · Warnings · 계산 근거 ·
        Configuration(options: Product options · Options) · Item name과 Price(item)."""
        res, item = self.results.get(line_id), self.sheet_line(line_id)
        d = views.detail(item.match, res)
        status = self.line_status(line_id)
        d.update({"line_id": line_id, "valve_tag": item.line.valve_tag, "status": status, "tone": views.TONES.get(status),
                  "sized": res is not None, "alternative": self.is_alternative(line_id),
                  "matched": views.match_rows(res, self.settings.units),
                  "rejected": views.rejected_rows(res), "performance": views.performance(item),
                  "options": self.product_options(line_id), "item": self.proposal(line_id)})
        return d

    def product_options(self, line_id: str) -> dict[str, Any]:
        """Configuration — Product options(SST 드롭다운 셋: Actuator handwheel · Coupling · Power supply, 그리고 Flange) +
        Options(원본의 옵션 — 묶음 · 가능 여부 · 조건). Coupling · Power supply는 엔진이 정한 하나다(요구 전원 · 베이스로 고른다).
        options는 묶음 차례(schema.OPTION_GROUPS — 묶음이 비었거나 그 밖의 것은 맨 뒤 "—")이고 묶음 안에서는 원본의 차례다.
        title = 보이는 글(`코드 — 이름`), group = 묶음 머리 글.
        Flange(사용자 결정 2026-12-15): flanges = 고를 수 있는 출력 플랜지(이름 → 보이는 글 — 기본에 (default), 규격을 넘거나 한도를 모르는 것에 ⚠),
        비면 고를 것이 없다(하나뿐이거나 줄의 Flange로 정해졌다 — flange만 보인다). flange_notes = 플랜지마다 규격과 비교한 글."""
        item = self.sheet_line(line_id)
        m = item.match
        if m is None:
            return {}
        chosen = self.selected_options(line_id)
        order = {group: at for at, group in enumerate(OPTION_GROUPS)}
        choices = sorted(self.option_choices(line_id), key=lambda c: order.get(c.group, len(order)))
        hws = m.model.handwheels
        current = (item.final.handwheel if item.final else None) or next((h.hw_type for h in hws if h.standard), None)
        return {
            "handwheels": {h.hw_type: h.hw_type.title() + (" (standard)" if h.standard else "") for h in hws},
            "handwheel": current, "coupling": output_values(item).get("CouplingType"),
            "flanges": {o.name: o.name + (" (default)" if o.default else "") + (" ⚠" if o.fit != 0 else "") for o in m.flange_choices},
            "flange": m.output_flange or m.values.get("Flange"), "flange_fixed": m.flange_fixed,
            "flange_notes": [{"text": f"{o.name}: {o.reason or o.word}", "warn": o.fit != 0} for o in m.flange_options],
            "power_supply": m.values.get("PowerSupplyName"),
            "options": [{"code": c.code, "name": c.name, "title": option_title(c.code, c.name),
                         "group": c.group.capitalize() if c.group in order else "—", "available": c.available,
                         "condition": c.condition, "on": c.code in chosen} for c in choices],
        }

    def match_rows(self, line_id: str) -> list[dict[str, Any]]:
        return views.match_rows(self.results.get(line_id), self.settings.units)
