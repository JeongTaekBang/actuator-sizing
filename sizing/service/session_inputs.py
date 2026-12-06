"""세션 조각 2 — Batch settings와 밸브 줄 (입력).

입력도 상속이다: 줄은 Batch settings를 물려받고, 덮어쓴 칸(줄 입력 — SST `a_*` 줄 속성, `LINE_INPUTS`)만 다르다.
줄 입력의 검증은 `_stored_input` 한 곳이다 — 격자 칸 · 폼 · 입력 엑셀이 같이 지난다.
줄을 고치면 그 줄의 결과만, Batch settings를 고치면 모든 줄의 결과를 지운다(`_invalidate`).
"""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import replace
from typing import Any

from sizing.batch import valve_value
from sizing.domain.requirement import LINE_INPUTS, InputError, Requirement, Settings, ValveLine, line_settings, setting_input
from sizing.service import forms, views
from sizing.service.session_state import SessionState

DESCRIPTIVE = ("valve_tag", "quantity", "valve_type", "valve_size", "valve_class")  # 사이징에 들지 않는 밸브 칸 — 고쳐도 결과는 그대로


class SessionInputs(SessionState):
    """Batch settings · 줄 읽기 · 줄 고치기 · 줄 입력의 검증."""

    # ── Batch settings (모든 줄의 기본값) ──
    def settings_choices(self) -> dict[str, Any]:
        """Batch settings 고를 거리 — 전압 · 옵션 카드 · 출력 플랜지 · 계열 · 기어 계열."""
        return forms.choices(self.catalog, self.options, self.settings)

    def settings_form(self) -> tuple[dict[str, Any], dict[tuple[str, str], dict]]:
        """Batch settings 폼과 안전율 표 (화면이 그대로 묶는다). 계열을 비워 두었으면 원본의 기본 선택 계열을 보인다."""
        s = self.settings
        if not s.actuator_ranges and self.catalog:
            s = s.with_(actuator_ranges=self.catalog.default_ranges())
        return forms.form_of(s, dict(self.project.header))

    def apply_settings_form(self, form: dict[str, Any], sf: dict[tuple[str, str], dict]) -> None:
        self.apply_settings(*forms.settings_of(self.settings, form, sf))

    def apply_settings(self, settings: Settings, header: dict[str, Any] | None = None) -> None:
        """Batch settings를 바꾼다 — 모든 줄이 물려받으므로 모든 줄의 결과를 지운다. 머리말은 받은 칸만 바꾼다
        (폼에 없는 칸 — Batch 파일의 Created — 은 남긴다). 고객은 머리말의 Customer 한 곳이다(고객 배수가 그 값을 쓴다)."""
        self.project.settings = settings
        if header is not None:
            self.project.header = {**self.project.header, **header}
        self._invalidate()
        self._changed()

    def ranges_without_values(self) -> list[tuple[str, str]]:
        """원본에 크기 · 속도 행이 하나도 없는 액추에이터 계열과 그 설명 (사람이 아직 채우지 않은 계열)."""
        if not self.catalog:
            return []
        return [(r.range, r.description or "") for r in self.catalog.ranges.values()
                if not any(sp.size == m.size for m in self.catalog.models_in([r.range]) for sp in self.catalog.speeds)]

    # ── 줄 읽기 ──
    def _line(self, line_id: str) -> ValveLine:
        for ln in self.project.lines:
            if ln.line_id == line_id:
                return ln
        raise KeyError(f"Line {line_id}가 없다")

    def _ids(self, line_ids: Iterable[str] | None) -> list[str]:
        """고른 줄 — 없으면 모든 줄 (SST [Match] · [Reset]). 없는 줄은 KeyError."""
        ids = list(line_ids or ())
        for i in ids:
            self._line(i)
        return ids or [ln.line_id for ln in self.project.lines]

    def line_inputs(self, line_id: str) -> dict[str, Any]:
        """그 줄이 Batch settings를 덮어쓴 칸 (없으면 빈 dict — 모두 물려받는다)."""
        self._line(line_id)
        return dict(self.project.inputs.get(line_id, {}))

    def settings_for(self, line_id: str) -> Settings:
        """그 줄의 설정 = Batch settings + 그 줄이 덮어쓴 칸."""
        return line_settings(self.settings, self.project.inputs.get(line_id))

    def requirement(self, line_id: str) -> Requirement:
        return Requirement(self._line(line_id), self.settings_for(line_id))

    # ── 줄 고치기 (Batch 격자 · 폼) ──
    def add_line(self) -> str:
        """[+ Line] — 빈 밸브 줄을 더하고 그 Line ID를 돌려준다(숫자 Line ID 중 가장 큰 것 + 1). 입력은 Batch settings를 물려받는다."""
        new_id = self._next_id()
        self.project.lines.append(ValveLine(new_id))
        self._changed()
        return new_id

    def _next_id(self) -> str:
        return str(max((int(ln.line_id) for ln in self.project.lines if ln.line_id.isdecimal()), default=0) + 1)

    def duplicate_line(self, line_id: str) -> str:
        """[Duplicate] — 그 줄의 밸브 값과 덮어쓴 설정을 새 줄로 베끼고 새 Line ID를 돌려준다(비슷한 밸브를 이어 넣을 때).
        결과 · 고른 대안 · Product options는 베끼지 않는다 — 새 줄은 Not sized다."""
        source = self._line(line_id)
        new_id = self._next_id()
        self.project.lines.append(replace(source, line_id=new_id))
        if line_id in self.project.inputs:
            self.project.inputs[new_id] = {k: list(v) if isinstance(v, list) else v for k, v in self.project.inputs[line_id].items()}
        self._changed()
        return new_id

    def delete_lines(self, line_ids: Iterable[str]) -> None:
        """[Delete] — 고른 줄을 지운다(고른 줄이 없으면 아무것도 지우지 않는다). 그 줄의 입력 · 결과 · 고른 대안도 지운다."""
        ids = set(line_ids)
        for i in ids:
            self._line(i)
        if not ids:
            return
        self.project.lines = [ln for ln in self.project.lines if ln.line_id not in ids]
        self._forget(ids)
        self._invalidate(ids)
        self._changed()

    def update_line(self, line_id: str, key: str, value: Any) -> None:
        """밸브 값 한 칸을 고친다(SST Batch 입력 열 B–V, 안쪽 단위 N·m · kN · mm — 화면은 edit_cell로 Batch 단위를 넘긴다). Line ID는 바꾸지 않는다 — 입력 ·
        결과가 Line ID로 묶여 있다. 사이징에 드는 칸이면 그 줄의 결과를 지운다."""
        if key == "line_id":
            raise ValueError("Line ID는 바꾸지 않는다 — 줄을 지우고 새로 더한다")
        line = self._line(line_id)
        new = replace(line, **{key: valve_value(key, value)})
        if new == line:
            return
        self.project.lines = [new if ln.line_id == line_id else ln for ln in self.project.lines]
        if key not in DESCRIPTIVE:
            self._invalidate([line_id])
        self._changed()

    def set_input(self, line_id: str, name: str, value: Any) -> None:
        """줄 입력 한 칸을 덮어쓴다(SST `a_*` 줄 속성). 비우거나(None · "") Batch settings와 같은 값이면 덮어쓰기를 지운다 —
        그 줄은 다시 Batch settings를 물려받는다. 고를 수 없는 값 · 숫자가 아닌 글자는 ValueError. 그 줄의 결과만 지운다."""
        self._line(line_id)
        if name not in LINE_INPUTS:
            raise InputError(name, "줄마다 덮어쓸 수 있는 항목이 아니다")
        stored = self._stored_input(name, value)
        if stored is not None and self._inherited(name, stored):
            stored = None
        before = self.project.inputs.get(line_id, {})
        inputs = {k: v for k, v in before.items() if k != name} | ({name: stored} if stored is not None else {})
        if inputs == before:
            return
        if inputs:
            self.project.inputs[line_id] = inputs
        else:
            self.project.inputs.pop(line_id, None)
        self._invalidate([line_id])
        self._changed()

    def edit_cell(self, line_id: str, field: str, value: Any) -> None:
        """Batch 격자 · 입력 폼의 칸 하나를 고친다 — 줄 입력이면 set_input, 밸브 값이면 update_line. 토크 · 추력 · 길이 칸은
        Batch 단위로 받아 안쪽 단위로 바꿔 둔다(예: kgf·m 배치에서 10 → 98 N·m). 계열 칸의 'All' = 빈 목록
        (기어 계열은 모두, 액추에이터 계열은 원본의 기본 선택)."""
        if field in LINE_INPUTS:
            self.set_input(line_id, field, value)
        elif field in views.QUANTITY:
            self.update_line(line_id, field, self.settings.units.read(views.QUANTITY[field], valve_value(field, value)))
        else:
            self.update_line(line_id, field, value)

    def reset(self, line_ids: Iterable[str] | None = None) -> None:
        """[Reset] — 고른 줄의(없으면 모든 줄의) 입력을 Batch settings 기본값으로 돌리고 결과를 지운다(SST "Reset all values
        to defaults and clear outputs"). 덮어쓴 칸 · 고른 대안 · Product options · 핸들을 지운다. 밸브 값은 그대로다."""
        ids = self._ids(line_ids)
        self._forget(ids)
        self._invalidate(ids)
        self._changed()

    def _forget(self, line_ids: Iterable[str]) -> None:
        """줄의 덮어쓴 칸 · 고른 대안 · Product options · 핸들을 지운다."""
        p = self.project
        for i in line_ids:
            for kept in (p.inputs, p.choices, p.options, p.handwheels):
                kept.pop(i, None)

    # ── 줄 입력의 검증 (격자 칸 · 폼 · 입력 엑셀이 같이 지난다) ──
    def _stored_input(self, name: str, value: Any) -> Any:
        """설정 한 칸 → 저장할 값(빈 칸은 None). 격자 칸 · 폼 · 엑셀 칸이 같이 쓰는 검증 — 고를 수 없는 값 · 숫자가 아닌 글자 ·
        원본에 없는 이름은 InputError(ValueError)."""
        stored = None if value is None or value == "" else setting_input(name, value)
        self._check_names(name, stored)
        return stored

    def _inherited(self, name: str, stored: Any, settings: Settings | None = None) -> bool:
        """저장할 값이 Batch settings(가져오는 중이면 새로 들어올 settings)와 같다 — 덮어쓸 것이 없다."""
        settings = settings or self.settings
        return getattr(line_settings(settings, {name: stored}), name) == getattr(settings, name)

    def _check_names(self, name: str, stored: Any) -> None:
        """계열 · 기어 계열 · 옵션 카드 · 출력 플랜지는 원본에 있는 이름만 — 없는 이름은 말없이 후보를 없앤다."""
        if stored is None:
            return
        c = self.settings_choices()
        allowed = {"actuator_ranges": c["ranges"], "gearbox_ranges": c["gearbox_ranges"], "option_cards": list(c["option_cards"]),
                   "output_flange": c["flanges"]}.get(name)
        if allowed is None:
            return
        unknown = [v for v in (stored if isinstance(stored, list) else [stored]) if v not in allowed]
        if unknown:
            raise InputError(name, f"{', '.join(unknown)}은 원본에 없다 (고를 수 있는 것: {', '.join(a for a in allowed if a)})")
