"""세션 조각 3 — 입력 엑셀 가져오기 ([Import Excel] · 명령줄 run).

엑셀의 꼴은 `sizing/batch.py`가 읽는다. 여기서는 읽은 값을 이 배치의 줄 · Batch settings · 줄 입력으로 들인다.
"""

from __future__ import annotations

from dataclasses import replace
from pathlib import Path
from typing import Any

from sizing.batch import read_batch, template_bytes
from sizing.domain.requirement import SETTING_INPUTS, InputError, line_settings
from sizing.service.session_inputs import SessionInputs

HEADER_LABELS = {"quote_number": "Quote Number", "revision": "Revision #", "customer": "Customer", "description": "Description",
                 "assignee": "Assignee", "created": "Created"}


class SessionImport(SessionInputs):
    """입력 엑셀(SST Batch 표 + 줄 설정 열 + Settings 시트) → 이 배치."""

    @staticmethod
    def batch_template() -> bytes:
        return template_bytes()

    def import_batch(self, content: bytes, filename: str) -> list[str]:
        """[Import Excel] — 입력 엑셀(SST Batch 표 + 줄 설정 열 + Settings 시트)을 이 배치의 줄로 바꾼다.
        돌려주는 것 = 오류(엑셀을 고쳐 다시 가져온다) + 알림. 오류가 있으면 [Match]를 막는다.

        파일에 적힌 값이 이긴다: 단위 칸 → Batch settings 단위(데이터시트도 그 단위로 쓴다), Settings 시트의 빈 칸이 아닌 값 →
        Batch settings, 줄 설정 칸 → 그 줄이 덮어쓴 칸. 머리말은 배치에 이미 있는 값이 남고, 파일 값과 다르면 알린다
        (고객이 다르면 고객 배수도 다르다). 설정 칸은 격자 칸 · 폼과 같은 검증(_stored_input)을 지나고, 틀린 칸은
        "7행 BK열 Voltage: …"로 알린다 — 말없이 기본값이 되지 않는다.
        값을 모두 바꾼 뒤에 한 번에 넣는다 — 읽다가 멈추면 배치는 그대로다(반쯤 바뀐 배치가 남지 않는다).
        줄이 바뀌었으므로 화면에서 덮어쓴 칸 · 고른 대안 · Product options를 지운다."""
        batch = read_batch(content)
        p = self.project
        errors, notices = list(batch.errors), list(batch.issues)
        settings = p.settings.with_(units=batch.units)
        stored = {name: self._stored_cell(name, cell, errors) for name, cell in batch.settings.items()}
        settings = line_settings(settings, {k: v for k, v in stored.items() if v is not None}, SETTING_INPUTS)
        if batch.safety:
            safety = dict(settings.safety)
            for key, cells in batch.safety.items():
                safety[key] = replace(settings.safety_for(*key), **cells)
            settings = settings.with_(safety=safety)
        inputs: dict[str, dict[str, Any]] = {}
        for line_id, cells in batch.inputs.items():
            given = {name: self._stored_cell(name, cell, errors) for name, cell in cells.items()}
            given = {k: v for k, v in given.items() if v is not None and not self._inherited(k, v, settings)}
            if given:
                inputs[line_id] = given
        kept = {k: v for k, v in p.header.items() if v}
        header = {**{k: v for k, v in batch.header.items() if v}, **kept}
        differs = [f"{HEADER_LABELS.get(k, k)} '{kept[k]}'(파일 '{v}')" for k, v in batch.header.items()
                   if v and k in kept and str(kept[k]) != str(v)]
        if differs:
            notices.append("머리말이 파일과 다르다 — 배치 값을 그대로 두었다: " + ", ".join(differs)
                           + ". 바꾸려면 Batch settings에서 고친다")
        p.settings, p.inputs = settings, inputs
        p.lines, p.batch_issues, p.batch_errors, p.batch_file = batch.lines, notices, errors, filename
        p.header = header
        p.choices, p.options, p.handwheels = {}, {}, {}
        self._invalidate()
        self._changed()
        return errors + notices

    def _stored_cell(self, name: str, cell: Any, errors: list[str]) -> Any:
        """엑셀 칸 하나 → 저장할 값. 틀리면 그 칸 자리와 이유를 errors에 넣고 None을 돌려준다."""
        try:
            return self._stored_input(name, cell.value)
        except InputError as err:
            errors.append(f"{cell.where}: {err.reason}")
        except (ValueError, TypeError):  # 검증이 예상하지 못한 꼴의 값 — 가져오기를 멈추지 않고 그 칸을 알린다
            errors.append(f"{cell.where}: 읽을 수 없는 값이다 ({cell.value!r})")
        return None

    def import_batch_path(self, path: str) -> list[str]:
        """이 PC의 경로로 가져오기 (따옴표는 떼고 읽는다)."""
        p = Path(path.strip().strip('"'))
        return self.import_batch(p.read_bytes(), p.name)
