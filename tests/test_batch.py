"""SST Batch 가져오기 — 값이 말없이 '요구 없음'이 되거나 한 줄이 다른 줄을 덮지 않는다 (리뷰 반영 2026-12-02)."""

from io import BytesIO

import pytest
from openpyxl import load_workbook

from sizing.batch import FIRST_ROW, read_batch, template_bytes
from sizing.service import SizingSession
from tests.conftest import GATE


def workbook(lines: list[dict], fmt: dict[str, str] | None = None, merge: str | None = None) -> bytes:
    """SST Batch 표 꼴. fmt: 칸 → 숫자 서식, merge: 병합할 칸 범위."""
    wb = load_workbook(BytesIO(template_bytes()))
    ws = wb["Table"]
    for i, cells in enumerate(lines):
        for letter, value in cells.items():
            ws[f"{letter}{FIRST_ROW + i}"] = value
    for cell, number_format in (fmt or {}).items():
        ws[cell].number_format = number_format
    if merge:
        ws.merge_cells(merge)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.fixture
def session() -> SizingSession:
    s = SizingSession()
    s.accept_master()
    s.apply_settings(s.settings.with_(voltage_v=380.0, frequency_hz="60"))
    return s


def valves_done(s: SizingSession) -> bool:
    """가져온 파일에 고칠 것이 없다 — [Match]가 막히지 않는다."""
    return s.match_blocked() is None


def test_clean_file_has_no_errors(session) -> None:
    assert session.import_batch(workbook([GATE]), "gate.xlsx") == [] and valves_done(session)


def test_percent_formatted_sf_is_read_as_percent() -> None:
    """엑셀에서 20%로 넣은 SF는 0.2로 저장된다 — 20%로 읽는다. '20%' 글자도 같다."""
    b = read_batch(workbook([{**GATE, "S": 0.2, "U": "20%"}], fmt={f"S{FIRST_ROW}": "0%"}))
    line = b.lines[0]
    assert (line.sf_torque_pct, line.sf_thrust_pct) == (20.0, 20.0) and b.errors == []


def test_unreadable_number_blocks_step_2(session) -> None:
    """'100 kN' 같은 글자를 요구 없음으로 계산하지 않는다 — 엑셀을 고쳐 다시 가져올 때까지 [Match]가 막힌다."""
    out = session.import_batch(workbook([{**GATE, "K": "100 kN"}]), "text.xlsx")
    assert any("K열" in e and "숫자로 읽을 수 없다" in e for e in out)
    assert session.project.batch_errors and not valves_done(session)


def test_merged_cells_block_step_2(session) -> None:
    """병합된 칸은 첫 칸 말고는 빈 칸으로 읽힌다 — 오류로 알리고 막는다."""
    rows = [GATE, {**GATE, "A": 2, "B": "GV-102", "K": None}, {**GATE, "A": 3, "B": "GV-103", "K": None}]
    out = session.import_batch(workbook(rows, merge=f"K{FIRST_ROW}:K{FIRST_ROW + 2}"), "merged.xlsx")
    assert any("병합" in e and f"K{FIRST_ROW}" in e for e in out) and not valves_done(session)


def test_duplicate_line_ids_block_step_2(session) -> None:
    """결과는 줄 ID로 저장된다 — 겹치면 한 줄이 다른 줄을 덮으므로 막는다."""
    out = session.import_batch(workbook([GATE, {**GATE, "B": "GV-999", "I": 3000}]), "dup.xlsx")
    assert any("Line ID 1가 겹친다" in e for e in out) and not valves_done(session)


def test_auto_numbered_id_is_only_a_notice(session) -> None:
    out = session.import_batch(workbook([{**GATE, "A": None}]), "noid.xlsx")
    assert out and session.project.batch_errors == [] and valves_done(session)
