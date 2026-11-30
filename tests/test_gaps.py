"""협업 표시 — 빈 칸을 제공 부서 색으로 칠하고, 부서별 요청 시트 줄 수가 빈 칸 수와 같은지 (docs/DESIGN.md)."""
import pytest

import gaps
from sizing import palette


@pytest.fixture(scope="module")
def built(repo):
    return gaps.build(repo)


def _cell(ws, key_col, key, col):
    header = [c.value for c in ws[1]]
    for row in ws.iter_rows(min_row=3):
        if row[header.index(key_col)].value == key:
            return row[header.index(col)]
    raise KeyError(key)


def test_request_sheets_match_blank_counts(built):
    wb, stats = built
    for dept in gaps.DEPTS:
        assert wb[f"{dept} 요청"].max_row - 1 == stats["requests"][dept], dept
    assert sum(b for _n, b in stats["tables"].values()) == sum(stats["requests"].values())


def test_cell_colors(built):
    wb, _ = built
    ws = wb["actuator_na"]
    blank = _cell(ws, "code", "NA120", "flange_std")                 # 빈 칸 → NOAH 기술 (노랑)
    assert blank.value is None or blank.value == ""
    assert blank.fill.fgColor.rgb.endswith(palette.PROVIDER["NOAH 기술"])
    conflict = _cell(ws, "code", "NA150", "flange_std")              # conflicts.csv → 빨강
    assert conflict.fill.fgColor.rgb.endswith(palette.CONFLICT)
    na = _cell(ws, "code", "NA100", "motor_w_dc")                    # N/A → 회색 글자
    assert na.value == "N/A" and na.font.color.rgb.endswith(palette.NOT_APPLICABLE_FONT)


def test_conflict_sheet_lists_open_conflicts(built, catalog):
    wb, stats = built
    open_ = [c for c in catalog.conflicts if c.status == "open"]
    assert stats["conflicts"] == len(open_) == wb["출처 충돌"].max_row - 1
