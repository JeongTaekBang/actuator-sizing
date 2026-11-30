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


def test_price_requests_are_in_noah_sales_sheet(built):
    # ICO 보충표의 MA·MS·기어박스 단가 빈 칸 → NOAH 영업 요청 시트 (가격은 계산 필수가 아니라 테두리가 없다)
    wb, _ = built
    rows = [[c.value for c in r] for r in wb["NOAH 영업 요청"].iter_rows(min_row=2)]
    assert ["ico_supplement", "MA01 0.2kW", "price_krw", "ICO 단가 (보충)", "KRW", "가격"] in [r[:6] for r in rows]
    cell = _cell(wb["ico_supplement"], "key", "MA01 0.2kW", "price_krw")
    assert cell.fill.fgColor.rgb.endswith(palette.PROVIDER["NOAH 영업"]) and cell.border.left.style is None
