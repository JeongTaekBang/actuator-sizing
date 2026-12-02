"""원본 도구 (tools/master_rows.MasterTool 하위 클래스)와 회신 양식 (tools/make_request_forms.py).

- 도구는 원본을 만든 방법이다 — 사본에 --force로 다시 돌려도 바뀐 칸이 없고 행 순서도 같아야 한다.
- 원문서(Rev G 토크표 · NOAH 견적 워크북)는 저장소 밖에 있다(읽기만). 이 PC에 없으면 그 시험은 건너뛴다.
"""

import shutil
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.master import schema
from sizing.master.reader import read_workbook
from tools import make_request_forms
from tools.build_bevel_master import BevelTool
from tools.build_ma_master import REVG, MaTool
from tools.build_ms_master import MsTool
from tools.build_prices import PricesTool
from tools.build_worm_master import WormTool
from tools.sambo import BACK

ROOT = Path(__file__).resolve().parents[1]
needs_sources = pytest.mark.skipif(not (REVG.exists() and BACK.exists()), reason="원문서가 이 PC에 없다")


def _copy(tmp_path: Path) -> Path:
    target = tmp_path / "master"
    target.mkdir()
    for book in schema.WORKBOOKS:
        shutil.copy(ROOT / "master" / book.filename, target / book.filename)
    return target


def _hashes(folder: Path) -> dict[str, str]:
    """시트마다 값 해시 (행 순서까지 본다)."""
    out = {}
    for book in schema.WORKBOOKS:
        loaded = read_workbook(folder / book.filename, book)
        assert not loaded.errors
        out.update({name: t.sha256 for name, t in loaded.tables.items()})
    return out


@needs_sources
def test_tools_rebuild_the_master_without_changing_a_cell(tmp_path: Path) -> None:
    """원본 사본에 모든 도구를 --force로 → 바뀐 칸 0, 행 순서 같음 (원본 v2를 만든 도구가 v2를 그대로 다시 만든다)."""
    master = _copy(tmp_path)
    before = _hashes(master)
    for tool in (MaTool, MsTool, WormTool, BevelTool, PricesTool):
        assert tool(master, force=True).run() == 0, tool.__name__
    assert _hashes(master) == before


def test_tool_skips_its_own_rows_without_force(tmp_path: Path, capsys: pytest.CaptureFixture) -> None:
    master = _copy(tmp_path)
    stamp = (master / "sizing.xlsx").stat().st_mtime_ns
    assert MsTool(master).run() == 0
    assert "값이 있어 건너뜀: ActuatorRanges" in capsys.readouterr().out
    assert (master / "sizing.xlsx").stat().st_mtime_ns == stamp


def test_tool_refuses_a_sheet_it_cannot_read(tmp_path: Path, capsys: pytest.CaptureFixture) -> None:
    """정의에 없는 열이 있는 시트는 쓰지 않는다 — 빈 표로 읽고 쓰면 값을 잃는다. 끝에 1을 돌려준다."""
    master = _copy(tmp_path)
    wb = load_workbook(master / "sizing.xlsx")
    ws = wb["ActuatorRanges"]
    ws.cell(row=schema.HEADER_ROW, column=ws.max_column + 1, value="mystery")
    wb.save(master / "sizing.xlsx")
    stamp = (master / "sizing.xlsx").stat().st_mtime_ns
    assert MsTool(master, force=True).run() == 1
    assert "쓰지 않는다: ActuatorRanges" in capsys.readouterr().out
    assert (master / "sizing.xlsx").stat().st_mtime_ns == stamp


def test_tool_writes_only_into_the_given_master(tmp_path: Path) -> None:
    """--master로 준 폴더에만 쓴다 — 저장소 원본은 그대로다."""
    master = _copy(tmp_path)
    repo = (ROOT / "master" / "sizing.xlsx").stat().st_mtime_ns
    assert MsTool.main(["--force", "--master", str(master)]) == 0
    assert (ROOT / "master" / "sizing.xlsx").stat().st_mtime_ns == repo


# ── 회신 양식 ──────────────────────────────────────────────────────

YELLOW = "00FFF2CC"


@pytest.fixture(scope="module")
def forms(tmp_path_factory: pytest.TempPathFactory) -> dict[str, object]:
    if not BACK.exists():
        pytest.skip("NOAH 견적 워크북이 이 PC에 없다")
    out = tmp_path_factory.mktemp("requests")
    made = make_request_forms.build(ROOT / "master", out)
    return {p.name.split("_")[1]: load_workbook(p) for p in made}


def _row(ws, key: str):
    return next(r for r in ws.iter_rows(min_row=schema.FIRST_DATA_ROW) if r[0].value == key)


def test_forms_are_shaped_like_the_master(forms) -> None:
    """원본 시트 꼴 시트는 1행이 원본 열 키다 — 회신을 원본의 같은 칸으로 옮길 수 있다. 삼보 양식만 출처 열을 뺀다."""
    for to, wb in forms.items():
        for ws in wb.worksheets:
            sheet = next((s for b in schema.WORKBOOKS for s in b.sheets if s.name == ws.title), None)
            if sheet is None:
                continue
            want = [c.key for c in sheet.columns if not (to == "삼보" and c.use == "meta" and c.key != "note")]
            assert [c.value for c in ws[schema.HEADER_ROW]] == want, (to, ws.title)


def test_forms_ask_only_for_blank_cells_of_the_provider(forms) -> None:
    tech = forms["NOAH기술"]["Actuators"]
    keys = [c.value for c in tech[schema.HEADER_ROW]]
    ma01 = _row(tech, "MA01")
    assert ma01[keys.index("weight_kg")].fill.fgColor.rgb == YELLOW                   # 빈 칸 = 미확인 → 묻는다
    assert ma01[keys.index("key_bore_max_mm")].fill.fgColor.rgb != YELLOW             # 아는 값은 회색
    gear = forms["삼보"]["Gearboxes"]
    keys = [c.value for c in gear[schema.HEADER_ROW]]
    worm = _row(gear, "SBWG-BFM")
    assert worm[keys.index("max_thrust_kn")].value == "N/A"                           # 웜에 없는 열
    assert worm[keys.index("input_flange")].fill.fgColor.rgb == YELLOW
    assert worm[keys.index("note")].value is None                                     # 내부 메모는 보내지 않는다


def test_sambo_form_carries_no_prices_or_internal_sources(forms) -> None:
    wb = forms["삼보"]
    assert not [n for n in wb.sheetnames if "Price" in n]
    cells = [str(c.value) for ws in wb.worksheets for row in ws.iter_rows() for c in row if c.value is not None]
    assert not [v for v in cells if v.endswith(("_krw", "_source")) or "NOAH-BACK" in v or "BACK DATA" in v]
