"""명령줄 끝까지 — 워크북을 읽어 결과 시트를 쓰고, 입력 시트는 건드리지 않는다."""
import shutil

import openpyxl
import pytest

from size import main
from sizing import workbook_schema as W
from sizing.output.result_sheets import BANNER
from tests.benchmark.bench import run_part_turn
from tests.helpers import FIX

INPUT_SHEETS = (W.SHEET_PROJECT, W.SHEET_MT, W.SHEET_PT)


def _values(path, sheets):
    wb = openpyxl.load_workbook(path)
    return {s: [[c.value for c in row] for row in wb[s].iter_rows()] for s in sheets}


def _selection(path) -> dict[str, dict]:
    ws = openpyxl.load_workbook(path)["선정"]
    header = [c.value for c in ws[4]]
    out = {}
    for row in ws.iter_rows(min_row=5, values_only=True):
        if row[0] is None:
            continue
        rec = dict(zip(header, row))
        out[rec["Tag No"]] = rec
    return out


@pytest.fixture(params=["part_turn_project.xlsx", "ma72_project.xlsx"])
def run(request, tmp_path, capsys):
    src = tmp_path / request.param
    shutil.copy(FIX / request.param, src)
    out = tmp_path / "result.xlsx"
    code = main([str(src), "--out", str(out)])
    return src, out, code, capsys.readouterr().out


def test_cli_writes_result_sheets_and_keeps_inputs(run):
    src, out, code, stdout = run
    assert code == 0, stdout
    wb = openpyxl.load_workbook(out)
    assert all(wb.sheetnames.count(s) == 1 for s in W.RESULT_SHEETS)
    assert wb["선정"]["A1"].value == BANNER and wb["검증"]["A1"].value == BANNER
    assert _values(out, INPUT_SHEETS) == _values(src, INPUT_SHEETS)
    sel = _selection(out)
    assert all(r["독립 검증"] in (None, "", "통과", "통과(미확인 있음)") for r in sel.values())


def test_rerun_in_place_replaces_result_sheets(run):
    src, out, code, _ = run
    assert main([str(out)]) == 0
    wb = openpyxl.load_workbook(out)
    assert [s for s in wb.sheetnames if s in W.RESULT_SHEETS] == list(W.RESULT_SHEETS)


def test_part_turn_cli_matches_benchmark(tmp_path, capsys):
    # 같은 입력으로 명령줄(워크북) 결과와 벤치마크(메모리 경로) 결과가 같다 (docs/DESIGN.md 끝까지 돌려 보기)
    src = tmp_path / "pt.xlsx"
    shutil.copy(FIX / "part_turn_project.xlsx", src)
    out = tmp_path / "pt_result.xlsx"
    assert main([str(src), "--out", str(out)]) == 0
    sel = _selection(out)
    for case in run_part_turn():
        got = sel[case.case]["Model"] or "NONE"
        assert got == case.got, case.case
        assert sel[case.case]["판정"] == case.status, case.case
    # 맞는 모델이 없으면 가장 가까운 후보와 모자란 비율을 보인다 (허용오차 칸을 켤지 정할 수 있게)
    assert "가장 가까운 후보 NA350: 토크 / 추력 — 토크 부족 357.14 < 357.63 kg·m (0.1% 부족)" in \
        sel["Flomatic 20in 110V (P/N 450000200)"]["문제·확인 사항"]


def test_project_tolerance_flows_to_engine_and_verifier(tmp_path, capsys):
    # Project 시트의 Part-turn 부족 허용오차 1% → NA350(0.1% 부족)을 ⚠로 받고, 독립 검증도 같은 값으로 통과
    wb = openpyxl.load_workbook(FIX / "part_turn_project.xlsx")
    ws = wb[W.SHEET_PROJECT]
    row = next(r for r in ws.iter_rows(min_row=2) if r[0].value == "Part-turn 부족 허용오차 (%)")
    row[1].value = 1
    src, out = tmp_path / "pt_tol1.xlsx", tmp_path / "pt_tol1_result.xlsx"
    wb.save(src)
    assert main([str(src), "--out", str(out)]) == 0
    sel = _selection(out)
    r20 = sel["Flomatic 20in 110V (P/N 450000200)"]
    assert (r20["Model"], r20["판정"]) == ("NA350", "⚠ 확인필요")
    assert r20["독립 검증"].startswith("통과")
    assert "부족 허용오차 1%" in openpyxl.load_workbook(out)["선정"]["A2"].value


def test_ma72_cli_has_every_tag_and_setting_column(tmp_path, capsys):
    src = tmp_path / "ma72.xlsx"
    shutil.copy(FIX / "ma72_project.xlsx", src)
    out = tmp_path / "ma72_result.xlsx"
    assert main([str(src), "--out", str(out)]) == 0
    sel = _selection(out)
    assert len(sel) == 72
    row14 = sel["10LBA01-AA101"]
    assert (row14["Model"], row14["OUTPUT SETTING TORQUE (%)"]) == ("MA02 1.5kW 19rpm", 70)
    assert all(r["ICO 원가 (KRW)"] is None for r in sel.values())      # MA는 ICO 가격이 없다 (MA03 0원 행은 임시)
