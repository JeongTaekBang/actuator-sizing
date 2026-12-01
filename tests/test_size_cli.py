"""명령줄 끝까지 — 밸브 데이터 엑셀(또는 프로젝트 파일)을 읽어 결과 워크북을 새 파일로 쓰고, 엑셀은 건드리지 않는다."""
import json
import shutil

import openpyxl
import pytest

from size import main
from sizing import workbook_schema as W
from sizing.output.result_sheets import BANNER, PRICE_BANNER
from sizing.service import SizingSession
from tests.benchmark.bench import run_part_turn
from tests.helpers import FIX, fixture_settings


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


def _args(tmp_path, name, out, **settings_over):
    src = tmp_path / name
    shutil.copy(FIX / name, src)
    args = [str(src), "--out", str(out)]
    settings = {**fixture_settings(name), **settings_over}
    if settings:
        sp = tmp_path / f"{src.stem}_settings.json"
        sp.write_text(json.dumps(settings, ensure_ascii=False), encoding="utf-8")
        args += ["--settings", str(sp)]
    return src, args


@pytest.fixture(params=["part_turn_project.xlsx", "ma72_project.xlsx"])
def run(request, tmp_path, capsys):
    out = tmp_path / "result.xlsx"
    src, args = _args(tmp_path, request.param, out)
    code = main(args)
    return src, out, code, capsys.readouterr().out


def test_cli_writes_a_new_result_workbook_and_keeps_the_excel(run):
    src, out, code, stdout = run
    assert code == 0, stdout
    wb = openpyxl.load_workbook(out)
    assert wb.sheetnames == list(W.RESULT_SHEETS)
    assert wb["선정"]["A1"].value == BANNER and wb["검증"]["A1"].value == BANNER
    assert src.read_bytes() == (FIX / src.name).read_bytes()          # 엑셀은 읽기만 한다
    sel = _selection(out)
    assert all(r["독립 검증"] in (None, "", "통과", "통과(미확인 있음)") for r in sel.values())


def test_default_out_is_next_to_the_input(tmp_path, capsys):
    src = tmp_path / "ma72.xlsx"
    shutil.copy(FIX / "ma72_project.xlsx", src)
    assert main([str(src)]) == 0
    assert (tmp_path / "ma72_result.xlsx").exists()


def test_project_file_input(tmp_path, capsys):
    s = SizingSession.for_screen(tmp_path / "home")
    s.import_path(FIX / "part_turn_project.xlsx")
    s.set_settings(fixture_settings("part_turn_project.xlsx"))
    out = tmp_path / "from_json.xlsx"
    assert main([str(s.path), "--out", str(out)]) == 0
    assert len(_selection(out)) == 10


def test_missing_input_is_an_error(tmp_path, capsys):
    assert main([str(tmp_path / "없음.xlsx")]) == 1
    assert "파일이 없다" in capsys.readouterr().out


def test_part_turn_cli_matches_benchmark(tmp_path, capsys):
    # 같은 입력으로 명령줄(엑셀) 결과와 벤치마크(메모리 경로) 결과가 같다 (docs/DESIGN.md 끝까지 돌려 보기)
    out = tmp_path / "pt_result.xlsx"
    _src, args = _args(tmp_path, "part_turn_project.xlsx", out)
    assert main(args) == 0
    sel = _selection(out)
    for case in run_part_turn():
        got = sel[case.case]["Model"] or "NONE"
        assert got == case.got, case.case
        assert sel[case.case]["판정"] == case.status, case.case
    # 맞는 모델이 없으면 가장 가까운 후보와 모자란 비율을 보인다 (허용오차 칸을 켤지 정할 수 있게)
    assert "가장 가까운 후보 NA350: 토크 / 추력 — 토크 부족 357.14 < 357.63 kg·m (0.1% 부족)" in \
        sel["Flomatic 20in 110V (P/N 450000200)"]["문제·확인 사항"]


def test_settings_tolerance_flows_to_engine_and_verifier(tmp_path, capsys):
    # 일반 설정의 Part-turn 부족 허용오차 1% → NA350(0.1% 부족)을 ⚠로 받고, 독립 검증도 같은 값으로 통과
    out = tmp_path / "pt_tol1_result.xlsx"
    _src, args = _args(tmp_path, "part_turn_project.xlsx", out, pt_shortfall_tol=1)
    assert main(args) == 0
    sel = _selection(out)
    r20 = sel["Flomatic 20in 110V (P/N 450000200)"]
    assert (r20["Model"], r20["판정"]) == ("NA350", "⚠ 확인필요")
    assert r20["독립 검증"].startswith("통과")
    assert "부족 허용오차 1%" in openpyxl.load_workbook(out)["선정"]["A2"].value


def test_ma72_cli_has_every_tag_and_setting_column(tmp_path, capsys):
    out = tmp_path / "ma72_result.xlsx"
    _src, args = _args(tmp_path, "ma72_project.xlsx", out)
    assert main(args) == 0
    sel = _selection(out)
    assert len(sel) == 72
    row14 = sel["10LBA01-AA101"]
    assert (row14["Model"], row14["OUTPUT SETTING TORQUE (%)"]) == ("MA02 1.5kW 19rpm", 70)
    assert all(r["ICO 원가 (KRW)"] is None for r in sel.values())      # MA는 ICO 가격이 없다 (MA03 0원 행은 임시)


def _price(path) -> tuple:
    ws = openpyxl.load_workbook(path)["가격"]
    rows = list(ws.iter_rows(values_only=True))
    at = next(i for i, r in enumerate(rows) if r[0] == "시트")
    body = [dict(zip(rows[at], r)) for r in rows[at + 1:] if any(v is not None for v in r)]
    return ws, [ws.cell(r, 1).value for r in range(2, at + 1)], body


def test_price_sheet(run):
    # 가격 시트: 내부용 머리말, 가격표 버전·고객 배수·과거가 출처, 태그마다 한 줄 + 합계 행
    src, out, code, _ = run
    ws, header, body = _price(out)
    assert ws["A1"].value == PRICE_BANNER
    assert any("NOAH ICO 2026" in (h or "") and "ico_supplement.csv" in (h or "") for h in header)
    assert any("배수 1.25" in (h or "") for h in header) and any("so_domestic" in (h or "") for h in header)
    *lines, total = body
    assert total["Tag No"] == "합계" and total["Q'ty"] == sum(l["Q'ty"] for l in lines if l["Model"])
    assert len(lines) == len(_selection(out))


def test_part_turn_price_lines(tmp_path, capsys):
    out = tmp_path / "pt_result.xlsx"
    _src, args = _args(tmp_path, "part_turn_project.xlsx", out)
    assert main(args) == 0
    _ws, _h, body = _price(out)
    na038 = next(l for l in body if l["Model"] == "NA038")
    assert na038["ICO 원가 (KRW)"] > 0 and na038["배수"] == 1.25
    assert na038["제안가 (KRW)"] == int(__import__("decimal").Decimal(str(na038["ICO 원가 (KRW)"])) * 125 / 100 + __import__("decimal").Decimal("0.5"))
    assert "최종 단가 미입력" in na038["확인 사항"]
    assert any(l["Model"] is None and "선정 없음" in l["확인 사항"] for l in body)


def test_ma72_has_no_proposal_until_noah_sales_replies(tmp_path, capsys):
    out = tmp_path / "ma72_result.xlsx"
    _src, args = _args(tmp_path, "ma72_project.xlsx", out)
    assert main(args) == 0
    *lines, total = _price(out)[2]
    assert len(lines) == 72 and all(l["제안가 (KRW)"] is None for l in lines)
    assert all("NOAH 영업 요청 중" in l["확인 사항"] for l in lines)
    assert "ICO 합계 미확인 (72줄 모름" in total["확인 사항"]
