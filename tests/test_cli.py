"""명령줄 (sizing/cli.py) — 화면 없이 입력 엑셀 한 파일 → 데이터시트. 화면과 같은 창구 · 같은 검증을 쓴다."""

import os
import subprocess
import sys
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.batch import read_batch
from sizing.cli import main
from tests.conftest import GATE, batch_bytes
from tests.test_examples import E1_LINE, E2_LINE, E3_LINE, TIME_10_120

ROOT = Path(__file__).resolve().parents[1]
BAT_PYTHON = Path(os.environ.get("LOCALAPPDATA", "")) / "miniconda3" / "envs" / "actuator-sizing" / "python.exe"   # run_sizing.bat이 쓰는 Python
E1_SETTINGS = {"Voltage [V]": 380, "Frequency [Hz]": 60, "Time − [%]": 100, "Time + [%]": -10}     # 배치 공통 = E1 조건
E2_INPUTS = {"BH": "Part", "BK": 440, "BT": "SBWG", "BQ": TIME_10_120, "BR": 0}                    # 줄 설정 = 그 줄만 다른 조건
E3_INPUTS = {"BK": 415, "BL": 50, "BU": "Yes", "BQ": TIME_10_120, "BR": 0}


@pytest.fixture
def examples(tmp_path: Path) -> Path:
    """예제 세 줄(E1–E3)을 엑셀 한 파일에 — 조건은 Settings 시트와 줄 설정 열에 적는다."""
    path = tmp_path / "examples.xlsx"
    path.write_bytes(batch_bytes([E1_LINE, {**E2_LINE, "A": 2, **E2_INPUTS}, {**E3_LINE, "A": 3, **E3_INPUTS}], settings=E1_SETTINGS))
    return path


def test_run_sizes_one_file_and_writes_the_datasheet(examples: Path, app_home: Path, capsys) -> None:
    """엑셀 한 파일만으로 세 예제의 1순위가 NOAH 선정과 같다. 입력 파일은 그대로이고 프로젝트 파일도 쓰지 않는다."""
    before = examples.read_bytes()
    assert main(["run", str(examples)]) == 0
    out = capsys.readouterr().out
    for label in ("MA02 F14 2.2kW 56rpm", "MA01 F10 0.2kW 19rpm / SBWG-0M F10", "MA03 F16 3.7kW 60rpm / SB-V2HM F25"):
        assert label in out
    sheet = examples.with_name("examples_datasheet.xlsx")
    ws = load_workbook(sheet)["Table"]
    assert [ws[f"W{r}"].value for r in (7, 8, 9)] == ["MA02 F14 2.2kW 56rpm", "MA01 F10 0.2kW 19rpm / SBWG-0M F10", "MA03 F16 3.7kW 60rpm / SB-V2HM F25"]
    assert examples.read_bytes() == before and not list(app_home.rglob("*.json"))


def test_run_does_not_overwrite_a_datasheet_without_force(examples: Path, capsys) -> None:
    out = examples.with_name("examples_datasheet.xlsx")
    out.write_bytes(b"mine")
    assert main(["run", str(examples)]) == 1 and out.read_bytes() == b"mine"
    assert "--force" in capsys.readouterr().out
    assert main(["run", str(examples), "--force"]) == 0 and out.read_bytes() != b"mine"
    assert main(["run", str(examples), "-o", str(examples)]) == 1                       # 입력 파일을 덮지 않는다


def test_run_with_quotation_writes_the_quote_next_to_the_datasheet(examples: Path, capsys) -> None:
    """--quotation: 견적서(1쪽 견적서 + 상세)도 쓴다. 줄 셋이 상세에 한 줄씩, 합계는 수식이다."""
    assert main(["run", str(examples), "--quotation"]) == 0
    out = capsys.readouterr().out
    quote = examples.with_name("examples_quotation.xlsx")
    assert f"Quotation → {quote}" in out and examples.with_name("examples_datasheet.xlsx").exists()
    wb = load_workbook(quote)
    assert wb.sheetnames == ["Quotation", "Detail"]
    d = wb["Detail"]
    assert [d[f"T{r}"].value for r in (15, 16, 17)] == ["MA02", "MA01", "MA03"]
    assert [d[f"AC{r}"].value for r in (15, 16, 17)] == [None, "SBWG-0M", "SB-V2HM"]
    assert d["AM19"].value == '=IF(COUNT(AM15:AM17)=ROWS(AM15:AM17),SUM(AM15:AM17),"PENDING")'
    assert wb["Quotation"]["Y18"].value == "=Detail!AM19"
    other = examples.with_name("quote.xlsx")
    assert main(["run", str(examples), "--quotation", str(other), "--force"]) == 0 and other.exists()   # 파일 이름을 줄 수 있다


def test_run_with_quotation_writes_nothing_when_a_file_exists_or_no_line_is_sized(examples: Path, tmp_path: Path, capsys) -> None:
    quote = examples.with_name("examples_quotation.xlsx")
    quote.write_bytes(b"mine")
    assert main(["run", str(examples), "--quotation"]) == 1 and quote.read_bytes() == b"mine"
    assert "--force" in capsys.readouterr().out and not examples.with_name("examples_datasheet.xlsx").exists()
    assert main(["run", str(examples), "--quotation", str(examples.with_name("examples_datasheet.xlsx"))]) == 1   # 두 출력이 같은 파일
    path = tmp_path / "big.xlsx"
    path.write_bytes(batch_bytes([{**GATE, "I": 50000}]))                                 # 맞는 것이 없는 줄뿐이다
    assert main(["run", str(path), "--quotation"]) == 1
    assert "견적서를 만들 수 없음: 조건에 맞는 조합이 있는 줄 없음 (모든 줄이 No match)" in capsys.readouterr().out   # Match는 돌았다
    assert not path.with_name("big_datasheet.xlsx").exists() and not path.with_name("big_quotation.xlsx").exists()


def test_run_takes_the_input_after_the_quotation_flag(examples: Path, capsys) -> None:
    """`run --quotation 입력.xlsx` — 뒤에 적은 파일이 입력이고 견적서는 기본 이름이다. 입력이 아예 없으면 쓰는 법을 알리고 멈춘다."""
    assert main(["run", "--quotation", str(examples)]) == 0
    assert examples.with_name("examples_datasheet.xlsx").is_file() and examples.with_name("examples_quotation.xlsx").is_file()
    with pytest.raises(SystemExit):
        main(["run"])
    assert "input Excel file is required" in capsys.readouterr().err


def test_run_writes_neither_file_when_one_of_them_cannot_be_written(examples: Path, capsys) -> None:
    """견적서 파일을 쓸 수 없으면(엑셀에서 열려 있다) 데이터시트도 바꾸지 않는다 — 하나만 바뀐 채로 끝나지 않는다."""
    sheet, quote = examples.with_name("examples_datasheet.xlsx"), examples.with_name("held")
    sheet.write_bytes(b"old")
    quote.mkdir()                                                                         # 열 수 없는 자리 — 엑셀이 잡고 있는 파일처럼
    assert main(["run", str(examples), "--quotation", str(quote), "--force"]) == 1
    out = capsys.readouterr().out
    assert sheet.read_bytes() == b"old" and "저장 불가" in out and "저장한 파일 없음" in out


@pytest.mark.parametrize("existing", [True, False])
def test_a_failed_quotation_replace_undoes_the_datasheet(examples: Path, existing: bool, monkeypatch, capsys) -> None:
    """두 파일의 쓰기 점검을 마친 뒤에 견적서가 잠겼다. 앞 파일을 원래대로 돌리고 기존 .tmp 파일도 그대로 둔다."""
    sheet, quote = examples.with_name("examples_datasheet.xlsx"), examples.with_name("examples_quotation.xlsx")
    if existing:
        sheet.write_bytes(b"old sheet")
    quote.write_bytes(b"old quote")
    sheet.with_suffix(".xlsx.tmp").write_bytes(b"other work")
    before = {p: p.read_bytes() for p in examples.parent.iterdir()}
    replace = os.replace

    def locked(src, dst):
        if dst == quote:
            assert sheet.read_bytes().startswith(b"PK")
            raise PermissionError("locked")
        return replace(src, dst)

    monkeypatch.setattr("sizing.cli.os.replace", locked)
    assert main(["run", str(examples), "--quotation", "--force"]) == 1
    assert "저장한 파일 없음" in capsys.readouterr().out
    assert {p: p.read_bytes() for p in examples.parent.iterdir()} == before


def test_a_failed_restore_keeps_the_backup_and_reports_it(examples: Path, monkeypatch, capsys) -> None:
    sheet, quote = examples.with_name("examples_datasheet.xlsx"), examples.with_name("examples_quotation.xlsx")
    sheet.write_bytes(b"old sheet")
    replace = os.replace

    def locked(src, dst):
        if dst == quote or (dst == sheet and Path(src).read_bytes() == b"old sheet"):
            raise PermissionError("locked")
        return replace(src, dst)

    monkeypatch.setattr("sizing.cli.os.replace", locked)
    assert main(["run", str(examples), "--quotation", "--force"]) == 1
    out = capsys.readouterr().out
    backup, = examples.parent.glob("*.tmp")
    assert backup.read_bytes() == b"old sheet" and str(backup) in out
    assert "복구 실패" in out and "저장한 파일 없음" not in out


def test_run_leaves_no_file_when_a_new_file_cannot_be_written(examples: Path, capsys) -> None:
    """새로 쓸 견적서의 자리를 만들 수 없으면(폴더 자리에 파일이 있다) 데이터시트도 남기지 않는다 — 임시 파일도 남지 않는다."""
    before = sorted(p.name for p in examples.parent.iterdir())
    blocker = examples.with_name("examples.xlsx")                                         # 파일이다 — 그 아래에 폴더를 만들 수 없다
    assert main(["run", str(examples), "--quotation", str(blocker / "quote.xlsx")]) == 1
    out = capsys.readouterr().out
    assert "저장 불가" in out and "저장한 파일 없음" in out and "Datasheet →" not in out
    assert sorted(p.name for p in examples.parent.iterdir()) == before
    sheet = examples.parent / "new" / "deep" / "sheet.xlsx"                               # 새 폴더에 쓰려던 데이터시트 — 폴더도 남지 않는다
    assert main(["run", str(examples), "-o", str(sheet), "--quotation", str(blocker / "quote.xlsx")]) == 1
    assert sorted(p.name for p in examples.parent.iterdir()) == before
    assert main(["run", str(examples), "-o", str(sheet), "--quotation"]) == 0 and sheet.is_file()   # 쓸 수 있으면 새 폴더에 쓴다
    assert not list(examples.parent.rglob("*.tmp"))


@pytest.mark.skipif(sys.platform != "win32" or not BAT_PYTHON.is_file(), reason="run_sizing.bat은 Windows와 이 PC의 conda env로 돈다")
def test_the_drop_file_sizes_every_file_it_is_given(tmp_path: Path) -> None:
    """run_sizing.bat — 다른 폴더에서 상대 경로로 불러도(파일의 전체 경로를 쓴다), 여러 파일을 주어도 파일마다 데이터시트를 쓴다.
    종료 코드는 실패한 파일이 하나라도 있으면 1이다(다른 프로그램 · 작업 예약이 결과를 안다) — 나머지 파일은 그대로 사이징한다."""
    (tmp_path / "in dir").mkdir()
    for name in ("in dir/one.xlsx", "two (b).xlsx"):
        (tmp_path / name).write_bytes(batch_bytes([GATE]))
    done = subprocess.run([str(ROOT / "run_sizing.bat"), "in dir\\one.xlsx", "two (b).xlsx"], cwd=tmp_path,
                          stdin=subprocess.DEVNULL, capture_output=True, timeout=120, check=False)
    said = done.stdout.decode("utf-8", "replace") + done.stderr.decode("utf-8", "replace")
    assert (tmp_path / "in dir" / "one_datasheet.xlsx").is_file() and (tmp_path / "two (b)_datasheet.xlsx").is_file(), said
    assert done.returncode == 0, said
    (tmp_path / "bad.xlsx").write_bytes(batch_bytes([{**GATE, "I": "abc"}]))                 # 틀린 칸 — 데이터시트를 쓰지 않는다
    (tmp_path / "three.xlsx").write_bytes(batch_bytes([GATE]))
    done = subprocess.run([str(ROOT / "run_sizing.bat"), "bad.xlsx", "three.xlsx"], cwd=tmp_path,
                          stdin=subprocess.DEVNULL, capture_output=True, timeout=120, check=False)
    said = done.stdout.decode("utf-8", "replace") + done.stderr.decode("utf-8", "replace")
    assert done.returncode == 1 and (tmp_path / "three_datasheet.xlsx").is_file() and not (tmp_path / "bad_datasheet.xlsx").exists(), said


def test_run_stops_on_input_errors_and_writes_nothing(tmp_path: Path, capsys) -> None:
    """틀린 칸은 그 칸 자리와 함께 찍고 종료 코드 1 — 데이터시트를 쓰지 않는다."""
    path = tmp_path / "bad.xlsx"
    path.write_bytes(batch_bytes([{**GATE, "BK": "abc"}]))
    assert main(["run", str(path)]) == 1
    assert "7행 BK열 Voltage: 숫자 아님" in capsys.readouterr().out
    assert not path.with_name("bad_datasheet.xlsx").exists()
    assert main(["run", str(tmp_path / "missing.xlsx")]) == 1
    (tmp_path / "not-excel.xlsx").write_bytes(b"hello")
    assert main(["run", str(tmp_path / "not-excel.xlsx")]) == 1


def test_run_on_a_file_without_valve_lines_writes_nothing(tmp_path: Path, capsys) -> None:
    """밸브 줄이 하나도 없는 파일(빈 양식 그대로)은 빈 데이터시트를 쓰고 성공으로 끝나지 않는다 — 알리고 종료 코드 1."""
    path = tmp_path / "empty.xlsx"
    path.write_bytes(batch_bytes([]))
    assert main(["run", str(path), "--quotation"]) == 1
    assert "empty.xlsx에 밸브 줄 없음 — 제목 행 아래부터 밸브 값 입력. 저장한 파일 없음" in capsys.readouterr().out
    assert sorted(p.name for p in tmp_path.iterdir()) == ["empty.xlsx"]


def test_run_stops_when_the_master_has_errors(examples: Path, tmp_path: Path, capsys) -> None:
    assert main(["run", str(examples), "--master", str(tmp_path / "no-master")]) == 1
    assert "마스터 데이터에 오류 있음" in capsys.readouterr().out and not examples.with_name("examples_datasheet.xlsx").exists()


def test_a_line_without_a_match_is_a_result_not_an_error(tmp_path: Path, capsys) -> None:
    path = tmp_path / "big.xlsx"
    path.write_bytes(batch_bytes([{**GATE, "I": 50000}]))
    assert main(["run", str(path)]) == 0
    assert "No match" in capsys.readouterr().out
    assert load_workbook(path.with_name("big_datasheet.xlsx"))["Table"]["W7"].value == "No match"


def test_template_writes_a_blank_input_file(tmp_path: Path) -> None:
    out = tmp_path / "blank.xlsx"
    assert main(["template", "-o", str(out)]) == 0
    b = read_batch(out.read_bytes())
    assert (b.lines, b.errors, b.settings, b.safety) == ([], [], {}, {})
    assert main(["template", "-o", str(out)]) == 1 and main(["template", "-o", str(out), "--force"]) == 0


def test_check_reports_the_master(tmp_path: Path, capsys) -> None:
    assert main(["check"]) == 0
    out = capsys.readouterr().out
    assert "✓ sizing.xlsx" in out and "ActuatorSpeeds 45" in out and "오류 없음" in out
    groups = [line.strip() for line in out.splitlines() if line.startswith("  ") and not line.startswith("    ")]
    assert "빈 칸(미확인) 68개" in out                                                  # 빈 칸은 그 열의 쓰임대로 구분해 입력 — 채울 것이 먼저
    assert groups[-3:] == ["판정에 쓰는 열 36개", "결과에 표시만 하는 열 12개", "현재 읽지 않는 열 20개"]
    assert main(["check", "--master", str(tmp_path / "no-master")]) == 1
    assert "파일 없음" in capsys.readouterr().out


def test_the_example_file_runs(tmp_path: Path, capsys) -> None:
    """templates/example_batch.xlsx — 지어낸 세 줄(직결 · 웜 · 베벨)이 오류 없이 돈다."""
    out = tmp_path / "example_datasheet.xlsx"
    assert main(["run", str(ROOT / "templates" / "example_batch.xlsx"), "-o", str(out)]) == 0
    text = capsys.readouterr().out
    assert "3 lines" in text and "오류" not in text
    ws = load_workbook(BytesIO(out.read_bytes()))["Table"]
    assert all(ws[f"W{r}"].value not in (None, "No match") for r in (7, 8, 9))
    assert " / SBWG" in ws["W8"].value and " / SB-V" in ws["W9"].value and " / " not in ws["W7"].value
