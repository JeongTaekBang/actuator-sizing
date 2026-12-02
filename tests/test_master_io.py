"""원본 엑셀 읽기·쓰기·변경 기록 (sizing/master/reader · writer · registry)."""

from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.domain.values import NA, known
from sizing.master import registry
from sizing.master.reader import convert, read_workbook
from sizing.master.schema import ACTUATOR_SPEEDS, FIRST_DATA_ROW, GEARBOXES, HEADER_ROW, OPTIONS, SIZING
from sizing.master.writer import sync_header, write_rows
from tools import make_master_templates


@pytest.fixture
def blank(tmp_path: Path) -> Path:
    make_master_templates.main(["--out", str(tmp_path)])
    return tmp_path / SIZING.filename


@pytest.fixture(autouse=True)
def app_home(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    monkeypatch.setenv(registry.ENV_HOME, str(tmp_path / "home"))
    return tmp_path / "home"


SPEED = {"size": "MA01", "phase": "3", "motor_kw": 0.2, "frequency_hz": "60", "rpm": 19.0,
         "max_torque_nm": 75.0, "rated_torque_nm": None, "source": "REVG-2024", "note": None}


def test_blank_na_zero_stay_apart() -> None:
    col = ACTUATOR_SPEEDS.column("max_torque_nm")
    assert convert(col, None) == (None, None)
    assert convert(col, "  ") == (None, None)
    assert convert(col, "N/A") == (NA, None)
    assert convert(col, 0) == (0.0, None)
    assert not known(None) and not known(NA) and known(0.0)


def test_enum_accepts_numbers_typed_in_excel() -> None:
    assert convert(ACTUATOR_SPEEDS.column("phase"), 3) == ("3", None)
    assert convert(ACTUATOR_SPEEDS.column("frequency_hz"), 60.0) == ("60", None)
    value, err = convert(ACTUATOR_SPEEDS.column("frequency_hz"), 55)
    assert value is None and "허용값" in err


def test_code_like_na_is_text_not_blank() -> None:
    """옵션 코드 'NA' 같은 글자는 N/A가 아니다 (N/A만 해당 없음)."""
    assert convert(OPTIONS.column("option"), "NA") == ("NA", None)


def test_write_then_read_round_trip(blank: Path) -> None:
    write_rows(blank, ACTUATOR_SPEEDS, [SPEED, {**SPEED, "rpm": 24.5, "rated_torque_nm": NA}])
    loaded = read_workbook(blank, SIZING)
    assert loaded.errors == []
    rows = loaded.table("ActuatorSpeeds").rows
    assert rows[0]["max_torque_nm"] == 75.0 and rows[0]["rated_torque_nm"] is None
    assert rows[1]["rated_torque_nm"] is NA
    ws = load_workbook(blank)["ActuatorSpeeds"]
    assert ws.cell(row=FIRST_DATA_ROW, column=1).value == "MA01"
    assert list((blank.parent / "_backup").glob("*.xlsx")), "쓰기 전에 사본을 남긴다"


def test_duplicate_and_blank_keys_are_errors(blank: Path) -> None:
    write_rows(blank, ACTUATOR_SPEEDS, [SPEED, SPEED, {**SPEED, "size": None, "rpm": 30.0}])
    errors = [str(e) for e in read_workbook(blank, SIZING).errors]
    assert any("겹친다" in e for e in errors)
    assert any("키가 비었거나" in e for e in errors)


def test_registry_auto_check_and_cell_changes(blank: Path) -> None:
    write_rows(blank, ACTUATOR_SPEEDS, [SPEED])
    first = read_workbook(blank, SIZING)
    assert registry.status(first).state == "⚠", "처음에는 불러온 기록이 없다"
    registry.accept(first)
    assert registry.status(read_workbook(blank, SIZING)).state == "✓"

    write_rows(blank, ACTUATOR_SPEEDS, [{**SPEED, "max_torque_nm": 80.0}, {**SPEED, "rpm": 24.5}])
    st = registry.status(read_workbook(blank, SIZING))
    assert st.state == "⚠"
    speeds = next(s for s in st.sheets if s.name == "ActuatorSpeeds")
    assert speeds.counts() == {"New": 1, "Modified": 1, "Deleted": 0}
    modified = next(c for c in speeds.changes if c.kind == "Modified")
    assert [(c.column, c.before, c.after) for c in modified.cells] == [("max_torque_nm", 75.0, 80.0)]


def test_errors_block_accept(blank: Path) -> None:
    write_rows(blank, ACTUATOR_SPEEDS, [SPEED, SPEED])
    loaded = read_workbook(blank, SIZING)
    assert registry.status(loaded).state == "✗"
    with pytest.raises(ValueError):
        registry.accept(loaded)


def test_sync_header_inserts_new_column_in_place(blank: Path) -> None:
    """정의에 새로 생긴 열(예: 4단계 stem_max_mm)을 제자리에 끼운다 — 값이 든 다른 열은 그대로다."""
    row = {"gearbox": "SB-V1M", "gear_type": "bevel", "ratio": 3.5, "bore_max_mm": 45.0, "weight_kg": None, "note": "메모"}
    write_rows(blank, GEARBOXES, [row])
    wb = load_workbook(blank)
    ws = wb[GEARBOXES.name]
    j = GEARBOXES.keys.index("stem_max_mm") + 1
    ws.delete_cols(j)                                      # 열이 생기기 전의 원본을 흉내 낸다
    wb.save(blank)
    assert read_workbook(blank, SIZING).errors      # 1행이 정의와 다르면 읽기 오류다
    assert sync_header(blank, GEARBOXES) == ["stem_max_mm"]
    assert sync_header(blank, GEARBOXES) == []             # 두 번째는 할 일이 없다
    got = read_workbook(blank, SIZING)
    assert not got.errors
    r = got.table(GEARBOXES.name).rows[0]
    assert (r["gearbox"], r["ratio"], r["bore_max_mm"], r["stem_max_mm"], r["note"]) == ("SB-V1M", 3.5, 45.0, None, "메모")
    dv = load_workbook(blank)[GEARBOXES.name].data_validations.dataValidation
    assert [str(d.sqref) for d in dv] == ["D3:D2000"]       # gear_type 드롭다운을 정의대로 다시 걸었다


def test_sync_header_refuses_unknown_columns(blank: Path) -> None:
    wb = load_workbook(blank)
    ws = wb[GEARBOXES.name]
    ws.cell(row=HEADER_ROW, column=len(GEARBOXES.columns) + 1, value="mystery")
    wb.save(blank)
    with pytest.raises(ValueError, match="정의에 없는 열"):
        sync_header(blank, GEARBOXES)


def test_failed_replace_leaves_no_temp_file(blank: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """원본이 엑셀에 열려 있어 바꿔치기가 실패해도 임시 파일(.sizing.tmp.xlsx)이 남지 않는다."""
    import sizing.master.writer as writer
    from sizing.master.schema import ACTUATOR_RANGES

    def locked(src, dst):
        raise PermissionError("locked")

    monkeypatch.setattr(writer.os, "replace", locked)
    with pytest.raises(PermissionError, match="열려 있으면"):
        write_rows(blank, ACTUATOR_RANGES, [{"range": "MA"}])
    assert not list(blank.parent.glob(".*.tmp.xlsx"))
