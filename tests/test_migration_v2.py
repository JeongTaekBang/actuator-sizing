"""원본 구조 옮기기 v1 → v2 — 값을 하나도 잃지 않는다 (sizing/master/migrations/v2.py · tools/migrate_master.py).

시험 자료: tests/fixtures/configuration_v1.xlsx = 2026-12-02 옮기기 직전의 master/configuration.xlsx (얼린 사본).
"""

import copy
import shutil
from pathlib import Path

import pytest

from sizing.domain.catalog import Catalog
from sizing.master import schema_v2 as v2
from sizing.master.binding import engine_tables
from sizing.master.migrations import schema_v1 as v1s
from sizing.master.migrations.v2 import MigrationError, translate
from sizing.master.reader import read_workbook, to_json_value
from tools import migrate_master
from tools.make_master_templates import build

FIXTURE = Path(__file__).parent / "fixtures" / "configuration_v1.xlsx"


@pytest.fixture(scope="module")
def v1() -> dict[str, list[dict]]:
    loaded = read_workbook(FIXTURE, v1s.CONFIGURATION)
    assert not loaded.errors
    return {n: t.rows for n, t in loaded.tables.items()}


def test_ledger_accounts_for_every_cell(v1) -> None:
    """v1에서 값이 있는 칸 5,482개가 모두 처분 하나씩을 받는다."""
    _, led = translate(v1)
    assert len(led.entries) == 5482
    assert dict(led.counts()) == {"옮김": 4683, "합침": 708, "계산으로 대체": 56, "구조상 N/A": 25, "규칙으로": 10}
    assert len(led.added) == 2                                   # 코드 규칙 Modulating → PCU · Explosionproof → EXP


def test_models_and_options(v1) -> None:
    out, _ = translate(v1)
    models = out["sizing"]["Actuators"]
    assert [(m["size"], m["flange"]) for m in models] == [("MA01", "F10"), ("MA02", "F14"), ("MA03", "F16"), ("MA04", "F25"),
                                                          ("MA04", "F30"), ("MA05", "F35"), ("MA06", "F40")]
    ma04 = {m["flange"]: m for m in models if m["size"] == "MA04"}
    assert (ma04["F25"]["thrust_max_kn"], ma04["F30"]["thrust_max_kn"]) == (265.0, 395.0)
    assert ma04["F25"]["volts_option"] == ("500", "525", "550", "575", "600") and ma04["F25"]["exp"] == "Y"
    assert [(r["when"], r["option"]) for r in out["configuration"]["OptionRules"]] == [
        ("duty=Modulating", "PCU"), ("enclosure=Explosionproof", "EXP"), ("supply=option", "HV600")]
    assert all(o["available_for"] == ("MA",) for o in out["configuration"]["Options"])


def test_engine_sees_the_same_catalog(v1) -> None:
    """v2를 엔진 꼴로 펼친 것(binding)으로 만든 Catalog가 v1으로 만든 것과 같다 — 결정된 충돌 이름만 바뀐다."""
    out, _ = translate(v1)
    a, b = Catalog(v1), Catalog(engine_tables(out["sizing"], out["configuration"]))
    for attr in ("ranges", "actuators", "speeds", "couplings", "handwheels", "gearboxes", "options", "supplies",
                 "flange_limits", "exclusions", "_combinations"):
        assert getattr(a, attr) == getattr(b, attr), attr
    assert {k: r["available"] for k, r in a._availability.items()} == {k: r["available"] for k, r in b._availability.items()}
    assert [c for c in a.conflicts if c.open] == [c for c in b.conflicts if c.open]


def test_written_files_read_back_identically(v1, tmp_path: Path) -> None:
    out, _ = translate(v1)
    for name, book in (("sizing", v2.SIZING), ("configuration", v2.CONFIGURATION)):
        build(book, tmp_path / book.filename, out[name])
        loaded = read_workbook(tmp_path / book.filename, book)
        assert not loaded.errors
        for sheet in book.sheets:
            want = [{k: to_json_value(r[k]) for k in sheet.keys} for r in out[name][sheet.name]]
            got = [{k: to_json_value(r[k]) for k in sheet.keys} for r in loaded.tables[sheet.name].rows]
            assert got == want, sheet.name


def _break(v1, how: str) -> dict:
    bad = copy.deepcopy(v1)
    if how == "coupling name":
        bad["Couplings"][0]["coupling"] = "MA01 F10 SCREW"
    elif how == "supply grid hole":
        bad["PowerSupplies"].pop()
    elif how == "combination row":
        bad["Combinations"] = [{"actuator_size": "MA01", "gearbox": "SBWG-0M", "allowed": "Y"}]
    elif how == "conflict on dropped sheet":
        bad["Conflicts"].append({"sheet": "OptionAvailability", "row_key": "MA01|EXP", "column": "available", "status": "open"})
    elif how == "blank availability":
        bad["OptionAvailability"][0]["available"] = None
    elif how == "two conditions":
        rows = [r for r in bad["OptionAvailability"] if r["option"] == "EXP"]
        rows[0]["condition"] = "다른 조건"
    return bad


@pytest.mark.parametrize("how", ["coupling name", "supply grid hole", "combination row", "conflict on dropped sheet",
                                 "blank availability", "two conditions"])
def test_lossy_input_stops_the_migration(v1, how: str) -> None:
    """합칠 값이 다르거나 옮길 곳이 없으면 버리지 않고 멈춘다."""
    with pytest.raises(MigrationError):
        translate(_break(v1, how))


def test_tool_check_then_write_once(tmp_path: Path) -> None:
    master = tmp_path / "master"
    master.mkdir()
    shutil.copy(FIXTURE, master / "configuration.xlsx")
    out = tmp_path / "out"
    assert migrate_master.main(["--check", "--master", str(master), "--out", str(out)]) == 0
    assert (out / "ledger.csv").exists() and not (master / "sizing.xlsx").exists()     # --check는 원본을 건드리지 않는다
    assert migrate_master.main(["--write", "--master", str(master), "--out", str(out)]) == 0
    assert not read_workbook(master / "sizing.xlsx", v2.SIZING).errors
    assert not read_workbook(master / "configuration.xlsx", v2.CONFIGURATION).errors
    assert list((master / "_backup").glob("configuration_*.xlsx"))                     # 옛 원본 사본
    assert migrate_master.main(["--check", "--master", str(master), "--out", str(out)]) == 2   # 이미 v2


def test_write_refuses_if_master_changed_after_check(tmp_path: Path) -> None:
    master = tmp_path / "master"
    master.mkdir()
    shutil.copy(FIXTURE, master / "configuration.xlsx")
    out = tmp_path / "out"
    assert migrate_master.main(["--check", "--master", str(master), "--out", str(out)]) == 0
    with open(master / "configuration.xlsx", "ab") as f:                                  # --check 뒤에 바뀐 원본
        f.write(b"\0")
    assert migrate_master.main(["--write", "--master", str(master), "--out", str(out)]) == 2
    assert not (master / "sizing.xlsx").exists()
