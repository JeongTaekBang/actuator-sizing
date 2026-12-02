"""원본 구조 옮기기 v1 → v2 — 값을 하나도 잃지 않는다 (sizing/master/migrations/v2.py · tools/migrate_master.py).

시험 자료: tests/fixtures/configuration_v1.xlsx = 2026-12-02 옮기기 직전의 master/configuration.xlsx (얼린 사본).
"""

import copy
import json
import shutil
from pathlib import Path

import pytest

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import OptionCatalog
from sizing.domain.values import NA
from sizing.master import schema as v2
from sizing.master.migrations import schema_v1 as v1s
from sizing.master.migrations.v2 import MigrationError, translate
from sizing.master import registry
from sizing.master.reader import read_workbook, to_json_value
from sizing.service import SizingSession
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
    assert all(o["not_for"] is NA for o in out["configuration"]["Options"])     # 크기별 행이 모두 Y — 쓸 수 없는 크기는 없다


def test_engine_objects_say_what_the_v1_rows_said(v1) -> None:
    """엔진(Catalog)은 옮긴 v2 행에서 바로 객체를 만든다(P4). v1이 행으로 적던 베이스 · 핸들 · 전원 · 옵션 가능 여부가
    모델 객체와 계산으로 같게 나온다."""
    out, _ = translate(v1)
    cat, opts = Catalog(out["sizing"]), OptionCatalog(out["configuration"])
    models = {(m.size, m.flange): m for m in cat.models}
    for c in v1["Couplings"]:
        base = models[(c["owner"], c["flange"])].base(c["coupling_type"])
        assert (base.name, base.max_dim_mm, base.max_torque_nm, base.source) == (
            c["coupling"], c["max_dim_mm"], c["max_torque_nm"], c["source"]), c["coupling"]
    for h in v1["ManualHandwheels"]:
        wheel = next(w for w in cat.handwheels_for(h["size"]) if w.hw_type == h["hw_type"])
        assert (wheel.ratio, wheel.standard) == (h["ratio"], h["standard"] == "Y")
    for s in v1["PowerSupplies"]:
        model = next(m for m in cat.models if m.range == s["range"])
        assert model.supply.availability(s["voltage_v"], s["phase"], s["frequency_hz"]) == s["availability"]
    assert [r.option for r in opts.rules if r.when == "supply=option"] == ["HV600"]
    for r in v1["OptionAvailability"]:
        assert opts.availability(r["option"], cat.models_of(r["size"])[0]) == r["available"]
    assert {g.name: g.gear_type for g in cat.gearboxes.values()} == {r["gearbox"]: r["gear_type"] for r in v1["Gearboxes"]}
    assert len([c for c in cat.conflicts if c.open]) == len([c for c in v1["Conflicts"] if c.get("status") != "decided"])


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


def _migrated_master(tmp_path: Path) -> Path:
    master = tmp_path / "master"
    master.mkdir()
    shutil.copy(FIXTURE, master / "configuration.xlsx")
    out = tmp_path / "out"
    assert migrate_master.main(["--check", "--master", str(master), "--out", str(out)]) == 0
    assert migrate_master.main(["--write", "--master", str(master), "--out", str(out)]) == 0
    return master


def _status(master: Path) -> dict[str, dict]:
    return {w["workbook"]: w for w in SizingSession(master_dir=master).master_status()}


def test_old_v1_record_is_compared_in_the_new_layout(tmp_path: Path) -> None:
    """0단계: 지난번 불러온 원본이 v1이면 새 구조로 옮겨 칸마다 비교한다 — 구조만 바뀌었으면 값 변경 0칸.
    옮긴 뒤 고친 칸은 그대로 보인다. [불러오기] 한 번이면 새 구조로 적고 ✓다."""
    from openpyxl import load_workbook

    registry.accept(read_workbook(FIXTURE, v1s.CONFIGURATION))          # 옛 승인본 (v1 한 파일)
    master = _migrated_master(tmp_path)
    st = _status(master)
    for name in ("sizing.xlsx", "configuration.xlsx"):
        assert (st[name]["state"], st[name]["layout_from"], st[name]["changed_cells"], st[name]["changed_rows"]) == ("⚠", 1, 0, 0)
    wb = load_workbook(master / "sizing.xlsx")
    ws = wb["Actuators"]
    col = v2.ACTUATORS.keys.index("weight_kg") + 1
    ws.cell(row=3, column=col, value=21.5)                                # 옮긴 뒤 회신으로 한 칸을 채웠다
    wb.save(master / "sizing.xlsx")
    st = _status(master)
    assert (st["sizing.xlsx"]["changed_cells"], st["configuration.xlsx"]["changed_cells"]) == (1, 0)
    s = SizingSession(master_dir=master)
    s.accept_master()                                                     # prices.xlsx가 없는 사본 — 있는 둘만 적는다
    st = _status(master)
    assert [(st[n]["state"], st[n]["layout_from"]) for n in ("sizing.xlsx", "configuration.xlsx")] == [("✓", None)] * 2


def test_record_from_before_the_power_option_column(tmp_path: Path) -> None:
    """PowerSupplies.option 열(HV600, 2026-12-02 리뷰 반영) 전에 불러온 기록도 옮겨 비교한다 — 그 열에서 온 규칙 R3만 New다."""
    registry.accept(read_workbook(FIXTURE, v1s.CONFIGURATION))
    snap = registry.home() / "master" / "snapshots" / "configuration.json"
    old = json.loads(snap.read_text(encoding="utf-8"))
    old["PowerSupplies"] = [{k: v for k, v in r.items() if k != "option"} for r in old["PowerSupplies"]]
    snap.write_text(json.dumps(old, ensure_ascii=False), encoding="utf-8")
    st = _status(_migrated_master(tmp_path))
    assert (st["sizing.xlsx"]["changed_cells"], st["sizing.xlsx"]["changed_rows"]) == (0, 0)
    changes = [c for s in st["configuration.xlsx"]["sheets"] for c in s["changes"]]
    assert [(c["kind"], c["key"]) for c in changes] == [("New", "R3")]
