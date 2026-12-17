"""프로젝트 파일 — 다른 프로젝트를 덮어쓰지 않고, 파일 하나가 깨져도 앱이 열린다 (리뷰 반영 2026-12-02)."""

import json
import os
from dataclasses import fields
from pathlib import Path

import pytest

from sizing.domain.requirement import Units
from sizing.project import DELETED_DIR, FORMAT, PER_LINE, VERSION, Project, delete_project, projects_dir, recent_projects
from sizing.service import SizingSession


def test_same_name_gets_its_own_file(tmp_path: Path) -> None:
    """'견적 1'과 '견적:1'은 파일 이름이 같아진다 — 둘째는 -2를 붙인다. 다시 저장하면 각자 제 파일에 쓴다."""
    a, b = Project(name="견적 1"), Project(name="견적:1")
    pa, pb = a.save(tmp_path), b.save(tmp_path)
    assert (pa.name, pb.name) == ("견적_1.json", "견적_1-2.json")
    a.customer = "고객A"
    assert a.save(tmp_path) == pa and Project.load(pb).customer is None


def test_opened_file_is_saved_back_to_itself(tmp_path: Path) -> None:
    """고객A_rev0.json으로 연 프로젝트는 이름이 '고객A'여도 고객A_rev0.json에 다시 쓴다."""
    path = tmp_path / "고객A_rev0.json"
    Project(name="고객A").save(tmp_path).rename(path)
    opened = Project.load(path)
    assert opened.save(tmp_path) == path and not (tmp_path / "고객A.json").exists()


def test_new_project_does_not_overwrite_default_name() -> None:
    first = Project(name="새 프로젝트")
    first.customer = "고객A"
    first.save()
    second = Project(name="새 프로젝트")
    assert second.save() != first.path and Project.load(first.path).customer == "고객A"


def test_unknown_fields_are_ignored_newer_version_is_refused() -> None:
    d = Project(name="p").to_json()
    d["settings"]["future_field"] = 1
    d["settings"]["units"]["future_unit"] = "x"
    d["lines"] = [{"line_id": "1", "seating_torque_nm": 100.0, "future_line_field": 2}]
    assert Project.from_json(d).lines[0].seating_torque_nm == 100.0
    old = Project.from_json(d).lines[0]                                    # 스템 칸이 없던 때의 파일 — 빈 칸으로 열린다
    assert (old.stem_pitch_mm, old.stem_starts, old.turns) == (None, None, None)
    d["lines"] = [{"line_id": "1", "stroke_length_mm": 420.0, "stem_pitch_mm": 7.0, "stem_starts": 2.0}]
    again = Project.from_json(Project.from_json(d).to_json()).lines[0]     # 스템 칸은 저장되고, 계산한 Turns는 저장하지 않는다
    assert (again.stem_pitch_mm, again.stem_starts, again.number_of_turns, again.turns) == (7.0, 2.0, None, 30.0)
    with pytest.raises(ValueError, match="상위 버전"):
        Project.from_json({**d, "version": 99})


def test_what_hangs_on_a_line_is_forgotten_in_one_place() -> None:
    """줄에 딸린 저장(덮어쓴 칸 · 고른 대안 · Product options · 핸들 · 플랜지)은 Project.forget 한 곳에서 비운다 — 저장이 늘어도 한 곳만 고친다."""
    def filled() -> Project:
        return Project(inputs={"1": {"duty": "Modulating"}, "2": {"phase": "1"}}, choices={"1": "a", "2": "b"},
                       options={"1": ["PCU"], "2": ["EXP"]}, handwheels={"1": "top", "2": "top"}, flanges={"1": "F30", "2": "F35"})

    p = filled()
    p.forget(["1"])
    assert all(list(getattr(p, name)) == ["2"] for name in PER_LINE)
    p = filled()
    p.forget(["1"], keep=("inputs",))                                                     # 고른 대안이 바뀌었다 — 덮어쓴 칸은 남는다
    assert list(p.inputs) == ["1", "2"] and list(p.choices) == list(p.options) == list(p.handwheels) == list(p.flanges) == ["2"]
    p.forget()
    assert not any(getattr(p, name) for name in PER_LINE)
    assert set(PER_LINE) <= {f.name for f in fields(Project)} and "header" not in PER_LINE  # 머리말은 줄에 딸린 것이 아니다


def test_the_flange_picked_for_a_line_is_saved_and_an_older_file_has_none() -> None:
    """줄마다 구성에서 고른 출력 플랜지는 배치 파일에 남는다(v5). 그 전 판의 파일에는 없다 — 열면 모든 줄이 기본 플랜지다."""
    p = Project(name="플랜지", flanges={"1": "F30"})
    written = p.to_json()
    assert (written["version"], written["flanges"]) == (VERSION, {"1": "F30"}) and VERSION >= 5
    assert Project.from_json(written).flanges == {"1": "F30"}
    old = {k: v for k, v in written.items() if k != "flanges"} | {"version": 4}
    assert Project.from_json(old).flanges == {}


def test_a_batch_file_with_a_unit_that_cannot_convert_is_unreadable_not_a_crash() -> None:
    """모르는 · 빈 단위가 적힌 배치 파일은 열리지 않는다(읽을 수 없음) — 열려서 값을 바꾸다 앱이 죽지 않는다."""
    with pytest.raises(ValueError, match="알 수 없는 토크 단위"):
        Units(torque=None)
    with pytest.raises(ValueError, match="알 수 없는 힘 단위"):
        Units(force="stone")
    assert Units(torque="kgm", force="N").torque == "kgm"                                 # 읽을 수 있는 다른 이름은 그대로 둔다
    good = Project(name="멀쩡한 배치")
    good.save()
    bad = good.to_json()
    bad["settings"]["units"]["torque"] = None
    (projects_dir() / "bad-units.json").write_text(json.dumps(bad), encoding="utf-8")
    with pytest.raises(ValueError, match="알 수 없는 토크 단위"):
        Project.load(projects_dir() / "bad-units.json")
    rows = {row["path"].rsplit(os.sep, 1)[-1]: row["problem"] for row in SizingSession().batches()}
    assert rows["bad-units.json"].startswith("읽을 수 없음: 알 수 없는 토크 단위") and rows[good.path.name] == ""


def test_the_customer_is_kept_in_the_header_only() -> None:
    """고객은 머리말 한 곳에만 적는다. v3까지 따로 적던 `customer`는 열 때 머리말로 옮긴다 — 머리말에 이미 있으면 그 값이 남는다."""
    old = {**Project(name="옛 배치").to_json(), "version": 3, "header": {"quote_number": "Q-1"}, "customer": "고객A"}
    moved = Project.from_json(old)
    assert moved.customer == "고객A" and moved.header == {"quote_number": "Q-1", "customer": "고객A"}
    assert Project.from_json({**old, "header": {"customer": "고객B"}}).customer == "고객B"
    written = moved.to_json()
    assert "customer" not in written and written["header"]["customer"] == "고객A" and written["version"] == VERSION
    moved.customer = None
    assert moved.customer is None and moved.header["quote_number"] == "Q-1"


def test_broken_recent_file_is_skipped_and_reported() -> None:
    """가장 최근 파일이 깨져 있어도 앱은 열린다 — 그다음 파일을 열고, 건너뛴 이유를 알린다."""
    good = Project(name="좋은 프로젝트")
    good.save()
    broken = projects_dir() / "깨진.json"
    broken.write_text("{", encoding="utf-8")
    later = good.path.stat().st_mtime + 10
    os.utime(broken, (later, later))
    s = SizingSession.resume()
    assert s.project.name == "좋은 프로젝트"
    assert any("깨진.json" in n for n in s.notices)


def test_open_project_failure_keeps_current_project(tmp_path: Path) -> None:
    s = SizingSession()
    s.new_project("지금 프로젝트")
    bad = tmp_path / "bad.json"
    bad.write_text('{"hello": 1}', encoding="utf-8")
    with pytest.raises(ValueError):
        s.open_project(str(bad))
    assert s.project.name == "지금 프로젝트"


def test_save_retries_when_windows_holds_the_new_file(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """검사 프로그램이 방금 쓴 파일을 잠깐 잡으면 바꿔치기가 막힌다(액세스 거부) — 저장은 조금 기다렸다 다시 한다."""
    import sizing.project as project_module
    real, calls = project_module.os.replace, []

    def flaky(a, b):
        calls.append(b)
        if len(calls) < 3:
            raise PermissionError(5, "access denied")
        real(a, b)

    monkeypatch.setattr(project_module.os, "replace", flaky)
    monkeypatch.setattr(project_module.time, "sleep", lambda s: None)
    path = Project(name="잡힌 파일").save(tmp_path)
    assert len(calls) == 3 and Project.load(path).name == "잡힌 파일"


def test_save_writes_through_its_own_temporary_file_and_leaves_none_behind(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """임시 파일 이름은 쓸 때마다 다르다 — 다른 저장이 쓰는 `<이름>.tmp`를 덮지 않는다. 바꿔치기가 끝내 막혀도 임시 파일은 남지 않는다."""
    import sizing.project as project_module
    theirs = tmp_path / "임시.tmp"
    theirs.write_text("남의 것", encoding="utf-8")
    p = Project(name="임시")
    p.save(tmp_path)
    assert theirs.read_text(encoding="utf-8") == "남의 것"
    assert sorted(f.name for f in tmp_path.iterdir()) == ["임시.json", "임시.tmp"]

    def held(a, b):
        raise PermissionError(5, "access denied")

    monkeypatch.setattr(project_module.os, "replace", held)
    monkeypatch.setattr(project_module.time, "sleep", lambda s: None)
    p.header = {"quote_number": "Q-2"}
    with pytest.raises(PermissionError):
        p.save(tmp_path)
    assert sorted(f.name for f in tmp_path.iterdir()) == ["임시.json", "임시.tmp"]
    assert Project.load(tmp_path / "임시.json").header == {}                           # 쓰던 파일은 그대로다


def test_every_batch_file_is_listed_and_unreadable_ones_say_why() -> None:
    """목록은 배치 파일 전부다(최근 10개만이 아니다). 읽을 수 없는 파일은 까닭과 함께 남는다 — [Open]과 같은 읽기를 거친다."""
    names = [f"배치 {i:02d}" for i in range(12)]
    for name in names:
        Project(name=name).save()
    folder = projects_dir()
    (folder / "깨진.json").write_text("{", encoding="utf-8")
    (folder / "다른것.json").write_text('{"hello": 1}', encoding="utf-8")
    (folder / "모자란.json").write_text(json.dumps({"format": FORMAT, "version": 3}), encoding="utf-8")   # name · settings가 없다
    assert len(recent_projects()) == 15
    rows = {b["name"]: b for b in SizingSession().batches()}
    assert all(rows[name]["problem"] == "" and rows[name]["lines"] == 0 for name in names)
    assert rows["깨진"]["problem"].startswith("읽을 수 없음: ") and rows["깨진"]["lines"] is None
    assert "프로젝트 파일이 아님" in rows["다른것"]["problem"] and "내용이 올바르지 않음" in rows["모자란"]["problem"]
    with pytest.raises(ValueError, match="내용이 올바르지 않음"):
        Project.load(folder / "모자란.json")


def test_a_deleted_batch_leaves_the_list_and_its_file_is_kept_aside(tmp_path: Path) -> None:
    """지운 배치는 목록에서 빠지고 파일은 _deleted로 간다(없애지 않는다). 같은 이름을 또 지우면 -2가 붙는다.
    프로젝트 폴더의 배치 파일이 아니면 손대지 않는다."""
    gone, kept = Project(name="지울 배치").save(), Project(name="남길 배치").save()
    moved = delete_project(gone)
    assert moved == projects_dir() / DELETED_DIR / "지울_배치.json" and moved.exists() and not gone.exists()
    assert recent_projects() == [kept]
    assert Project.load(moved).name == "지울 배치"                    # 내용은 그대로 — 되돌리려면 파일을 다시 옮긴다
    again = Project(name="지울 배치").save()
    assert delete_project(again).name == "지울_배치-2.json"
    outside = tmp_path / "other.json"
    outside.write_text("{}", encoding="utf-8")
    with pytest.raises(ValueError, match="배치 파일이 아님"):
        delete_project(outside)
    with pytest.raises(ValueError, match="배치 파일이 아님"):
        delete_project(gone)                                          # 이미 없는 파일
    assert outside.exists()


def test_a_long_batch_name_is_saved_under_a_short_file_name(tmp_path: Path) -> None:
    """배치 이름이 길어도 저장된다 — 파일 이름만 줄이고 이름은 파일 안에 그대로다(300자 이름은 경로 한도를 넘어 FileNotFoundError였다).
    앞부분이 같은 다른 배치는 제 파일을 얻는다."""
    name = "가나다 " * 75
    first, second = Project(name=name), Project(name=name + "끝")
    path = first.save(tmp_path)
    assert len(path.stem) <= 80 and Project.load(path).name == name
    assert second.save(tmp_path) != path and len(list(tmp_path.glob("*.json"))) == 2
