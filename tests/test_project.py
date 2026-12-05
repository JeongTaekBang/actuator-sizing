"""프로젝트 파일 — 다른 프로젝트를 덮어쓰지 않고, 파일 하나가 깨져도 앱이 열린다 (리뷰 반영 2026-12-02)."""

import json
import os
from pathlib import Path

import pytest

from sizing.project import DELETED_DIR, FORMAT, Project, delete_project, projects_dir, recent_projects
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
    with pytest.raises(ValueError, match="더 새 판"):
        Project.from_json({**d, "version": 99})


def test_the_customer_is_kept_in_the_header_only() -> None:
    """고객은 머리말 한 곳에만 적는다. v3까지 따로 적던 `customer`는 열 때 머리말로 옮긴다 — 머리말에 이미 있으면 그 값이 남는다."""
    old = {**Project(name="옛 배치").to_json(), "version": 3, "header": {"quote_number": "Q-1"}, "customer": "고객A"}
    moved = Project.from_json(old)
    assert moved.customer == "고객A" and moved.header == {"quote_number": "Q-1", "customer": "고객A"}
    assert Project.from_json({**old, "header": {"customer": "고객B"}}).customer == "고객B"
    written = moved.to_json()
    assert "customer" not in written and written["header"]["customer"] == "고객A" and written["version"] == 4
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
    assert "프로젝트 파일이 아니다" in rows["다른것"]["problem"] and "내용이 맞지 않다" in rows["모자란"]["problem"]
    with pytest.raises(ValueError, match="내용이 맞지 않다"):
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
    with pytest.raises(ValueError, match="배치 파일이 아니다"):
        delete_project(outside)
    with pytest.raises(ValueError, match="배치 파일이 아니다"):
        delete_project(gone)                                          # 이미 없는 파일
    assert outside.exists()
