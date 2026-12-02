"""프로젝트 파일 — 다른 프로젝트를 덮어쓰지 않고, 파일 하나가 깨져도 앱이 열린다 (리뷰 반영 2026-12-02)."""

import os
from pathlib import Path

import pytest

from sizing.project import Project, projects_dir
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
