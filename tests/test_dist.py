"""배포판(tools/make_dist.py)에 담는 패키지 — 실행에 쓰는 것은 다 들어가고 시험용은 들어가지 않는다.

배포판 자체(담은 Python으로 check · run_sizing.bat · 화면 모듈 import)는 만들 때마다 make_dist.self_check가 돌려 본다."""

from __future__ import annotations

import sys
from importlib import metadata
from pathlib import Path

import pytest
from packaging.utils import canonicalize_name

from tests.test_structure import _imports, _py_files
from tools import make_dist

ROOT = Path(__file__).resolve().parents[1]
REQUIREMENTS = (ROOT / "requirements.txt").read_text(encoding="utf-8")


def test_runtime_requirements_stop_at_the_dev_line() -> None:
    """requirements.txt의 `# dev` 아래(pytest · anyio)는 실행에 쓰지 않는다."""
    assert [r.name for r in make_dist.runtime_requirements(REQUIREMENTS)] == ["nicegui", "openpyxl", "pillow"]
    assert [str(r) for r in make_dist.runtime_requirements("a==1  # why\n\n# dev\nb==2\n")] == ["a==1"]


def test_closure_follows_dependencies_and_their_extras_but_not_the_dev_packages() -> None:
    """nicegui는 `uvicorn[standard]`를 찾는다 — 그 extra의 것(httptools · websockets)까지 담아야 시험한 env와 같은 서버로 돈다."""
    packaged = set(make_dist.closure(make_dist.runtime_requirements(REQUIREMENTS)))
    assert {"nicegui", "openpyxl", "pillow", "et-xmlfile", "uvicorn", "httptools", "websockets"} <= packaged
    assert not {"pytest", "pluggy", "iniconfig"} & packaged


def test_every_package_the_tool_imports_is_packaged() -> None:
    """app · sizing · main.py가 import하는 바깥 패키지는 모두 배포판에 담긴다 — 새 패키지를 `# dev` 아래에 적으면 여기서 걸린다."""
    packaged = set(make_dist.closure(make_dist.runtime_requirements(REQUIREMENTS)))
    provided_by = metadata.packages_distributions()
    used = ({name.partition(".")[0] for path in [*_py_files("sizing", "app"), ROOT / "main.py"] for name in _imports(path)}
            - set(sys.stdlib_module_names) - {"sizing", "app"})
    missing = sorted(m for m in used if not {canonicalize_name(d) for d in provided_by.get(m, [])} & packaged)
    assert {"nicegui", "openpyxl"} <= used and missing == []


def test_the_readme_of_a_distribution_is_the_committed_one(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """배포판은 커밋 하나다 — README.txt도 작업 폴더가 아니라 HEAD의 안내문으로 쓴다(커밋하지 않은 글이 담기지 않게).
    커밋하지 않은 변경을 알리는 목록에도 그 파일이 든다."""
    asked = []

    def git(*args: str) -> str:
        asked.append(args)
        return "HEAD의 안내문\n둘째 줄"

    monkeypatch.setattr(make_dist, "git", git)
    make_dist.write_readme(tmp_path)
    assert asked == [("show", f"HEAD:{make_dist.README}")] and make_dist.README == "tools/dist_readme.txt"
    assert (tmp_path / "README.txt").read_bytes() == "\ufeffHEAD의 안내문\r\n둘째 줄\r\n".encode("utf-8")
    assert make_dist.README in make_dist.TRACKED
