"""배포판(tools/make_dist.py)에 담는 패키지 — 실행에 쓰는 것은 다 들어가고 시험용은 들어가지 않는다. 원본 안내는 HTML 한 파일이 된다.

배포판 자체(담은 Python으로 check · run_sizing.bat · 화면 모듈 import)는 만들 때마다 make_dist.self_check가 돌려 본다."""

from __future__ import annotations

import sys
from importlib import metadata
from pathlib import Path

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


def test_guide_page_has_the_tables_a_contents_list_and_the_check_report_of_that_build() -> None:
    """원본 안내는 표 · 차례가 있는 한 파일이 되고, 끝에 그 배포판의 원본 점검 결과가 붙는다 — 임시 폴더의 경로는 싣지 않는다."""
    report = "✓ prices.xlsx — Prices (internal)  (C:\\Temp\\actuator-sizing-dist-x\\actuator-sizing\\master\\prices.xlsx)\n빈 칸 <2>개\n"
    page = make_dist.guide_html("# 안내\n\n## 1. Sheets\n\n| 열 | 뜻 |\n|---|---|\n| `a_b` | x |\n", "20261209-abc1234", report)
    assert page.startswith("<!DOCTYPE html>") and '<meta charset="utf-8">' in page
    assert "<table>" in page and "<code>a_b</code>" in page and '<a href="#1-sheets">1. Sheets</a>' in page and 'id="1-sheets"' in page
    assert "actuator-sizing 20261209-abc1234" in page and "Prices (internal)  (master\\prices.xlsx)" in page
    assert "C:\\Temp" not in page and "빈 칸 &lt;2&gt;개" in page


def test_every_package_the_tool_imports_is_packaged() -> None:
    """app · sizing · main.py가 import하는 바깥 패키지는 모두 배포판에 담긴다 — 새 패키지를 `# dev` 아래에 적으면 여기서 걸린다."""
    packaged = set(make_dist.closure(make_dist.runtime_requirements(REQUIREMENTS)))
    provided_by = metadata.packages_distributions()
    used = ({name.partition(".")[0] for path in [*_py_files("sizing", "app"), ROOT / "main.py"] for name in _imports(path)}
            - set(sys.stdlib_module_names) - {"sizing", "app"})
    missing = sorted(m for m in used if not {canonicalize_name(d) for d in provided_by.get(m, [])} & packaged)
    assert {"nicegui", "openpyxl"} <= used and missing == []
