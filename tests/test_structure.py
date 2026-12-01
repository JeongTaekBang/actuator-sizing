"""층 규칙을 시험으로 지킨다 (CLAUDE.md "층", "데이터 규칙")."""

from __future__ import annotations

import ast
import re
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
DOMAIN_FORBIDDEN = {"openpyxl", "pandas", "nicegui", "xlwings", "sqlite3", "streamlit"}
APP_ALLOWED_LOCAL = ("app", "sizing.service")


def _py_files(*dirs: str) -> list[Path]:
    return sorted(p for d in dirs for p in (ROOT / d).rglob("*.py"))


def _imports(path: Path) -> list[str]:
    tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
    names: list[str] = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            names += [a.name for a in node.names]
        elif isinstance(node, ast.ImportFrom) and node.module and node.level == 0:
            names.append(node.module)
    return names


@pytest.mark.parametrize("path", _py_files("sizing/domain"), ids=lambda p: p.name)
def test_domain_is_pure(path: Path) -> None:
    for name in _imports(path):
        top = name.split(".")[0]
        assert top not in DOMAIN_FORBIDDEN, f"{path.name}: {name}"
        if top == "sizing":
            assert name.startswith("sizing.domain"), f"{path.name}: domain은 domain 밖을 부르지 않는다 ({name})"


@pytest.mark.parametrize("path", _py_files("app") + [ROOT / "main.py"], ids=lambda p: p.name)
def test_app_calls_only_service(path: Path) -> None:
    for name in _imports(path):
        top = name.split(".")[0]
        if top in sys.stdlib_module_names or top == "nicegui":
            continue
        assert name.startswith(APP_ALLOWED_LOCAL), f"{path.name}: 화면은 sizing.service만 부른다 ({name})"


def test_kgf_constant_lives_in_units_only() -> None:
    pattern = re.compile(r"(?<![\d.])9\.8(0665)?(?![\d])")
    allowed = ROOT / "sizing" / "domain" / "units.py"
    offenders = [p.relative_to(ROOT).as_posix() for p in _py_files("sizing", "app", "tools")
                 if p != allowed and pattern.search(p.read_text(encoding="utf-8"))]
    assert offenders == []
