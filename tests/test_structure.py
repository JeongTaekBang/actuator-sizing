"""구조 시험 — 층 규칙을 코드가 지키는지 (CLAUDE.md '층', docs/DESIGN.md 층 분리).

- ④ 판단(sizing/domain, sizing/engine.py)은 openpyxl·xlwings·sqlite3·pandas를 import하지 않는다.
- domain은 domain 밖의 sizing 모듈(저장소·출력)을 모른다.
- kgf 환산 9.8은 sizing/domain/quantity.py 한 곳에만 둔다.
- 파일 형식(openpyxl·sqlite3)은 저장소만 안다: sizing/service.py는 openpyxl·sqlite3·pandas·streamlit을 import하지 않는다.
- 출력 내용(sizing/output/content.py)은 엑셀을 모른다. sizing 아래 어디도 streamlit을 import하지 않는다.
"""
import ast
from pathlib import Path

import pytest

from tests.helpers import ROOT

SIZING = ROOT / "sizing"
FORBIDDEN = {"openpyxl", "xlwings", "sqlite3", "pandas"}
PURE = sorted((SIZING / "domain").glob("*.py")) + [SIZING / "engine.py"]


def _imports(path: Path) -> list[tuple[str, int]]:
    """(모듈 이름, 상대 import 단계) — 함수 안의 늦은 import도 모두 센다."""
    out = []
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Import):
            out += [(a.name, 0) for a in node.names]
        elif isinstance(node, ast.ImportFrom):
            out.append((node.module or "", node.level))
    return out


@pytest.mark.parametrize("path", PURE, ids=lambda p: p.name)
def test_judgement_layer_has_no_io_imports(path):
    bad = [m for m, _lvl in _imports(path) if m.split(".")[0] in FORBIDDEN]
    assert bad == [], f"{path.name}: {bad}"


@pytest.mark.parametrize("path", sorted((SIZING / "domain").glob("*.py")), ids=lambda p: p.name)
def test_domain_does_not_reach_outside(path):
    for module, level in _imports(path):
        assert level <= 1, f"{path.name}: 상대 import '{'.' * level}{module}'가 domain 밖으로 나간다"
        assert not module.startswith("sizing."), f"{path.name}: {module}"


def test_kgf_constant_lives_only_in_quantity():
    found = []
    for path in SIZING.rglob("*.py"):
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Constant) and node.value in (9.8, 9.80665):
                found.append(path.relative_to(ROOT).as_posix())
    assert found == ["sizing/domain/quantity.py"]


def test_service_knows_no_file_formats():
    bad = [m for m, _lvl in _imports(SIZING / "service.py")
           if m.split(".")[0] in {"openpyxl", "sqlite3", "pandas", "streamlit", "xlwings"}]
    assert bad == []


@pytest.mark.parametrize("name", ["content.py", "explain.py"])
def test_content_is_pure(name):
    assert [m for m, _lvl in _imports(SIZING / "output" / name) if m.split(".")[0] in FORBIDDEN] == []


def test_project_parse_knows_no_file_formats():
    assert [m for m, _lvl in _imports(SIZING / "project_parse.py") if m.split(".")[0] in FORBIDDEN] == []


def test_sizing_does_not_import_streamlit():
    bad = [(p.name, m) for p in SIZING.rglob("*.py") for m, _lvl in _imports(p) if m.split(".")[0] == "streamlit"]
    assert bad == []


def test_app_calls_only_the_service():
    """화면(app/)은 SizingSession만 부른다: 표준 라이브러리(sqlite3 제외), streamlit, pandas, sizing.service, app 자신."""
    import sys
    std = set(sys.stdlib_module_names) - {"sqlite3"}
    files = sorted((ROOT / "app").rglob("*.py"))
    assert files
    bad = []
    for path in files:
        for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Import):
                mods = [a.name for a in node.names]
            elif isinstance(node, ast.ImportFrom) and not node.level:
                mods = [f"{node.module}.{a.name}" for a in node.names] if node.module == "sizing" else [node.module]
            else:
                continue
            for m in mods:
                top = m.split(".")[0]
                if not (top in std or top in ("streamlit", "pandas", "app") or m == "sizing.service"):
                    bad.append((path.name, m))
    assert bad == []
