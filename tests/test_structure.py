"""층 규칙과 데이터 규칙을 시험으로 지킨다 (CLAUDE.md "층", "데이터 규칙", 다시 짓기 2026-12-02)."""

from __future__ import annotations

import ast
import inspect
import re
import sys
import textwrap
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.domain.evaluation import WARNING_NAMES, CheckName

ROOT = Path(__file__).resolve().parents[1]
SLANG = ("깡통", "분칠")  # 사용자의 말버릇 — 화면 · 파일은 SST/RQM 용어만 쓴다
# 실주문 · 실견적 예제의 이름 — tests/에만 있다 (뒤의 아홉은 tests/quote_extract.py가 뽑는 견적)
ORDER_NAMES = ("양식-2", "SJV", "에스제이브이", "SABIYA", "삼신",
               "양식-1", "NAIRYHA", "Rumah", "Hajar", "광양", "고성", "공주", "수원", "묘도")
ORDER_NUMBERS = re.compile(r"(?<![\w-])(?:2\d-\d{4}|L2\d{5})(?![\w-])")  # 견적 번호(25-2633 꼴) · 수주 번호(L252016 꼴)
DOMAIN_FORBIDDEN = {"openpyxl", "pandas", "nicegui", "xlwings", "sqlite3", "streamlit"}
APP_ALLOWED_LOCAL = ("app", "sizing.service")


def _allowed(name: str, prefixes: tuple[str, ...]) -> bool:
    """모듈 이름이 접두어와 같거나 그 아래다 (예: 'app' · 'app.shell' — 'application'은 아니다)."""
    return any(name == p or name.startswith(p + ".") for p in prefixes)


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
        assert _allowed(name, APP_ALLOWED_LOCAL), f"{path.name}: 화면은 sizing.service만 부른다 ({name})"


def test_cli_calls_only_service() -> None:
    """명령줄도 화면과 같은 창구만 부른다 — 판단 · 읽기 · 쓰기를 따로 하지 않는다."""
    for name in _imports(ROOT / "sizing" / "cli.py"):
        assert name.split(".")[0] in sys.stdlib_module_names or _allowed(name, ("sizing.service",)), name


def test_batch_file_layer_reads_only_the_domain() -> None:
    """입력 엑셀(층 ①)은 꼴만 읽는다 — 원본 · 서비스를 모른다."""
    for name in _imports(ROOT / "sizing" / "batch.py"):
        if name.split(".")[0] == "sizing":
            assert name.startswith("sizing.domain"), name


def test_kgf_constant_lives_in_units_only() -> None:
    """9.8 · 9.80665 · 9.81 · 0.0098 같은 kgf 환산 상수는 units.py 한 곳에만 있다."""
    pattern = re.compile(r"(?<![\d.])(9\.8\d*|0\.0098\d*)(?![\d])")
    allowed = ROOT / "sizing" / "domain" / "units.py"
    offenders = [p.relative_to(ROOT).as_posix() for p in _py_files("sizing", "app", "tools")
                 if p != allowed and pattern.search(p.read_text(encoding="utf-8"))]
    assert offenders == []


@pytest.mark.parametrize("path", _py_files("sizing", "app") + [ROOT / "main.py"], ids=lambda p: p.relative_to(ROOT).as_posix())
def test_no_relative_imports(path: Path) -> None:
    """상대 import는 층 검사를 피해 간다 — 쓰지 않는다."""
    tree = ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
    assert not [n for n in ast.walk(tree) if isinstance(n, ast.ImportFrom) and n.level > 0]


def test_sizing_and_app_never_read_order_fixtures() -> None:
    """실주문 · 실견적(양식-2 · SJV · SABIYA)은 인수 시험 자료다 — 엔진 · 화면은 시험 자료를 읽지 않는다 (CLAUDE.md)."""
    offenders = [p.relative_to(ROOT).as_posix() for p in _py_files("sizing", "app")
                 if re.search(r"fixtures|form2_ma|sjv_worm|sabiya_ma|tests\.acceptance", p.read_text(encoding="utf-8"))]
    assert offenders == []


def test_session_slices_call_only_downwards() -> None:
    """SizingSession은 조각을 아래에서 위로 쌓은 것이다(sizing/service/session.py 머리 글): 조각 하나 = 파일 하나 = 맡은 일 하나.
    조각은 제 이름과 아래 조각의 이름만 쓴다 — 아래 조각이 위 조각을 부르면 다시 한 덩어리다. 조각 파일도 아래 조각 파일만
    import한다. 상태는 맨 아래 조각의 `__init__` 한 곳에서만 만들고, 같은 이름을 두 조각이 정의하지 않는다."""
    from sizing.service import SizingSession
    chain = [c for c in reversed(SizingSession.__mro__) if c is not object]
    assert [c.__bases__ for c in chain] == [(object,), *((below,) for below in chain[:-1])], "조각은 한 줄로 쌓는다(섞어 붙이지 않는다)"
    assert len({c.__module__ for c in chain}) == len(chain) and all(c.__module__.startswith("sizing.service.session") for c in chain)
    for i, cls in enumerate(chain):
        reached = {m for m in _imports(Path(sys.modules[cls.__module__].__file__)) if m.startswith("sizing.service.session")}
        above = sorted(reached - {c.__module__ for c in chain[:i]})
        assert not above, f"{cls.__module__}: 제 조각 · 위 조각 파일을 import한다 — {above}"

    def uses(node: ast.AST, store_only: bool = False) -> set[str]:
        return {n.attr for n in ast.walk(node) if isinstance(n, ast.Attribute) and isinstance(n.value, ast.Name)
                and n.value.id in ("self", "cls") and (isinstance(n.ctx, ast.Store) or not store_only)}

    known: set[str] = set()
    for cls in chain:
        body = ast.parse(textwrap.dedent(inspect.getsource(cls))).body[0].body
        defined = ({n.name for n in body if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef))}
                   | {t.id for n in body if isinstance(n, ast.Assign) for t in n.targets}
                   | {n.target.id for n in body if isinstance(n, ast.AnnAssign)})
        assert not defined & known, f"{cls.__name__}: 아래 조각에 이미 있는 이름이다 — {sorted(defined & known)}"
        if cls is chain[0]:
            defined |= uses(next(n for n in body if isinstance(n, ast.FunctionDef) and n.name == "__init__"), store_only=True)
        known |= defined
        loose = sorted(set().union(*(uses(n) for n in body)) - known)
        assert not loose, (f"{cls.__name__}: 제 조각 · 아래 조각에 없는 이름을 쓴다 — {loose}. 위 조각의 동작이면 부르는 쪽을 위 조각으로 "
                           f"올리고, 새 상태면 {chain[0].__name__}.__init__에 더한다")


def test_output_content_has_no_renderer() -> None:
    """출력 층은 내용 객체(content)와 엑셀 렌더러(datasheet · quotation · xlsx_template)를 나눈다 — content는 openpyxl을 모른다."""
    assert not [n for n in _imports(ROOT / "sizing" / "output" / "content.py") if n.split(".")[0] == "openpyxl"]


def _cell_text(book) -> str:
    return "\n".join(str(v) for ws in book.worksheets for row in ws.iter_rows(values_only=True) for v in row if isinstance(v, str))


def _texts_outside_tests() -> dict[str, str]:
    """tests/ 밖에서 저장소에 들어가는 것 — 코드 · 문서 · 원본 엑셀과 입력 양식(칸 글자)."""
    out = {p.relative_to(ROOT).as_posix(): p.read_text(encoding="utf-8")
           for p in [*_py_files("sizing", "app", "tools"), ROOT / "main.py", ROOT / "README.md", ROOT / "CLAUDE.md",
                     *sorted((ROOT / "docs").rglob("*.md"))]}
    for p in sorted([*(ROOT / "master").glob("*.xlsx"), *(ROOT / "templates").glob("*.xlsx")]):
        book = load_workbook(p, read_only=True)
        out[p.relative_to(ROOT).as_posix()] = _cell_text(book)
        book.close()
    return out


def test_no_slang_outside_tests() -> None:
    """화면 · 파일은 SST/RQM 용어만 쓴다 — '깡통' · '분칠'은 없다 (사용자 지적 2026-12-02)."""
    assert sorted(f"{name}: {w}" for name, text in _texts_outside_tests().items() for w in SLANG if w in text) == []


def test_no_order_names_or_numbers_outside_tests() -> None:
    """실주문 · 실견적은 tests/의 예제로만 쓴다 — 원본 · 코드 · 화면 · 문서에 그 프로젝트 이름 · 견적 · 수주 번호가 없다."""
    found = {f"{name}: {w}" for name, text in _texts_outside_tests().items()
             for w in [*(n for n in ORDER_NAMES if n in text), *ORDER_NUMBERS.findall(text)]}
    assert sorted(found) == []


def test_datasheet_output_has_no_slang() -> None:
    from sizing.service import SizingSession
    from tests.conftest import GATE, batch_bytes
    s = SizingSession()
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    s.match()
    text = _cell_text(load_workbook(BytesIO(s.datasheet())))
    assert "Matching result" in text and [w for w in SLANG if w in text] == []


def test_quotation_output_has_no_slang_or_order_names() -> None:
    """견적서는 고객에게 간다 — 양식에서 온 글과 채운 값 어디에도 말버릇 · 실주문 이름 · 번호가 없다."""
    from sizing.service import SizingSession
    from tests.conftest import GATE, batch_bytes
    s = SizingSession()
    s.import_batch(batch_bytes([GATE]), "gate.xlsx")
    s.match()
    text = _cell_text(load_workbook(BytesIO(s.quotation())))
    assert "ACTUATOR SELECTION DATA SHEET" in text and "GV-101" in text
    assert [w for w in (*SLANG, *ORDER_NAMES) if w in text] == [] and ORDER_NUMBERS.findall(text) == []


def _shown_strings(path: Path) -> list[str]:
    """그 파일의 글자 상수 중 docstring이 아닌 것 — 화면에 나갈 수 있는 글."""
    tree = ast.parse(path.read_text(encoding="utf-8"))
    docs = {id(n.body[0].value) for n in ast.walk(tree)
            if isinstance(n, (ast.Module, ast.ClassDef, ast.FunctionDef, ast.AsyncFunctionDef)) and n.body
            and isinstance(n.body[0], ast.Expr) and isinstance(n.body[0].value, ast.Constant)}
    return [n.value for n in ast.walk(tree) if isinstance(n, ast.Constant) and isinstance(n.value, str) and id(n) not in docs]


def test_screens_and_results_carry_no_sources() -> None:
    """화면 · 결과물에는 출처(문서 이름 · 쪽수 · 제조사 꼬리표)를 내지 않는다 — 근거는 엔진 docstring에 둔다(사용자 결정 2026-12-04)."""
    cited = re.compile(r"Source|ISG|Inside Sales|카탈로그|p\.\d|DESIGN")
    for path in _py_files("app"):
        assert [s for s in _shown_strings(path) if cited.search(s)] == [], path.name
    from sizing.service import SizingSession
    from tests.conftest import GATE, batch_bytes
    s = SizingSession()
    s.import_batch(batch_bytes([GATE, {**GATE, "A": 2, "BU": "Yes"}]), "gate.xlsx")
    s.match()
    for line_id in ("1", "2"):
        d = s.line_detail(line_id)
        rows = [*d["checks"], *d["trace"], *d["item"]["lines"], *d["options"]["options"], *d["rejected"]]
        assert rows and not [r for r in rows if "source" in r]
        text = " ".join(str(v) for r in rows for v in r.values()) + " ".join(d["item"]["problems"])
        assert not re.search(r"\(NOAH\)|\(삼보|ISG|카탈로그|DESIGN", text), text


def test_warning_names_list_every_check_name_once() -> None:
    """화면의 Warnings 보기(줄 × 경고 이름)는 WARNING_NAMES로 열을 세운다 — 판정 이름(CheckName)이 모두 한 번씩 들어 있어야
    새 규칙의 판정이 그 표에서 빠지지 않는다."""
    names = [value for key, value in vars(CheckName).items() if key.isupper()]
    assert sorted(WARNING_NAMES) == sorted(names) and len(set(WARNING_NAMES)) == len(WARNING_NAMES)
