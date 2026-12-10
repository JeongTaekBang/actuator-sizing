"""멀티턴 사이징 한 페이지(docs/MULTITURN_SIZING.html, tools/make_sizing_page.py) — Input → Sizing(master + 계산식) → Result.

숫자는 손으로 적지 않는다: 고정 원본(tests/fixtures/master_backdata)으로 예시 한 줄을 사이징해 페이지를 만들고, 같은 줄을 따로 사이징한 값과 견준다.
식의 글은 사람이 쓴다 — 시험은 빠진 줄 · 없는 이름 · 실리면 안 되는 것(가격 · 출처)만 잡는다."""

from __future__ import annotations

import html
import re
from functools import lru_cache
from pathlib import Path
from typing import Any

import pytest

from sizing import batch
from sizing.domain.evaluation import WARNING_NAMES
from sizing.domain.status import Status
from sizing.service import SizingSession
from tests.conftest import BACKDATA_MASTER
from tools import make_sizing_page as tool

ROOT = Path(__file__).resolve().parents[1]
PAGE = tool.PAGE.read_text(encoding="utf-8")


@lru_cache(maxsize=1)
def built() -> tuple[dict[str, Any], str]:
    """고정 원본으로 만든 페이지 — (모은 내용, HTML)."""
    content = tool.collect(BACKDATA_MASTER, "2026-12-05")
    return content, tool.build(content)


@lru_cache(maxsize=1)
def detail() -> dict[str, Any]:
    """같은 예시를 도구를 거치지 않고 사이징한 것 — 화면의 Result 탭이 받는 내용."""
    session = SizingSession(master_dir=BACKDATA_MASTER, persist=False)
    assert session.import_batch(tool.EXAMPLE.read_bytes(), tool.EXAMPLE.name) == []
    session.match()
    return session.line_detail(next(row["line_id"] for row in session.batch_rows() if row["valve_tag"] == tool.TAG))


def box(page: str, name: str) -> str:
    """페이지의 상자 하나(input · sizing · result)의 안쪽."""
    return re.search(rf'<section class="[^"]*\b{name}">(.*?)</section>', page, re.S).group(1)


def rows(page: str, name: str) -> list[tuple[str, str, str]]:
    """상자 안의 줄 묶음 하나(calc = 계산식 · calc check = 판정)의 줄 — (on 또는 off, 이름, 값 자리의 글)."""
    block = re.search(rf'<ol class="{name}">(.*?)</ol>', page, re.S).group(1)
    found = re.findall(r'<li class="(on|off)"><b>([^<]*)</b><span class="f">.*?</span><span class="v">([^<]*)</span></li>', block)
    return [(kind, html.unescape(label), html.unescape(value)) for kind, label, value in found]


def pairs(text: str) -> list[tuple[str, str]]:
    """이름과 값의 줄 — (이름, 값). 빈 칸의 값은 '빈 칸'이다."""
    return [(html.unescape(name), html.unescape(value))
            for name, value in re.findall(r'<span class="kv(?: none)?"><i>([^<]*)</i><b>([^<]*)</b></span>', text)]


def test_the_page_is_three_boxes_input_then_sizing_with_master_formulas_and_checks_then_result() -> None:
    """페이지는 상자 셋이다 — Input, Sizing(그 안에 master · 계산식 · 판정), Result. Input에는 입력 양식의 밸브 값 16칸과 Batch settings가 다 있고,
    예시가 비운 칸은 빈 칸으로 보인다(계산한 Turns는 입력이 아니다)."""
    _, page = built()
    assert re.findall(r'<section class="([^"]*)">', page) == ["io input", "sizing", "io result"]
    typed, sizing = pairs(box(page, "input")), box(page, "sizing")
    cells = [c.label for c in batch.TEMPLATE_COLUMNS]
    assert len(cells) == 16 and [name for name, _ in typed] == cells + [c.label for c, _ in batch.SETTINGS_ROWS] + list(tool.SAFETY_NAMES)
    line = dict(typed[:len(cells)])
    assert line["Valve tag"] == tool.TAG and line["Valve required torque"] == "250 N·m" and line["Turns"] == line["Turn type"] == "빈 칸"
    marks = ("<b>master</b>", "<h3>Calculation", '<ol class="calc">', "<h3>Check", '<ol class="calc check">', 'class="pick"')
    assert [sizing.index(mark) for mark in marks] == sorted(sizing.index(mark) for mark in marks)
    assert sizing.count("<li ") == len(tool.FORMULAS) + len(tool.CHECKS) == 17 + 17


def test_every_calculation_line_of_the_engine_is_in_the_box_with_its_value_and_the_result_is_the_engines() -> None:
    """고른 조합의 계산 근거가 하나도 빠지지 않고 그 이름의 식 줄에 값으로 실린다. 이 예시에 없는 계산은 식만 있고 값 자리에 어느 때 나오는지를 적는다.
    Result의 값은 Result 탭의 Output performance 것이다."""
    content, page = built()
    d, result = detail(), box(page, "result")
    lines = rows(page, "calc")
    shown = {label: value for kind, label, value in lines if kind == "on"}
    assert len(d["trace"]) > 8 and " / " not in d["matching_result"] and [label for _, label, _ in lines] == [f.label for f in tool.FORMULAS]
    assert shown == {**{t["label"]: t["result"] for t in d["trace"]}, tool.WINDOW: "30.0–90.0 s"} == content["values"]
    assert {label: value for kind, label, value in lines if kind == "off"} == {f.label: f"— {f.when}" for f in tool.FORMULAS if f.label not in shown} != {}
    panel = d["performance"][0]
    values = {row["label"]: "빈 칸" if row["value"] == "—" else row["value"] for row in panel["rows"]}
    assert panel["title"] == "Output performance" and pairs(result) == [(key, values[key]) for key in tool.RESULT_KEYS]
    assert f'<strong>{html.escape(d["matching_result"])}</strong><span class="st">{html.escape(d["status"])}</span>' in result


def test_every_check_of_the_engine_is_in_the_box_with_the_result_of_the_example() -> None:
    """경고 이름마다 판정 줄이 하나씩 빠짐없이 있다. 이 조합에서 줄이 나온 판정에는 그 결과(줄이 여럿이면 가장 무거운 것)가,
    줄이 나오지 않은 판정에는 어느 때 나오는지가 값 자리에 있다."""
    _, page = built()
    d, lines = detail(), rows(page, "calc check")
    assert sorted(label for _, label, _ in lines) == sorted(WARNING_NAMES) and len(lines) == len(tool.CHECKS) == 17
    by_text = {status.text: status for status in Status}
    worst = {name: max((by_text[k["status"]] for k in d["checks"] if k["name"] == name), key=lambda s: s.severity).text
             for name in {k["name"] for k in d["checks"]}}
    assert len(worst) > 5 and worst["Flange rating"] == Status.OK.text and Status.CHECK.text in worst.values()
    assert {label: value for kind, label, value in lines if kind == "on"} == worst
    assert {label: value for kind, label, value in lines if kind == "off"} == {c.label: f"— {c.when}" for c in tool.CHECKS if c.label not in worst}
    assert all(c.when for c in tool.CHECKS if c.label not in worst)


def test_every_calculation_label_of_the_engine_has_a_formula_and_a_wrong_name_stops_the_build(monkeypatch: pytest.MonkeyPatch) -> None:
    """엔진이 계산 근거에 붙이는 이름마다 식이 있고, 엔진에 없는 이름의 식은 없다 — 규칙에 계산이 생기면 여기서 걸린다.
    식 · 판정의 표에 없는 이름이 든 내용, 경고 이름이 빠진 판정 표, 정의에 없는 열 · 입력 양식에 없는 칸 이름으로는 페이지를 만들지 못한다."""
    rules = (ROOT / "sizing" / "domain" / "rules.py").read_text(encoding="utf-8")
    names = (ROOT / "sizing" / "domain" / "evaluation.py").read_text(encoding="utf-8")
    labels = [f.label for f in tool.FORMULAS]
    written = set(re.findall(r'ctx\.explain\(\s*"([^"]+)"', rules))
    assert len(written) > 10 and written <= set(labels) and len(labels) == len(set(labels))
    assert [label for label in labels if label != tool.WINDOW and f'"{label}"' not in rules + names] == []
    content, page = built()
    for unknown in ({"values": {**content["values"], "새 계산": "1"}}, {"checks": {**content["checks"], "새 경고": Status.CHECK.text}}):
        with pytest.raises(SystemExit):
            tool.build({**content, **unknown})
    last = tool.CHECKS[-1]
    for checks in (tool.CHECKS[:-1], (*tool.CHECKS[:-1], tool.Formula(last.label, "[in:No such cell]"))):  # 경고 이름 하나가 빠졌다 · 없는 칸 이름
        with monkeypatch.context() as patch:
            patch.setattr(tool, "CHECKS", checks)
            with pytest.raises(SystemExit):
                tool.build(content)
    for wrong in ("[ms:Gearboxes.no_such_column|기어 값]", "[ms:NoSheet.ratio|기어비]", "[in:No such cell]", "[set:No such setting]"):
        with monkeypatch.context() as patch:
            patch.setattr(tool, "FORMULAS", (*tool.FORMULAS, tool.Formula("새 식", wrong)))
            with pytest.raises(SystemExit):
                tool.build(content)
    assert tool.build(content) == page


def test_the_page_carries_no_price_no_source_and_opens_alone() -> None:
    """순위 가격의 금액 · 원가 · 배수, 근거 문서의 이름 · 쪽수를 싣지 않는다. 바깥 파일을 부르지 않고(파일 하나로 열린다) PC의 폴더 경로가 없다."""
    _, page = built()
    prices = {row["rank_price"] for row in detail()["matched"] if row["rank_price"]}
    amounts = "|".join(re.escape(text) for p in prices for text in (f"{p:,.0f}", f"{p:.0f}"))  # 그 숫자만 (소수의 꼬리에 든 숫자는 아니다)
    assert len(prices) > 5 and re.findall(rf"(?<![\d.,])(?:{amounts})(?![\d,])", page) == []
    for text in (page, PAGE):
        assert not re.search(r"rank_price|price_krw|cost_krw|markup|multiplier|KRW|\d ?원(?!본)", text)
        assert not re.search(r"Source|ISG|Inside Sales|카탈로그|p\.\d|DESIGN|PUB\d", text)
        assert re.findall(r'(?:src|href)="(?!#)[^"]*"', text) == [] and "@import" not in text and "url(" not in text
        assert text.count("<script") == 1 and str(ROOT) not in text and str(ROOT).replace("\\", "/") not in text


def test_the_page_in_docs_is_what_the_tool_makes_from_its_stored_content() -> None:
    """docs/MULTITURN_SIZING.html은 지금의 틀 · 식으로 만든 것과 같다 — 틀이나 도구를 고치면 `python -X utf8 tools/make_sizing_page.py`로 다시 만든다.
    숫자는 만든 날의 원본 것이라, 페이지에 담긴 내용 그대로 다시 만들어 견준다."""
    state = tool.state_of(PAGE)
    assert tool.build(state) == PAGE, "다시 만든다: python -X utf8 tools/make_sizing_page.py"
    assert tool.TAG in state["example"] and state["result"] and set(state["values"]) <= {f.label for f in tool.FORMULAS}
    assert set(state["checks"]) <= set(WARNING_NAMES)
