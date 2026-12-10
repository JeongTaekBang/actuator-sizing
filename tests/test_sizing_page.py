"""멀티턴 사이징 한 페이지(docs/MULTITURN_SIZING.html, tools/make_sizing_page.py) — 엔진이 낸 값이 빠짐없이 실리는지,
도구의 풀이 표(식 · 판정 · 입력이 쓰이는 곳)가 엔진 · 원본 정의 · 원본 안내와 어긋나지 않는지 본다.

페이지는 예시마다 흐름도 하나다(여섯 걸음 — 칩 = 값 하나, 카드 = 계산 하나 또는 판정 하나). 위의 단추로 예시를 바꿔 본다.
숫자는 손으로 적지 않는다: 고정 원본(tests/fixtures/master_backdata)으로 예시 두 줄을 사이징해 페이지를 만들고, 같은 줄을 따로 사이징한 값과 견준다.
풀이의 글은 사람이 쓴다 — 시험은 빠진 줄 · 없는 이름 · 실리면 안 되는 것(가격 · 출처)만 잡는다."""

from __future__ import annotations

import html
import re
from functools import lru_cache
from pathlib import Path
from typing import Any

import pytest

from sizing import batch
from sizing.domain.evaluation import WARNING_NAMES
from sizing.service import SizingSession
from tests.conftest import BACKDATA_MASTER
from tools import make_guide
from tools import make_sizing_page as tool

ROOT = Path(__file__).resolve().parents[1]
PAGE = tool.PAGE.read_text(encoding="utf-8")
KEPT = {"rank", "matching_result", "stroke_time", "torque", "pct_seating", "resultant_thrust", "status"}  # Matched 줄에서 싣는 칸 — 순위 가격은 없다


@lru_cache(maxsize=1)
def built() -> tuple[dict[str, Any], str]:
    """고정 원본으로 만든 페이지 — (모은 내용, HTML)."""
    content = tool.collect(BACKDATA_MASTER, "2026-12-05")
    return content, tool.build(content)


@lru_cache(maxsize=1)
def sized() -> tuple[SizingSession, dict[str, str]]:
    """같은 예시를 도구를 거치지 않고 사이징한 것 — (세션, Valve tag → 줄)."""
    session = SizingSession(master_dir=BACKDATA_MASTER, persist=False)
    assert session.import_batch(tool.EXAMPLE.read_bytes(), tool.EXAMPLE.name) == []
    session.match()
    return session, {row["valve_tag"]: row["line_id"] for row in session.batch_rows()}


def flow(page: str, mark: str) -> str:
    """페이지에서 그 예시의 흐름도 한 토막."""
    return re.search(rf'<article class="case" id="case-{mark}">(.*?)</article>', page, re.S).group(1)


def chips(text: str, kind: str) -> list[tuple[str, str]]:
    """그 종류(in · set · ms · calc)의 칩 — (이름, 값). 빈 칸의 값은 '빈 칸'이다."""
    return re.findall(rf'<span class="chip {kind}(?: none)?"[^>]*><i>([^<]*)</i><b>([^<]*)</b>', text)


def test_every_calculation_line_and_check_reason_of_both_examples_is_on_its_flowchart() -> None:
    """예시 두 줄(직결 · 베벨기어)에서 고른 조합의 계산 근거(결과 · 넣은 값) · 판정 사유가 하나도 빠지지 않고 그 예시의 흐름도에 실린다.
    결과 상자의 값은 Result 탭의 Output performance 것이다(정격은 조합의 정격 — 기어 칸의 Rated torque = 기어의 한도와 섞이지 않는다)."""
    content, page = built()
    session, lines = sized()
    for (tag, mark, kind), case in zip(tool.EXAMPLES, content["cases"], strict=True):
        detail, part = session.line_detail(lines[tag]), flow(page, mark)
        assert case["tag"] == tag and case["result"] == detail["matching_result"] and (" / " in case["result"]) == (kind != "직결")
        assert len(detail["trace"]) > 8 and len(detail["checks"]) > 5
        for line in detail["trace"]:
            card = f'<h5>{html.escape(line["label"])}</h5><span class="tk calc">{html.escape(line["result"])}</span></div>'
            assert card in part and f'<p class="put">{html.escape(line["expr"])}</p>' in part, line["label"]
        for check in detail["checks"]:
            assert f'{html.escape(check["status"])}</span> {html.escape(check["message"])}</p>' in part, check["name"]
        panel = detail["performance"][0]
        shown = {row["label"]: "빈 칸" if row["value"] == "—" else row["value"] for row in panel["rows"]}
        assert panel["title"] == "Output performance" and f'<strong>{html.escape(case["result"])}</strong>' in part
        assert [(name, value) for name, value in chips(part, "calc")] == [(key, shown[key]) for key in tool.RESULT_KEYS]


def test_every_calculation_label_of_the_engine_has_a_formula_card() -> None:
    """엔진이 계산 근거에 붙이는 이름마다 계산 카드가 있고, 엔진에 없는 이름의 카드는 없다 — 규칙에 계산이 생기면 여기서 걸린다.
    예시마다 계산 카드는 식의 수만큼, 판정 카드는 경고 이름의 수만큼이다(그 예시에 없는 것은 점선 카드). 풀이 표에 없는 이름이 든 내용으로는 페이지를 만들지 못한다."""
    rules = (ROOT / "sizing" / "domain" / "rules.py").read_text(encoding="utf-8")
    names = (ROOT / "sizing" / "domain" / "evaluation.py").read_text(encoding="utf-8")
    labels = [f.label for f in tool.FORMULAS]
    written = set(re.findall(r'ctx\.explain\(\s*"([^"]+)"', rules))
    assert len(written) > 10 and written <= set(labels) and len(labels) == len(set(labels))
    assert [label for label in labels if label != tool.WINDOW and f'"{label}"' not in rules + names] == []
    content, page = built()
    for case in content["cases"]:
        part = flow(page, case["mark"])
        assert sorted(re.findall(r'<div class="card calc(?: off)?"[^>]*><div class="hd"><h5>([^<]*)</h5>', part)) == sorted(html.escape(x) for x in labels)
        assert sorted(re.findall(r'<div class="card verdict[^"]*"[^>]*><div class="hd"><h5>([^<]*)</h5>', part)) == sorted(WARNING_NAMES)
        on = {line["label"] for line in case["trace"]} | ({tool.WINDOW} if case["window_line"] else set())
        assert part.count('<div class="card calc off"') == len(labels) - len(on) > 0
        assert part.count('<div class="card verdict off"') == len(WARNING_NAMES) - len({k["name"] for k in case["checks"]}) > 0
    first, second = content["cases"]
    for broken in ({**first, "trace": [*first["trace"], {"label": "새 계산", "expr": "1", "result": "1"}]},
                   {**first, "checks": [*first["checks"], {"name": "새 경고", "status": "⚠ Check", "message": "…"}]}):
        with pytest.raises(SystemExit):
            tool.build({**content, "cases": [broken, second]})


def test_each_flowchart_has_every_input_cell_and_every_setting_as_a_chip() -> None:
    """예시마다 입력 양식의 밸브 값 16칸 · Batch settings의 줄이 칩으로 모두 있다. 예시가 비운 칸은 빈 칸으로,
    계산한 Turns는 어디서 계산하는지와 함께, 그 줄에만 더한 열은 줄의 입력으로 보인다."""
    content, page = built()
    assert len(batch.TEMPLATE_COLUMNS) == 16 and len(WARNING_NAMES) == 17 and set(tool.WARNINGS) == set(WARNING_NAMES)
    direct, geared = content["cases"]
    assert direct["inputs"]["number_of_turns"] == "" and direct["computed"] == {"number_of_turns": "40"} and geared["computed"] == {}
    assert geared["added"] == {"requires_gearbox": "Yes"} and direct["added"] == {}
    settings = [col.label for col, _ in batch.SETTINGS_ROWS] + [f"Safety factor {name}" for name in batch.SAFETY_HEAD[2:]] + ["Units"]
    for case in content["cases"]:
        part = flow(page, case["mark"])
        typed = dict(chips(part, "in"))
        assert list(typed) == [col.label for col in batch.TEMPLATE_COLUMNS] + [c.label for c in batch.NAMED_COLUMNS if c.key in case["added"]]
        assert [name for name, _ in chips(part, "set")] == settings
        assert typed["Valve tag"] == case["tag"] and typed["Turn type"] == "빈 칸"
    assert '<i>Turns</i><b>빈 칸</b><em>→ ②에서 계산 40</em>' in flow(page, "A") and dict(chips(flow(page, "B"), "in"))["Turns"] == "80"
    assert dict(chips(flow(page, "B"), "in"))["Requires gearbox"] == "Yes" and dict(chips(flow(page, "B"), "set"))["Requires gearbox"] == "Any"


def test_the_two_flowcharts_are_switched_by_the_buttons_without_a_script() -> None:
    """예시마다 흐름도 하나(여섯 걸음 · 그 사이 다섯 번의 넘어감)이고, 위의 단추(라디오 단추 + CSS)로 하나씩 본다 — 첫 예시가 켜져 있다.
    스크립트는 없다(담긴 내용뿐). 인쇄하면 둘 다 나온다. 단추를 숨기는 CSS 이름을 다른 것(표의 맨 윗줄 · 그림의 큰 점)이 쓰지 않는다."""
    content, page = built()
    marks = [case["mark"] for case in content["cases"]]
    assert marks == [mark for _, mark, _ in tool.EXAMPLES] and len(re.findall(r'<article class="case"', page)) == len(marks)
    assert re.findall(r'<input class="swap" type="radio" name="case" id="pick-(\w)"[^>]*?( checked)?>', page) == [("A", " checked"), ("B", "")]
    assert re.findall(r'class="[^"]*\bswap\b[^"]*"', page) == ['class="swap"'] * len(marks) and ".swap {" in page
    for mark in marks:
        part = flow(page, mark)
        assert f'<label for="pick-{mark}">' in page and f"#pick-{mark}:checked ~ #case-{mark}" in page
        assert page.index(f'id="pick-{mark}"') < page.index('<div class="bar">') < page.index(f'id="case-{mark}"')
        assert part.count('<li class="step">') == len(tool.STEPS) == 6 and part.count('<li class="hop">') == 5
        assert '<tr class="pick">' in part and part.count('class="dot pick"') == 1
    assert page.count("<script") == 1 and '<script type="application/json" id="page-state">' in page
    printed = page[page.index("@media print"):page.index("@page")]
    assert ".case { display: block; }" in printed and ".swap, .tabs { display: none; }" in printed and ".case + .case { break-before: page; }" in printed


def test_the_columns_the_page_names_exist_and_are_the_ones_the_guide_names() -> None:
    """페이지에 적은 `시트.열`(칩 · 식의 값에 마우스를 올리면 나오는 이름)은 정의에 있는 이름이고, 판정마다 적은 열은 원본 안내 3.3절의 그 경고가 읽는 열과 같다.
    조합이 원본에서 읽는 열마다 페이지에서 부르는 이름이 있다."""
    _, page = built()
    named = re.findall(r'title="([A-Z]\w+)\.(\w+) — ', page)
    assert len(set(named)) > 25 and [f"{s}.{c}" for s, c in named if s not in tool.SHEETS or c not in tool.SHEETS[s].keys] == []
    guide = make_guide.read_guide((ROOT / "docs" / "MASTER_GUIDE.md").read_text(encoding="utf-8"))
    rows = {item["name"]: {f"{sheet}.{key}" for sheet, key in item["refs"]}
            for group in guide["groups"] if group["title"] == "Warnings" for item in group["items"]}
    assert {name: set(w.columns) ^ rows[name] for name, w in tool.WARNINGS.items() if set(w.columns) != rows[name]} == {}
    assert set(tool.column_refs()) <= set(tool.column_names())


def test_a_wrong_name_in_the_tables_of_the_tool_stops_the_build(monkeypatch: pytest.MonkeyPatch) -> None:
    """풀이 표에 정의에 없는 열 · 입력 양식에 없는 칸 이름을 적거나, 판정의 견줌에 그 경고의 열이 아닌 열을 적거나,
    입력 칸의 '쓰이는 곳' · 열의 이름을 빠뜨리면 페이지를 만들지 못한다."""
    content, _ = built()
    for wrong in ("[ms:Gearboxes.no_such_column|기어 값]", "[ms:NoSheet.ratio|기어비]", "[in:No such cell]", "[set:No such setting]"):
        with monkeypatch.context() as patch:
            patch.setattr(tool, "FORMULAS", (*tool.FORMULAS, tool.Formula("작동시간", "combo", wrong)))
            with pytest.raises(SystemExit):
                tool.build(content)
    starts = tool.WARNINGS["Starts"]
    for versus in ("[in:No such cell] ≤ 1", "[calc:Turns] ≤ [ms:Gearboxes.ratio|기어비]"):  # 뒤의 것은 정의에는 있지만 Starts가 읽는 열이 아니다
        with monkeypatch.context() as patch:
            patch.setitem(tool.WARNINGS, "Starts", tool.Warning(versus, starts.what, starts.quiet, starts.columns))
            with pytest.raises(SystemExit):
                tool.build(content)
    for table, key in ((tool.USED, "stroke_time_s"), (tool.MORE_NAMES, "Gearboxes.input_shaft_mm"), (tool.STATUS_WORDS, "CHECK")):
        with monkeypatch.context() as patch:
            patch.delitem(table, key)
            with pytest.raises(SystemExit):
                tool.build(content)
    assert tool.build(content) == built()[1]


def test_the_page_carries_no_price_no_source_and_opens_alone() -> None:
    """순위 가격의 금액 · 원가 · 배수, 근거 문서의 이름 · 쪽수를 싣지 않는다. 바깥 파일을 부르지 않고(파일 하나로 열린다) PC의 폴더 경로가 없다."""
    content, page = built()
    session, lines = sized()
    prices = {row["rank_price"] for tag, _, _ in tool.EXAMPLES for row in session.line_detail(lines[tag])["matched"] if row["rank_price"]}
    amounts = "|".join(re.escape(text) for p in prices for text in (f"{p:,.0f}", f"{p:.0f}"))  # 그 숫자만 (소수의 꼬리에 든 숫자는 아니다)
    assert len(prices) > 5 and re.findall(rf"(?<![\d.,])(?:{amounts})(?![\d,])", page) == []
    for text in (page, PAGE):
        assert not re.search(r"rank_price|price_krw|cost_krw|markup|multiplier|KRW|\d ?원(?!본)", text)
        assert not re.search(r"Source|ISG|Inside Sales|카탈로그|p\.\d|DESIGN|PUB\d", text)
        assert re.findall(r'(?:src|href)="(?!#)[^"]*"', text) == [] and "@import" not in text and "url(" not in text
        assert str(ROOT) not in text and str(ROOT).replace("\\", "/") not in text
        assert all(set(row) == KEPT for case in tool.state_of(text)["cases"] for row in case["matched"])


def test_the_page_in_docs_is_what_the_tool_makes_from_its_stored_content() -> None:
    """docs/MULTITURN_SIZING.html은 지금의 틀 · 풀이 표로 만든 것과 같다 — 틀이나 도구를 고치면 `python -X utf8 tools/make_sizing_page.py`로 다시 만든다.
    숫자는 만든 날의 원본 것이라, 페이지에 담긴 내용 그대로 다시 만들어 견준다. 담긴 후보 수는 앞뒤가 맞는다."""
    state = tool.state_of(PAGE)
    assert tool.build(state) == PAGE, "다시 만든다: python -X utf8 tools/make_sizing_page.py"
    assert [(case["tag"], case["mark"], case["kind"]) for case in state["cases"]] == list(tool.EXAMPLES)
    for case in (*state["cases"], *built()[0]["cases"]):
        n = case["counts"]
        assert n["made"] == n["direct"] + n["geared"] == n["evaluated"] + sum(count for _, count in n["screened"])
        assert n["evaluated"] == n["matched"] + n["rejected"] and n["matched"] > 0 and len(case["matched"]) == tool.TOP
