"""멀티턴 사이징 한 페이지(docs/MULTITURN_SIZING.html, tools/make_sizing_page.py) — 엔진이 낸 값이 빠짐없이 실리는지,
도구의 풀이 표(식 · 판정 · 입력이 쓰이는 곳)가 엔진 · 원본 정의 · 원본 안내와 어긋나지 않는지 본다.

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


def test_every_calculation_line_check_reason_and_result_value_of_both_examples_is_on_the_page() -> None:
    """예시 두 줄(직결 · 베벨기어)에서 고른 조합의 계산 근거(식 = 결과) · 판정 사유 · Result 탭의 값이 하나도 빠지지 않고 실린다.
    머리의 한눈 보기에 나오는 정격은 조합의 정격이다(기어 칸의 Rated torque = 기어의 한도와 섞이지 않는다)."""
    content, page = built()
    session, lines = sized()
    for (tag, _, kind), case in zip(tool.EXAMPLES, content["cases"], strict=True):
        detail = session.line_detail(lines[tag])
        assert case["tag"] == tag and case["result"] == detail["matching_result"] and (" / " in case["result"]) == (kind != "직결")
        assert len(detail["trace"]) > 8 and len(detail["checks"]) > 5
        for line in detail["trace"]:
            assert f'{html.escape(line["expr"])}<span class="eq">= {html.escape(line["result"])}</span>' in page, line["label"]
        for check in detail["checks"]:
            assert f'{html.escape(check["status"])}</span> {html.escape(check["message"])}</p>' in page, check["name"]
        assert all(f'<td class="v">{html.escape(row["value"])}</td>' in page for panel in detail["performance"] for row in panel["rows"])
        rated = next(row["value"] for row in detail["performance"][0]["rows"] if row["label"] == "Rated torque")
        assert detail["performance"][0]["title"] == "Output performance" and f"<b>{html.escape(case['result'])}</b><span>정격 {rated} " in page


def test_every_calculation_label_of_the_engine_has_a_formula_row() -> None:
    """엔진이 계산 근거에 붙이는 이름마다 식 줄이 있고, 엔진에 없는 이름의 식 줄은 없다 — 규칙에 계산이 생기면 여기서 걸린다.
    풀이 표에 없는 이름이 든 내용으로는 페이지를 만들지 못한다."""
    rules = (ROOT / "sizing" / "domain" / "rules.py").read_text(encoding="utf-8")
    names = (ROOT / "sizing" / "domain" / "evaluation.py").read_text(encoding="utf-8")
    labels = [f.label for f in tool.FORMULAS]
    written = set(re.findall(r'ctx\.explain\(\s*"([^"]+)"', rules))
    assert len(written) > 10 and written <= set(labels) and len(labels) == len(set(labels))
    assert [label for label in labels if label != tool.WINDOW and f'"{label}"' not in rules + names] == []
    content, page = built()
    assert all(f"<tr><th>{html.escape(label)}</th>" in page for label in labels)
    first, second = content["cases"]
    for broken in ({**first, "trace": [*first["trace"], {"label": "새 계산", "expr": "1", "result": "1"}]},
                   {**first, "checks": [*first["checks"], {"name": "새 경고", "status": "⚠ Check", "message": "…"}]}):
        with pytest.raises(SystemExit):
            tool.build({**content, "cases": [broken, second]})


def test_the_page_has_every_input_cell_every_setting_and_every_warning_name() -> None:
    """입력 양식의 밸브 값 16칸 · Batch settings의 줄 · 경고 이름 17개가 모두 있다. 예시가 비운 칸은 빈 칸으로, 계산한 Turns는 계산한 값으로 보인다."""
    content, page = built()
    assert len(batch.TEMPLATE_COLUMNS) == 16 and len(WARNING_NAMES) == 17 and set(tool.WARNINGS) == set(WARNING_NAMES)
    assert all(f'<span class="tk in">{html.escape(col.label)}</span>' in page for col in batch.TEMPLATE_COLUMNS)
    assert all(f'<span class="tk set">{html.escape(col.label)}' in page for col, _ in batch.SETTINGS_ROWS)
    assert all(f"<tr><th>{name}</th>" in page for name in WARNING_NAMES)
    direct, geared = content["cases"]
    assert direct["inputs"]["number_of_turns"] == "" and direct["computed"] == {"number_of_turns": "40"} and geared["computed"] == {}
    assert '<span class="blank">빈 칸</span> → <span class="tk calc">40</span>' in page
    assert geared["added"] == {"requires_gearbox": "Yes"} and direct["added"] == {}


def test_the_columns_the_page_names_exist_and_are_the_ones_the_guide_names() -> None:
    """페이지에 적은 `시트.열`은 정의에 있는 이름이고, 판정마다 적은 열은 원본 안내 3.3절의 그 경고가 읽는 열과 같다."""
    _, page = built()
    named = re.findall(r"<code>([A-Z]\w+)\.(\w+)</code>", page)
    assert len(named) > 25 and [f"{s}.{c}" for s, c in named if s not in tool.SHEETS or c not in tool.SHEETS[s].keys] == []
    guide = make_guide.read_guide((ROOT / "docs" / "MASTER_GUIDE.md").read_text(encoding="utf-8"))
    rows = {item["name"]: {f"{sheet}.{key}" for sheet, key in item["refs"]}
            for group in guide["groups"] if group["title"] == "Warnings" for item in group["items"]}
    assert {name: set(w.columns) ^ rows[name] for name, w in tool.WARNINGS.items() if set(w.columns) != rows[name]} == {}


def test_a_wrong_name_in_the_tables_of_the_tool_stops_the_build(monkeypatch: pytest.MonkeyPatch) -> None:
    """풀이 표에 정의에 없는 열 · 입력 양식에 없는 칸 이름을 적거나, 입력 칸의 '쓰이는 곳'을 빠뜨리면 페이지를 만들지 못한다."""
    content, _ = built()
    for wrong in ("[ms:Gearboxes.no_such_column|기어 값]", "[ms:NoSheet.ratio|기어비]", "[in:No such cell]", "[set:No such setting]"):
        with monkeypatch.context() as patch:
            patch.setattr(tool, "FORMULAS", (*tool.FORMULAS, tool.Formula("작동시간", "combo", wrong)))
            with pytest.raises(SystemExit):
                tool.build(content)
    with monkeypatch.context() as patch:
        patch.delitem(tool.USED, "stroke_time_s")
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
