"""멀티턴 사이징 한 페이지(docs/MULTITURN_SIZING.html, tools/make_sizing_page.py) — 탭 둘(직결 · Gearbox), 탭마다 Input → Sizing(master + 계산식 + 판정) → Result.

숫자는 손으로 적지 않는다: 고정 원본(tests/fixtures/master_backdata)으로 예시 두 줄을 사이징해 페이지를 만들고, 같은 줄을 따로 사이징한 값과 비교한다.
식 · 뜻의 글은 사람이 쓴다(숫자를 넣은 식은 엔진의 것이다) — 시험은 빠진 줄 · 없는 이름 · 실리면 안 되는 것(가격 · 출처)만 잡는다."""

from __future__ import annotations

import html
import re
from functools import lru_cache
from pathlib import Path
from typing import Any, NamedTuple

import pytest
from openpyxl import load_workbook

from sizing import batch
from sizing.domain.evaluation import WARNING_NAMES
from sizing.domain.status import Status
from sizing.service import SizingSession
from tests.conftest import BACKDATA_MASTER
from tools import make_sizing_page as tool

ROOT = Path(__file__).resolve().parents[1]
PAGE = tool.PAGE.read_text(encoding="utf-8")
KEYS = [key for key, _, _ in tool.TABS]


@lru_cache(maxsize=1)
def built() -> tuple[dict[str, Any], str]:
    """고정 원본으로 만든 페이지 — (모은 내용, HTML)."""
    content = tool.collect(BACKDATA_MASTER, "2026-12-05")
    return content, tool.build(content)


@lru_cache(maxsize=1)
def details() -> dict[str, dict[str, Any]]:
    """같은 예시 줄들을 도구를 거치지 않고 사이징한 것 — 탭 이름 → 화면의 Result 탭이 받는 내용."""
    session = SizingSession(master_dir=BACKDATA_MASTER, persist=False)
    assert session.import_batch(tool.EXAMPLE.read_bytes(), tool.EXAMPLE.name) == []
    session.match()
    lines = {row["valve_tag"]: row["line_id"] for row in session.batch_rows()}
    return {key: session.line_detail(lines[tag]) for key, _, tag in tool.TABS}


def panel(page: str, key: str) -> str:
    """탭 하나의 상자 셋."""
    return re.search(rf'<div class="panel {key}">(.*?)(?=<div class="panel |<footer)', page, re.S).group(1)


def box(text: str, name: str) -> str:
    """상자 하나(input · sizing · result)의 안쪽."""
    return re.search(rf'<section class="[^"]*\b{name}">(.*?)</section>', text, re.S).group(1)


def rows(text: str) -> list[tuple[str, str, str]]:
    """계산식의 줄 — (on 또는 off, 이름, 값 자리의 글)."""
    block = re.search(r'<ol class="calc">(.*?)</ol>', text, re.S).group(1)
    found = re.findall(r'<li class="(on|off)"><b>([^<]*)</b><span class="f">.*?</span><span class="v">([^<]*)</span></li>', block)
    return [(kind, html.unescape(label), html.unescape(value)) for kind, label, value in found]


class Row(NamedTuple):
    """판정의 줄 하나."""

    kind: str                              # on(이 예시에 줄이 나왔다) 또는 off
    label: str                             # 경고 이름
    value: str                             # 결과 자리의 글
    used: list[tuple[str, str, str, str]]  # 수식 [(on 또는 off, 이름, 숫자를 넣은 식 → 결과, 수식의 뜻)]
    got: list[tuple[str, str]]             # 엔진이 낸 줄 [(결과, 사유 글)]
    why: str                               # 판정의 뜻


def checks(text: str) -> list[Row]:
    """판정의 줄 — 이름 · 비교하는 식 · 결과, 그 아래에 수식 · 결과 · 뜻."""
    block = re.search(r'<ol class="calc check">(.*?)</ol>', text, re.S).group(1)
    found = re.findall(r'<li class="(on|off)"><b>([^<]*)</b><span class="f">.*?</span><span class="v">([^<]*)</span>(.*?)'
                       r'<i class="k">뜻</i><span class="why">([^<]*)</span></li>', block)
    out = []
    for kind, label, value, middle, why in found:
        how = re.search(r'<i class="k">수식</i><div class="how">(.*?)</div>', middle)
        gots = re.search(r'<i class="k">결과</i><div class="gots">(.*?)</div>', middle)
        assert middle == (how.group(0) if how else "") + (gots.group(0) if gots else "")  # 그 밖의 것은 없다
        used = re.findall(r'<p class="(on|off)"><b>([^<]*)</b> <span class="f">= .*?</span><span class="n">([^<]*)</span><small>([^<]*)</small></p>',
                          how.group(1) if how else "")
        got = re.findall(r'<span class="got"><i>([^<]*)</i>([^<]*)</span>', gots.group(1) if gots else "")
        out.append(Row(kind, html.unescape(label), html.unescape(value), [tuple(html.unescape(x) for x in u) for u in used],
                       [(html.unescape(s), html.unescape(m)) for s, m in got], html.unescape(why)))
    return out


def pairs(text: str) -> list[tuple[str, str]]:
    """이름과 값의 줄 — (이름, 값). 빈 칸의 값은 '빈 칸'이다."""
    return [(html.unescape(name), html.unescape(value))
            for name, value in re.findall(r'<span class="kv(?: none)?"><i>([^<]*)</i><b>([^<]*)</b></span>', text)]


def test_the_page_is_two_tabs_direct_and_gearbox_each_with_the_three_boxes() -> None:
    """페이지는 탭 둘이다 — 직결(먼저 보인다) · Gearbox. 탭마다 상자 셋이 있다: Input, Sizing(그 안에 master · 계산식 · 판정), Result.
    Input에는 입력 양식의 밸브 값 16칸과 Batch settings가 다 있고, 예시가 비운 칸은 빈 칸으로 보인다(계산한 Turns는 입력이 아니다).
    그 줄이 16칸 밖에 더 적은 열(Gearbox 탭의 Requires gearbox)도 Input에 보인다. 직결 탭의 결과는 직결이고 Gearbox 탭의 결과는 기어 조합이다."""
    _, page = built()
    buttons = re.findall(r'<input type="radio" name="tab" id="tab-(\w+)"( checked)?><label for="tab-(\w+)">([^<]*)</label>', page)
    assert buttons == [("direct", " checked", "direct", "직결"), ("geared", "", "geared", "Gearbox")] == [
        (key, " checked" if n == 0 else "", key, label) for n, (key, label, _) in enumerate(tool.TABS)]
    assert re.findall(r'<div class="panel (\w+)">', page) == KEYS and "<!--" not in page
    for key in KEYS:  # 틀의 CSS가 그 탭의 단추를 누르면 그 탭의 상자만 보이게 한다
        assert f"#tab-{key}:checked ~ .panel.{key}" in page
    cells = [c.label for c in batch.TEMPLATE_COLUMNS]
    tail = [c.label for c, _ in batch.SETTINGS_ROWS] + list(tool.SAFETY_NAMES)
    extra = {"direct": [], "geared": [("Requires gearbox", "Yes")]}
    torque = {"direct": "250 N·m", "geared": "2,500 N·m"}
    for (key, _, tag), d in zip(tool.TABS, details().values(), strict=True):
        text = panel(page, key)
        assert re.findall(r'<section class="([^"]*)">', text) == ["io input", "sizing", "io result"]
        typed, sizing = pairs(box(text, "input")), box(text, "sizing")
        assert len(cells) == 16 and [name for name, _ in typed] == cells + [name for name, _ in extra[key]] + tail
        line = dict(typed[:len(cells)])
        assert line["Valve tag"] == tag and line["Valve required torque"] == torque[key] and line["Turn type"] == "빈 칸"
        assert typed[len(cells):len(cells) + len(extra[key])] == extra[key]
        settings = dict(typed[len(cells) + len(extra[key]):])                             # 끈 설정은 빈 칸이 아니라 No다
        assert (settings["Requires gearbox"], settings["Match torque only"], settings["Adaption allowed"]) == ("Any", "No", "No")
        assert settings["Actuator ranges"] == "MA" and settings["Gearbox ranges"] == "빈 칸"       # 비운 액추에이터 계열 = 원본의 기본 계열
        marks =("<b>master</b>", "<h3>Calculation", '<ol class="calc">', "<h3>Check", '<ol class="calc check">', 'class="pick"')
        assert [sizing.index(mark) for mark in marks] == sorted(sizing.index(mark) for mark in marks)
        assert sizing.count("<li ") == len(tool.FORMULAS) + len(tool.CHECKS) == 19 + 17
        assert (" / " in d["matching_result"]) == (key == "geared")
    assert dict(pairs(box(panel(page, "direct"), "input")))["Turns"] == "빈 칸"  # 직결 예시의 Turns는 스템 값으로 계산한 것이다


def test_the_time_window_of_a_line_without_a_stroke_time_is_written_with_the_time_used(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Stroke time을 비운 줄의 허용 작동시간 식에는 사이징에 쓴 시간(밸브 크기로 낸 기본 시간)이 들어간다 — 빈 칸 × … 가 아니다."""
    wb = load_workbook(tool.EXAMPLE)
    ws = wb["Valves"]
    assert (ws["A3"].value, ws["D2"].value, ws["P2"].value, ws["P3"].value) == ("EXAMPLE-1", "Size", "Stroke time [sec]", 60)
    ws["D3"], ws["P3"] = "DN300", None                                                    # 12인치 × 5초 = 60초 — 적었던 시간과 같다
    path = tmp_path / tool.EXAMPLE.name
    wb.save(path)
    monkeypatch.setattr(tool, "EXAMPLE", path)
    direct = tool.collect(BACKDATA_MASTER, "2026-12-05")["tabs"][0]
    assert dict(direct["inputs"])["Stroke time"] == "" and direct["values"]["기본 Stroke time"]
    assert (direct["exprs"][tool.WINDOW], direct["values"][tool.WINDOW]) == ("60 × (1 − 50%) … 60 × (1 + 50%)", "30.0–90.0 s")


def joined(trace: list[dict[str, str]], key: str) -> dict[str, str]:
    """계산 근거의 이름 → 값. 같은 이름의 줄이 여럿이면(출력 플랜지 — 플랜지마다 한 줄) 낸 차례대로 ' / '로 이은 것 — 페이지에 하나도 빠지지 않는다."""
    names = list(dict.fromkeys(t["label"] for t in trace))
    return {name: " / ".join(t[key] for t in trace if t["label"] == name) for name in names}


def test_every_calculation_line_of_the_engine_is_in_the_box_with_its_value_and_the_result_is_the_engines() -> None:
    """탭마다, 고른 조합의 계산 근거가 하나도 빠지지 않고 그 이름의 식 줄에 값으로 실린다. 그 예시에 없는 계산은 식만 있고 값 자리에 어느 때 나오는지를 적는다.
    Result의 값은 Result 탭의 Output performance 것이다."""
    content, page = built()
    windows = {"direct": "30.0–90.0 s", "geared": "90.0–270.0 s"}
    for tab, (key, d) in zip(content["tabs"], details().items(), strict=True):
        text = panel(page, key)
        result, lines = box(text, "result"), rows(text)
        shown = {label: value for kind, label, value in lines if kind == "on"}
        assert len(d["trace"]) > 8 and [label for _, label, _ in lines] == [f.label for f in tool.FORMULAS]
        assert shown == {**joined(d["trace"], "result"), tool.WINDOW: windows[key]} == tab["values"]
        assert {name: expr for name, expr in tab["exprs"].items() if name != tool.WINDOW} == joined(d["trace"], "expr")
        assert {label: value for kind, label, value in lines if kind == "off"} == {f.label: f"— {f.when}" for f in tool.FORMULAS if f.label not in shown} != {}
        shows = d["performance"][0]
        values = {row["label"]: "빈 칸" if row["value"] == "—" else row["value"] for row in shows["rows"]}
        assert shows["title"] == "Output performance" and pairs(result) == [(name, values[name]) for name in tool.RESULT_KEYS]
        assert f'<strong>{html.escape(d["matching_result"])}</strong><span class="st">{html.escape(d["status"])}</span>' in result
    shown = {key: {label for kind, label, _ in rows(panel(page, key)) if kind == "on"} for key in KEYS}
    assert "기어 입력 토크" in shown["geared"] - shown["direct"] and "스템 리드" in shown["direct"] - shown["geared"]


def test_every_check_line_of_the_engine_is_in_the_box_with_its_values_and_every_check_has_its_meaning() -> None:
    """탭마다, 경고 이름마다 판정 줄이 하나씩 빠짐없이 있다. 그 조합에 엔진이 낸 줄(결과 + 값이 든 사유 글)이 낸 차례대로 하나도 빠지지 않고 그 이름의 줄에 있고,
    줄의 결과는 그 가운데 가장 무거운 것이다. 줄이 나오지 않은 판정에는 어느 때 나오는지가 결과 자리에 있다. 판정 17개 모두에 뜻이 있다."""
    _, page = built()
    by_text = {status.text: status for status in Status}
    why = {c.label: c.why for c in tool.CHECKS}
    for key, d in details().items():
        lines = checks(panel(page, key))
        assert [row.label for row in lines] == [c.label for c in tool.CHECKS] and sorted(why) == sorted(WARNING_NAMES) and len(lines) == 17
        got = {name: [(k["status"], k["message"]) for k in d["checks"] if k["name"] == name] for name in {k["name"] for k in d["checks"]}}
        assert len(got) > 4 and sum(len(v) for v in got.values()) == len(d["checks"])
        assert {row.label: row.got for row in lines if row.kind == "on"} == got
        assert {row.label: row.value for row in lines if row.kind == "on"} == {
            name: max((by_text[status] for status, _ in found), key=lambda s: s.severity).text for name, found in got.items()}
        assert {row.label: (row.value, row.got) for row in lines if row.kind == "off"} == {
            c.label: (f"— {c.when}", []) for c in tool.CHECKS if c.label not in got}
        assert all(c.when for c in tool.CHECKS if c.label not in got)
        assert {row.label: row.why for row in lines} == why and all(len(text) > 20 for text in why.values())
    direct, geared = ({row.label: row for row in checks(panel(page, key))} for key in KEYS)
    low = direct["Low torque"]
    assert low.value == Status.OK.text and low.got == [(Status.OK.text, "254 ≥ 250.0 N·m")]            # 값이 든 사유 글이 그대로 보인다
    assert direct["Low thrust"].got == [(Status.OK.text, "베이스 125 ≥ 60.0 kN")]                     # 추력 한도는 thrust 베이스의 정격이다
    assert direct["Flange rating"].value == Status.OK.text and len(direct["MAST"].got) == 2
    assert geared["Adaption"].value == Status.CHECK.text and direct["Adaption"].kind == "off" and direct["Adaption"].got == []


def test_every_check_shows_the_formulas_behind_its_values_with_the_engines_numbers_and_their_meaning() -> None:
    """판정 줄에는 비교하는 값을 낸 수식이 같이 있다(`Check.uses`의 차례대로): 식, 엔진이 숫자를 넣은 식 → 결과, 그 수식의 뜻.
    그 예시에 없는 수식(직결의 밸브 쪽 정격 …)은 숫자 자리에 어느 때 나오는지를 적는다. 계산 없이 비교하는 판정에는 수식 묶음이 없다."""
    content, page = built()
    formulas = {f.label: f for f in tool.FORMULAS}
    assert sum(1 for c in tool.CHECKS if c.uses) >= 8 and all(formulas[name].why for c in tool.CHECKS for name in c.uses)
    for tab, (key, d) in zip(content["tabs"], details().items(), strict=True):
        text = panel(page, key)
        trace = {name: f'= {expr} → {joined(d["trace"], "result")[name]}' for name, expr in joined(d["trace"], "expr").items()}
        trace[tool.WINDOW] = f'= {tab["exprs"][tool.WINDOW]} → {tab["values"][tool.WINDOW]}'
        for row, c in zip(checks(text), tool.CHECKS, strict=True):
            assert row.used == [("on" if name in trace else "off", name, trace.get(name, f"— {formulas[name].when}"), formulas[name].why) for name in c.uses]
        assert text.count('<i class="k">수식</i>') == sum(1 for c in tool.CHECKS if c.uses) and text.count('<i class="k">뜻</i>') == 17
    direct, geared = ({row.label: {name: number for _, name, number, _ in row.used} for row in checks(panel(page, key))} for key in KEYS)
    assert direct["Low torque"] == {"요구 토크": "= 250 × (1 + 0%) → 250.0 N·m", "액추에이터 토크": "= 모터 최대 254 → 254 N·m",
                                    "밸브 쪽 정격 (CbRatedTorque)": "— 기어 조합에만", "모듈레이팅 정격": "— Duty가 Modulating인 줄에만"}
    assert direct["Stroke time"]["허용 작동시간"] == "= 60 × (1 − 50%) … 60 × (1 + 50%) → 30.0–90.0 s"
    assert direct["Resultant thrust"] == {"Resultant thrust": "= 60 × 254 ÷ 250 → 61.0 kN"}  # 판정 줄은 나오지 않았어도 값은 계산됐다
    assert geared["Low torque"]["밸브 쪽 정격 (CbRatedTorque)"] == "= min(556 × MA 5.2, 기어 최대 출력 3500) → 2891 N·m"
    assert geared["Gearbox"]["기어 입력 토크"] == "= 2500.0 ÷ MA 5.2 → 480.8 N·m (최대 669.9)" and direct["Power supply"] == {}


def test_every_calculation_label_of_the_engine_has_a_formula_and_a_wrong_name_stops_the_build(monkeypatch: pytest.MonkeyPatch) -> None:
    """엔진이 계산 근거에 붙이는 이름마다 식이 있고, 엔진에 없는 이름의 식은 없다 — 규칙에 계산이 생기면 여기서 걸린다.
    식 · 판정의 표에 없는 이름이 든 내용, 탭이 빠진 내용, 경고 이름이 빠지거나 뜻이 비거나 없는 수식 · 뜻 없는 수식을 쓰는 판정 표, 정의에 없는 열 · 입력 양식에 없는 칸 이름으로는 페이지를 만들지 못한다."""
    rules = (ROOT / "sizing" / "domain" / "rules.py").read_text(encoding="utf-8")
    names = (ROOT / "sizing" / "domain" / "evaluation.py").read_text(encoding="utf-8")
    labels = [f.label for f in tool.FORMULAS]
    written = set(re.findall(r'ctx\.explain\(\s*"([^"]+)"', rules))
    assert len(written) > 10 and written <= set(labels) and len(labels) == len(set(labels))
    assert [label for label in labels if label != tool.WINDOW and f'"{label}"' not in rules + names] == []
    content, page = built()
    first, second = content["tabs"]
    for unknown in ({"values": {**first["values"], "새 계산": "1"}}, {"checks": {**first["checks"], "새 경고": [[Status.CHECK.text, "글"]]}}):
        with pytest.raises(SystemExit):
            tool.build({**content, "tabs": [{**first, **unknown}, second]})
    no_numbers = {key: value for key, value in first.items() if key != "exprs"}
    for tabs in ([first], [second, first], [], [no_numbers, second]):  # 탭이 빠졌다 · 차례가 다르다 · 옛 내용(탭이 없다) · 숫자를 넣은 식이 없다
        with pytest.raises(SystemExit):
            tool.build({**content, "tabs": tabs})
    last = tool.CHECKS[-1]
    for changed in (tool.CHECKS[:-1], (*tool.CHECKS[:-1], last._replace(formula="[in:No such cell]")),  # 경고 이름 하나가 빠졌다 · 없는 칸 이름
                    (*tool.CHECKS[:-1], last._replace(why=" ")),                                         # 뜻이 비었다
                    (*tool.CHECKS[:-1], last._replace(uses=("없는 수식",))),                              # 식의 표에 없는 수식을 쓴다
                    (*tool.CHECKS[:-1], last._replace(uses=("토크 스위치 설정 (필요)",)))):               # 뜻을 적지 않은 수식을 쓴다
        with monkeypatch.context() as patch:
            patch.setattr(tool, "CHECKS", changed)
            with pytest.raises(SystemExit):
                tool.build(content)
    for wrong in ("[ms:Gearboxes.no_such_column|기어 값]", "[ms:NoSheet.ratio|기어비]", "[in:No such cell]", "[set:No such setting]"):
        with monkeypatch.context() as patch:
            patch.setattr(tool, "FORMULAS", (*tool.FORMULAS, tool.Formula("새 식", wrong)))
            with pytest.raises(SystemExit):
                tool.build(content)
    assert tool.build(content) == page


def test_the_page_carries_no_price_no_source_and_opens_alone() -> None:
    """순위 가격의 금액 · 원가 · 배수, 근거 문서의 이름 · 쪽수를 싣지 않는다. 바깥 파일을 부르지 않고(파일 하나로 열린다) PC의 폴더 경로가 없다.
    탭은 스크립트 없이 바뀐다 — 페이지의 <script>는 담긴 내용 하나뿐이다."""
    _, page = built()
    prices = {row["rank_price"] for d in details().values() for row in d["matched"] if row["rank_price"]}
    amounts = "|".join(re.escape(text) for p in prices for text in (f"{p:,.0f}", f"{p:.0f}"))  # 그 숫자만 (소수의 꼬리에 든 숫자는 아니다)
    assert len(prices) > 5 and re.findall(rf"(?<![\d.,])(?:{amounts})(?![\d,])", page) == []
    for text in (page, PAGE):
        assert not re.search(r"rank_price|price_krw|cost_krw|markup|multiplier|KRW|\d ?원(?!본)", text)
        assert not re.search(r"Source|ISG|Inside Sales|카탈로그|p\.\d|DESIGN|PUB\d", text)
        assert re.findall(r'(?:src|href)="(?!#)[^"]*"', text) == [] and "@import" not in text and "url(" not in text
        assert text.count("<script") == 1 and str(ROOT) not in text and str(ROOT).replace("\\", "/") not in text


def test_the_page_in_docs_is_what_the_tool_makes_from_its_stored_content() -> None:
    """docs/MULTITURN_SIZING.html은 지금의 틀 · 식으로 만든 것과 같다 — 틀이나 도구를 고치면 `python -X utf8 tools/make_sizing_page.py`로 다시 만든다.
    숫자는 만든 날의 원본 것이라, 페이지에 담긴 내용 그대로 다시 만들어 비교한다."""
    state = tool.state_of(PAGE)
    assert tool.build(state) == PAGE, "다시 만든다: python -X utf8 tools/make_sizing_page.py"
    assert [t["key"] for t in state["tabs"]] == KEYS
    for t, (_, _, tag) in zip(state["tabs"], tool.TABS, strict=True):
        assert tag in t["example"] and t["result"] and set(t["values"]) <= {f.label for f in tool.FORMULAS} and set(t["checks"]) <= set(WARNING_NAMES)
