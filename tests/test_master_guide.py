"""마스터 데이터 안내 문서(docs/MASTER_GUIDE.md)가 원본 정의 · 경고 이름과 어긋나지 않는지 본다 — 열을 더하거나 이름을 바꾸면 여기서 걸린다.

문서의 글(의미 · 쓰이는 곳 · 비어 있으면)은 사람이 쓴다. 시험은 빠진 열 · 없는 열 · 틀린 이름만 잡는다.
그림으로 만든 페이지(docs/MASTER_GUIDE.html, tools/make_guide.py)가 지금의 안내 글로 만든 것인지도 본다."""

from __future__ import annotations

import re
from pathlib import Path

import pytest

from sizing.domain.evaluation import WARNING_NAMES
from sizing.master.schema import WORKBOOKS
from tools import make_guide

GUIDE = (Path(__file__).resolve().parents[1] / "docs" / "MASTER_GUIDE.md").read_text(encoding="utf-8")
SHEETS = {s.name: s for book in WORKBOOKS for s in book.sheets}
COLUMNS = {c.key for s in SHEETS.values() for c in s.columns}


def _section(number: int) -> str:
    """`## n.`으로 시작하는 절의 글 (다음 `## ` 앞까지)."""
    return re.search(rf"^## {number}\. .*?(?=^## |\Z)", GUIDE, re.M | re.S).group(0)


def _first_cells(text: str) -> list[str]:
    """표의 값 행마다 첫 칸 (머리 행 · 구분 행은 뺀다)."""
    return [line.split("|")[1].strip() for line in text.splitlines() if line.startswith("|")][2:]


def test_section_4_lists_every_sheet_and_column_of_the_schema_in_order() -> None:
    """4절의 시트 · 열이 정의와 같다(차례까지 — 엑셀의 열 차례다). 굵은 열은 그 시트의 키다."""
    parts = re.split(r"^### (\w+)\n", _section(4), flags=re.M)
    listed = dict(zip(parts[1::2], parts[2::2]))
    assert list(listed) == list(SHEETS)
    for name, sheet in SHEETS.items():
        cells = _first_cells(listed[name])
        assert [c.strip("*`") for c in cells] == list(sheet.keys), name
        assert tuple(c.strip("*`") for c in cells if c.startswith("**")) == sheet.key, name


def test_section_3_has_a_row_for_every_warning_name() -> None:
    """3.3절의 표에 경고 이름이 모두 있다 — 화면의 Warnings 보기와 같은 차례로."""
    table = re.search(r"^### 3\.3 .*?(?=^### |\Z)", _section(3), re.M | re.S).group(0)
    assert _first_cells(table) == list(WARNING_NAMES)


def test_the_columns_the_guide_names_exist() -> None:
    """글 속의 `시트.열`과 `열_이름`은 정의에 있는 이름이다 — 없는 열을 채우라고 안내하지 않는다."""
    qualified = [(s, c) for s, c in re.findall(r"`(\w+)\.(\w+)`", GUIDE) if s in SHEETS]
    bare = set(re.findall(r"`([a-z]+(?:_[a-z0-9]+)+)`", GUIDE))
    assert len(qualified) > 50 and len(bare) > 30
    assert [f"{s}.{c}" for s, c in qualified if c not in SHEETS[s].keys] == []
    assert bare - COLUMNS == set()


# ── 그림으로 만든 페이지 ─────────────────────────────────────────

PAGE = make_guide.PAGE.read_text(encoding="utf-8")


def test_every_result_of_the_map_reads_columns_that_exist() -> None:
    """지도의 결과(3절의 표)마다 "원본 열" 칸의 이름이 정의의 시트 · 열이다. 열을 읽지 않는 결과는 입력만 보는 Coupling type과
    비교할 열이 아직 없는 Rim pull뿐이다. 정의에 없는 이름 · 어느 시트의 것인지 적지 않은 열은 멈춘다."""
    guide = make_guide.read_guide(GUIDE)
    items = [item for group in guide["groups"] for item in group["items"]]
    assert len(items) > 45 and [item["name"] for item in items if not item["refs"]] == ["Coupling type", "Rim pull"]
    assert all(sheet in SHEETS and (key is None or key in SHEETS[sheet].keys) for item in items for sheet, key in item["refs"])
    assert make_guide.refs("`Gearboxes.ratio` · `mech_advantage`, `Actuators`") == [("Gearboxes", "ratio"), ("Gearboxes", "mech_advantage"), ("Actuators", None)]
    for cell in ("`Gearboxes.ratio` · `no_such_column`", "`max_torque_nm`"):
        with pytest.raises(SystemExit):
            make_guide.refs(cell)


def test_the_page_in_docs_is_what_the_tool_makes_from_the_guide_now() -> None:
    """docs/MASTER_GUIDE.html은 지금의 안내 글 · 정의 · 틀로 만든 것과 같다 — 안내를 고치면 `python -X utf8 tools/make_guide.py`로 다시 만든다.
    원본의 숫자는 만든 날의 것이라, 페이지에 담긴 상태 그대로 다시 만들어 비교한다."""
    assert make_guide.build(GUIDE, make_guide.state_of(PAGE)) == PAGE, "다시 만든다: python -X utf8 tools/make_guide.py"


def test_the_page_opens_alone_and_has_a_box_for_every_sheet_and_column() -> None:
    """페이지는 바깥 파일을 부르지 않고(인터넷 없이 열린다) PC의 폴더 경로를 싣지 않는다. 시트마다 상자 · 열 목록이, 열마다 칸이 있다."""
    assert re.findall(r'(?:src|href)="(?!#)[^"]*"', PAGE) == [] and "@import" not in PAGE and "url(" not in PAGE
    assert str(make_guide.ROOT) not in PAGE and all(set(book) == {"workbook", "mark", "about", "errors", "warnings", "rows"}
                                                    for book in make_guide.state_of(PAGE)["books"])
    for name, sheet in SHEETS.items():
        assert f'class="node" href="#fill-{name}"' in PAGE and f'id="fill-{name}"' in PAGE and f'id="{name.lower()}"' in PAGE
        assert all(f'data-col="{name}.{key}"' in PAGE and f'id="d-{name}.{key}"' in PAGE for key in sheet.keys), name
    assert PAGE.count('class="item"') == sum(len(group["items"]) for group in make_guide.read_guide(GUIDE)["groups"])


def test_the_tree_of_section_1_is_drawn_as_boxes_and_agrees_with_the_schema() -> None:
    """안내 1절의 글 나무(위 시트 └ 아래 시트)는 정의의 '없으면 오류'인 관계와 같다. 페이지에서는 그 글 대신 그림이 나온다 —
    시트마다 상자 하나, 아래 시트는 위 시트의 상자 아래에. 나무가 정의와 다르면 페이지를 만들지 못한다."""
    parents = make_guide.read_guide(GUIDE)["parents"]
    must = {(s.name, target.partition(".")[0]) for s in SHEETS.values() for c in s.columns if c.ref and c.ref.must for target in c.ref.targets}
    assert set(parents) == set(SHEETS) and parents["Actuators"] == "ActuatorSizes" and parents["ActuatorRanges"] is None
    assert must and {(name, above) for name, above in parents.items() if above} == must
    text = PAGE.partition('<article class="text">')[2]
    figure = text[text.index('<figure class="tree"'):text.index("</figure>")]
    assert "<pre>" not in text.partition('id="2-')[0] and figure.count('class="tr-card"') == len(SHEETS)
    assert all(f'<a class="tr-sheet" href="#{name.lower()}">{name}</a>' in figure for name in SHEETS)
    assert re.search(r'ActuatorSizes</a>.*?<ul><li style="--leaves:1"><div class="tr-card"><a class="tr-sheet" href="#actuators">', figure, re.S)
    with pytest.raises(SystemExit):
        make_guide.build(GUIDE.replace("    └ Gearboxes", "  Gearboxes  "), make_guide.state_of(PAGE))


def test_section_4_explains_every_column_that_a_result_reads() -> None:
    """4절의 열 설명(`####` 제목 "열 — 이름")은 그 시트의 열을 가리키고 한 열에 하나다. 3절의 결과 · 경고가 읽는 열에는 모두 설명이 있다 —
    결과가 읽는 열을 더하고 설명을 빠뜨리면 여기서 걸린다. 설명마다 네 항목(의미 · 사이징에서 · 비어 있으면 · 문의할 것)이 있고,
    페이지에서는 대응표에서 그 열을 누르면 나오는 칸에 함께 나온다(라벨은 글 위의 작은 제목이다). 형식이 어긋난 설명은 페이지를 만들지 못한다."""
    guide = make_guide.read_guide(GUIDE)
    read = {(sheet, key) for group in guide["groups"] for item in group["items"] for sheet, key in item["refs"] if key}
    notes = [(name, note) for name, sheet in guide["sheets"].items() for note in sheet["notes"]]
    noted = [(name, key) for name, note in notes for key in note["columns"]]
    assert len(noted) == len(set(noted)) and [f"{name}.{key}" for name, key in noted if key not in SHEETS[name].keys] == []
    assert len(read) > 50 and read - set(noted) == set()
    assert all(label in note["text"] for _, note in notes for label in make_guide.NOTE_LABELS)
    assert guide["sheets"]["Actuators"]["intro"].startswith("모델 한 행") and make_guide.NOTE_LABELS[0] not in guide["sheets"]["Actuators"]["intro"]
    assert PAGE.count('<div class="note">') == len(noted)
    for name, key in noted:
        detail = PAGE.partition(f'id="d-{name}.{key}"')[2].partition('<div class="detail"')[0]
        assert '<div class="note"><h4>' in detail and f"<code>{key}</code>" in detail.partition("</h4>")[0].partition("<h4>")[2], (name, key)
        assert all(f"<li class=\"nt\"><strong>{label.strip('*')}</strong>" in detail for label in make_guide.NOTE_LABELS), (name, key)
    for broken in (GUIDE.replace("#### `max_starts_per_hour` —", "#### `no_such_column` —"),      # 그 시트에 없는 열
                   GUIDE.replace("#### `max_turns` —", "#### `max_starts_per_hour` —"),            # 한 열에 풀이 둘
                   GUIDE.replace("- **문의할 것** — NOAH 기술: 계열의 시간당", "- 계열의 시간당")):    # 네 항목 가운데 하나가 빠졌다
        assert broken != GUIDE
        with pytest.raises(SystemExit):
            make_guide.read_guide(broken)


def test_a_distribution_page_ends_with_the_check_report_of_that_build() -> None:
    """배포판의 페이지는 끝에 그 배포판의 마스터 데이터 점검 결과가 붙는다 — 임시 폴더의 경로는 싣지 않는다."""
    state = dict(make_guide.state_of(PAGE), stamp="actuator-sizing 20261209-abc1234")
    report = "✓ prices.xlsx — Prices (internal)  (C:\\Temp\\actuator-sizing-dist-x\\actuator-sizing\\master\\prices.xlsx)\n빈 칸 <2>개\n"
    page = make_guide.build(GUIDE, state, report)
    assert page.startswith("<!DOCTYPE html>") and '<meta charset="utf-8">' in page
    assert "<title>마스터 데이터 안내 — actuator-sizing 20261209-abc1234</title>" in page and "이 배포판의 마스터 데이터 점검 결과</h2>" in page
    assert "Prices (internal)  (master\\prices.xlsx)" in page and "C:\\Temp" not in page and "빈 칸 &lt;2&gt;개" in page


def test_a_fill_card_is_marked_done_only_when_it_names_columns_only_and_all_of_them_are_filled() -> None:
    """5절의 카드는 가리킨 열이 모두 채워지면 "모두 채워졌습니다"를 보인다. 시트의 행(가격 행처럼 아직 없는 행)을 가리키는 카드는
    같이 가리킨 열이 다 차 있어도 끝난 것이 아니다 — 표시하지 않는다."""
    guide = make_guide.read_guide(GUIDE)
    full = make_guide.Counts({**make_guide.state_of(PAGE), "blanks": {}})                # 빈 칸이 하나도 없는 마스터 데이터

    def card(refs: list[tuple[str, str | None]]) -> str:
        return make_guide.fill_html({**guide, "fill": [{**guide["fill"][0], "refs": refs}]}, full)

    done = "이 항목의 열은 모두 채워졌습니다"
    assert done in card([("Gearboxes", "weight_kg")])
    assert done not in card([("Gearboxes", "weight_kg"), ("GearboxPrices", None)]) and done not in card([("GearboxPrices", None)])
