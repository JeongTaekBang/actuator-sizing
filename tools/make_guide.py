"""마스터 데이터 안내(원본 안내)를 그림으로 만든다 — 브라우저로 여는 한 파일이다 (바깥 글꼴 · 스크립트를 부르지 않는다).

    python -X utf8 tools/make_guide.py            # docs/MASTER_GUIDE.html

재료는 셋이고 같은 내용을 두 번 적지 않는다.
- 글: `docs/MASTER_GUIDE.md`의 표 (의미 · 쓰이는 곳 · 비어 있으면 · 결과가 읽는 열 · 채울 우선순위)와 1절의 글 나무 (위 시트 └ 아래 시트 — 글 자리에 그림으로 그린다),
  4절의 열 설명 (`####` 제목 "열 — 이름" 아래 네 항목 — 대응표에서 그 열을 누르면 같이 나온다)
- 구조: `sizing/master/schema.py` (시트 · 열 · 키 · 시트 사이 관계)
- 숫자: 원본 폴더를 읽어 센다 (행 수 · 빈 칸 · 점검 오류 · 경고) — `master_state`

페이지의 틀(모양 · 누르는 동작)은 `tools/guide_page.html`이고 여기서는 내용을 끼워 넣는다. 안내의 "원본 열" 칸에 적힌 이름이 정의에 없으면
멈춘다. 원본의 값은 읽어 세기만 한다 — 싣는 것은 시트 · 열 · 행의 이름과 개수, Data Admin이 보이는 점검 글뿐이고 PC의 폴더 경로는 싣지 않는다.
숫자는 만든 날의 원본이다 — 안내 글을 고치면 다시 만든다
(`tests/test_master_guide.py`가 비교한다). 배포판(`tools/make_dist.py`)은 담긴 원본으로 같은 페이지를 만들고 끝에 그 배포판의 점검 결과를 붙인다.
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from collections.abc import Iterable, Sequence
from datetime import date
from pathlib import Path
from typing import Any

import markdown2  # nicegui가 함께 까는 패키지다 — 이 도구를 위해 따로 더하지 않았다

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import checks  # noqa: E402
from sizing.master.schema import WORKBOOKS  # noqa: E402
from sizing.service.master import MasterData  # noqa: E402

GUIDE = ROOT / "docs" / "MASTER_GUIDE.md"
PAGE = ROOT / "docs" / "MASTER_GUIDE.html"
TEMPLATE = Path(__file__).with_name("guide_page.html")
SHEETS = {s.name: s for book in WORKBOOKS for s in book.sheets}
BOOK_OF = {s.name: book.filename for book in WORKBOOKS for s in book.sheets}
MARKDOWN = {"tables": None, "fenced-code-blocks": None, "header-ids": None, "toc": {"depth": 3}}
TREE_MARK = "tree-of-the-sheets"  # 안내 1절의 글 나무가 있던 자리 — 글을 HTML로 바꾼 뒤 그림을 끼운다
NOTE_LABELS = ("**의미**", "**사이징에서**", "**비어 있으면**", "**문의할 것**")  # 4절의 열 설명 하나에 적는 네 항목
_LABEL = re.compile(r"<li><strong>(" + "|".join(label.strip("*") for label in NOTE_LABELS) + r")</strong> — ")
STATUS = {"OK": "✅", "Check": "⚠", "Input missing": "❓", "Not evaluable": "⬜", "Fail": "❌"}  # 판정 이름 → 기호 (안내 3절)
_STATUS = re.compile(r"(?<![A-Za-z])(" + "|".join(sorted(STATUS, key=len, reverse=True)) + r")(?![A-Za-z])")
# 3절의 표 — 제목 줄의 머리와 칸의 자리 (이름 · 설명 · 원본 열 · 비면). 없는 칸은 None
GROUPS = (("### 3.1", (0, None, 1, 2)), ("### 3.2", (0, 1, 2, None)), ("### 3.3", (0, 1, 2, 3)), ("### 3.4", (0, 1, 2, 3)))

# 관계 그림 — 시트 상자의 자리(왼쪽 위 모서리). 가리킴을 받는 시트가 왼쪽 · 위다. 시트가 늘면 여기에 자리를 더한다.
BOX_W, BOX_H = 180, 66
PLACE = {
    "Options": (145, 60), "OptionPrices": (750, 60),
    "ActuatorRanges": (30, 172), "ActuatorSizes": (260, 172), "ActuatorPrices": (750, 172),
    "ActuatorSpeeds": (260, 280), "Actuators": (490, 280), "Customers": (750, 280),
    "Flanges": (490, 384), "Meta": (750, 384),
    "GearboxRanges": (30, 488), "Gearboxes": (260, 488), "GearboxPrices": (750, 488),
}
# 곧게 이으면 다른 상자를 지나는 선의 길 — (가리키는 시트, 가리킴을 받는 시트) → (길, 화살 끝, 화살 방향)
ROUTES = {
    ("OptionPrices", "ActuatorRanges"): ("M750,108 C600,150 330,146 240,150 C170,153 130,156 126,164", (126, 172), "down"),
    ("OptionPrices", "ActuatorSizes"): ("M750,100 C640,104 520,205 448,205", (440, 205), "left"),
}


# ── 안내 글 읽기 ─────────────────────────────────────────────────

def _part(text: str, heading: str) -> str:
    """`heading`(예: "## 5." · "### 3.3")으로 시작하는 제목부터 같은 높이 · 더 높은 제목 앞까지."""
    depth = len(heading.split()[0])
    found = re.search(rf"^{re.escape(heading)}.*?(?=^#{{1,{depth}}} |\Z)", text, re.M | re.S)
    if not found:
        raise SystemExit(f"안내에 '{heading}' 절이 없다")
    return found.group(0)


def _table(text: str, cells: int) -> tuple[list[str], list[list[str]]]:
    """글 안 첫 표의 머리 행과 값 행 — 칸 수가 다르면 멈춘다(칸 안에 세로줄을 쓰면 표가 깨진다)."""
    lines: list[str] = []
    for line in text.splitlines():
        if line.startswith("|"):
            lines.append(line)
        elif lines:
            break
    rows = [[cell.strip() for cell in line.strip().strip("|").split("|")] for line in lines]
    if len(rows) < 3 or any(len(row) != cells for row in rows):
        raise SystemExit(f"안내의 표가 {cells}칸이 아니다: {lines[:1]}")
    return rows[0], rows[2:]


def refs(cell: str) -> list[tuple[str, str | None]]:
    """"원본 열" 칸에 적힌 이름 → (시트, 열). `시트.열` 뒤에 시트 없이 적은 열은 그 시트의 열이고, `시트`만 적으면 열은 None이다.
    정의에 없는 이름 · 어느 시트의 것인지 알 수 없는 이름이면 멈춘다."""
    found: list[tuple[str, str | None]] = []
    current = None
    for token in re.findall(r"`([^`]+)`", cell):
        sheet, _, column = token.partition(".")
        if sheet in SHEETS:
            current = sheet
        elif current and not column:
            sheet, column = current, token
        if sheet not in SHEETS or (column and column not in SHEETS[sheet].keys):
            raise SystemExit(f"안내의 `{token}`이 원본 정의에 없다 — 열은 `시트.열`로 적는다: {cell}")
        if (sheet, column or None) not in found:
            found.append((sheet, column or None))
    return found


def read_guide(text: str) -> dict[str, Any]:
    """안내 글 → 그림의 재료. 글은 Markdown 그대로 둔다(HTML로 바꾸는 것은 조립할 때)."""
    tree = re.search(r"```\n(.*?)```", _part(text, "## 1."), re.S)
    if not tree:
        raise SystemExit("안내 1절에 시트의 나무(``` 로 묶은 글)가 없다")
    roles: dict[str, list[str]] = {}
    parents: dict[str, str | None] = {}  # 시트 → 나무에서 바로 위의 시트 (맨 위면 None). 들여쓴 깊이로 안다
    above: list[tuple[int, str]] = []
    for line in tree.group(1).splitlines():
        name, *rest = re.split(r"\s{2,}", line.strip(" └├│"))
        if name in SHEETS:
            roles[name] = (rest + ["", ""])[:2]  # 한 줄 설명 · 그 시트에 적는 값
            indent = line.index(name)
            while above and above[-1][0] >= indent:
                above.pop()
            parents[name] = above[-1][1] if above else None
            above.append((indent, name))
    groups = []
    for heading, (name_at, how_at, refs_at, effect_at) in GROUPS:
        part = _part(text, heading)
        head, rows = _table(part, 4 - [how_at, effect_at].count(None))
        title = part.splitlines()[0].split(" ", 2)[2].partition(" — ")[0]
        groups.append({
            "title": title, "how": head[how_at] if how_at is not None else "", "refs": head[refs_at],
            "effect": head[effect_at] if effect_at is not None else "",
            "items": [{"name": row[name_at], "how": row[how_at] if how_at is not None else "", "cell": row[refs_at],
                       "refs": refs(row[refs_at]), "effect": row[effect_at] if effect_at is not None else ""} for row in rows],
        })
    sheets = {}
    parts = re.split(r"^### (\w+)\n", _part(text, "## 4."), flags=re.M)
    for name, body in zip(parts[1::2], parts[2::2]):
        table, *noted = re.split(r"^#### (.+)\n", body, flags=re.M)  # 표까지의 글, 그 뒤로 풀이의 (제목, 글)이 번갈아 온다
        intro = table.strip().partition("\n\n")[0].replace("\n", " ")  # 시트 제목 아래의 첫 문단
        sheets[name] = {"intro": intro, "columns": {row[0].strip("*`"): row[1:] for row in _table(table, 4)[1]},
                        "notes": [{"title": title.strip(), "text": words.strip(),
                                   "columns": re.findall(r"`([^`]+)`", title.partition(" — ")[0])}
                                  for title, words in zip(noted[::2], noted[1::2])]}
    if list(sheets) != list(SHEETS) or any(tuple(sheets[n]["columns"]) != SHEETS[n].keys for n in SHEETS) or set(roles) != set(SHEETS):
        raise SystemExit("안내 1절 · 4절의 시트 · 열이 원본 정의와 다르다 (tests/test_master_guide.py가 어디인지 알린다)")
    for name, sheet in sheets.items():
        noted_columns = [key for note in sheet["notes"] for key in note["columns"]]
        wrong = [key for key in noted_columns if key not in SHEETS[name].keys or noted_columns.count(key) > 1]
        if wrong or not all(note["columns"] and all(label in note["text"] for label in NOTE_LABELS) for note in sheet["notes"]):
            raise SystemExit(f"안내 4절 {name}의 풀이가 맞지 않다 — 제목은 '#### `열` — 이름'이고 한 열에 풀이 하나, "
                             f"글에는 {' · '.join(NOTE_LABELS)}이 있어야 한다: {wrong}")
    flow = [{"step": step, "does": does, "sheets": [n for n in SHEETS if re.search(rf"\b{n}\b", reads)]}
            for step, does, reads in _table(_part(text, "## 1."), 3)[1]]
    fill_head, fill_rows = _table(_part(text, "## 5."), 5)
    fill = [{"n": n, "what": what, "now": now, "then": then, "who_text": who, "refs": refs(what),
             "who": list(dict.fromkeys(re.sub(r"\s*\(.*?\)", "", one).strip() for one in who.split("·")))}
            for n, what, now, then, who in fill_rows]
    return {"roles": roles, "parents": parents, "tree": tree.group(0), "groups": groups, "sheets": sheets, "flow": flow,
            "fill": fill, "fill_head": fill_head}


# ── 원본의 지금 상태 ─────────────────────────────────────────────

def master_state(folder: Path, stamp: str) -> dict[str, Any]:
    """원본 폴더를 읽어 센 숫자 — 시트별 행 수, 점검 오류 · 경고 글, 시트.열별 빈 칸(개수와 그 행의 키 몇 개). 파일의 경로는 담지 않는다."""
    master = MasterData(folder)
    books = [{"workbook": s["workbook"], "mark": s["state"], "about": s["about"], "errors": s["errors"], "warnings": s["warnings"],
              "rows": {sheet["name"]: sheet["rows"] for sheet in s["sheets"]}} for s in master.status()]
    blanks = {f"{c.sheet}.{c.column}": {"count": c.count, "keys": c.keys} for c in checks.blanks(master.loaded.values(), sample=6)}
    return {"stamp": stamp, "books": books, "blanks": blanks}


class Counts:
    """상태에서 꺼내는 숫자 — (채운 칸, 칸 수). 키 열 · 설명 열은 빈 칸으로 세지 않는다(None)."""

    def __init__(self, state: dict[str, Any]) -> None:
        self.rows = {name: n for book in state["books"] for name, n in book["rows"].items()}
        self.blanks = state["blanks"]

    def column(self, sheet: str, key: str) -> tuple[int, int] | None:
        if SHEETS[sheet].column(key).info or key in SHEETS[sheet].key:
            return None
        total = self.rows.get(sheet, 0)
        return total - self.blanks.get(f"{sheet}.{key}", {"count": 0})["count"], total

    def sheet(self, sheet: str) -> tuple[int, int]:
        counted = [c for c in (self.column(sheet, key) for key in SHEETS[sheet].keys) if c]
        return sum(c[0] for c in counted), sum(c[1] for c in counted)

    def keys(self, sheet: str, key: str) -> list[str]:
        return self.blanks.get(f"{sheet}.{key}", {"keys": []})["keys"]


# ── HTML 조각 ────────────────────────────────────────────────────

def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def inline(text: str, marks: bool = False) -> str:
    """표의 한 칸(Markdown) → HTML — `코드`와 **굵게**만 쓴다. marks면 판정 이름(Check · Not evaluable …)에 기호를 붙인다."""
    out = []
    for at, piece in enumerate(re.split(r"`([^`]+)`", text)):
        if at % 2:
            out.append(f"<code>{esc(piece)}</code>")
            continue
        piece = html.escape(piece, quote=False)
        out.append(_STATUS.sub(lambda m: f'<span class="st">{STATUS[m[1]]} {m[1]}</span>', piece) if marks else piece)
    return re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", "".join(out))


def plain(text: str) -> str:
    return re.sub(r"[`*]", "", text)


def labelled(words: str) -> str:
    """열 설명의 네 항목(HTML) — 라벨(의미 · 사이징에서 …)을 글 위의 작은 제목으로 놓는다: 그 항목에 class를 달고 라벨 뒤의 줄표를 뺀다."""
    return _LABEL.sub(r'<li class="nt"><strong>\1</strong> ', words)


def meter(count: tuple[int, int], keys: Sequence[str] = ()) -> str:
    """채운 비율의 막대와 "채운 칸 / 행 수". 올리면 빈 행의 이름이 보인다."""
    filled, total = count
    tip = f"채운 칸 {filled} · 빈 칸 {total - filled} ({total}행)"
    if keys:
        tip += "\n빈 행: " + ", ".join(keys) + (" …" if total - filled > len(keys) else "")
    width = 100 * filled / total if total else 0
    return (f'<span class="meter" data-tip="{esc(tip)}"><i style="width:{width:.1f}%"></i></span>'
            f'<span class="fig">{filled} / {total}</span>')


def column_now(counts: Counts, sheet: str, key: str) -> str:
    count = counts.column(sheet, key)
    if count:
        return meter(count, counts.keys(sheet, key))
    return '<span class="fig">키</span>' if key in SHEETS[sheet].key else '<span class="fig">집계하지 않는 참고용 열</span>'


def state_html(state: dict[str, Any], counts: Counts) -> str:
    filled, cells = (sum(v) for v in zip(*(counts.sheet(name) for name in SHEETS)))
    errors = [e for book in state["books"] for e in book["errors"]]
    warnings = [w for book in state["books"] for w in book["warnings"]]
    share = f"{100 * filled / cells:.0f}%" if cells else "—"
    tiles = [("시트", len(SHEETS), f"파일 {len(WORKBOOKS)}"), ("행", f"{sum(counts.rows.values()):,}", "값이 적힌 행"),
             ("채운 칸", share, meter((filled, cells))), ("빈 칸 (미확인)", f"{cells - filled:,}", "키 · 참고용 열은 집계하지 않습니다"),
             ("점검 오류", len(errors), "[Match]를 실행할 수 없습니다" if errors else "없음"), ("점검 경고", len(warnings), "읽었지만 확인할 것")]
    out = ['<div class="tiles">']
    out += [f'<div class="tile"><div class="tile-label">{esc(label)}</div><div class="tile-value">{esc(value)}</div>'
            f'<div class="tile-note">{note}</div></div>' for label, value, note in tiles]
    out.append('</div>\n<p class="files">')
    out.append(" &nbsp;·&nbsp; ".join(f"{esc(b['mark'])} <code>{esc(b['workbook'])}</code>" + (f" — {esc(b['about'])}" if b["about"] else "")
                                      for b in state["books"]))
    out.append("</p>")
    for title, lines, opened in (("점검 오류", errors, " open"), ("점검 경고", warnings, "")):
        if lines:
            out.append(f'<details class="issues"{opened}><summary>{title} {len(lines)}개</summary><ul>'
                       + "".join(f"<li>{esc(line)}</li>" for line in lines) + "</ul></details>")
    return "\n".join(out)


def _edges() -> dict[tuple[str, str], dict[str, Any]]:
    """정의의 관계(Column.ref) → (가리키는 시트, 가리킴을 받는 시트)마다 한 선. 하나라도 '없으면 오류'면 실선이다."""
    found: dict[tuple[str, str], dict[str, Any]] = {}
    for sheet in SHEETS.values():
        for column in sheet.columns:
            for target in column.ref.targets if column.ref else ():
                edge = found.setdefault((sheet.name, target.partition(".")[0]), {"must": False, "columns": []})
                edge["must"] |= column.ref.must
                edge["columns"].append((column.key, target))
    return found


def _route(start: tuple[int, int], end: tuple[int, int]) -> tuple[str, tuple[float, float], str]:
    """두 상자를 잇는 길 · 화살 끝 · 화살 방향 — 위아래로 겹치면 세로로, 아니면 옆으로 잇는다."""
    (ax, ay), (bx, by) = start, end
    if abs(ax - bx) < BOX_W:
        down = ay < by
        sx, sy, ex, ey = ax + BOX_W / 2, ay + (BOX_H if down else 0), bx + BOX_W / 2, by + (0 if down else BOX_H)
        stop, mid = ey - 8 if down else ey + 8, (sy + ey) / 2
        return f"M{sx:g},{sy:g} C{sx:g},{mid:g} {ex:g},{mid:g} {ex:g},{stop:g}", (ex, ey), "down" if down else "up"
    right = ax < bx
    sx, sy, ex, ey = ax + (BOX_W if right else 0), ay + BOX_H / 2, bx + (0 if right else BOX_W), by + BOX_H / 2
    stop, mid = ex - 8 if right else ex + 8, (sx + ex) / 2
    return f"M{sx:g},{sy:g} C{mid:g},{sy:g} {mid:g},{ey:g} {stop:g},{ey:g}", (ex, ey), "right" if right else "left"


def _arrow(tip: tuple[float, float], direction: str) -> str:
    x, y = tip
    dx, dy = {"right": (-9, 4.5), "left": (9, 4.5), "down": (4.5, -9), "up": (4.5, 9)}[direction]
    if direction in ("left", "right"):
        return f"{x:g},{y:g} {x + dx:g},{y - dy:g} {x + dx:g},{y + dy:g}"
    return f"{x:g},{y:g} {x - dx:g},{y + dy:g} {x + dx:g},{y + dy:g}"


def relations_html(guide: dict[str, Any], counts: Counts) -> str:
    if set(PLACE) != set(SHEETS):
        raise SystemExit("관계 그림의 자리(PLACE)가 원본 정의의 시트와 다르다 — 자리를 더하거나 뺀다")
    edges = _edges()
    if not set(ROUTES) <= set(edges):
        raise SystemExit("관계 그림의 길(ROUTES)에 정의에 없는 관계가 있다")
    width = max(x for x, _ in PLACE.values()) + BOX_W + 30
    height = max(y for _, y in PLACE.values()) + BOX_H + 30
    out = [f'<div class="rel"><svg viewBox="0 0 {width} {height}" role="img" aria-label="마스터 시트 {len(SHEETS)}개와 시트 간 관계">']
    for book in WORKBOOKS:
        xs, ys = zip(*(PLACE[s.name] for s in book.sheets))
        out.append(f'<rect class="frame" x="{min(xs) - 16}" y="{min(ys) - 46}" width="{max(xs) - min(xs) + BOX_W + 32}" '
                   f'height="{max(ys) - min(ys) + BOX_H + 62}" rx="10"/>'
                   f'<text class="frame-name" x="{min(xs) - 4}" y="{min(ys) - 24}">{esc(book.filename)}</text>')
    for (source, target), edge in edges.items():
        path, tip, direction = ROUTES.get((source, target)) or _route(PLACE[source], PLACE[target])
        out.append(f'<g class="edge{"" if edge["must"] else " lookup"}" data-from="{source}" data-to="{target}">'
                   f'<path d="{path}"/><polygon points="{_arrow(tip, direction)}"/></g>')
    for name, (x, y) in PLACE.items():
        points = [f"{key} → {to}" for (source, _), edge in edges.items() if source == name for key, to in edge["columns"]]
        pointed = [f"{source}.{key}" for (source, target), edge in edges.items() if target == name for key, _ in edge["columns"]]
        tip = "\n".join(filter(None, ["참조한다: " + ", ".join(points) if points else "",
                                       "이 시트를 참조한다: " + ", ".join(pointed) if pointed else ""])) or "다른 시트와 관계가 없습니다"
        filled, cells = counts.sheet(name)
        width_pct = 100 * filled / cells if cells else 0
        out.append(
            f'<a class="node" href="#fill-{name}" data-sheet="{name}" data-tip="{esc(tip)}">'
            f'<rect x="{x}" y="{y}" width="{BOX_W}" height="{BOX_H}" rx="7"/>'
            f'<foreignObject x="{x}" y="{y}" width="{BOX_W}" height="{BOX_H}"><div class="nd"><b>{name}</b>'
            f'<span class="nd-role">{esc(guide["roles"][name][0])}</span><span class="nd-fill"><span class="meter">'
            f'<i style="width:{width_pct:.1f}%"></i></span><em>{counts.rows.get(name, 0)}행 · 빈 칸 {cells - filled}</em></span></div>'
            f'</foreignObject></a>')
    out.append('</svg></div>\n<p class="legend"><span class="key-line"></span> 참조하는 이름이 없으면 오류 ([Match]를 실행할 수 없습니다) &nbsp; '
               '<span class="key-line dashed"></span> 없으면 경고 &nbsp; <span class="meter"><i style="width:60%"></i></span> 채운 칸의 비율</p>')
    return "\n".join(out)


def tree_html(guide: dict[str, Any]) -> str:
    """안내 1절의 글 나무를 그림으로 — 상자는 시트(한 행이 무엇인가 · 거기에 적는 값)이고, 위아래로 이은 선은 '아래 시트의 행이 위 시트의 행을
    이름으로 가리킨다'이다. 나무의 위아래는 정의의 '없으면 오류'인 관계와 같아야 한다. 그 밖의 관계(없으면 경고)는 상자 안에 `→ 시트`로 적는다."""
    parents, edges = guide["parents"], _edges()
    if {(name, above) for name, above in parents.items() if above} != {pair for pair, edge in edges.items() if edge["must"]}:
        raise SystemExit("안내 1절의 나무(위 시트 └ 아래 시트)가 원본 정의의 '없으면 오류'인 관계와 다르다")

    def below(name: str) -> list[str]:
        return [sheet for sheet, above in parents.items() if above == name]

    def leaves(name: str) -> int:
        return sum(map(leaves, below(name))) or 1

    def branch(name: str) -> str:
        row, values = guide["roles"][name]
        also = {target: edge["columns"] for (source, target), edge in edges.items() if source == name and not edge["must"]}
        tip = "\n".join([f"{key} → {to}" for columns in also.values() for key, to in columns] + ["그 이름이 없으면 경고입니다"])
        card = (f'<div class="tr-card"><a class="tr-sheet" href="#{name.lower()}">{name}</a><span class="tr-row">{inline(row)}</span>'
                + (f'<span class="tr-values">{inline(values)}</span>' if values else "")
                + (f'<span class="tr-also" data-tip="{esc(tip)}">→ {" · ".join(also)}</span>' if also else "") + "</div>")
        return (f'<li style="--leaves:{leaves(name)}">{card}'
                + ("<ul>" + "".join(map(branch, below(name))) + "</ul>" if below(name) else "") + "</li>")

    out = [f'<figure class="tree" aria-label="마스터 시트 {len(SHEETS)}개 — 위 시트와 그 아래 시트">']
    for book in WORKBOOKS:
        roots = [name for name, above in parents.items() if above is None and BOOK_OF[name] == book.filename]
        out.append(f'<div class="tr-book"><div class="tr-file">{esc(book.filename)}</div><ul class="tr">'
                   + "".join(map(branch, roots)) + "</ul></div>")
    out.append('<figcaption class="legend"><span class="lg"><span class="key-line"></span> 아래 시트의 행이 위 시트의 행을 이름으로 참조합니다. '
               '그 이름이 없으면 오류입니다</span> <span class="lg"><span class="key-line dashed"></span> <b>→ 시트</b> 그 시트의 이름을 참조하는 열이 있습니다. '
               '없으면 경고입니다</span> <span class="lg">모든 화살표를 그린 그림은 <a href="#v-relations">시트 간 관계</a>에 있습니다</span></figcaption></figure>')
    return "\n".join(out)


def flow_html(guide: dict[str, Any]) -> str:
    steps = [f'<div class="step"><h3>{esc(step["step"])}</h3><p>{inline(step["does"])}</p><p class="reads">'
             + " ".join(f'<a class="sheet-link" href="#fill-{name}">{name}</a>' for name in step["sheets"]) + "</p></div>"
             for step in guide["flow"]]
    return '<div class="flow">' + "".join(steps) + "</div>"


def _column_rows(guide: dict[str, Any], counts: Counts, columns: Iterable[tuple[str, str | None]]) -> str:
    """결과가 읽는 열마다 한 줄 — 열(누르면 그 열을 고른다) · 지금 · 비어 있으면."""
    rows = []
    for sheet, key in columns:
        if key is None:
            rows.append(f"<tr><td><code>{sheet}</code> 시트의 행</td><td><span class=\"fig\">{counts.rows.get(sheet, 0)}행</span></td><td>—</td></tr>")
            continue
        rows.append(f'<tr><td><button class="go" data-go-col="{sheet}.{key}"><code>{sheet}.{key}</code></button></td>'
                    f"<td>{column_now(counts, sheet, key)}</td><td>{inline(guide['sheets'][sheet]['columns'][key][2], marks=True)}</td></tr>")
    return "".join(rows)


def map_html(guide: dict[str, Any], counts: Counts) -> str:
    items = [(f"i{at}", group, item) for at, (group, item) in
             enumerate((group, item) for group in guide["groups"] for item in group["items"])]
    used: dict[str, list[tuple[str, str]]] = {}  # "시트.열" → 그 열을 읽는 결과 (id, 이름)
    for item_id, _, item in items:
        for sheet, key in item["refs"]:
            used.setdefault(f"{sheet}.{key}", []).append((item_id, plain(item["name"])))
    left, details, title = [], [], None
    for item_id, group, item in items:
        if group["title"] != title:
            title = group["title"]
            left.append(f"<h3>{esc(title)}</h3>")
        marks = " ".join(f"{sheet}.{key}" if key else sheet for sheet, key in item["refs"])
        left.append(f'<button class="item" data-id="{item_id}" data-refs="{marks}" aria-pressed="false">{inline(item["name"])}</button>')
        detail = [f'<div class="detail" id="d-{item_id}" hidden><h3>{inline(item["name"])} <small>{esc(title)}</small></h3>']
        detail += [f"<p><b>{esc(group[label])}</b> {inline(item[label], marks=True)}</p>" for label in ("how", "effect") if item[label]]
        detail.append(f"<p><b>{esc(group['refs'])}</b> {inline(item['cell'])}</p>")
        if item["refs"]:
            detail.append('<table class="mini"><tr><th>열</th><th>현재 (채운 칸 / 행)</th><th>비어 있으면</th></tr>'
                          + _column_rows(guide, counts, item["refs"]) + "</table>")
        details.append("".join(detail) + "</div>")
    cards = []
    for name, sheet in SHEETS.items():
        chips = []
        notes = {key: note for note in guide["sheets"][name]["notes"] for key in note["columns"]}  # 열 → 그 열의 풀이
        for column in sheet.columns:
            meaning, where, blank = guide["sheets"][name]["columns"][column.key]
            note = notes.get(column.key)
            count = counts.column(name, column.key)
            kind = " key" if column.key in sheet.key else " info" if column.info else ""
            bar = f'<i style="--f:{100 * count[0] / count[1] if count[1] else 0:.1f}%"></i>' if count else ""
            chips.append(f'<button class="chip{kind}" data-col="{name}.{column.key}" data-tip="{esc(plain(meaning))}" '
                         f'aria-pressed="false">{column.key}{bar}</button>')
            readers = used.get(f"{name}.{column.key}", [])
            details.append(
                f'<div class="detail" id="d-{name}.{column.key}" hidden><h3><code>{name}.{column.key}</code> '
                f'<small>{esc(BOOK_OF[name])}{" · 키" if kind == " key" else ""}</small></h3>'
                f"<p><b>의미</b> {inline(meaning)}</p><p><b>쓰이는 곳</b> {inline(where)}</p>"
                f"<p><b>비어 있으면</b> {inline(blank, marks=True)}</p><p><b>현재</b> {column_now(counts, name, column.key)}"
                + (f" — 빈 행: {esc(', '.join(counts.keys(name, column.key)))}"
                   + (" …" if count and count[1] - count[0] > len(counts.keys(name, column.key)) else "")
                   if counts.keys(name, column.key) else "") + "</p>"
                + ("<p><b>이 열을 사용하는 결과</b> " + " ".join(f'<button class="go" data-go-item="{i}">{esc(label)}</button>' for i, label in readers)
                   + "</p>" if readers else "")
                + (f'<div class="note"><h4>{inline(note["title"])}</h4>{labelled(markdown2.markdown(note["text"]))}</div>' if note else "")
                + "</div>")
        cards.append(f'<div class="sh" data-sheet="{name}"><h4>{name} <small>{esc(guide["roles"][name][0])}</small></h4>'
                     f'<div class="chips">{"".join(chips)}</div></div>')
    return ('<div class="map"><div class="map-items">' + "".join(left) + '</div><div class="map-right"><div class="map-detail" aria-live="polite">'
            '<button class="clear" hidden>선택 해제</button><p class="hint">왼쪽의 결과나 아래의 열을 클릭하면 여기에 설명이 표시됩니다.</p>'
            + "".join(details) + '</div><div class="map-sheets">' + "".join(cards) + "</div></div></div>")


def fill_html(guide: dict[str, Any], counts: Counts) -> str:
    tags = list(dict.fromkeys(tag for row in guide["fill"] for tag in row["who"]))
    head = guide["fill_head"]
    out = ['<p class="filters"><span>문의처별로 보기</span> <button class="who" data-who="" aria-pressed="true">전체</button>'
           + "".join(f'<button class="who" data-who="{esc(tag)}" aria-pressed="false">{esc(tag)}</button>' for tag in tags) + "</p>",
           '<div class="cards">']
    for row in guide["fill"]:
        columns = [(sheet, key) for sheet, key in row["refs"] if key]
        lines = [f'<li><code>{sheet}.{key}</code> <span class="now">{column_now(counts, sheet, key)}</span></li>' if key else
                 f'<li><code>{sheet}</code> <span class="now"><span class="fig">{counts.rows.get(sheet, 0)}행</span></span></li>'
                 for sheet, key in row["refs"]]
        counted = [count for count in (counts.column(sheet, key) for sheet, key in columns) if count]
        full = (len(columns) == len(row["refs"]) and bool(counted)  # 시트의 행(아직 없는 가격 행)을 가리키는 항목은 열이 차 있어도 끝난 것이 아니다
                and all(filled == total for filled, total in counted))
        out.append(f'<article class="card" data-who="{esc("|".join(row["who"]))}"><div class="card-n">{esc(row["n"])}</div>'
                   f'<h3>{inline(row["what"])}</h3><p><b>{esc(head[2])}</b> {inline(row["now"], marks=True)}</p>'
                   f'<p><b>{esc(head[3])}</b> {inline(row["then"], marks=True)}</p><ul class="card-cols">{"".join(lines)}</ul>'
                   + ('<p class="done">✅ 이 항목의 열은 모두 채워졌습니다</p>' if full else "")
                   + f'<p class="who-line"><b>{esc(head[4])}</b> {inline(row["who_text"])}</p></article>')
    out.append('</div>\n<h3 class="by-sheet">시트별 채움 현황</h3>')
    for name, sheet in SHEETS.items():
        filled, cells = counts.sheet(name)
        rows = "".join(f"<tr><td><code>{'<strong>' + c.key + '</strong>' if c.key in sheet.key else c.key}</code></td>"
                       f"<td>{column_now(counts, name, c.key)}</td><td>{inline(guide['sheets'][name]['columns'][c.key][0])}</td>"
                       f"<td>{inline(guide['sheets'][name]['columns'][c.key][2], marks=True)}</td></tr>" for c in sheet.columns)
        out.append(f'<details class="sheet-fill" id="fill-{name}"><summary><b>{name}</b> <span class="role">{esc(guide["roles"][name][0])} · '
                   f'{counts.rows.get(name, 0)}행</span> {meter((filled, cells))}</summary>'
                   f'<p class="sheet-intro">{inline(guide["sheets"][name]["intro"])} <a href="#{name.lower()}">열 설명 보기</a></p>'
                   f'<table class="mini"><tr><th>열</th><th>현재 (채운 칸 / 행)</th><th>의미 (단위)</th><th>비어 있으면</th></tr>{rows}</table></details>')
    return "\n".join(out)


VISUALS = (  # (id, 제목, 한 줄 설명)
    ("v-state", "마스터 데이터의 현재 상태", "<code>master</code> 폴더의 엑셀을 읽어 집계한 숫자입니다. 마스터를 수정하면 달라집니다. "
     "최신 숫자는 화면의 Data Admin에서 항상 확인할 수 있습니다."),
    ("v-relations", "시트 간 관계", "화살표는 ‘이 시트의 칸이 저 시트의 이름을 참조한다’는 뜻입니다. 상자에 마우스를 올리면 그 시트의 화살표만 남고, "
     "클릭하면 그 시트의 열 목록으로 이동합니다."),
    ("v-flow", "결과가 나오는 과정", "단계별로 읽는 시트입니다. 시트 이름을 클릭하면 그 시트의 열 목록으로 이동합니다."),
    ("v-map", "결과 ↔ 열 대응표", "왼쪽은 화면에 표시되는 결과, 오른쪽은 마스터의 열입니다. 결과를 클릭하면 그 결과가 읽는 열이 강조 표시되고, "
     "열을 클릭하면 그 열을 사용하는 결과가 강조 표시됩니다. 굵게 표시된 열은 키이고, 열 아래의 막대는 채운 칸의 비율입니다"
     "(키 · 참고용 열은 집계하지 않으므로 막대가 없습니다)."),
    ("v-fill", "지금 채울 항목", "채웠을 때 효과가 큰 순서입니다. 열 옆의 숫자는 현재 채운 칸 / 행 수입니다."),
)


def build(text: str, state: dict[str, Any], report: str = "") -> str:
    """안내 글 + 원본 상태 → 페이지. report(배포판의 `check` 출력)가 있으면 글의 끝에 붙인다 — 임시 폴더의 경로는 `master\\파일`로 줄인다."""
    guide, counts = read_guide(text), Counts(state)
    title, _, rest = text.partition("\n")
    intro, _, rest = rest.partition("\n## ")
    rest = ("## " + rest).replace(guide["tree"], TREE_MARK, 1)
    if report:
        report = re.sub(r"\([^()]*[\\/](master[\\/][^()\\/]+)\)", r"(\1)", report.strip())
        rest += ("\n\n## 이 배포판의 마스터 데이터 점검 결과\n\n"
                 f"{state['stamp']}에 포함된 마스터 데이터를 점검한 결과입니다. 화면의 Data Admin에 표시되는 목록과 같으며, 마스터를 수정하면 달라집니다.\n\n"
                 f"```\n{report}\n```\n")
    body = markdown2.markdown(rest, extras=MARKDOWN)
    words = labelled(str(body)).replace(f"<p>{TREE_MARK}</p>", tree_html(guide))
    if TREE_MARK in words:
        raise SystemExit("안내 1절의 나무 자리에 그림을 끼우지 못했다")
    made = {"v-state": state_html(state, counts), "v-relations": relations_html(guide, counts), "v-flow": flow_html(guide),
            "v-map": map_html(guide, counts), "v-fill": fill_html(guide, counts)}
    visual = "\n".join(f'<section class="v" id="{key}"><h2>{esc(name)}</h2><p class="sub">{sub}</p>\n{made[key]}\n</section>'
                       for key, name, sub in VISUALS)
    toc = "<ul>" + "".join(f'<li><a href="#{key}">{esc(name)}</a></li>' for key, name, _ in VISUALS) + "</ul>"
    page = TEMPLATE.read_text(encoding="utf-8")
    for mark, value in (("{{title}}", esc(title.lstrip("# "))), ("{{stamp}}", esc(state["stamp"])),
                        ("{{intro}}", markdown2.markdown(intro)), ("{{visual}}", visual), ("{{toc-visual}}", toc),
                        ("{{toc-text}}", body.toc_html or ""), ("{{body}}", words),
                        ("{{state}}", json.dumps(state, ensure_ascii=False).replace("</", "<\\/"))):
        if mark not in page:
            raise SystemExit(f"{TEMPLATE.name}에 {mark} 자리가 없다")
        page = page.replace(mark, value)
    return page


def state_of(page: str) -> dict[str, Any]:
    """만들어진 페이지에 담긴 원본 상태 — 같은 상태로 다시 만들어 비교할 때 쓴다."""
    return json.loads(re.search(r'<script type="application/json" id="guide-state">(.*?)</script>', page, re.S).group(1))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build docs/MASTER_GUIDE.html from docs/MASTER_GUIDE.md, the schema and the master data.")
    parser.add_argument("--master", type=Path, default=ROOT / "master", help="master data folder (default: master/)")
    parser.add_argument("--out", type=Path, default=PAGE, help="page to write (default: docs/MASTER_GUIDE.html)")
    args = parser.parse_args(argv)
    page = build(GUIDE.read_text(encoding="utf-8"), master_state(args.master, f"{date.today():%Y-%m-%d}"))
    args.out.write_text(page, encoding="utf-8", newline="\n")
    print(f"{args.out}  ({len(page.encode('utf-8')) / 1e3:.0f} kB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
