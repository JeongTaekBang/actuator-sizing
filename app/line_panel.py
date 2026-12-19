"""고른 줄의 탭 다섯 — Input(입력 폼) · Result(성능 · Warnings · Calculation) · Alternatives(Matched · Rejected) ·
Configuration(무엇을 만드는가: Item name · Product options · Options) · Price(얼마인가: 원가 줄 · 배수 · 가격 — 내부용).
격자에서 줄을 누르면 그 줄로 바뀐다.

Input 폼은 격자와 같은 칸이다: 서비스가 준 묶음 · 칸(session.input_form)을 그리고, 고치면 격자와 같이 session.edit_cell을 부른다
(검증이 한 곳). 숫자 칸도 글자 칸이다 — 친 글자를 그대로 넘겨 서비스가 읽는다. 브라우저의 숫자 칸(type=number)은 읽지 못한 글자
("2e" · "1,5")를 빈 칸으로 넘겨, 저장된 값이 알림 없이 지워졌다.
줄 설정 칸은 Batch defaults를 물려받은 값이 흐리게, 덮어쓴 값이 굵게 보이고, 비우면(여러 개 고르기는 모두 지우면) 다시 물려받는다.
폼을 고칠 때는 폼을 다시 그리지 않는다(다음 칸으로 옮긴 포커스 · 치고 있는 글자를 잃지 않게) — 고친 칸과 값이 달라진 칸만 맞추고,
머리 줄 · 나머지 탭 · 격자를 다시 그린다. 화면은 서비스가 준 것을 그리기만 한다.
"""

from __future__ import annotations

from collections.abc import Callable
from itertools import groupby
from typing import Any

from nicegui import ui

from app.parts import chip, krw, table
from sizing.service import SizingSession

TABS = ("Input", "Result", "Alternatives", "Configuration", "Price")
INPUT, RESULT, ALTERNATIVES, CONFIGURATION, PRICE = TABS
AVAILABLE = {"Y": "", "N": " (not available)"}
LOOKS = "inherited-field override-field"
TYPED = "(e) => emit(e.target.value)"  # 칸을 떠날 때 그 칸에 적힌 글자를 그대로 보낸다 (값 갱신 이벤트의 순서에 기대지 않는다)


def _look(f: dict[str, Any]) -> str:
    """줄 설정 칸의 모양 — 물려받은 값은 흐리게, 덮어쓴 값은 굵게. 밸브 값 칸은 그대로 — 계산해 보인 값(Turns)만 흐리게."""
    if f["kind"] != "input":
        return "inherited-field" if f["computed"] else ""
    return "override-field" if f["overridden"] else "inherited-field"


def _shown(f: dict[str, Any]) -> Any:
    """위젯에 넣는 값 — 체크 칸은 참 · 거짓, 글자 칸은 빈 글자, 숫자 칸은 그 숫자의 글자(250.0 → "250")."""
    value = f["value"]
    if f["editor"] == "flag":
        return bool(value)
    if f["editor"] == "number":
        return "" if value is None else str(int(value)) if float(value).is_integer() else str(value)
    return value or "" if f["editor"] == "text" else value


def _same(a: Any, b: Any) -> bool:
    return (None if a == "" else a) == (None if b == "" else b)


def _typed(text: Any) -> str | None:
    """칸에 친 글자 → 넣을 값. 빈 칸은 None. 숫자 칸의 글자도 그대로 넘긴다 — 숫자로 읽기 · 알리기는 서비스가 한다
    (격자 칸 · 엑셀과 같은 검증: "1,5"를 15로 읽지 않는다)."""
    return str(text or "").strip() or None


def build(session: SizingSession, state: dict[str, Any], rows_changed: Callable[[], None],
          current: Callable[[], bool]) -> Callable[[], None]:
    """고른 줄(state["line"])의 탭을 그린다. 돌려주는 함수는 탭 전체를 다시 그린다(줄을 바꿨거나 격자에서 고쳤을 때).
    rows_changed = 이 탭에서 줄을 고쳤을 때 격자 줄 · 개수 칩을 다시 그리는 함수."""
    widgets: dict[str, Any] = {}
    known: dict[str, dict[str, Any]] = {}   # 칸 → 마지막으로 그린 값 · 모양
    parts: dict[str, Any] = {"syncing": False}

    # ── 머리 줄 ──
    @ui.refreshable
    def head(d: dict[str, Any]) -> None:
        with ui.row().classes("items-center w-full q-gutter-x-md"):
            ui.label(f"Line {d['line_id']}").classes("text-subtitle1 text-weight-medium")
            if d["valve_tag"]:
                ui.label(d["valve_tag"]).classes("text-subtitle1")
            chip(d["status"], d["tone"])
            if d.get("matching_result"):
                ui.label(d["matching_result"] + ("  (Alt.)" if d["alternative"] else "")).classes("text-subtitle1 text-teal-9")
        for issue in d.get("input_issues", []):
            ui.label(issue).classes("text-warning text-caption")

    def refresh_outputs() -> None:
        """머리 줄과 결과 탭 넷을 다시 그린다 (Input 폼은 그대로 둔다)."""
        d = session.line_detail(state["line"])
        head.refresh(d)
        result.refresh(d)
        alternatives.refresh(d)
        configuration.refresh(d)
        price.refresh(d)
        parts["alternatives_tab"].set_label(alternatives_label(d))

    def changed() -> None:
        rows_changed()
        refresh_outputs()

    # ── Input ──
    def commit(name: str, value: Any) -> None:
        if parts["syncing"] or not current() or _same(value, known[name]["shown"]):
            return
        try:
            session.edit_cell(state["line"], name, value)
        except (ValueError, KeyError) as err:
            ui.notify(str(err), type="negative", multi_line=True)
        sync(name)
        changed()

    def sync(committed: str) -> None:
        """고친 칸과 세션 값이 달라진 칸의 값 · 모양을 세션에 맞춘다. 다른 칸은 건드리지 않는다(치고 있는 글자를 지우지 않게)."""
        parts["syncing"] = True
        try:
            for group in session.input_form(state["line"]):
                for f in group["fields"]:
                    name, w, before = f["field"], widgets[f["field"]], known[f["field"]]
                    if name == committed or not _same(f["value"], before["value"]):
                        w.set_value(_shown(f))
                    if _look(f) != before["look"]:
                        w.classes(remove=LOOKS, add=_look(f))
                    known[name] = {"value": f["value"], "shown": _shown(f), "look": _look(f)}
        finally:
            parts["syncing"] = False

    def field(f: dict[str, Any]) -> Any:
        name = f["field"]
        if f["editor"] == "choice":
            w = ui.select(f["choices"], value=_shown(f), label=f["label"], clearable=f["kind"] == "input",
                          on_change=lambda e: commit(name, e.value))
        elif f["editor"] == "list":
            w = ui.select(f["choices"], value=_shown(f), label=f["label"], multiple=True, clearable=True,
                          on_change=lambda e: commit(name, e.value or None)).props("use-chips")  # 모두 지우면 다시 물려받는다
        elif f["editor"] == "flag":
            w = ui.checkbox(f["label"], value=_shown(f), on_change=lambda e: commit(name, e.value))
        else:  # 글자 · 숫자 — 치는 동안이 아니라 칸을 떠날 때(또는 Enter) 넣는다
            w = ui.input(f["label"], value=_shown(f))
            if f["editor"] == "number":
                w.props("inputmode=decimal")
            for event in ("blur", "keydown.enter"):
                w.on(event, lambda e: commit(name, _typed(e.args)), js_handler=TYPED)
        if f["editor"] != "flag":
            w.props("dense outlined stack-label")
        return w.classes(f"w-44 {_look(f)}").mark(f"field {name}")

    def form() -> None:
        with ui.row().classes("w-full items-start q-gutter-md"):
            for group in session.input_form(state["line"]):
                with ui.card().props("flat bordered").classes("q-pa-sm"):
                    ui.label(group["title"]).classes("panel-title q-mb-xs")
                    with ui.grid(columns=2).classes("gap-x-3 gap-y-2 items-center"):
                        for f in group["fields"]:
                            widgets[f["field"]] = field(f)
                            known[f["field"]] = {"value": f["value"], "shown": _shown(f), "look": _look(f)}

    # ── Result ──
    def not_ready(d: dict[str, Any]) -> bool:
        """결과가 없으면 그 까닭을 한 줄로 보이고 True."""
        if not d["sized"]:
            ui.label("Not sized — [Match]를 클릭하면 결과 표시").classes("text-grey-7")
        elif not d.get("matching_result"):
            ui.label("No match — Alternatives 탭의 Rejected에서 이유 확인").classes("text-grey-7")
        return not d.get("matching_result")

    @ui.refreshable
    def result(d: dict[str, Any]) -> None:
        if not_ready(d):
            return
        with ui.row().classes("w-full items-stretch no-wrap q-gutter-md"):
            for panel in d["performance"]:
                with ui.card().props("flat bordered").classes("col q-pa-sm"):
                    ui.label(panel["title"]).classes("panel-title")
                    with ui.grid(columns=2).classes("w-full gap-x-3 gap-y-0 text-body2"):
                        for r in panel["rows"]:
                            ui.label(r["label"]).classes("text-grey-7 break-words")   # 좁은 창에서 긴 낱말이 값 칸을 덮지 않게
                            ui.label(str(r["value"]))
        ui.label("Warnings").classes("panel-title q-mt-md")
        table((("name", "Warning"), ("status", "Status"), ("message", "Reason")), d.get("checks", []))
        with ui.expansion("Calculation", icon="functions", value=True).classes("w-full q-mt-xs").mark("calculation"):
            table((("label", "What"), ("expr", "Expression"), ("result", "Result")), d.get("trace", []))

    # ── Alternatives ──
    def alternatives_label(d: dict[str, Any]) -> str:
        return f"{ALTERNATIVES} ({len(d['matched'])})" if d["sized"] else ALTERNATIVES

    def pick(key: str, name: str) -> None:
        """대안을 고른다 — key로 고르고(조합을 가리키는 이름) 보이는 이름으로 알린다."""
        if not current():
            return
        try:
            session.select(state["line"], key)
        except ValueError as err:
            ui.notify(str(err), type="negative")
            return
        changed()
        ui.notify(f"Line {state['line']}: {name}")

    @ui.refreshable
    def alternatives(d: dict[str, Any]) -> None:
        if not d["sized"]:
            not_ready(d)
            return
        ui.label(f"Matched — {len(d['matched'])}").classes("panel-title")
        if d["matched"]:
            matched = ui.aggrid({
                "columnDefs": [{"field": k, "headerName": h, "resizable": True} for k, h in session.matched_columns()],
                "rowData": d["matched"], "autoSizeStrategy": {"type": "fitCellContents"},
                "rowSelection": {"mode": "singleRow", "checkboxes": False, "enableClickSelection": True},
                "defaultColDef": {"suppressHeaderMenuButton": True}, "rowHeight": 28,
            }, theme="balham", auto_size_columns=False).classes("w-full")\
                .style(f"height: {min(330, 64 + 28 * len(d['matched']))}px").mark("matched-grid")
            matched.on("cellClicked", lambda e: pick(e.args["data"]["key"], e.args["data"]["matching_result"]))
            matched.tooltip("Click a row to make it the Matching result of this line")
        if d["rejected"]:
            ui.label(f"Rejected — first {len(d['rejected'])}").classes("panel-title q-mt-md")
            table((("matching_result", "Matching result"), ("status", "Status"), ("reasons", "Reasons")), d["rejected"])

    # ── Configuration ──
    def set_handwheel(value: str | None) -> None:
        if not current():
            return
        session.set_handwheel(state["line"], value)
        changed()

    def set_flange(value: str | None) -> None:
        if not current():
            return
        try:
            session.set_flange(state["line"], value)
        except ValueError as err:
            ui.notify(str(err), type="negative")
            return
        changed()

    def toggle_option(code: str, on: bool) -> None:
        if not current():
            return
        options = session.selected_options(state["line"])
        session.set_options(state["line"], options | {code} if on else options - {code})
        changed()

    def options_to_all() -> None:
        if not current():
            return
        session.apply_options_to_all(state["line"])
        rows_changed()
        ui.notify("The options added or removed on this line were applied to all matched lines")

    def item_name(it: dict[str, Any]) -> None:
        """구성의 결과 — 품명과 그대로 싣지 못한 것(쓸 수 없는 옵션 · 빠진 기본 옵션 …)."""
        with ui.row().classes("items-baseline q-gutter-x-md"):
            ui.label("Item name").classes("panel-title")
            ui.label(it["name"]).classes("text-subtitle1 text-teal-9").mark("item-name")
        for problem in it["problems"]:
            ui.label(problem).classes("text-warning text-caption")

    def product_options(o: dict[str, Any]) -> None:
        """고른 제품이 내는 것 가운데 고르기 — SST Product options(Actuator handwheel · Coupling · Power supply)와 Flange."""
        with ui.card().props("flat bordered").classes("w-80 q-pa-sm"):
            ui.label("Product options").classes("panel-title")
            if o["handwheels"]:
                ui.select(o["handwheels"], value=o["handwheel"], label="Actuator handwheel",
                          on_change=lambda e: set_handwheel(e.value)).props("dense").classes("w-full")
            else:
                ui.input("Actuator handwheel", value="—").props("dense readonly").classes("w-full")
            if o["flanges"]:   # 기어가 내는 출력 플랜지가 둘 이상이다 — 다른 것으로 바꿀 수 있다
                ui.select(o["flanges"], value=o["flange"], label="Flange",
                          on_change=lambda e: set_flange(e.value)).props("dense").classes("w-full").mark("flange-select")
            else:
                ui.input("Flange", value=o["flange"] or "—").props("dense readonly").classes("w-full")
            if o["flange_fixed"]:
                ui.label("Set by the Flange of this line").classes("text-caption text-grey-7")
            for note in o["flange_notes"]:
                ui.label(note["text"]).classes("text-caption " + ("text-warning" if note["warn"] else "text-grey-7"))
            ui.input("Coupling", value=o["coupling"] or "—").props("dense readonly").classes("w-full")
            ui.input("Power supply", value=o["power_supply"] or "—").props("dense readonly").classes("w-full")

    def option_boxes(o: dict[str, Any]) -> None:
        """원본 Options의 옵션 — 묶음 머리 아래 체크. 묶음의 차례 · 머리 글 · 옵션의 글은 서비스가 준 그대로다."""
        with ui.card().props("flat bordered").classes("col q-pa-sm"):
            ui.label("Options").classes("panel-title")
            with ui.row().classes("w-full items-start gap-x-8 gap-y-3"):
                for group, members in groupby(o["options"], key=lambda c: c["group"]):
                    with ui.column().classes("gap-0"):
                        ui.label(group).classes("text-caption text-weight-medium text-grey-7").mark("option-group")
                        for c in members:
                            avail = AVAILABLE.get(c["available"], " (availability unknown)")
                            box = ui.checkbox(f"{c['title']}{avail}", value=c["on"],
                                              on_change=lambda e, code=c["code"]: toggle_option(code, e.value))
                            box.props("dense").mark(f"option {c['code']}")
                            if c["available"] == "N":
                                box.disable()
                            if c["condition"]:
                                ui.label(c["condition"]).classes("text-caption text-grey-7 q-ml-lg")
            ui.button("Apply options to all lines", icon="content_copy", on_click=options_to_all).props("flat dense no-caps")

    @ui.refreshable
    def configuration(d: dict[str, Any]) -> None:
        if not_ready(d):
            return
        if d["item"]:
            item_name(d["item"])
        if d["options"]:
            with ui.row().classes("w-full items-stretch no-wrap q-gutter-md"):
                product_options(d["options"])
                option_boxes(d["options"])

    # ── Price ──
    def price_values(it: dict[str, Any]) -> list[tuple[str, str, bool]]:
        """여섯 값(이름 · 글 · 경고 색) — 데이터시트 내부 시트의 열과 같은 말이다. 모르는 값은 —."""
        def won(value: Any) -> str:
            return f"{krw(value)} KRW" if value is not None else "—"
        quantity, by = it.get("quantity"), it["multiplier_from"]
        return [("Cost", won(it["total"]), False),
                ("Missing prices", ", ".join(it["missing"]) or "—", bool(it["missing"])),
                ("Multiplier", f"× {it['multiplier']} ({by})" if it["multiplier"] is not None else f"— ({by})", it["multiplier"] is None),
                ("Price", won(it["proposal"]), False),
                ("Quantity", "—" if quantity is None else f"{quantity:g}", quantity is None),
                ("Amount", won(it.get("amount")), False)]

    @ui.refreshable
    def price(d: dict[str, Any]) -> None:
        if not_ready(d):
            return
        it = d["item"]
        with ui.card().props("flat bordered").classes("w-full q-pa-sm"):
            ui.label("Price (internal)").classes("panel-title")
            if not it:
                ui.label("—")
                return
            ui.label(it["name"]).classes("text-subtitle1 text-teal-9")
            rows = [{"item": x["item"], "price": krw(x["price"]), "note": x["note"]} for x in it["lines"]]
            table((("item", "Item"), ("price", "Cost (KRW)"), ("note", "Note")), rows)
            with ui.grid(columns="auto auto").classes("gap-x-6 gap-y-0 text-body2 q-mt-sm justify-start").mark("price-values"):
                for label, text, warn in price_values(it):
                    ui.label(label).classes("text-grey-7")
                    ui.label(text).classes("text-warning" if warn else "")
            if it.get("quantity") is None:
                ui.label("Quantity is blank — no amount. Fill it in before the quotation.").classes("text-warning text-caption")

    # ── 탭 ──
    @ui.refreshable
    def panel() -> None:
        widgets.clear()
        known.clear()
        d = session.line_detail(state["line"])
        with ui.card().classes("w-full q-pa-none q-mt-sm gap-0"):
            with ui.column().classes("w-full q-px-md q-pt-sm gap-0"):
                head(d)
            with ui.tabs(value=state["tab"], on_change=lambda e: state.update(tab=e.value))\
                    .props("dense no-caps align=left active-color=teal-9 indicator-color=teal-9").classes("w-full").mark("line-tabs") as tabs:
                ui.tab(INPUT)
                ui.tab(RESULT)
                parts["alternatives_tab"] = ui.tab(ALTERNATIVES, label=alternatives_label(d))
                ui.tab(CONFIGURATION)
                ui.tab(PRICE)
            ui.separator()
            with ui.tab_panels(tabs, value=state["tab"], animated=False).classes("w-full"):
                with ui.tab_panel(INPUT):
                    form()
                with ui.tab_panel(RESULT):
                    result(d)
                with ui.tab_panel(ALTERNATIVES):
                    alternatives(d)
                with ui.tab_panel(CONFIGURATION):
                    configuration(d)
                with ui.tab_panel(PRICE):
                    price(d)

    panel()
    return panel.refresh
