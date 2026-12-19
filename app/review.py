"""선정 검토 — Batch에서 여는 전체 화면. 줄 탐색과 비교는 읽기 전용, 변경 확인과 실행 취소만 저장한다."""

from __future__ import annotations

from collections import Counter
from collections.abc import Callable
from pathlib import Path
from typing import Any

from nicegui import ui

from app.parts import chip, reopened, table
from sizing.service import SizingSession

CSS = Path(__file__).with_suffix(".css").read_text(encoding="utf-8")
ALL, ATTENTION = "전체", "확인 필요"
FLAT = "flat dense no-caps color=teal-9"
PRIMARY = "unelevated no-caps color=teal-9"
ROW = "items-center w-full gap-2"
SUB = "text-caption text-blue-grey-8"
Row = dict[str, Any]


def number(value: float | None, unit: str = "", *, signed: bool = False) -> str:
    if value is None:
        return "—"
    text = f"{value:+,.6f}" if signed else f"{value:,.6f}"
    return (text.rstrip("0").rstrip(".") + " " + unit).strip()


def status(row: Row) -> None:
    chip(row["status"], row["tone"]).classes("review-status")


def codes(items: list[str]) -> str:
    return ", ".join(items) or "없음"


def rank_text(row: Row) -> str:
    rank = row["rank"]
    return rank.replace("=", "공동 ") + "위" + (" · 가격 미확인" if row["rank_price"] is None else "")


class Review:
    """검토 창 하나의 표시 상태. 다른 창이나 배치에서 변경하면 이 창과 확인창을 함께 닫는다."""

    def __init__(self, session: SizingSession, dialog: ui.dialog, popup: ui.dialog,
                 refresh: Callable[[], None], return_to: Callable[[str, str], None]) -> None:
        self.session, self.dialog, self.popup = session, dialog, popup
        self.refresh, self.return_to = refresh, return_to
        self.revision = session.batch_revision
        self.rows = session.review_lines()
        self.scope = ALL
        self.active: Row = {}
        self.data: Row = {}
        self.preview = ""

    def current(self) -> bool:
        return self.dialog.value and self.session.batch_revision == self.revision

    def open(self, line: str, key: str | None, scope: str) -> None:
        self.scope = scope
        visible = self.filtered()
        if not visible:
            ui.notify("표시할 줄 없음", type="info")
            return
        self.load(next((r for r in visible if r["id"] == line), visible[0]), key)
        with reopened(self.dialog), ui.card().classes("review-screen q-pa-none"):
            self.page()
        self.dialog.open()

    def load(self, row: Row, key: str | None = None) -> None:
        self.active = row
        self.data = self.session.review_line(row["id"], key)
        self.preview = self.data.get("preview", "")

    def filtered(self) -> list[Row]:
        if self.scope == ALL:
            return self.rows
        if self.scope == ATTENTION:
            return [r for r in self.rows if r["attention"]]
        return [r for r in self.rows if self.scope == r["status"] or self.scope in r["warnings"]]

    def filter(self, scope: str) -> None:
        if not self.current():
            return
        self.scope = scope
        visible = self.filtered()
        if visible and self.active not in visible:
            self.load(visible[0])
        self.page.refresh()

    def goto(self, row: Row) -> None:
        if not self.current():
            return
        self.popup.close()
        if row not in self.filtered():
            self.scope = ALL
        self.load(row)
        self.page.refresh()

    def next_line(self) -> None:
        start = self.rows.index(self.active) + 1
        visible = {r["id"] for r in self.filtered()}
        for row in self.rows[start:] + self.rows[:start]:
            if row["id"] in visible and row["attention"]:
                self.goto(row)
                return
        ui.notify("현재 목록에 확인할 줄 없음", type="info")

    def back(self, tab: str = "") -> None:
        if self.current():
            self.dialog.close()
            self.return_to(self.active["id"], tab)

    @ui.refreshable_method
    def page(self) -> None:
        count = sum(r["attention"] for r in self.rows)
        with ui.row().classes("review-bar items-center"):
            ui.button("Batch", icon="arrow_back", on_click=lambda: self.back()).props("flat dense no-caps color=white").mark("review-back")
            ui.label("Sizing & Selection").classes("text-subtitle1 text-weight-bold")
            ui.space()
            ui.label(self.session.project.name).classes("ellipsis text-teal-1")
        with ui.column().classes("review-body"):
            with ui.row().classes(ROW):
                with ui.column().classes("gap-0"):
                    ui.label("밸브 선정 검토").classes("text-h6 text-weight-bold")
                    source = self.session.project.batch_file
                    caption = [source, f"{len(self.rows)}줄", self.session.defaults_summary()]
                    ui.label("　·　".join(x for x in caption if x)).classes(SUB)
                ui.space()
                ui.button(f"견적 전 점검  {count}줄", icon="checklist", on_click=self.checklist).props(PRIMARY).mark("review-checklist")
            with ui.element("div").classes("review-layout"):
                self.sidebar(count)
                if self.filtered():
                    self.detail()
                else:
                    with ui.column().classes("review-detail"):
                        ui.label("현재 조건에 해당하는 줄 없음")
                        ui.button("전체 보기", on_click=lambda: self.filter(ALL)).props(FLAT)

    def sidebar(self, count: int) -> None:
        choices = Counter(r["status"] for r in self.rows)
        choices.update(w for r in self.rows for w in r["warnings"])
        names = {ALL: "상태 · 경고 필터", ATTENTION: ATTENTION, **{n: f"{n} ({v})" for n, v in choices.items()}}
        with ui.column().classes("review-side"):
            with ui.column().classes("w-full gap-1 q-pa-sm"):
                with ui.row().classes(ROW):
                    ui.label("밸브 목록").classes("text-weight-bold q-pl-xs")
                    ui.space()
                    ui.button("다음 확인 ↓", on_click=self.next_line).props(FLAT).mark("review-next")
                with ui.row().classes(ROW):
                    for label, total in ((ALL, len(self.rows)), (ATTENTION, count)):
                        ui.button(f"{label} {total}", on_click=lambda _, name=label: self.filter(name))\
                            .props(FLAT).classes("review-filter" + (" active" if label == self.scope else "")).mark(f"review-{label}")
                ui.select(names, value=self.scope, on_change=lambda e: self.filter(e.value))\
                    .props("outlined dense options-dense").classes("w-full").mark("review-filter")
            with ui.column().classes("review-list"):
                for row in self.filtered():
                    selected = row is self.active
                    with ui.element("button").props(f"aria-pressed={str(selected).lower()}")\
                            .classes("review-row" + (" active" if selected else ""))\
                            .on("click", lambda _, r=row: self.goto(r)).mark(f"review-row-{row['id']}") as button:
                        with ui.row().classes(ROW):
                            ui.label(row["tag"] or f"Line {row['id']}").classes("text-weight-bold ellipsis col")
                            status(row)
                        ui.label(" · ".join(x for x in (f"#{row['id']}", row["type"], row["size"],
                                                        number(row["need"], self.data["torque_unit"])) if x)).classes(SUB)
                        if row["model"]:
                            ui.label(f"{row['model']} · {number(row['time'], 's')}").classes("review-model")
                        if row["notes"]:
                            ui.label(row["notes"][0]).classes("text-caption text-negative")
                    if selected:
                        button.run_method("scrollIntoView", {"block": "nearest", "inline": "nearest"})

    def peek(self, key: str) -> None:
        self.preview = key
        self.detail.refresh()

    @ui.refreshable_method
    def detail(self) -> None:
        row, d = self.active, self.data
        candidates = d["candidates"]
        with ui.column().classes("review-detail"):
            with ui.row().classes(ROW):
                ui.label(row["tag"] or f"Line {row['id']}").classes("text-h6 text-weight-bold")
                status(row)
                ui.label(" · ".join(x for x in (f"Line {row['id']}", row["type"], row["size"]) if x)).classes(SUB)
                ui.space()
                ui.button("입력", on_click=lambda: self.back("Input")).props(FLAT)
                if candidates:
                    ui.button("구성", on_click=lambda: self.back("Configuration")).props(FLAT).mark("review-config")
                    ui.button("판정 근거", on_click=self.reasons).props("outline dense no-caps color=teal-9").mark("review-why")
            with ui.row().classes("review-requirement"):
                ui.label("요구 토크  " + number(row["need"], d["torque_unit"]))
                if d["thrust"] is not None:
                    ui.label("요구 추력  " + number(d["thrust"], d["force_unit"]))
                ui.label("목표 시간  " + number(d["target"], "s"))
                if d["window"]:
                    lo, hi = d["window"]
                    ui.label(f"허용  {number(lo)}–{number(hi)} s")
            for name, text in row["warnings"].items():
                ui.label(f"{name}　{text}").classes("review-warning")
            if not candidates:
                ui.label("선정할 후보 없음 — 입력 확인 후 Batch에서 Match 실행").classes("text-grey-8")
                if d["rejected"]:
                    table((("matching_result", "Rejected"), ("reasons", "Reasons")), d["rejected"])
            else:
                self.compare(candidates)
            if row["notes"]:
                ui.label(" · ".join(row["notes"])).classes("text-negative text-caption")
            if d["change"]:
                with ui.row().classes(ROW + " review-history"):
                    ui.label(d["change"]).classes("col text-caption")
                    ui.button("실행 취소", icon="undo", on_click=self.undo).props(FLAT).mark("review-undo")

    def compare(self, rows: list[Row]) -> None:
        d = self.data
        other = next(r for r in rows if r["key"] == self.preview)
        with ui.row().classes(ROW):
            ui.label(f"후보 비교  ·  {len(rows)}개").classes("text-weight-bold")
            ui.label(f"Matched {d['total']:,}개　현재 동순위 {d['tied']:,}개").classes(SUB)
            ui.space()
            ui.button("전체 후보 찾기", icon="search", on_click=self.search).props(FLAT).mark("review-search")

        def cell(row: Row, tag: str = "td") -> ui.element:
            cls = "applied" if row is rows[0] else "preview" if row is other else ""
            return ui.element(tag).classes(cls)

        with ui.element("div").classes("review-scroll"):
            with ui.element("table").props('aria-label="후보별 성능과 경고 비교"').classes("review-table").mark("review-compare"):
                with ui.element("thead"), ui.element("tr"):
                    with ui.element("th"):
                        ui.label("액추에이터 속도")
                    for i, row in enumerate(rows):
                        with cell(row, "th"):
                            ui.label("적용 중" if not i else "비교 중" if row is other else f"후보 {i + 1}").classes("text-caption")
                            ui.label(number(row["actuator_rpm"], "rpm")).classes("text-weight-bold")
                with ui.element("tbody"):
                    measures = [("Matching result", "matching_result", ""), ("선정 순위", "rank", ""),
                                ("Rated torque", "torque", d["torque_unit"]), ("토크 여유", "margin", d["torque_unit"])]
                    if d["thrust"] is not None:
                        measures += [("Rated thrust", "thrust", d["force_unit"]), ("Resultant thrust", "resultant_thrust", d["force_unit"])]
                    measures += [("Stroke time", "stroke_time", "s")]
                    for label, key, unit in measures:
                        with ui.element("tr"):
                            with ui.element("th"):
                                ui.label(label)
                            for row in rows:
                                with cell(row):
                                    if key == "matching_result":
                                        for part in row[key].split(" / "):
                                            ui.label(part)
                                    elif key == "rank":
                                        ui.label(rank_text(row))
                                    else:
                                        ui.label(number(row[key], unit)).classes("review-value")
                    with ui.element("tr"):
                        with ui.element("th"):
                            ui.label("판정")
                        for row in rows:
                            with cell(row):
                                status(row)
                                if row["warnings"]:
                                    ui.label(" · ".join(row["warnings"])).classes("text-caption")
                    with ui.element("tr"):
                        with ui.element("th"):
                            ui.label("미리보기")
                        for i, row in enumerate(rows):
                            with cell(row):
                                if not i:
                                    ui.label("✓ 적용 중").classes("text-teal-9 text-weight-bold")
                                else:
                                    ui.button("비교 중" if row is other else "비교하기",
                                              on_click=lambda _, k=row["key"]: self.peek(k))\
                                        .props("outline dense no-caps color=primary").mark(f"review-peek-{i}")
        if other is rows[0]:
            ui.label("비교할 후보 선택" if len(rows) > 1 else "조건에 맞는 다른 후보 없음").classes(SUB)
            return
        with ui.row().classes(ROW):
            with ui.column().classes("gap-0 col"):
                ui.label(f"{number(rows[0]['actuator_rpm'])} → {number(other['actuator_rpm'], 'rpm')}　"
                         f"Rated torque {number(other['torque_delta'], d['torque_unit'], signed=True)}　"
                         f"Stroke time {number(other['time_delta'], 's', signed=True)}").classes("text-weight-bold text-blue-9")
                ui.label(f"{rows[0]['status']} → {other['status']}　·　순위 가격은 본체와 기어 기준").classes(SUB)
            ui.button("변경 내용 확인 →", on_click=self.confirm).props(PRIMARY).mark("review-confirm")

    def reasons(self) -> None:
        with reopened(self.popup), ui.card().classes("review-popup"):
            ui.label("후보별 판정 근거").classes("text-h6")
            for row in self.data["candidates"]:
                ui.label(row["matching_result"]).classes("text-weight-bold text-teal-9")
                for reason in row["checks"]:
                    ui.label(reason)
                ui.separator()
            ui.button("닫기", on_click=self.popup.close).props(FLAT)
        self.popup.open()

    def search(self) -> None:
        """표시 순서와 필터는 이 창에만 적용한다. 후보를 눌러도 실제 선택은 바뀌지 않는다."""
        def update() -> None:
            if not self.current() or grid.is_deleted:
                return
            matches = self.session.review_candidates(self.active["id"], query.value or "", tied=tied.value, ok=ok.value,
                                                     same_gear=gear.value, nearest=nearest.value)
            count.set_text(f"비교 가능한 대안 {len(matches):,}개")
            with grid.props.suspend_updates():
                grid.options["rowData"] = matches
            grid.run_grid_method("setGridOption", "rowData", matches)

        def preview(e) -> None:
            if not self.current() or not self.popup.value or grid.is_deleted:
                return
            self.load(self.active, e.args["data"]["key"])
            self.popup.close()
            self.detail.refresh()

        with reopened(self.popup), ui.card().classes("review-popup"):
            ui.label("전체 후보 찾기").classes("text-h6")
            query = ui.input("모델 · kW · rpm · 기어 검색").props("dense clearable debounce=250").classes("w-full").mark("review-query")
            with ui.row().classes(ROW):
                tied = ui.checkbox("동순위").mark("review-tied")
                ok = ui.checkbox("OK만").mark("review-ok")
                gear = ui.checkbox("같은 기어")
                nearest = ui.checkbox("목표 시간순")
            count = ui.label().classes(SUB)
            grid = ui.aggrid({
                "columnDefs": [{"field": k, "headerName": h, "flex": width, "minWidth": 80}
                               for k, h, width in (("rank", "순위", 1), ("name", "Matching result", 5),
                                                   ("time", "Stroke time (s)", 2), ("status", "판정", 2))],
                "rowData": [], "rowHeight": 32,
            }, theme="balham", auto_size_columns=False).classes("w-full h-80").mark("review-results")
            grid.on("cellClicked", preview)
            for widget in (query, tied, ok, gear, nearest):
                widget.on_value_change(update)
            update()
            with ui.row().classes(ROW):
                ui.label("후보 클릭 → 비교표에 표시").classes(SUB)
                ui.space()
                ui.button("취소", on_click=self.popup.close).props(FLAT)
        self.popup.open()

    def confirm(self) -> None:
        if not self.current():
            return
        line, key, revision = self.active["id"], self.preview, self.revision
        plan = self.session.selection_preview(line, key)

        @ui.refreshable
        def impact(keep: bool) -> None:
            if not self.current():
                return
            data = plan if keep else self.session.selection_preview(line, key, keep_options=False)
            ui.label(f"옵션　{codes(data['before'])} → {codes(data['after'])}").classes("text-weight-bold")
            for issue in data["problems"]:
                ui.label(issue).classes("text-warning")
            if data["missing"]:
                ui.label("단가 미확인 · " + codes(data["missing"])).classes("text-negative")

        def apply() -> None:
            if not self.dialog.value or not self.popup.value:
                return
            try:
                self.session.apply_selection(line, key, revision, keep_options=keep.value, reason=reason.value)
            except OSError as err:
                ui.notify(f"배치 저장 실패 — 변경 전 상태 유지 · {err}", type="negative")
                return
            except ValueError as err:
                ui.notify(str(err), type="warning")
                return
            self.popup.close()
            self.committed(line)

        with reopened(self.popup), ui.card().classes("review-popup"):
            ui.label(f"{self.active['tag'] or f'Line {line}'} · 선정 변경 검토").classes("text-h6")
            ui.label(plan["old"])
            ui.label("→ " + plan["new"]).classes("text-weight-bold text-teal-9")
            old = self.data["candidates"][0]
            new = next(r for r in self.data["candidates"] if r["key"] == key)
            ui.label(f"Rated torque {number(old['torque'])} → {number(new['torque'], self.data['torque_unit'])}　"
                     f"Stroke time {number(old['stroke_time'])} → {number(new['stroke_time'], 's')}")
            for warning in plan["warnings"]:
                ui.label(warning).classes("review-warning")
            resets = [f"{name} {value} → 기본" for name, value in (("핸드휠", plan["handwheel"]), ("출력 플랜지", plan["flange"])) if value]
            if resets:
                ui.label("수동 설정 초기화　" + " · ".join(resets)).classes("review-warning")
            if plan["added"] or plan["removed"]:
                ui.label(f"수동 추가　{codes(plan['added'])}　·　수동 제외　{codes(plan['removed'])}")
            if plan["unavailable"]:
                ui.label("사용 불가 또는 미확인으로 유지할 수 없는 수동 옵션 · " + codes(plan["unavailable"])).classes("review-warning")
            keep = ui.checkbox("호환되는 수동 추가 · 제외 유지", value=True, on_change=lambda e: impact.refresh(e.value))\
                .mark("review-keep")
            keep.set_visibility(bool(plan["added"] or plan["removed"]))
            impact(True)
            reason = ui.input("선정 사유 (선택 · 현재 세션에만 표시)").props("dense maxlength=250").classes("w-full").mark("review-reason")
            with ui.row().classes("w-full justify-end"):
                ui.button("취소", on_click=self.popup.close).props(FLAT).mark("review-cancel")
                ui.button("선정 적용", on_click=apply).props(PRIMARY).mark("review-apply")
        self.popup.open()

    def undo(self) -> None:
        if not self.current():
            return
        line = self.active["id"]
        try:
            self.session.undo_selection(line, self.revision)
        except OSError as err:
            ui.notify(f"배치 저장 실패 — 취소 전 상태 유지 · {err}", type="negative")
            return
        except ValueError as err:
            ui.notify(str(err), type="warning")
            return
        self.committed(line)

    def committed(self, line: str) -> None:
        self.revision = self.session.batch_revision
        self.refresh()
        self.rows = self.session.review_lines()
        self.goto(next(r for r in self.rows if r["id"] == line))

    def checklist(self) -> None:
        if not self.current():
            return
        with reopened(self.popup), ui.card().classes("review-popup"):
            ui.label("견적 전 점검").classes("text-h6")
            ui.label("현재 적용된 선정 기준 · 미리보기 제외").classes(SUB)
            ui.label("　·　".join(f"{label} {sum(r[key] for r in self.rows)}줄" for key, label in (
                ("technical", "기술 · 입력 확인"), ("price_missing", "단가 미확인"), ("quantity_missing", "수량 누락")
            ))).classes("text-weight-bold")
            if blocked := self.session.quotation_blocked():
                ui.label("견적서 생성 불가 · " + blocked).classes("text-negative")
            else:
                for note in self.session.quotation_notes():
                    ui.label(note).classes("text-negative")
                if not any(r["attention"] for r in self.rows):
                    ui.label("추가 확인 항목 없음")
            for r in self.rows:
                if r["attention"]:
                    with ui.row().classes(ROW):
                        ui.label(f"#{r['id']}  {r['tag'] or ''}").classes("text-weight-bold")
                        status(r)
                        ui.label(" · ".join([*r["warnings"], *r["notes"]])).classes("col")
                        ui.button("검토", on_click=lambda _, row=r: self.goto(row)).props(FLAT).mark(f"check-{r['id']}")
            ui.button("닫기", on_click=self.popup.close).props(FLAT)
        self.popup.open()
