"""4 구성 → 최종 모델 — SST Product options 패널 + NOAH 옵션. 깡통 모델 + 옵션 → NOAH 품명 · 원가 · 제안가."""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import SizingSession

AVAIL = {"Y": "가능", "N": "불가"}


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    ids = [ln.line_id for ln in session.project.lines if session.chosen(ln.line_id)]
    state = {"line": ids[0] if ids else None}
    if not ids:
        ui.label("고른 깡통 모델이 없다 — 3단계에서 계산한다.").classes("text-grey-7")
        return

    @ui.refreshable
    def panel() -> None:
        line_id = state["line"]
        m = session.chosen(line_id)
        ui.label(f"깡통 모델: {m.label} — {m.status}").classes("text-h6")
        chosen = session.selected_options(line_id)
        with ui.row().classes("w-full items-start q-gutter-md"):
            with ui.card().classes("w-96"):
                ui.label("옵션").classes("text-subtitle1")
                for c in session.option_choices(line_id):
                    avail = AVAIL.get(c.available, "미확인")
                    disabled = c.available == "N" or (c.blocked_by is not None and c.code not in chosen)
                    box = ui.checkbox(f"{c.code} — {c.name} ({avail})", value=c.code in chosen,
                                      on_change=lambda e, code=c.code: toggle(code, e.value))
                    if disabled:
                        box.disable()
                    hint = "; ".join(x for x in (c.note, c.blocked_by) if x)
                    if hint:
                        ui.label(hint).classes("text-caption text-grey-7 q-ml-lg")
                hw = session.handwheel_choices(line_id)
                if hw:
                    ui.select(hw, value=session.project.handwheels.get(line_id), label="수동 핸들 (비우면 표준 사이드)",
                              clearable=True, on_change=lambda e: set_hw(e.value)).classes("w-full q-mt-md")
            with ui.card().classes("w-[36rem]"):
                f = session.final(line_id)
                ui.label("최종 모델").classes("text-subtitle1")
                ui.label(f.name).classes("text-h6 text-teal-9")
                for p in f.problems:
                    ui.label(p).classes("text-warning text-caption")
                prop = session.proposal(line_id)
                rows = [{"item": x["item"], "price": f"{x['price']:,.0f}" if x["price"] is not None else "미확인",
                         "source": x["source"] or x["note"]} for x in prop["lines"]]
                ui.table(columns=[{"name": k, "label": l, "field": k, "align": "left"} for k, l in
                                  (("item", "항목"), ("price", "원가 (원)"), ("source", "출처"))], rows=rows).props("dense flat")
                total = prop["total"]
                ui.label(f"원가 합계: {total:,.0f}원" if total is not None else "원가 합계: 미확인 (빈 가격이 있다)")
                if prop["multiplier"] is not None:
                    ui.label(f"고객 배수 {prop['multiplier']} ({prop['multiplier_from']})")
                if prop["proposal"] is not None:
                    ui.label(f"제안가: {prop['proposal']:,}원").classes("text-subtitle1")
                    if prop.get("amount") is not None and prop.get("quantity") not in (None, 1, 1.0):
                        ui.label(f"수량 {prop['quantity']:g} × 제안가 = 금액 {prop['amount']:,}원").classes("text-subtitle2")

    def toggle(code: str, on: bool) -> None:
        current = session.selected_options(state["line"])
        current = current | {code} if on else current - {code}
        session.set_options(state["line"], current)
        panel.refresh()

    def set_hw(value) -> None:
        session.set_handwheel(state["line"], value)
        panel.refresh()

    def to_all() -> None:
        session.apply_options_to_all(session.selected_options(state["line"]))
        ui.notify("이 옵션을 모든 줄에 적용했다")

    def confirm() -> None:
        session.mark_done("configure")
        refresh_steps()
        ui.notify("구성을 확정했다", type="positive")

    def select_line(e) -> None:
        state["line"] = e.value
        panel.refresh()

    with ui.row().classes("items-center"):
        ui.select(ids, value=state["line"], label="줄", on_change=select_line).classes("w-40")
        ui.button("이 옵션을 모든 줄에", icon="content_copy", on_click=to_all).props("outline")
        ui.button("구성 확정", icon="check", on_click=confirm)
        ui.button("다음: 데이터시트", icon="arrow_forward", on_click=lambda: ui.navigate.to("/datasheet")).props("flat")
    panel()
