"""Batch settings — AX2009 RQM General 탭(docs/rqm.md) + SST Inputs 기본값. 모든 줄이 물려받는 기본값이다.

줄마다 다른 값은 Batch 격자 칸에서 덮어쓴다(굵게). 폼 ↔ Settings 바꾸기는 서비스가 한다(sizing/service/forms.py).
"""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import DUTIES, TURNS, SizingSession

UNITS = (("u_length", "Length", ["mm", "in"]), ("u_mass", "Mass", ["kg", "lb"]), ("u_force", "Force", ["kN", "kgf", "lbf"]),
         ("u_rim", "Rim pull", ["N", "kgf", "lbf"]), ("u_torque", "Torque", ["Nm", "kgf.m", "lbf.ft"]))
HEADER = (("quote_number", "Batch reference number (Quote Number)"), ("revision", "Revision #"),
          ("customer", "Customer (고객 배수에 쓴다)"), ("description", "Description"), ("assignee", "Assignee"))


def open_settings(session: SizingSession, applied: Callable[[], None]) -> None:
    form, sf = session.settings_form()
    choices = session.settings_choices()

    with ui.dialog().props("maximized=false") as dialog, ui.card().classes("w-[72rem] max-w-full"):
        ui.label("Batch settings").classes("text-h6")
        ui.label("모든 줄의 기본값이다. 줄마다 다른 값은 Batch 격자 칸에서 덮어쓴다(굵게 보인다). "
                 "적용하면 모든 줄의 결과를 지운다 — [Match]를 다시 누른다.")\
            .classes("text-caption text-grey-7")
        with ui.row().classes("w-full items-start no-wrap q-gutter-md"):
            with ui.column().classes("w-72"):
                ui.label("Batch").classes("panel-title")
                for key, label in HEADER:
                    ui.input(label).bind_value(form, key).props("dense").classes("w-full")
                ui.label("Units (Batch 파일 · 데이터시트)").classes("panel-title q-mt-md")
                for key, label, opts in UNITS:
                    ui.select(opts, label=label).bind_value(form, key).props("dense").classes("w-full")
            with ui.column().classes("w-80"):
                ui.label("Default values (RQM General)").classes("panel-title")
                ui.select(list(TURNS), label="Turn type").bind_value(form, "turn_type").props("dense").classes("w-full")
                ui.label("Multi = MA·MS 직결 또는 + 베벨기어 (게이트 · 글로브), Part = MA·MS + 웜기어 (버터플라이 · 볼)")\
                    .classes("text-caption text-grey-7")
                ui.select(list(DUTIES), label="Duty").bind_value(form, "duty").props("dense").classes("w-full")
                with ui.row().classes("w-full no-wrap"):
                    ui.select(["3", "1"], label="Phase").bind_value(form, "phase").props("dense").classes("col")
                    ui.select(["50", "60"], label="Frequency (Hz)").bind_value(form, "frequency_hz").props("dense").classes("col")
                    ui.select(choices["voltages"] or [380.0], label="Voltage (V)", new_value_mode="add-unique")\
                        .bind_value(form, "voltage_v").props("dense").classes("col")
                ui.number("Starts / hour (비우면 보지 않는다)").bind_value(form, "min_starts_per_hour").props("dense").classes("w-full")
                ui.select(["Watertight", "Explosionproof"], label="Enclosure type").bind_value(form, "enclosure_type")\
                    .props("dense").classes("w-full")
                ui.select(choices["option_cards"], label="Control type", multiple=True).bind_value(form, "option_cards")\
                    .props("dense use-chips").classes("w-full")
                ui.select(["자동", "thrust", "non-thrust"], label="Coupling type (자동 = 추력이 있으면 thrust)")\
                    .bind_value(form, "coupling_type").props("dense").classes("w-full")
                ui.select(choices["flanges"], label="Flange (비우면 All)").bind_value(form, "output_flange").props("dense").classes("w-full")
                ui.number("Max. rim pull (N)").bind_value(form, "max_rim_pull_n").props("dense").classes("w-full")
            with ui.column().classes("w-80"):
                ui.label("Stroke time tolerance · Sizing parameters").classes("panel-title")
                with ui.row().classes("w-full no-wrap"):
                    ui.number("Tol. − %").bind_value(form, "tol_min").props("dense").classes("col")
                    ui.number("Tol. + %").bind_value(form, "tol_max").props("dense").classes("col")
                ui.switch("Match torque only").bind_value(form, "match_torque_only")
                ui.switch("Adaption allowed").bind_value(form, "allow_adaption")
                ui.label("Available actuators · gearboxes").classes("panel-title q-mt-md")
                ui.select(choices["ranges"], label="Actuator ranges", multiple=True).bind_value(form, "actuator_ranges")\
                    .props("dense use-chips").classes("w-full")
                for name, why in session.ranges_without_values():
                    ui.label(f"{name}: 값이 아직 없어 골라도 후보가 없다 — {why}").classes("text-caption text-warning")
                ui.select(choices["gearbox_ranges"], label="Gearbox ranges (비우면 All)", multiple=True)\
                    .bind_value(form, "gearbox_ranges").props("dense use-chips").classes("w-full")
                ui.select(["Any", "Yes", "No"], label="Requires gearbox").bind_value(form, "requires_gearbox")\
                    .props("dense").classes("w-full")
                ui.label("Any = 직결이 되면 직결을 먼저, 기어 조합은 그 뒤 대안 (ISG p.84) · Yes = 기어 조합만 · No = 직결만")\
                    .classes("text-caption text-grey-7")

        ui.label("Safety factors (%) — 지정된 경우에만 넣는다 (Inside Sales Guide p.54–55)").classes("panel-title q-mt-md")
        with ui.grid(columns=5).classes("items-center gap-x-4 gap-y-0"):
            for head in ("Turn type", "Duty", "Seating %", "Modulating %", "Included %"):
                ui.label(head).classes("text-weight-medium")
            for t in TURNS:
                for d in DUTIES:
                    ui.label(t)
                    ui.label(d)
                    for key in ("seating", "modulating", "included"):
                        ui.number().bind_value(sf[(t, d)], key).props("dense").classes("w-24")
        ui.label("Included % = 밸브 토크 · 추력에 이미 들어 있는 SF다. 두 SF를 겹치지 않는다: 요구 = max(밸브 값, "
                 "밸브 값 ÷ (1 + Included %) × (1 + Seating %)) (p.55). 비우면 0이다.").classes("text-caption text-grey-7")

        def apply() -> None:
            session.apply_settings_form(form, sf)
            dialog.close()
            applied()
            ui.notify("Batch settings applied — [Match]를 다시 누른다", type="positive")

        with ui.row().classes("w-full justify-end q-mt-md"):
            ui.button("Cancel", on_click=dialog.close).props("flat no-caps")
            ui.button("Apply", icon="check", on_click=apply).props("no-caps").mark("apply-settings")
    dialog.open()
