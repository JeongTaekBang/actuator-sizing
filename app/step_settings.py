"""1 기본 설정 — AX2009 RQM General 탭(docs/rqm.md) + SST Inputs 패널(docs/sst.md). 새 줄의 기본값이다."""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import DUTIES, TURNS, SizingSession


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    form, sf = session.settings_form()          # 폼 ↔ Settings 바꾸기는 서비스가 한다 (sizing/service/forms.py)
    choices = session.settings_choices()
    supplies, option_names, flanges = choices["voltages"], choices["option_cards"], choices["flanges"]

    with ui.row().classes("w-full items-start q-gutter-md"):
        with ui.card().classes("w-80"):
            ui.label("견적 머리말").classes("text-subtitle1")
            for k, label in (("quote_number", "Quote Number"), ("revision", "Revision #"), ("customer", "Customer (고객 배수에 쓴다)"),
                             ("description", "Description"), ("assignee", "Assignee")):
                ui.input(label).bind_value(form, k).classes("w-full")
            ui.label("단위").classes("text-subtitle1 q-mt-md")
            for k, label, opts in (("u_length", "Length", ["mm", "in"]), ("u_mass", "Mass", ["kg", "lb"]),
                                   ("u_force", "Force", ["kN", "kgf", "lbf"]), ("u_rim", "Rim pull", ["N", "kgf", "lbf"]),
                                   ("u_torque", "Torque", ["Nm", "kgf.m", "lbf.ft"])):
                ui.select(opts, label=label).bind_value(form, k).classes("w-full")
        with ui.card().classes("w-96"):
            ui.label("새 줄 기본값 (RQM Default values)").classes("text-subtitle1")
            ui.select(list(TURNS), label="Actuator type (Turn type)").bind_value(form, "turn_type").classes("w-full")
            ui.label("Multi = MA·MS 직결 또는 + 삼보 베벨기어 (게이트·글로브), Part = MA·MS + 삼보 웜기어 (버터플라이·볼)"
                     ).classes("text-caption text-grey-7")
            ui.select(list(DUTIES), label="Valve duty").bind_value(form, "duty").classes("w-full")
            with ui.row():
                ui.select(["3", "1"], label="Phase").bind_value(form, "phase").classes("w-24")
                ui.select(["50", "60"], label="Frequency (Hz)").bind_value(form, "frequency_hz").classes("w-28")
                ui.select(supplies or [380.0], label="Voltage (V)", new_value_mode="add-unique").bind_value(form, "voltage_v").classes("w-28")
            ui.number("Number of starts (/h, 비우면 보지 않는다)").bind_value(form, "min_starts_per_hour").classes("w-full")
            ui.select(["Watertight", "Explosionproof"], label="Enclosure").bind_value(form, "enclosure_type").classes("w-full")
            ui.select(option_names, label="Control type (옵션 카드)", multiple=True).bind_value(form, "option_cards").classes("w-full")
            ui.select(["자동", "thrust", "non-thrust"], label="Coupling type (자동 = 추력이 있으면 thrust)").bind_value(form, "coupling_type").classes("w-full")
            ui.select(flanges, label="Output flange (비우면 All)").bind_value(form, "output_flange").classes("w-full")
            ui.number("Max. Rim pull (N)").bind_value(form, "max_rim_pull_n").classes("w-full")
        with ui.card().classes("w-80"):
            ui.label("Tolerance · Sizing parameters").classes("text-subtitle1")
            ui.number("Stroke time tolerance %−").bind_value(form, "tol_min").classes("w-full")
            ui.number("Stroke time tolerance %+").bind_value(form, "tol_max").classes("w-full")
            ui.switch("Match torque only").bind_value(form, "match_torque_only")
            ui.switch("Adaption allowed").bind_value(form, "allow_adaption")
            ui.label("Actuator · Gearbox selection").classes("text-subtitle1 q-mt-md")
            ui.select(choices["ranges"], label="Actuator ranges", multiple=True).bind_value(form, "actuator_ranges").classes("w-full")
            for r, why in session.ranges_without_values():
                ui.label(f"{r}: 값이 아직 없어 골라도 후보가 없다 — {why}").classes("text-caption text-warning")
            ui.select(choices["gearbox_ranges"], label="Gearbox ranges (비우면 모두)", multiple=True).bind_value(form, "gearbox_ranges").classes("w-full")
            ui.select(["Any", "Yes", "No"], label="Requires gearbox").bind_value(form, "requires_gearbox").classes("w-full")
            ui.label("Any = 직결이 되면 직결을 먼저, 기어 조합은 그 뒤 대안으로 (ISG p.84) · Yes = 기어 조합만 · No = 직결만. "
                     "줄마다 2단계 격자에서 바꿀 수 있다").classes("text-caption text-grey-7")

    with ui.card().classes("w-full q-mt-md"):
        ui.label("Safety factors (%) — 지정된 경우에만 넣는다 (Inside Sales Guide p.54–55)").classes("text-subtitle1")
        with ui.grid(columns=5).classes("items-center"):
            for h in ("Actuator type", "Valve duty", "Seating %", "Modulating %", "Included %"):
                ui.label(h).classes("text-weight-medium")
            for t in TURNS:
                for d in DUTIES:
                    ui.label(t)
                    ui.label(d)
                    for k in ("seating", "modulating", "included"):
                        ui.number().bind_value(sf[(t, d)], k).props("dense").classes("w-28")
        ui.label("Included % = 밸브 토크 · 추력에 이미 들어 있는 SF다. 두 SF를 겹치지 않는다: "
                 "요구 = max(밸브 값, 밸브 값 ÷ (1 + Included %) × (1 + Seating %)) (p.55). 비우면 0이다. "
                 "추력이 있는 줄은 밸브메이커가 추력에도 넣었는지 ⚠로 묻는다.").classes("text-caption text-grey-7")

    def apply() -> None:
        session.apply_settings_form(form, sf)
        refresh_steps()
        ui.notify("기본 설정을 적용했다", type="positive")

    with ui.row().classes("q-mt-md"):
        ui.button("적용", icon="check", on_click=apply)
        ui.button("다음: 밸브 데이터", icon="arrow_forward", on_click=lambda: ui.navigate.to("/valves")).props("flat")
