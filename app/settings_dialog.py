"""Batch settings — AX2009 RQM General 탭(docs/rqm.md) + SST Inputs 기본값. 모든 줄이 물려받는 기본값이다.
화면에는 문서 이름 · 쪽수를 적지 않는다(근거는 엔진 docstring에 있다).

줄마다 다른 값은 Batch 격자 칸 · 줄의 Input 탭에서 덮어쓴다(굵게). 폼 ↔ Settings 바꾸기는 서비스가 한다(sizing/service/forms.py).
설명은 문단으로 적지 않고 그 칸의 툴팁으로 둔다.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

from nicegui import ui

from app.parts import reopened
from sizing.service import DUTIES, TURNS, SizingSession

UNITS = (("u_length", "Length", "length"), ("u_mass", "Mass", "mass"), ("u_force", "Force", "force"),
         ("u_rim", "Rim pull", "rim_pull"), ("u_torque", "Torque", "torque"))  # (폼 칸, 이름, 단위 종류) — 고를 거리는 서비스가 준다
HEADER = (("quote_number", "Batch reference number (Quote Number)"), ("revision", "Revision #"),
          ("customer", "Customer (고객 배수에 사용)"), ("description", "Description"), ("assignee", "Assignee"))


def _with(options: list[Any], stored: Any) -> list[Any]:
    """고를 거리 + 저장된 값. 저장된 값이 목록에 없으면(엑셀에서 온 단위 이름 kgm, 고른 계열의 목록에 없는 전압, 원본에서
    사라진 플랜지) 고르는 칸이 그 값을 비워 버리고 [Apply]가 빈 값을 저장한다 — 목록에 더해 그대로 보인다."""
    return list(options) if stored in (None, "") or stored in options else [*options, stored]


def open_settings(popup: ui.dialog, session: SizingSession, applied: Callable[[], None], current: Callable[[], bool]) -> None:
    """popup = 페이지의 대화창(하나) — 열 때마다 지금 설정으로 새로 채운다."""
    form, sf = session.settings_form()
    choices = session.settings_choices()
    before = session.settings

    with reopened(popup) as dialog, ui.card().classes("w-[72rem] max-w-full"):
        ui.label("Batch settings — defaults for every line").classes("text-h6")
        with ui.row().classes("w-full items-start no-wrap q-gutter-md"):
            with ui.column().classes("w-72"):
                ui.label("Batch").classes("panel-title")
                for key, label in HEADER:
                    ui.input(label).bind_value(form, key).props("dense").classes("w-full")
                ui.label("Units").classes("panel-title q-mt-md")
                for key, label, kind in UNITS:
                    ui.select(_with(choices["units"][kind], form[key]), label=label).bind_value(form, key)\
                        .props("dense").classes("w-full")
            with ui.column().classes("w-80"):
                ui.label("Default values (RQM General)").classes("panel-title")
                ui.select(list(TURNS), label="Turn type").bind_value(form, "turn_type").props("dense").classes("w-full")\
                    .tooltip("Multi = direct or with a bevel gearbox (gate · globe), Part = with a worm gearbox (butterfly · ball)")
                ui.select(list(DUTIES), label="Duty").bind_value(form, "duty").props("dense").classes("w-full")
                with ui.row().classes("w-full no-wrap"):
                    ui.select(["3", "1"], label="Phase").bind_value(form, "phase").props("dense").classes("col")
                    ui.select(["50", "60"], label="Frequency (Hz)").bind_value(form, "frequency_hz").props("dense").classes("col")
                    ui.select(_with(choices["voltages"] or [380.0], form["voltage_v"]), label="Voltage (V)", new_value_mode="add-unique")\
                        .bind_value(form, "voltage_v").props("dense").classes("col")
                ui.number("Starts / hour (비우면 확인하지 않음)").bind_value(form, "min_starts_per_hour").props("dense").classes("w-full")
                ui.select(["Watertight", "Explosionproof"], label="Enclosure type").bind_value(form, "enclosure_type")\
                    .props("dense").classes("w-full")
                ui.select(choices["option_cards"], label="Control type", multiple=True).bind_value(form, "option_cards")\
                    .props("dense use-chips").classes("w-full")
                ui.select(["자동", "thrust", "non-thrust"], label="Coupling type (자동 = 추력이 있으면 thrust)")\
                    .bind_value(form, "coupling_type").props("dense").classes("w-full")
                ui.select(_with(choices["flanges"], form["output_flange"]), label="Flange (비우면 All)")\
                    .bind_value(form, "output_flange").props("dense").classes("w-full")
                ui.number().bind_value(form, "max_rim_pull").props("dense").classes("w-full")\
                    .bind_label_from(form, "u_rim", lambda unit: f"Max. rim pull ({unit})")  # Batch 림풀 단위로 받고 보인다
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
                    ui.label(f"{name}: 값이 아직 없어 선택해도 후보 없음 — {why}").classes("text-caption text-warning")
                ui.select(choices["gearbox_ranges"], label="Gearbox ranges (비우면 All)", multiple=True)\
                    .bind_value(form, "gearbox_ranges").props("dense use-chips").classes("w-full")
                ui.select(["Any", "Yes", "No"], label="Requires gearbox").bind_value(form, "requires_gearbox")\
                    .props("dense").classes("w-full")\
                    .tooltip("Any = direct first, gearbox combinations as alternatives · Yes = gearbox only · No = direct only")

        ui.label("Safety factors (%)").classes("panel-title q-mt-md")\
            .tooltip("Included % = a safety factor already inside the valve values. "
                     "Sizing value = valve value × (1 + Seating or Modulating %) ÷ (1 + Included %). Blank = 0.")
        with ui.grid(columns=5).classes("items-center gap-x-4 gap-y-0"):
            for head in ("Turn type", "Duty", "Seating %", "Modulating %", "Included %"):
                ui.label(head).classes("text-weight-medium")
            for t in TURNS:
                for d in DUTIES:
                    ui.label(t)
                    ui.label(d)
                    for key in ("seating", "modulating", "included"):
                        ui.number().bind_value(sf[(t, d)], key).props("dense").classes("w-24")

        def apply() -> None:
            if not current():
                return
            try:
                session.apply_settings_form(form, sf)
            except ValueError as err:  # 틀린 칸(빈 Tol. % · 음수 …) — 대화창을 닫지 않고 그 칸을 알린다
                ui.notify(str(err), type="negative")
                return
            dialog.close()
            applied()
            cleared = session.settings != before  # 설정이 그대로면(머리말만 고쳤으면) 결과도 그대로다
            ui.notify("Batch settings applied" + (" — press Match again" if cleared else ""), type="positive")

        with ui.row().classes("w-full justify-end q-mt-md"):
            ui.button("Cancel", on_click=dialog.close).props("flat no-caps")
            ui.button("Apply", icon="check", on_click=apply).props("no-caps").mark("apply-settings")
    dialog.open()
