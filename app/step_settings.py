"""1 기본 설정 — AX2009 RQM General 탭(docs/rqm.md) + SST Inputs 패널(docs/sst.md). 새 줄의 기본값이다."""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import SafetyFactor, SizingSession, Units

TURNS = ("Part", "Multi", "Linear")
DUTIES = ("Isolating", "Modulating")


def page(session: SizingSession, refresh_steps: Callable[[], None]) -> None:
    s = session.settings
    cat = session.catalog
    supplies = sorted({sup.voltage_v for r in s.actuator_ranges for sup in cat.supplies_for(r)}) if cat else []
    option_names = {o.code: f"{o.code} — {o.name_ko}" for o in cat.options.values()
                    if o.group in ("control", "signal", "fieldbus")} if cat else {}
    flanges = [""] + sorted({f for a in cat.actuators.values() for f in a.flanges}) if cat else [""]
    header = dict(session.project.header)
    form = {
        "quote_number": header.get("quote_number") or "", "revision": header.get("revision") or "",
        "customer": header.get("customer") or session.project.customer or "", "description": header.get("description") or "",
        "assignee": header.get("assignee") or "",
        "turn_type": s.turn_type, "duty": s.duty, "phase": s.phase, "frequency_hz": s.frequency_hz, "voltage_v": s.voltage_v,
        "min_starts_per_hour": s.min_starts_per_hour, "enclosure_type": s.enclosure_type, "option_cards": list(s.option_cards),
        "coupling_type": s.coupling_type or "자동", "output_flange": s.output_flange or "",
        "tol_min": s.stroke_time_tolerance_min_pct, "tol_max": s.stroke_time_tolerance_max_pct, "max_rim_pull_n": s.max_rim_pull_n,
        "actuator_ranges": list(s.actuator_ranges), "gearbox_ranges": list(s.gearbox_ranges), "requires_gearbox": s.requires_gearbox,
        "match_torque_only": s.match_torque_only, "allow_adaption": s.allow_adaption,
        "u_length": s.units.length, "u_mass": s.units.mass, "u_force": s.units.force, "u_rim": s.units.rim_pull, "u_torque": s.units.torque,
    }
    sf = {(t, d): {"seating": s.safety_for(t, d).seating_pct, "modulating": s.safety_for(t, d).modulating_pct,
                   "included": s.safety_for(t, d).included_pct} for t in TURNS for d in DUTIES}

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
            ranges = list(cat.ranges) if cat else ["MA"]
            ui.select(ranges, label="Actuator ranges", multiple=True).bind_value(form, "actuator_ranges").classes("w-full")
            for r, why in session.ranges_without_values():
                ui.label(f"{r}: 값이 아직 없어 골라도 후보가 없다 — {why}").classes("text-caption text-warning")
            series = sorted({g.series for g in cat.gearboxes.values() if g.series}) if cat else []
            ui.select(series, label="Gearbox ranges (비우면 모두)", multiple=True).bind_value(form, "gearbox_ranges").classes("w-full")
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
        units = Units(form["u_length"], form["u_mass"], form["u_force"], form["u_rim"], form["u_torque"])
        safety = {k: SafetyFactor(v["seating"], v["modulating"], v["included"]) for k, v in sf.items()
                  if any(x not in (None, "") for x in v.values())}
        new = s.with_(
            turn_type=form["turn_type"], duty=form["duty"], phase=form["phase"], frequency_hz=form["frequency_hz"],
            voltage_v=float(form["voltage_v"]) if form["voltage_v"] not in (None, "") else None,
            min_starts_per_hour=form["min_starts_per_hour"], enclosure_type=form["enclosure_type"],
            option_cards=tuple(form["option_cards"] or ()), coupling_type=None if form["coupling_type"] == "자동" else form["coupling_type"],
            output_flange=form["output_flange"] or None, stroke_time_tolerance_min_pct=float(form["tol_min"] or 0),
            stroke_time_tolerance_max_pct=float(form["tol_max"] or 0), max_rim_pull_n=form["max_rim_pull_n"],
            actuator_ranges=tuple(form["actuator_ranges"] or ()), gearbox_ranges=tuple(form["gearbox_ranges"] or ()),
            requires_gearbox=form["requires_gearbox"],
            match_torque_only=bool(form["match_torque_only"]), allow_adaption=bool(form["allow_adaption"]),
            safety=safety, units=units,
        )
        head = {k: form[k] or None for k in ("quote_number", "revision", "customer", "description", "assignee")}
        session.apply_settings(new, head, form["customer"] or None)
        session.save()
        refresh_steps()
        ui.notify("기본 설정을 적용했다", type="positive")

    with ui.row().classes("q-mt-md"):
        ui.button("적용", icon="check", on_click=apply)
        ui.button("다음: 밸브 데이터", icon="arrow_forward", on_click=lambda: ui.navigate.to("/valves")).props("flat")
