"""Batch settings(기본 설정)의 고를 거리 · 폼 ↔ Settings 바꾸기 (화면은 묶기만 한다).

AX2009 RQM General 탭(docs/rqm.md) + SST Inputs 패널(docs/sst.md). 폼은 화면 위젯이 그대로 묶는 평평한 dict다.
"""

from __future__ import annotations

from typing import Any

from sizing.domain.catalog import Catalog
from sizing.domain.configuration import OptionCatalog, option_title
from sizing.domain.requirement import DUTIES, InputError, SafetyFactor, Settings, Units, number_of, setting_input
from sizing.domain.units import CHOICES

TURNS = ("Part", "Multi", "Linear")  # 안전율 표의 차례(RQM) — 값은 requirement.TURN_TYPES와 같다(시험이 본다)
CARD_GROUPS = ("control", "signal", "fieldbus")  # Control type 카드로 고르는 옵션 묶음
HEADER_KEYS = ("quote_number", "revision", "customer", "description", "assignee")
AUTO = "자동"


def choices(catalog: Catalog | None, options: OptionCatalog | None, settings: Settings) -> dict[str, Any]:
    """고를 거리: 전압(고른 계열이 받는 것) · 옵션 카드 · 출력 플랜지 · 계열 · 기어 계열 · 단위(입력 양식과 같은 목록)."""
    return {
        "units": {kind: list(names) for kind, names in CHOICES.items()},
        "voltages": catalog.voltages(settings.actuator_ranges or catalog.default_ranges()) if catalog else [],
        "option_cards": {o.code: option_title(o.code, o.name) for o in options.options.values() if o.group in CARD_GROUPS}
        if options else {},
        "flanges": [""] + catalog.output_flanges() if catalog else [""],
        "ranges": list(catalog.ranges) if catalog else [],
        "gearbox_ranges": sorted({g.series for g in catalog.gearboxes.values() if g.series}) if catalog else [],
    }


def form_of(settings: Settings, header: dict[str, Any]) -> tuple[dict[str, Any], dict[tuple[str, str], dict]]:
    """Settings · 견적 머리말 → (폼, 안전율 표 {(turn, duty): {seating, modulating, included}})."""
    s, h = settings, header
    form = {
        **{k: h.get(k) or "" for k in HEADER_KEYS},
        "turn_type": s.turn_type, "duty": s.duty, "phase": s.phase, "frequency_hz": s.frequency_hz, "voltage_v": s.voltage_v,
        "min_starts_per_hour": s.min_starts_per_hour, "enclosure_type": s.enclosure_type, "option_cards": list(s.option_cards),
        "coupling_type": s.coupling_type or AUTO, "output_flange": s.output_flange or "",
        "tol_min": s.stroke_time_tolerance_min_pct, "tol_max": s.stroke_time_tolerance_max_pct, "max_rim_pull": _rim_shown(s),
        "actuator_ranges": list(s.actuator_ranges), "gearbox_ranges": list(s.gearbox_ranges), "requires_gearbox": s.requires_gearbox,
        "match_torque_only": s.match_torque_only, "allow_adaption": s.allow_adaption,
        "u_length": s.units.length, "u_mass": s.units.mass, "u_force": s.units.force, "u_rim": s.units.rim_pull, "u_torque": s.units.torque,
    }
    sf = {(t, d): {"seating": s.safety_for(t, d).seating_pct, "modulating": s.safety_for(t, d).modulating_pct,
                   "included": s.safety_for(t, d).included_pct} for t in TURNS for d in DUTIES}
    return form, sf


def _rim_shown(s: Settings) -> float | None:
    """Max. rim pull 칸에 보이는 값 — Batch 림풀 단위(N · kgf · lbf)로 바꿔 반올림한 값. 저장은 N이다."""
    return s.units.rounded("rim_pull", s.max_rim_pull_n, 3)


def _rim_pull(base: Settings, value: Any, units: Units) -> float | None:
    """Max. rim pull 칸(Batch 림풀 단위) → N. 칸의 숫자를 고치지 않았으면 저장된 값 그대로다 — 보인 값은 반올림한 것이라
    다시 읽으면 값이 조금 달라진다. 단위만 바꿨으면 같은 힘을 새 단위로 보인다(밸브 값 칸과 같다)."""
    typed = _optional(f"Max. rim pull ({units.label('rim_pull')})", value)
    return base.max_rim_pull_n if typed == _rim_shown(base) else units.read("rim_pull", typed)


def _required(name: str, label: str, value: Any) -> float:
    """폼의 꼭 있어야 하는 숫자 칸 — 비우면 0이 되지 않고 InputError(화면이 그 칸 이름으로 알린다)."""
    if value in (None, ""):
        raise InputError(label, "비어 있다 — 숫자를 넣는다")
    try:
        return setting_input(name, value)
    except InputError as err:
        raise InputError(label, err.reason) from None


def _optional(label: str, value: Any, name: str | None = None) -> float | None:
    """폼의 비워도 되는 숫자 칸 — 빈 칸은 None(미확인 · 보지 않는다), 음수는 InputError."""
    if value in (None, ""):
        return None
    try:
        n = setting_input(name, value) if name else number_of(value)
    except InputError as err:
        raise InputError(label, err.reason) from None
    except ValueError as err:
        raise InputError(label, f"{err} ({value!r})") from None
    if n < 0:
        raise InputError(label, f"0 이상이어야 한다 ({value!r})")
    return n


def settings_of(base: Settings, form: dict[str, Any], sf: dict[tuple[str, str], dict]) -> tuple[Settings, dict[str, Any]]:
    """폼 → (Settings, 견적 머리말 — 고객도 여기 있다). 안전율 칸이 모두 빈 줄은 넣지 않는다(기본값).
    숫자 칸은 격자 칸 · 엑셀과 같은 검증(setting_input)을 지난다 — 빈 Tol. % · 음수는 InputError(말없이 0이 되지 않는다)."""
    units = Units(form["u_length"], form["u_mass"], form["u_force"], form["u_rim"], form["u_torque"])
    safety = {k: SafetyFactor(*(_optional(f"Safety factor {k[0]} · {k[1]} {name}", v[name])
                                for name in ("seating", "modulating", "included")))
              for k, v in sf.items() if any(x not in (None, "") for x in v.values())}
    settings = base.with_(
        turn_type=form["turn_type"], duty=form["duty"], phase=form["phase"], frequency_hz=form["frequency_hz"],
        voltage_v=_optional("Voltage (V)", form["voltage_v"], "voltage_v"),
        min_starts_per_hour=_optional("Starts / hour", form["min_starts_per_hour"], "min_starts_per_hour"),
        enclosure_type=form["enclosure_type"],
        option_cards=tuple(form["option_cards"] or ()), coupling_type=None if form["coupling_type"] == AUTO else form["coupling_type"],
        output_flange=form["output_flange"] or None,
        stroke_time_tolerance_min_pct=_required("stroke_time_tolerance_min_pct", "Tol. − %", form["tol_min"]),
        stroke_time_tolerance_max_pct=_required("stroke_time_tolerance_max_pct", "Tol. + %", form["tol_max"]),
        max_rim_pull_n=_rim_pull(base, form["max_rim_pull"], units),
        actuator_ranges=tuple(form["actuator_ranges"] or ()), gearbox_ranges=tuple(form["gearbox_ranges"] or ()),
        requires_gearbox=form["requires_gearbox"],
        match_torque_only=bool(form["match_torque_only"]), allow_adaption=bool(form["allow_adaption"]),
        safety=safety, units=units,
    )
    return settings, {k: form[k] or None for k in HEADER_KEYS}
