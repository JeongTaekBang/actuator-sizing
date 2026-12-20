"""배치 화면의 내용 — Batch 격자 열 · 줄, 고른 줄의 입력 폼, Matched(대안) 줄, 성능 패널, 판정 · 계산 근거 (화면은 보이기만 한다).

열 이름 · 묶음 머리는 SST 배치 화면(docs/sst.md "화면 구조")을 따른다. 열 보기는 넷이다(Input · Result · All — 사용자 결정
2026-12-04, Warnings — 2026-12-08): 열의 종류(kind)가 보기를 정한다. Warnings 보기는 줄 × 경고 이름 표다(RQM Warnings 탭의 꼴 —
docs/rqm.md): 줄마다 눌러 보지 않고 전체 줄의 판정을 한 번에 본다. 라벨은 영어(SST/RQM)이고 판정 사유 · 계산 근거 문장만 한국어다(사용자 결정 2026-12-02).
토크 · 힘 · 길이 · 무게는 Batch 단위(Batch settings의 Units — 예: kgf·m · kgf)로 보인다(사용자 결정 2026-12-04). 단위는 열 머리에 적는다.
저장과 계산은 안쪽 단위(N·m · kN · mm · kg)다 — 여기서 보일 때만 바꾼다.
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from typing import Any

from sizing.domain.catalog import fmt
from sizing.domain.configuration import FinalModel
from sizing.domain.evaluation import WARNING_NAMES, CheckName, Evaluation, LineResult
from sizing.domain.pricing import Quote
from sizing.domain.requirement import Requirement, Settings, Units, ValveLine
from sizing.domain.status import Status, worst
from sizing.domain.values import NA
from sizing.output.content import SheetLine, match_row, output_values, range_name

NOT_SIZED = "Not sized"
NO_MATCH = "No match"
UNKNOWN = "—"  # 빈 칸 = 미확인

# 열 보기 — 보기마다 보이는 열의 종류. 줄 열(line)과 늘 보이는 열(key)은 모든 보기에 있다
VIEWS = ("Input", "Result", "Warnings", "All")
VIEW_KINDS = {"Input": ("valve", "input"), "Result": ("result",), "Warnings": ("warning",),
              "All": ("valve", "input", "result", "warning")}
INPUT_WARNING = "Input"  # Warnings 보기의 첫 열 — 입력에서 빠진 것(LineResult.input_issues). 판정 이름이 아니다

# 줄 상태 — 보이는 순서와 색조 (화면이 개수 칩의 색으로 쓴다)
LINE_STATUSES = ((Status.OK.text, "positive"), (Status.CHECK.text, "warning"), (Status.CLARIFY.text, "warning"),
                 (NO_MATCH, "negative"), (NOT_SIZED, "grey"))


TONES = dict(LINE_STATUSES)


def status_text(status: Status) -> str:
    return status.text


def status_counts(statuses: list[str]) -> list[dict[str, Any]]:
    """줄 상태별 개수 — 있는 상태만, LINE_STATUSES 순서로."""
    counts = Counter(statuses)
    return [{"status": s, "count": counts[s], "tone": tone} for s, tone in LINE_STATUSES if counts[s]]


@dataclass(frozen=True)
class GridColumn:
    """Batch 격자 열 하나. kind: line · valve(밸브 값 — Batch 표 A–V) · input(줄 설정 — Batch defaults를 물려받는다) ·
    result(결과 — SST처럼 회색) · warning(경고 이름 하나 — 칸은 판정 아이콘). editor: None(읽기만) · text · number · choice · list(여럿) · flag.
    quantity: 값의 종류(torque · force · length · mass) — 있으면 Batch 단위로 보이고 받으며, 머리에 그 단위를 적는다.
    key: 어느 보기에서나 왼쪽에 고정해 보인다. name: 묶음 머리 없이 쓰는 이름(입력 폼 · Columns 창) — 없으면 header."""

    field: str
    header: str
    group: str | None = None
    kind: str = "result"
    editor: str | None = None
    quantity: str | None = None
    key: bool = False
    name: str | None = None

    @property
    def pinned(self) -> bool:
        return self.kind == "line" or self.key

    def shown_in(self, view: str) -> bool:
        return self.pinned or self.kind in VIEW_KINDS[view]

    def title(self, units: Units) -> str:
        """열 머리 — 단위가 있는 열은 Batch 단위를 붙인다 (예: Torque (kgf·m))."""
        return self._with_unit(self.header, units)

    def full_name(self, units: Units) -> str:
        """묶음 머리 없이 쓰는 이름 (예: Seating torque (kgf·m))."""
        return self._with_unit(self.name or self.header, units)

    def _with_unit(self, text: str, units: Units) -> str:
        return f"{text} ({units.label(self.quantity)})" if self.quantity else text


def _valve(field: str, header: str, group: str | None = None, editor: str = "number", q: str | None = None,
           name: str | None = None, key: bool = False) -> GridColumn:
    return GridColumn(field, header, group, "valve", editor, q, key, name)


def _input(field: str, header: str, group: str | None = None, editor: str = "choice", name: str | None = None) -> GridColumn:
    return GridColumn(field, header, group, "input", editor, name=name)


def _result(field: str, header: str, group: str | None = None, q: str | None = None, key: bool = False) -> GridColumn:
    return GridColumn(field, header, group, "result", None, q, key)


def warning_field(name: str) -> str:
    """경고 열의 칸 이름 — 경고 이름을 소문자 · 밑줄로 (Low torque → w_low_torque)."""
    return "w_" + name.lower().replace(" ", "_")


# Warnings 보기의 열 — Input(입력에서 빠진 것) + 판정 이름마다 하나(WARNING_NAMES 차례)
WARNING_COLUMNS = tuple(GridColumn(warning_field(name), name, kind="warning") for name in (INPUT_WARNING, *WARNING_NAMES))


GRID_COLUMNS: tuple[GridColumn, ...] = (
    GridColumn("line_id", "Line ID", kind="line"),
    GridColumn("status", "Status", kind="line"),
    GridColumn("warnings", "Warnings", kind="line"),
    GridColumn("alternatives", "Alternatives", kind="line"),
    _valve("valve_tag", "Valve tag", editor="text", key=True),
    _result("matching_result", "Matching result", key=True),
    # 밸브 값 (SST Batch 표 A–V + 스템 칸 Stem pitch · Stem starts)
    _valve("quantity", "Quantity"),
    _valve("valve_type", "Type", "Valve", "text", name="Valve type"),
    _valve("valve_size", "Size", "Valve", "text", name="Valve size"),
    _valve("valve_class", "Class", "Valve", "text", name="Valve class"),
    _valve("seating_torque_nm", "Torque", "Seating", q="torque", name="Seating torque"),
    _valve("seating_thrust_kn", "Thrust", "Seating", q="force", name="Seating thrust"),
    _valve("modulating_torque_nm", "Torque", "Modulating", q="torque", name="Modulating torque"),
    _valve("modulating_thrust_kn", "Thrust", "Modulating", q="force", name="Modulating thrust"),
    _valve("mast_torque_nm", "Torque", "MAST", q="torque", name="MAST torque"),
    _valve("mast_thrust_kn", "Thrust", "MAST", q="force", name="MAST thrust"),
    _valve("coupling_type", "Type", "Coupling", "text", name="Coupling type"),
    _valve("coupling_dimension_mm", "Dimension", "Coupling", q="length", name="Coupling dimension"),
    _valve("number_of_turns", "Turns", "Stroke"),
    _valve("stroke_length_mm", "Length", "Stroke", q="length", name="Stroke length"),
    _valve("stroke_time_s", "Time (s)", "Stroke", name="Stroke time (s)"),
    _valve("stem_pitch_mm", "Pitch", "Stem", q="length", name="Stem pitch"),
    _valve("stem_starts", "Starts", "Stem", name="Stem starts"),
    _valve("sf_torque_pct", "Torque %", "Safety factors"),
    _valve("sf_modulating_torque_pct", "Mod. torque %", "Safety factors", name="Modulating torque %"),
    _valve("sf_thrust_pct", "Thrust %", "Safety factors"),
    _valve("sf_modulating_thrust_pct", "Mod. thrust %", "Safety factors", name="Modulating thrust %"),
    # 줄 설정 (LINE_INPUTS와 같은 순서) — 빈 칸이면 Batch defaults를 물려받는다
    _input("turn_type", "Turn type"),
    _input("duty", "Duty"),
    _input("phase", "Phase", "Power supply"),
    _input("voltage_v", "Voltage (V)", "Power supply", "number"),
    _input("frequency_hz", "Frequency (Hz)", "Power supply"),
    _input("min_starts_per_hour", "Starts / hour", editor="number"),
    _input("enclosure_type", "Enclosure type"),
    _input("option_cards", "Control type", editor="list"),
    _input("output_flange", "Flange"),
    _input("stroke_time_tolerance_min_pct", "− %", "Time tolerance", "number", name="Time tolerance − %"),
    _input("stroke_time_tolerance_max_pct", "+ %", "Time tolerance", "number", name="Time tolerance + %"),
    _input("actuator_ranges", "Ranges", "Available actuators", "list", name="Actuator ranges"),
    _input("gearbox_ranges", "Ranges", "Available gearboxes", "list", name="Gearbox ranges"),
    _input("requires_gearbox", "Requires gearbox", "Available gearboxes"),
    _input("match_torque_only", "Match torque only", editor="flag"),
    _input("allow_adaption", "Adaption allowed", editor="flag"),
    # 결과
    _result("range_name", "Range name"),
    _result("alt", "Alt."),
    _result("size_name", "Actuator size name"),
    _result("stroke_time", "Stroke time (s)"),
    _result("output_rpm", "Output RPM"),
    _result("gearbox_ratio", "Ratio", "Gearbox"),
    _result("gearbox_torque", "Torque", "Gearbox", "torque"),
    _result("gearbox_thrust", "Thrust", "Gearbox", "force"),
    _result("rated_torque", "Torque", "Rated", "torque"),
    _result("rated_thrust", "Thrust", "Rated", "force"),
    _result("rated_mod_torque", "Mod. torque", "Rated", "torque"),
    _result("pct_seating", "% Seating torque", "Calculated safety factors"),
    _result("pct_modulating", "% Modulating torque", "Calculated safety factors"),
    _result("pct_thrust", "% Seating thrust", "Calculated safety factors"),
    _result("max_starts", "Max starts per hour"),
    _result("flange_name", "Flange name"),
    _result("resultant_thrust", "Resultant thrust", q="force"),
    _result("actuator_weight", "Actuator", "Weight", "mass"),
    _result("gearbox_weight", "Gearbox", "Weight", "mass"),
    _result("total_weight", "Total", "Weight", "mass"),
    _result("coupling", "Coupling", "Couplings"),
    _result("coupling_max", "Max dim", "Couplings", "length"),
    _result("power_supply", "Power supply", "Power supplies"),
    _result("handwheel", "Type", "Actuator handwheels"),
    _result("handwheel_ratio", "Ratio", "Actuator handwheels"),
    _result("item_name", "Item name"),
    _result("price", "Price (KRW)"),
    *WARNING_COLUMNS,
)
COLUMNS = {c.field: c for c in GRID_COLUMNS}

# 고른 줄의 입력 폼 — (묶음, 칸들). 고칠 수 있는 열(밸브 값 · 줄 설정)이 모두 한 번씩 든다 (시험이 지킨다)
FORM: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("Valve", ("valve_tag", "quantity", "valve_type", "valve_size", "valve_class", "coupling_type", "coupling_dimension_mm")),
    ("Torque & thrust", ("seating_torque_nm", "seating_thrust_kn", "modulating_torque_nm", "modulating_thrust_kn",
                         "mast_torque_nm", "mast_thrust_kn")),
    ("Stroke", ("number_of_turns", "stroke_length_mm", "stem_pitch_mm", "stem_starts", "stroke_time_s",
                "stroke_time_tolerance_min_pct", "stroke_time_tolerance_max_pct")),
    ("Duty & power supply", ("turn_type", "duty", "min_starts_per_hour", "phase", "voltage_v", "frequency_hz")),
    ("Selection", ("actuator_ranges", "requires_gearbox", "gearbox_ranges", "output_flange", "enclosure_type", "option_cards",
                   "match_torque_only", "allow_adaption")),
    ("Safety factors", ("sf_torque_pct", "sf_modulating_torque_pct", "sf_thrust_pct", "sf_modulating_thrust_pct")),
)

QUANTITY = {c.field: c.quantity for c in GRID_COLUMNS if c.quantity}  # 열 → 값의 종류 (Batch 단위로 보이고 받는 열)

# Matched(대안) 격자 열 — (칸, 머리, 값의 종류)
MATCHED = (("rank", "Rank", None), ("warn", "⚠", None), ("status", "Status", None), ("range", "Range name", None),
           ("matching_result", "Matching result", None), ("torque", "Torque", "torque"), ("pct_seating", "% of Seating", None),
           ("max_starts", "Max starts/h", None), ("thrust", "Thrust", "force"), ("resultant_thrust", "Resultant thrust", "force"),
           ("stroke_time", "Stroke time (s)", None), ("output_rpm", "Output RPM", None), ("actuator_rpm", "Actuator RPM", None),
           ("gearbox_ratio", "Gearbox ratio", None), ("total_weight", "Total weight", "mass"), ("rank_price", "Rank price (KRW)", None))


def matched_columns(units: Units) -> list[tuple[str, str]]:
    """Matched 격자의 (칸, 머리) — 단위가 있는 열은 Batch 단위를 붙인다."""
    return [(field, f"{head} ({units.label(q)})" if q else head) for field, head, q in MATCHED]


def _round(v: Any, digits: int = 1) -> Any:
    """격자 칸 값 — 숫자는 반올림, N/A(해당 없음)는 글자로 (격자는 JSON만 받는다)."""
    if v is NA:
        return str(NA)
    return round(v, digits) if isinstance(v, (int, float)) and not isinstance(v, bool) else v


def _in(units: Units, kind: str, v: Any, digits: int = 1) -> Any:
    """안쪽 단위 값 → Batch 단위의 격자 칸 값 (반올림 — digits는 안쪽 단위에서의 소수 자리). N/A는 글자로."""
    return str(NA) if v is NA else units.rounded(kind, v, digits)


def _join(items: tuple[str, ...] | list[str]) -> str:
    return ", ".join(items)


def defaults_summary(s: Settings) -> str:
    """Batch defaults 한 줄 — 모든 줄이 물려받는 값과 Batch 단위."""
    u = s.units
    volts = fmt(s.voltage_v) if s.voltage_v is not None else UNKNOWN
    return " · ".join([
        s.turn_type, s.duty, f"{s.phase}ph {volts} V {s.frequency_hz} Hz", s.enclosure_type,
        f"Time −{fmt(s.stroke_time_tolerance_min_pct)} / +{fmt(s.stroke_time_tolerance_max_pct)} %",
        f"Gearbox {s.requires_gearbox}", *(u.label(kind) for kind in ("torque", "force", "length"))])


def input_form(row: dict[str, Any], settings: Settings, units: Units, choices: dict[str, Any],
               default_ranges: tuple[str, ...]) -> list[dict[str, Any]]:
    """고른 줄의 입력 폼 — 묶음마다 칸(이름 · 편집기 · 고를 값 · 지금 값 · 덮어썼는가). 값은 격자 줄(batch_row)과 같다 —
    Batch 단위이고, 줄 설정 칸은 물려받은 값 또는 덮어쓴 값이다. 여럿 고르는 칸(list)만 목록으로 준다.
    computed = 적은 값이 아니라 다른 데서 온 값이다(Turns — 스템 값으로 계산, 안전율 — Batch settings 안전율 표)."""
    lists = {"actuator_ranges": list(settings.actuator_ranges or default_ranges), "gearbox_ranges": list(settings.gearbox_ranges),
             "option_cards": list(settings.option_cards)}
    groups = []
    for title, fields in FORM:
        cells = []
        for name in fields:
            col = COLUMNS[name]
            value = lists[name] if col.editor == "list" else row.get(name)
            options = choices.get(name, [])
            missing = [v for v in (value if isinstance(value, list) else [value]) if col.editor in ("list", "choice")
                       and v is not None and v not in options]      # 저장된 값이 고를 값에 없어도 보이게
            if missing:
                options = {**options, **{v: v for v in missing}} if isinstance(options, dict) else [*options, *missing]
            cells.append({"field": name, "label": col.full_name(units), "editor": col.editor, "kind": col.kind,
                          "choices": options, "value": value, "overridden": name in row["_overridden"],
                          "computed": name in row["_computed"]})
        groups.append({"title": title, "fields": cells})
    return groups


def line_warnings(res: LineResult | None, m: Evaluation | None) -> dict[str, tuple[Status, str]]:
    """한 줄의 경고 칸 — {칸 이름: (판정, 사유 글)}. 입력에서 빠진 것(Input 열)과 고른 조합의 판정을 이름으로 묶은 것이다.
    같은 이름의 판정이 여럿이면(MAST 토크 · 추력) 나쁜 쪽의 판정을 보이고 사유는 줄마다 모두 적는다. 그 줄에서 비교하지 않은 이름은
    없다(빈 칸 = 비교하지 않았다). Match 전의 줄은 비어 있고, 맞는 조합이 없는 줄은 입력에서 빠진 것만 있다."""
    if res is None:
        return {}
    found: dict[str, tuple[Status, str]] = {}
    if res.input_issues:
        found[warning_field(INPUT_WARNING)] = (Status.CHECK, "\n".join(res.input_issues))
    named: dict[str, list] = {}
    for c in (m.checks if m else ()):
        named.setdefault(c.name, []).append(c)
    for name, checks in named.items():
        found[warning_field(name)] = (worst([c.status for c in checks]), "\n".join(c.message for c in checks))
    return found


def warning_counts(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """경고 열마다 그 경고가 있는 줄 수 — 있는 것만, 열 차례로 (화면의 개수 칩). rows = batch_row가 만든 줄."""
    counts = Counter(field for r in rows for field in r.get("_warned", ()))
    return [{"name": c.header, "count": counts[c.field]} for c in WARNING_COLUMNS if counts[c.field]]


def warning_reasons(columns: list[dict[str, Any]], rows: list[dict[str, Any]]) -> list[dict[str, Any]] | None:
    """내보내는 격자의 경고 칸마다 한 줄 — 줄 · 경고 이름 · 판정 아이콘 · 사유 글(화면에서는 그 칸의 툴팁이다). 엑셀에는 툴팁이 없어
    둘째 시트에 적는다. columns = 내보내는 열(grid_columns), rows = batch_row가 만든 줄. 경고 열이 없으면(Input · Result 보기) None이다."""
    shown = [c for c in columns if c["kind"] == "warning"]
    if not shown:
        return None
    return [{"line_id": r["line_id"], "valve_tag": r.get("valve_tag"), "matching_result": r.get("matching_result"),
             "warning": c["header"], "status": r[c["field"]], "reason": r["_why"][c["field"]]}
            for r in rows for c in shown if c["field"] in r.get("_why", {})]


def batch_row(line: ValveLine, settings: Settings, inputs: dict[str, Any], res: LineResult | None, item: SheetLine | None,
              quote: Quote | None, status: str, alternative: bool, default_ranges: tuple[str, ...]) -> dict[str, Any]:
    """Batch 격자 한 줄 — 밸브 값 + 그 줄의 설정(물려받은 값 또는 덮어쓴 값) + 결과 + 경고 칸. `_overridden` = 덮어쓴 칸(굵게).
    `_computed` = 적은 값이 없어 다른 데서 온 값을 보이는 칸(흐리게, Requirement.computed) — Turns가 비고 Stroke length · Stem pitch ·
    Stem starts가 있을 때, Stroke time이 비고 밸브 크기로 기본 시간을 냈을 때, 안전율 칸이 비고 Batch settings 안전율 표에 값이 있을 때.
    경고 칸(`w_…`) = 판정 아이콘, `_why` = 그 칸의 사유 글(툴팁), `_warned` = 충족이 아닌 경고 칸(색 · 정렬 · 개수)."""
    s, u = settings, settings.units
    row: dict[str, Any] = {k: _in(u, QUANTITY[k], v, 3) if k in QUANTITY else _round(v, 3) for k, v in line.__dict__.items()}
    computed = Requirement(line, settings).computed
    row.update({key: _round(value, 3) for key, value in computed.items()})
    row.update({
        "status": status, "_overridden": sorted(inputs), "_computed": sorted(computed),
        "turn_type": s.turn_type, "duty": s.duty, "voltage_v": s.voltage_v, "phase": s.phase, "frequency_hz": s.frequency_hz,
        "actuator_ranges": _join(s.actuator_ranges or default_ranges), "requires_gearbox": s.requires_gearbox,
        "gearbox_ranges": _join(s.gearbox_ranges) or "All", "output_flange": s.output_flange or "",
        "stroke_time_tolerance_min_pct": _round(s.stroke_time_tolerance_min_pct, 2),
        "stroke_time_tolerance_max_pct": _round(s.stroke_time_tolerance_max_pct, 2),
        "min_starts_per_hour": s.min_starts_per_hour, "option_cards": _join(s.option_cards),
        "match_torque_only": s.match_torque_only, "allow_adaption": s.allow_adaption, "enclosure_type": s.enclosure_type,
    })
    if res is not None:
        m = item.match if item else None
        issues = len(res.input_issues) + (len(m.warnings) if m else 0)
        row.update({"warnings": f"⚠ {issues}" if issues else "", "alternatives": len(res.matches)})
        found = line_warnings(res, m)
        row.update({field: found_status.icon for field, (found_status, _) in found.items()})
        row.update({"_why": {field: why for field, (_, why) in found.items()},
                    "_warned": [field for field, (found_status, _) in found.items() if found_status is not Status.OK]})
    if item is None or item.match is None:
        return row
    m, out, v = item.match, output_values(item), item.match.values
    hw = _handwheel(m, item.final)
    row.update({
        "range_name": range_name(m), "matching_result": m.name, "alt": "✓" if alternative else "",
        "size_name": m.speed.size, "stroke_time": _round(v.get("StrokeTimeResult")), "output_rpm": _round(v.get("CbOutputRPM"), 2),
        "gearbox_ratio": v.get("GearboxRatio"), "gearbox_torque": _in(u, "torque", v.get("GearboxRatedTorque")),
        "gearbox_thrust": _in(u, "force", v.get("GearboxRatedThrust")), "rated_torque": _in(u, "torque", out.get("CbRatedTorque")),
        "rated_thrust": _in(u, "force", out.get("CbRatedThrust")),
        "rated_mod_torque": _in(u, "torque", out.get("CbRatedModulatingTorque")),
        "pct_seating": _round(v.get("RatedTorqueSafetyFactorResult"), 0),
        "pct_modulating": _round(v.get("ModulatingTorqueSafetyFactorResult"), 0),
        "pct_thrust": _round(v.get("RatedThrustSafetyFactorResult"), 0), "max_starts": _round(m.model.max_starts_per_hour),
        "flange_name": v.get("Flange"), "resultant_thrust": _in(u, "force", v.get("ResultantThrustResult")),
        "actuator_weight": _in(u, "mass", v.get("ActuatorWeight"), 3), "gearbox_weight": _in(u, "mass", v.get("GearboxWeight"), 3),
        "total_weight": _in(u, "mass", v.get("CbWeight"), 3),
        "coupling": out.get("CouplingType"), "coupling_max": _in(u, "length", out.get("CouplingMaxDimension"), 3),
        "power_supply": v.get("PowerSupplyName"), "handwheel": hw.hw_type.title() if hw else None,
        "handwheel_ratio": hw.ratio if hw else None, "item_name": item.final.name if item.final else None,
        "price": quote.unit_price if quote else None,
    })
    return row


def _handwheel(m: Evaluation, final: FinalModel | None):
    """고른 핸들 — 고르지 않았으면 그 크기의 표준 핸들."""
    wanted = final.handwheel if final else None
    for h in m.model.handwheels:
        if (wanted and h.hw_type == wanted) or (not wanted and h.standard):
            return h
    return None


def _shown(v: Any, unit: str = "", digits: int = 1) -> str:
    if v is None or v == "":
        return UNKNOWN
    if isinstance(v, float):
        v = f"{v:,.{digits}f}".rstrip("0").rstrip(".") if digits else f"{v:,.0f}"
    return f"{v} {unit}".strip()


def _tcb(m: Evaluation) -> str:
    """Coupling 카드의 Thrust compensation base 칸 — 스템 속도와 완충 베이스 추천 속도를 비교한 값(계산 근거의 그 줄, mm/min).
    추천 속도 이상이라 확인을 알린 줄은 ⚠ Check를 앞에 붙인다. 밸브 추력을 액추에이터 베이스가 받지 않는 조합(기어 · non-thrust 베이스)은
    N/A(해당 없음), 비교할 값이 없는 줄(Stroke length · 원본의 추천 속도가 빈 칸)은 —(미확인)."""
    if m.gearbox or m.base.kind != "thrust":
        return str(NA)
    compared = next((t.result for t in m.trace if t.label == CheckName.TCB), None)
    if compared is None:
        return UNKNOWN
    asked = any(c.name == CheckName.TCB for c in m.checks)
    return f"{Status.CHECK.text} — {compared}" if asked else compared


def _flange(m: Evaluation) -> str:
    """Result의 Flange 칸 — 그 조합의 출력 플랜지, 낼 수 있는 다른 플랜지가 있으면 함께 적는다(구성의 Flange에서 바꾼다)."""
    own = m.output_flange
    others = [o.name for o in m.flange_options if o.name != own]
    if not own and others:
        return f"미선택 — 후보: {' · '.join(others)}"
    return _shown(own) + (f" — 다른 플랜지: {' · '.join(others)}" if others else "")


def performance(item: SheetLine) -> list[dict[str, Any]]:
    """SST 성능 패널 넷 — Output performance · Coupling · Actuator performance · Gearbox performance. 빈 값은 — (미확인).
    토크 · 추력 · 치수 · 무게는 Batch 단위로 적는다. Thrust compensation base 칸은 SST에 없는 칸이다(NOAH 옵션 — `_tcb`)."""
    m, req, final = item.match, item.req, item.final
    if m is None:
        return []
    v, out, s = m.values, output_values(item), req.settings
    hw = _handwheel(m, final)
    base = m.base

    def qty(kind: str, value: Any) -> str:
        q = s.units.quantity(kind)
        return _shown(s.units.show(kind, value), q.name, q.places(1))

    def setting(torque: Any, pct: Any) -> str:
        """토크 스위치 설정 — 액추에이터 토크 · 모터 최대 토크에 대한 %."""
        return UNKNOWN if torque is None else f"{qty('torque', torque)} · {_shown(pct, '%')}"

    panels = [
        {"title": "Output performance", "rows": [
            ("Matching result", m.name), ("Stroke time", _shown(v.get("StrokeTimeResult"), "s")),
            ("Linear speed", _shown(v.get("ActuatorLinearSpeed"), "mm/sec", 2)),
            ("Rated torque", qty("torque", out.get("CbRatedTorque"))), ("Rated thrust", qty("force", out.get("CbRatedThrust"))),
            ("Resultant thrust", qty("force", v.get("ResultantThrustResult"))),
            ("% of Seating (torque)", _shown(v.get("RatedTorqueSafetyFactorResult"), "%", 0)),
            ("% of Modulating (torque)", _shown(v.get("ModulatingTorqueSafetyFactorResult"), "%", 0)),
            ("% of Seating (thrust)", _shown(v.get("RatedThrustSafetyFactorResult"), "%", 0)),
            ("Torque switch setting (min)", setting(v.get("TorqueSwitchSetting"), v.get("TorqueSwitchSettingPercent"))),
            ("Torque switch setting (max)", setting(v.get("TorqueSwitchSettingMax"), v.get("TorqueSwitchSettingMaxPercent"))),
            ("Flange", _flange(m)), ("Weight", qty("mass", v.get("CbWeight")))]},
        {"title": "Coupling", "rows": [
            ("Coupling", _shown(out.get("CouplingType"))),
            ("Type", _shown(v.get("CouplingType") if m.gearbox else base.kind)),
            ("Max dim", qty("length", out.get("CouplingMaxDimension"))),
            ("Min dim", qty("length", None if m.gearbox else base.dim_min)),
            ("Thrust compensation base", _tcb(m))]},
        {"title": "Actuator performance", "rows": [
            ("Voltage", _shown(s.voltage_v, "V", 0)), ("Phase", _shown(s.phase)), ("Frequency", _shown(s.frequency_hz, "Hz")),
            ("Motor", _shown(m.speed.motor_kw, "kW", 2)), ("Actuator RPM", _shown(v.get("ActuatorSpeedRPM"))),
            ("Handwheel type", _shown(hw.hw_type.title() if hw else None)), ("Handwheel ratio", _shown(hw.ratio if hw else None)),
            ("Max starts per hour", _shown(m.model.max_starts_per_hour)), ("Enclosure", _shown(s.enclosure_type)),
            ("Actuator weight", qty("mass", v.get("ActuatorWeight")))]},
    ]
    if m.gearbox:
        panels.append({"title": "Gearbox performance", "rows": [
            ("Gearbox", _shown(v.get("GearboxName"))), ("Ratio", _shown(v.get("GearboxRatio"))),
            ("Mechanical advantage", _shown(v.get("GearboxMechanicalAdvantage"))),
            ("Rated torque", qty("torque", v.get("GearboxRatedTorque"))),
            ("Rated thrust", qty("force", v.get("GearboxRatedThrust"))), ("Weight", qty("mass", v.get("GearboxWeight")))]})
    else:
        panels.append({"title": "Gearbox performance", "rows": [("Gearbox", "None — direct drive")]})
    return [{"title": p["title"], "rows": [{"label": k, "value": val} for k, val in p["rows"]]} for p in panels]


def match_rows(res: LineResult | None, units: Units) -> list[dict[str, Any]]:
    """Matched — 그 줄의 대안(통과 조합), 순위 가격 순 · 동순위 "=n". 토크 · 추력 · 무게는 Batch 단위다."""
    if not res:
        return []
    return [{**match_row(m, units), "status": status_text(m.status), "max_starts": _round(m.model.max_starts_per_hour)}
            for m in res.matches]


def rejected_rows(res: LineResult | None, limit: int = 10) -> list[dict[str, Any]]:
    if not res:
        return []
    rows = []
    for m in res.rejected[:limit]:
        reasons = [c.message for c in m.checks if not c.status.selectable]
        rows.append({"matching_result": m.name, "status": status_text(m.status), "reasons": "; ".join(reasons)})
    return rows


def detail(m: Evaluation | None, res: LineResult | None) -> dict[str, Any]:
    """고른 Matching result의 Warnings(RQM 이름 + 한국어 사유) · 계산 근거."""
    if not m:
        return {"input_issues": res.input_issues if res else []}
    return {
        "matching_result": m.name, "status": status_text(m.status),
        "checks": [{"name": c.name, "status": status_text(c.status), "message": c.message} for c in m.checks],
        "trace": [{"label": t.label, "expr": t.expr, "result": t.result} for t in m.trace],
        "values": m.values, "input_issues": res.input_issues if res else [],
    }

