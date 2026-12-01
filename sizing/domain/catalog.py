"""구성 모델(SST Data Admin 카드)의 도메인 객체.

master 표의 행(dict)을 받아 만든다 — 파일 형식은 모른다(층 ④). 값은 빈 칸(None) · N/A(NA) · 실제 값을 그대로 둔다.
"""

from __future__ import annotations

from collections.abc import Iterable
from dataclasses import dataclass
from fnmatch import fnmatchcase
from typing import Any

from sizing.domain.values import NA, known

Row = dict[str, Any]


def fmt(x: Any) -> str:
    """숫자를 이름에 넣을 때 쓴다: 2.0 → '2', 24.5 → '24.5'."""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x)


@dataclass(frozen=True)
class Range:
    range: str
    name_external: str | None
    turn_type: str | None
    description: str | None = None


@dataclass(frozen=True)
class Actuator:
    size: str
    range: str | None
    flanges: tuple[str, ...]
    duty_rating: Any
    enclosure_std: Any
    ambient_min_c: Any
    ambient_max_c: Any
    weight_kg: Any
    mount_source: str | None
    spec_source: str | None


@dataclass(frozen=True)
class Speed:
    """모터·속도 변형 하나 (ActuatorSpeeds 한 행). 토크는 50/60 Hz 칸이 같다."""

    size: str
    phase: str
    motor_kw: float
    frequency_hz: str
    rpm: float
    max_torque_nm: Any
    rated_torque_nm: Any
    source: str | None

    @property
    def label(self) -> str:
        return f"{self.size} {fmt(self.motor_kw)}kW {fmt(self.rpm)}rpm"

    @property
    def row_key(self) -> str:
        return "|".join((self.size, self.phase, fmt(self.motor_kw), self.frequency_hz, fmt(self.rpm)))


@dataclass(frozen=True)
class Coupling:
    name: str
    owner: str | None
    flange: str | None
    coupling_type: str | None
    max_dim_mm: Any
    min_dim_mm: Any
    key_or_thread: Any
    max_torque_nm: Any
    max_thrust_kn: Any
    source: str | None


@dataclass(frozen=True)
class Gearbox:
    """삼보 기어박스 한 종 (Gearboxes 한 행). 웜은 Turns to close로, 베벨은 비로 회전수를 바꾼다.

    bore_max_mm = 키 보어 최대(웜 보어 · 베벨 KEY), stem_max_mm = 나사 스템 최대(베벨 TW, 웜은 N/A).
    """

    name: str
    maker: Any
    series: Any
    gear_type: Any
    ratio: Any
    mech_advantage: Any
    max_input_torque_nm: Any
    max_output_torque_nm: Any
    max_thrust_kn: Any
    turns_to_close: Any
    input_flange: Any
    input_shaft: Any
    output_flanges: tuple[str, ...]
    bore_max_mm: Any
    stem_max_mm: Any
    weight_kg: Any
    ip: Any
    perf_source: str | None
    mount_source: str | None


@dataclass(frozen=True)
class Handwheel:
    size: str
    hw_type: str
    standard: Any
    ratio: Any
    diameter_mm: Any
    source: str | None


@dataclass(frozen=True)
class Option:
    code: str
    group: str | None
    name_ko: str | None
    description: str | None
    source: str | None


@dataclass(frozen=True)
class Supply:
    range: str
    voltage_v: float
    phase: str
    frequency_hz: str
    availability: Any
    source: str | None
    option: Any = None  # 옵션 전원에 필요한 옵션 (예: 500–600 V → HV600). 표준이면 N/A

    @property
    def name(self) -> str:
        """SST PowerSupplyName 꼴: 380-3-60."""
        return f"{fmt(self.voltage_v)}-{self.phase}-{self.frequency_hz}"

    @property
    def row_key(self) -> str:
        return "|".join((self.range, fmt(self.voltage_v), self.phase, self.frequency_hz))


@dataclass(frozen=True)
class FlangeLimit:
    standard: str
    flange: str
    max_torque_nm: Any
    max_thrust_kn: Any
    source: str | None


@dataclass(frozen=True)
class Exclusion:
    rule: str
    when: str | None
    then_not: str | None
    reason: str | None
    source: str | None


@dataclass(frozen=True)
class Conflict:
    sheet: str
    row_key: str
    column: str
    value_a: Any
    source_a: Any
    value_b: Any
    source_b: Any
    status: Any
    decided: Any

    @property
    def open(self) -> bool:
        return self.status != "decided"


def _rows(tables: dict[str, list[Row]], name: str) -> list[Row]:
    return list(tables.get(name, []))


class Catalog:
    """SST 구성 모델 하나. 엔진은 이 객체만 본다."""

    def __init__(self, tables: dict[str, list[Row]]) -> None:
        self.ranges = {r["range"]: Range(r["range"], r.get("name_external"), r.get("turn_type"), r.get("description"))
                       for r in _rows(tables, "ActuatorRanges")}
        self.actuators = {
            r["size"]: Actuator(r["size"], r.get("range"), tuple(r.get("flanges") or ()) if known(r.get("flanges")) else (),
                                r.get("duty_rating"), r.get("enclosure_std"), r.get("ambient_min_c"), r.get("ambient_max_c"),
                                r.get("weight_kg"), r.get("mount_source"), r.get("spec_source"))
            for r in _rows(tables, "Actuators")
        }
        self.speeds = [Speed(r["size"], r["phase"], r["motor_kw"], r["frequency_hz"], r["rpm"], r.get("max_torque_nm"),
                             r.get("rated_torque_nm"), r.get("torque_source")) for r in _rows(tables, "ActuatorSpeeds")]
        self.couplings = [Coupling(r["coupling"], r.get("owner"), r.get("flange"), r.get("coupling_type"), r.get("max_dim_mm"),
                                   r.get("min_dim_mm"), r.get("key_or_thread"), r.get("max_torque_nm"), r.get("max_thrust_kn"),
                                   r.get("source")) for r in _rows(tables, "Couplings")]
        self.handwheels = [Handwheel(r["size"], r["hw_type"], r.get("standard"), r.get("ratio"), r.get("diameter_mm"),
                                     r.get("source")) for r in _rows(tables, "ManualHandwheels")]
        self.gearboxes = {
            r["gearbox"]: Gearbox(r["gearbox"], r.get("maker"), r.get("series"), r.get("gear_type"), r.get("ratio"),
                                  r.get("mech_advantage"), r.get("max_input_torque_nm"), r.get("max_output_torque_nm"),
                                  r.get("max_thrust_kn"), r.get("turns_to_close"), r.get("input_flange"), r.get("input_shaft"),
                                  tuple(r.get("output_flanges") or ()) if known(r.get("output_flanges")) else (),
                                  r.get("bore_max_mm"), r.get("stem_max_mm"), r.get("weight_kg"), r.get("ip"),
                                  r.get("perf_source"), r.get("mount_source"))
            for r in _rows(tables, "Gearboxes")
        }
        self._combinations = {(r["actuator_size"], r["gearbox"]): r for r in _rows(tables, "Combinations")}
        self.options = {r["option"]: Option(r["option"], r.get("group"), r.get("name_ko"), r.get("description"),
                                            r.get("source")) for r in _rows(tables, "Options")}
        self._availability = {(r["size"], r["option"]): r for r in _rows(tables, "OptionAvailability")}
        self.supplies = [Supply(r["range"], r["voltage_v"], r["phase"], r["frequency_hz"], r.get("availability"),
                                r.get("source"), r.get("option")) for r in _rows(tables, "PowerSupplies")]
        self.flange_limits = {(r["standard"], r["flange"]): FlangeLimit(r["standard"], r["flange"], r.get("max_torque_nm"),
                                                                        r.get("max_thrust_kn"), r.get("source"))
                              for r in _rows(tables, "Flanges")}
        self.exclusions = [Exclusion(r["rule"], r.get("when"), r.get("then_not"), r.get("reason"), r.get("source"))
                           for r in _rows(tables, "Exclusions")]
        self.conflicts = [Conflict(r["sheet"], r["row_key"], r["column"], r.get("value_a"), r.get("source_a"),
                                   r.get("value_b"), r.get("source_b"), r.get("status"), r.get("decided"))
                          for r in _rows(tables, "Conflicts")]

    # ── 찾기 ──
    def sizes_in(self, ranges: Iterable[str]) -> list[Actuator]:
        wanted = set(ranges)
        return [a for a in self.actuators.values() if a.range in wanted]

    def speeds_for(self, size: str, phase: str, frequency_hz: str) -> list[Speed]:
        return [s for s in self.speeds if s.size == size and s.phase == phase and s.frequency_hz == frequency_hz]

    def couplings_for(self, owner: str, coupling_type: str | None = None) -> list[Coupling]:
        return [c for c in self.couplings if c.owner == owner and (coupling_type is None or c.coupling_type == coupling_type)]

    def gearboxes_of(self, gear_type: str, series: Iterable[str] = ()) -> list[Gearbox]:
        wanted = set(series)
        return [g for g in self.gearboxes.values() if g.gear_type == gear_type and (not wanted or g.series in wanted)]

    def combination(self, size: str, gearbox: str) -> Row | None:
        """Combinations 행 (없으면 None = 붙일 수 있는지 미확인)."""
        return self._combinations.get((size, gearbox))

    def handwheels_for(self, size: str) -> list[Handwheel]:
        return [h for h in self.handwheels if h.size == size]

    def availability(self, size: str, option: str) -> Any:
        """'Y' · 'N' · NA · None(미확인)."""
        row = self._availability.get((size, option))
        return None if row is None else row.get("available")

    def availability_note(self, size: str, option: str) -> str | None:
        row = self._availability.get((size, option))
        return None if row is None else row.get("condition")

    def supply(self, range_: str, voltage_v: float, phase: str, frequency_hz: str) -> Supply | None:
        for s in self.supplies:
            if s.range == range_ and s.phase == phase and s.frequency_hz == frequency_hz and s.voltage_v == voltage_v:
                return s
        return None

    def supplies_for(self, range_: str) -> list[Supply]:
        return [s for s in self.supplies if s.range == range_]

    def open_conflicts(self, sheet: str, row_key: str, columns: Iterable[str]) -> list[Conflict]:
        """열린 출처 충돌. Conflicts.row_key는 패턴(`MA|500|3|*`)일 수 있다 — 원본 점검(checks.py)과 같은 fnmatch 규칙."""
        wanted = set(columns)
        return [c for c in self.conflicts if c.open and c.sheet == sheet and fnmatchcase(row_key, str(c.row_key))
                and (c.column == "*" or c.column in wanted)]


__all__ = ["Catalog", "Actuator", "Speed", "Coupling", "Gearbox", "Handwheel", "Option", "Supply", "FlangeLimit",
           "Exclusion", "Conflict", "Range", "fmt", "NA", "known"]
