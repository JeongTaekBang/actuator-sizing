"""요구 — Batch settings(AX2009 RQM General 탭 + SST Inputs 기본값) + 밸브 줄(SST Batch 표) → Requirement.

필드 이름은 SST 요구 속성(`a_*`, docs/sst.md)을 따른다. 값은 안쪽 단위(N·m · kN · mm · 초)로 둔다.
입력도 상속이다: 줄은 Batch settings를 물려받고, 줄마다 덮어쓴 값(`LINE_INPUTS`)만 다르다 — `line_settings`.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field, replace
from typing import Any

from sizing.domain.units import KINDS, NOMINAL_INCH_MM, Quantity, factor, from_unit, to_unit, unit_name

TURN_TYPES = ("Multi", "Part", "Linear")
# 요구의 Turn type → 그 밸브에 바로 다는 액추에이터 계열의 회전 형식 — 원본 ActuatorRanges.turn_type의 허용값이 여기서 나온다
RANGE_TURN_TYPES = dict(zip(TURN_TYPES, ("Multi-turn", "Part-turn", "Linear")))
DUTIES = ("Isolating", "Modulating")
ENCLOSURES = ("Watertight", "Explosionproof")
PHASES = ("3", "1")          # 원본의 상(ActuatorRanges.phases · ActuatorSpeeds.phase) 허용값도 이것이다 — 요구할 수 없는 상은 원본에 두지 않는다
FREQUENCIES = ("50", "60")   # 원본의 주파수 허용값도 이것이다
REQUIRES_GEARBOX = ("Any", "Yes", "No")
COUPLING_TYPES = ("thrust", "non-thrust")
# Coupling type 이름 → thrust · non-thrust. 이 도구의 두 이름과 SST 목록(docs/sst.md 사용 안내서 6쪽)에서 뜻이 분명한 것만 안다.
# "Thrust Base - Key"는 thrust 베이스에 키 보어라 스템 치수를 어느 한도와 비교할지 확인하지 못했다 — 모르는 이름으로 둔다.
COUPLING_KINDS = {"thrust": "thrust", "non-thrust": "non-thrust", "thrust base - threaded": "thrust",
                  "bore and rectangular key": "non-thrust", "bore and square key": "non-thrust",
                  "female square": "non-thrust", "flat head": "non-thrust", "male square": "non-thrust"}


def coupling_kind(text: Any) -> str | None:
    """Coupling type 글 → thrust · non-thrust. 빈 글 · 모르는 이름은 None (대소문자 · 빈칸은 가리지 않는다)."""
    return COUPLING_KINDS.get(" ".join(str(text or "").lower().split()))

# 밸브 종류 — Type 칸(D열)은 자유 글이다. 종류마다 다른 값(완충 베이스 추천 속도)을 고를 때만 읽는다
VALVE_KINDS = ("gate", "globe")


def valve_kind(text: Any) -> str | None:
    """Type 글 → gate · globe — 그 낱말이 들어 있는가(대소문자는 가리지 않는다: "GATE" · "Knife gate" · "Globe (angle)").
    빈 글 · 둘 다 아닌 글 · 둘 다 든 글은 None이다."""
    found = [kind for kind in VALVE_KINDS if kind in str(text or "").lower()]
    return found[0] if len(found) == 1 else None


# Stroke time을 적지 않은 줄의 기본 요구 시간 — 밸브 크기 1인치(25 mm)당 5초 (ISG p.60: "12” (300 mm) of valve size per minute …
# sometimes expressed as 1” (25 mm) / 5 seconds. If no operating time is specified, use 12” (300 mm) / minute as a default")
SECONDS_PER_INCH = 5.0
# 그 기본 시간을 쓰지 않는 밸브 — ISG p.72(글로브 · 초크): "If none is specified, default to slow operation"(행정이 짧다)
SLOW_BY_DEFAULT = ("globe", "choke")
_INCH_NUMBER = r"((?:\d+[ -])?\d+/\d+|\d+(?:\.\d+)?)"   # 1-1/2 · 1 1/2 · 3/4 · 1.5 · 4
_INCH_UNIT = r"(?:\"|in\.?|inch|inches|인치|b)"
_SIZE_MM = re.compile(r"dn ?(\d+(?:\.\d+)?)|(\d+(?:\.\d+)?) ?(?:a|mm)")
_SIZE_INCH = re.compile(rf"nps ?{_INCH_NUMBER}(?: ?{_INCH_UNIT})?|{_INCH_NUMBER} ?{_INCH_UNIT}")
_FRACTION = re.compile(r"(?:(\d+)[ -])?(\d+)/(\d+)")


def slow_by_default(text: Any) -> bool:
    """Type 글에 Globe · Choke가 들어 있는가(대소문자는 가리지 않는다) — 시간이 없으면 느린 속도로 가는 밸브다."""
    return any(word in str(text or "").lower() for word in SLOW_BY_DEFAULT)


def valve_size_inches(text: Any) -> float | None:
    """Size 글 → 호칭 크기(인치). 단위가 적힌 글만 읽는다(사용자 결정 2026-12-15) — 숫자만 적힌 글("100")은 DN인지 인치인지
    알 수 없어 None이다. 두 크기가 든 글("DN100xDN80") · 그 밖의 글 · 0도 None.
    - mm 쪽: "DN100" · "100A" · "100 mm" → ÷ 25 (호칭 크기 — units.NOMINAL_INCH_MM)
    - 인치 쪽: '4"' · "4 in" · "4 inch" · "4B" · "NPS 4", 분수 '1-1/2"' · '3/4"'"""
    t = str(text or "").lower().replace("″", '"').replace("”", '"').replace("“", '"').replace("''", '"')
    t = " ".join(t.split())
    mm = _SIZE_MM.fullmatch(t)
    if mm:
        inches = float(mm.group(1) or mm.group(2)) / NOMINAL_INCH_MM
    else:
        inch = _SIZE_INCH.fullmatch(t)
        if not inch:
            return None
        number = inch.group(1) or inch.group(2)
        part = _FRACTION.fullmatch(number)
        if part and not int(part.group(3)):
            return None
        inches = int(part.group(1) or 0) + int(part.group(2)) / int(part.group(3)) if part else float(number)
    return inches if inches > 0 else None


# 줄마다 덮어쓸 수 있는 Batch settings 항목 — SST 줄 속성(a_required_turn_type · a_required_voltage · a_requires_gearbox …)
LINE_INPUTS = ("turn_type", "duty", "phase", "voltage_v", "frequency_hz", "min_starts_per_hour", "enclosure_type", "option_cards",
               "output_flange", "stroke_time_tolerance_min_pct", "stroke_time_tolerance_max_pct", "actuator_ranges",
               "gearbox_ranges", "requires_gearbox", "match_torque_only", "allow_adaption")
# 배치 공통으로만 정하는 항목까지 — 엑셀 Settings 시트 · Batch settings가 받는다
SETTING_INPUTS = LINE_INPUTS + ("coupling_type",)
LIST_INPUTS = ("option_cards", "actuator_ranges", "gearbox_ranges")
RANGE_INPUTS = ("actuator_ranges", "gearbox_ranges")  # "All" = 빈 목록 (계열은 원본의 기본 선택, 기어 계열은 모두)
NUMBER_INPUTS = ("voltage_v", "min_starts_per_hour", "stroke_time_tolerance_min_pct", "stroke_time_tolerance_max_pct")
FLAG_INPUTS = ("match_torque_only", "allow_adaption")
INPUT_CHOICES = {"turn_type": TURN_TYPES, "duty": DUTIES, "phase": PHASES, "frequency_hz": FREQUENCIES,
                 "enclosure_type": ENCLOSURES, "requires_gearbox": REQUIRES_GEARBOX, "coupling_type": COUPLING_TYPES}
YES, NO = ("yes", "y", "true", "1"), ("no", "n", "false", "0")


class InputError(ValueError):
    """입력 한 칸이 틀렸다 — name(항목) · reason(이유). 글은 "항목: 이유"다. 엑셀에서 온 칸은 reason 앞에 칸 자리를 붙인다."""

    def __init__(self, name: str, reason: str) -> None:
        super().__init__(f"{name}: {reason}")
        self.name, self.reason = name, reason


NOT_A_NUMBER = "숫자 아님"
_PLAIN_NUMBER = re.compile(r"[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?")
_THOUSANDS = re.compile(r"[+-]?\d{1,3}(,\d{3})+(\.\d*)?")
# 설정 숫자 칸의 범위 — (아래 끝, 아래 끝을 넣는가, 틀렸을 때 글). Stroke time tolerance는 막지 않는다 — Time +%가 음수면
# 허용 구간의 위 끝이 요구 시간보다 짧다는 뜻으로 쓴다(예: −10 = 요구 시간의 90 % 안).
NUMBER_LIMITS = {"voltage_v": (0.0, False, "0보다 커야 함"), "min_starts_per_hour": (0.0, True, "0 이상이어야 함")}


def number_of(value: Any) -> float | None:
    """숫자 한 칸(엑셀 칸 · 격자 칸 · 폼) → float. 빈 칸 · 빈 글은 None이다. 읽을 수 없으면 ValueError(NOT_A_NUMBER).

    쉼표는 천 단위 자리(`1,234.5`)일 때만 받는다 — `1,5`를 15로, `1.234,5`를 1.2345로 읽으면 값이 말없이 열 배 · 천 배 틀린다.
    NaN · 무한대 · 참 거짓도 숫자가 아니다."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool):
        raise ValueError(NOT_A_NUMBER)
    if isinstance(value, (int, float)):
        n = float(value)
    else:
        text = str(value).strip()
        if _THOUSANDS.fullmatch(text):
            text = text.replace(",", "")
        if not _PLAIN_NUMBER.fullmatch(text):
            raise ValueError(NOT_A_NUMBER)
        n = float(text)
    if not math.isfinite(n):
        raise ValueError(NOT_A_NUMBER)
    return n


@dataclass(frozen=True)
class SafetyFactor:
    """RQM General 탭 안전율 표 한 줄 (Inside Sales Guide p.97–98). 값은 %."""

    seating_pct: float | None = None
    modulating_pct: float | None = None
    included_pct: float | None = None


@dataclass(frozen=True)
class Units:
    """Batch 단위(SST·RQM 단위 칸) — 입력 엑셀 · 화면에서 값을 받고, 화면 · 사유 글 · 데이터시트에 값을 보이는 단위다.
    저장과 계산은 안쪽 단위(N·m · kN · mm · kg · N)다. kind = 필드 이름(length · mass · force · rim_pull · torque)."""

    length: str = "mm"
    mass: str = "kg"
    force: str = "kN"
    rim_pull: str = "N"
    torque: str = "Nm"

    def __post_init__(self) -> None:
        """모르는 단위 · 빈 단위로는 만들어지지 않는다(ValueError) — 그런 단위가 배치에 저장되면 그 배치는 값을 바꿀 수도,
        다시 계산할 수도 없다. 폼 · 입력 엑셀 · 배치 파일 어디서 오든 여기서 막힌다."""
        for kind in KINDS:
            factor(kind, getattr(self, kind))

    def show(self, kind: str, value: Any) -> Any:
        """안쪽 단위 값 → Batch 단위 값. 숫자가 아닌 값(빈 칸 · N/A · 글자)은 그대로."""
        return to_unit(kind, value, getattr(self, kind)) if _is_number(value) else value

    def read(self, kind: str, value: Any) -> Any:
        """Batch 단위 값 → 안쪽 단위 값. 숫자가 아닌 값은 그대로."""
        return from_unit(kind, value, getattr(self, kind)) if _is_number(value) else value

    def rounded(self, kind: str, value: Any, digits: int = 1) -> Any:
        """안쪽 단위 값 → Batch 단위로 바꿔 반올림한 값 (격자 칸). digits는 안쪽 단위에서의 소수 자리다(Quantity.places)."""
        return round(self.show(kind, value), self.quantity(kind).places(digits)) if _is_number(value) else value

    def label(self, kind: str) -> str:
        """화면에 적는 단위 이름 (N·m · kgf·m …)."""
        return unit_name(getattr(self, kind))

    def quantity(self, kind: str) -> Quantity:
        """그 종류의 값을 이 단위로 적는 것 (판정 사유 · 계산 근거)."""
        return Quantity(kind, getattr(self, kind))


def _is_number(value: Any) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool)


@dataclass(frozen=True)
class Settings:
    """Batch settings — 모든 줄의 기본값 (RQM General · SST Inputs 패널). 줄은 LINE_INPUTS만 덮어쓴다."""

    turn_type: str = "Multi"
    duty: str = "Isolating"
    phase: str = "3"
    voltage_v: float | None = 380.0
    frequency_hz: str = "60"
    min_starts_per_hour: float | None = None
    enclosure_type: str = "Watertight"
    option_cards: tuple[str, ...] = ()
    coupling_type: str | None = None
    output_flange: str | None = None
    stroke_time_tolerance_min_pct: float = 50.0
    stroke_time_tolerance_max_pct: float = 50.0
    max_rim_pull_n: float | None = None
    actuator_ranges: tuple[str, ...] = ()  # 비우면 원본의 기본 선택 계열 (Catalog.default_ranges)
    gearbox_ranges: tuple[str, ...] = ()
    requires_gearbox: str = "Any"
    match_torque_only: bool = False
    allow_adaption: bool = False
    safety: dict[tuple[str, str], SafetyFactor] = field(default_factory=dict)
    units: Units = field(default_factory=Units)

    def safety_for(self, turn_type: str, duty: str) -> SafetyFactor:
        return self.safety.get((turn_type, duty), SafetyFactor())

    def with_(self, **changes: Any) -> Settings:
        return replace(self, **changes)


def line_settings(settings: Settings, inputs: dict[str, Any] | None, names: tuple[str, ...] = LINE_INPUTS) -> Settings:
    """줄의 설정 = Batch settings + 그 줄이 덮어쓴 값(LINE_INPUTS만). 목록 값은 튜플로.
    엑셀 Settings 시트의 값을 Batch settings에 넣을 때는 names=SETTING_INPUTS로 부른다."""
    if not inputs:
        return settings
    changes = {k: (tuple(v) if k in LIST_INPUTS else v) for k, v in inputs.items() if k in names}
    return settings.with_(**changes) if changes else settings


def _plain_text(value: Any) -> str:
    """칸 값 → 글. 엑셀이 60을 60.0으로 주어도 "60"이다."""
    return str(int(value) if isinstance(value, float) and value.is_integer() else value).strip()


def setting_input(name: str, value: Any) -> Any:
    """설정 한 칸(격자 칸 · 폼 · 엑셀 칸) → 저장할 값(프로젝트 JSON에 그대로 든다). 고를 수 없는 값 · 숫자가 아닌 글자 ·
    범위 밖의 숫자(NUMBER_LIMITS)는 InputError(ValueError) — 값이 말없이 기본값이 되지 않게.
    목록은 쉼표나 |로 나눈다("SBWG, SB-V"). 목록 칸에 값 하나(숫자 포함)가 오면 한 항목이다."""
    if name not in SETTING_INPUTS:
        raise InputError(name, "설정 항목이 아님")
    if name in LIST_INPUTS:
        if isinstance(value, str):
            items = value.replace("|", ",").split(",")
        else:
            items = list(value) if isinstance(value, (list, tuple, set)) else [value]
        items = [_plain_text(v) for v in items if _plain_text(v)]
        return [] if name in RANGE_INPUTS and [i.lower() for i in items] == ["all"] else items
    if name in NUMBER_INPUTS:
        try:
            n = number_of(value)
        except ValueError:
            n = None
        if n is None:
            raise InputError(name, f"{NOT_A_NUMBER} ({value!r})")
        low, inclusive, words = NUMBER_LIMITS.get(name, (-math.inf, True, ""))
        if n < low or (n == low and not inclusive):
            raise InputError(name, f"{words} ({value!r})")
        return n
    if name in FLAG_INPUTS:
        if isinstance(value, bool):
            return value
        text = _plain_text(value).lower()
        if text not in YES + NO:
            raise InputError(name, f"{value!r} 선택 불가 (선택할 수 있는 값: Yes · No)")
        return text in YES
    text = _plain_text(value)  # 60.0 → "60" (Hz · 상)
    if name in INPUT_CHOICES:
        found = next((c for c in INPUT_CHOICES[name] if c.lower() == text.lower()), None)
        if found is None:
            raise InputError(name, f"'{text}' 선택 불가 (선택할 수 있는 값: {' · '.join(INPUT_CHOICES[name])})")
        return found
    return text


@dataclass(frozen=True)
class ValveLine:
    """밸브 줄 하나 — SST Batch 표 Input 열(A–V) + 스템 칸 둘(입력 양식의 Stem pitch · Stem starts — SST 표에는 없다). 단위는 이미 안쪽 단위로 바꿨다.
    줄의 설정 덮어쓰기는 따로 든다(line_settings)."""

    line_id: str
    valve_tag: str | None = None
    quantity: float | None = 1.0
    valve_type: str | None = None
    valve_size: str | None = None
    valve_class: str | None = None
    mast_torque_nm: float | None = None
    mast_thrust_kn: float | None = None
    seating_torque_nm: float | None = None
    modulating_torque_nm: float | None = None
    seating_thrust_kn: float | None = None
    modulating_thrust_kn: float | None = None
    coupling_type: str | None = None
    coupling_dimension_mm: float | None = None
    number_of_turns: float | None = None
    stroke_length_mm: float | None = None
    stroke_time_s: float | None = None
    sf_torque_pct: float | None = None
    sf_modulating_torque_pct: float | None = None
    sf_thrust_pct: float | None = None
    sf_modulating_thrust_pct: float | None = None
    stem_pitch_mm: float | None = None
    stem_starts: float | None = None

    @property
    def stem_lead_mm(self) -> float | None:
        """스템 리드 = Pitch × Starts — 스템이 한 바퀴에 움직이는 거리 (Inside Sales Guide p.70–71).
        둘 중 하나라도 비면 None이다. Starts를 1로 짐작하지 않는다(빈 칸 = 미확인)."""
        if self.stem_pitch_mm is None or self.stem_starts is None:
            return None
        return self.stem_pitch_mm * self.stem_starts

    @property
    def computed_turns(self) -> float | None:
        """Stroke length ÷ 스템 리드 (ISG p.70–71). Stroke length · Pitch · Starts 중 하나라도 없으면 None."""
        lead = self.stem_lead_mm
        if not self.stroke_length_mm or not lead:
            return None
        return self.stroke_length_mm / lead

    @property
    def turns(self) -> float | None:
        """사이징에 쓰는 Turns — 적은 값(O열 number_of_turns)이 먼저다. 없으면 Stroke length ÷ 스템 리드."""
        return self.number_of_turns if self.number_of_turns is not None else self.computed_turns

    @property
    def default_stroke_time_s(self) -> float | None:
        """Stroke time을 적지 않은 줄의 기본 요구 시간 = 밸브 크기(인치) × 5초 (ISG p.60 · 게이트 p.71 · 파트턴 p.77).
        글로브 · 초크 밸브(slow_by_default)와 Size를 크기로 읽지 못한 줄(valve_size_inches)은 None — 시간으로 비교하지 않는다.
        사용자 결정 2026-12-15."""
        if slow_by_default(self.valve_type):
            return None
        inches = valve_size_inches(self.valve_size)
        return None if inches is None else inches * SECONDS_PER_INCH

    @property
    def required_stroke_time_s(self) -> float | None:
        """사이징에 쓰는 요구 시간 — 적은 값(Q열 stroke_time_s)이 먼저다. 없으면 밸브 크기로 낸 기본 시간."""
        return self.stroke_time_s if self.stroke_time_s is not None else self.default_stroke_time_s

    @property
    def computed(self) -> dict[str, float]:
        """적은 값이 없어 계산한 값으로 사이징한 칸 → 그 값 — Turns(스템 값으로) · Stroke time(밸브 크기로).
        격자는 이 칸을 흐리게 보이고, 데이터시트 · 견적서는 이 값을 싣는다."""
        used = {"number_of_turns": self.turns, "stroke_time_s": self.required_stroke_time_s}
        return {key: value for key, value in used.items() if getattr(self, key) is None and value is not None}


def with_safety_factor(value: float | None, required_pct: float, included_pct: float = 0.0) -> float | None:
    """밸브 값 → 사이징에 쓰는 요구 값 — SST 식 그대로다 (사용자 결정 2026-12-05, docs/sst.md 사용 안내서 7쪽).

    요구 = 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %). 시팅 · 모듈레이팅, 토크 · 추력에 같은 식이다.
    - Required % · Modulating %: 지정된 SF를 더한다(Inside Sales Guide p.54–55).
    - Included %: 밸브 값에 이미 들어 있는 SF를 뺀다(ISG p.55: 밸브메이커 SF를 빼고 사용자 SF를 넣는다).
      하한은 없다 — Included가 더 크면 요구가 밸브 값보다 작아진다.
    """
    if value is None:
        return None
    return value * (1 + required_pct / 100) / (1 + (included_pct or 0.0) / 100)


# 줄의 안전율 칸(S–V열) → 그 칸이 비었을 때 쓰는 Batch settings 안전율 표의 칸
SAFETY_CELLS = {"sf_torque_pct": "seating_pct", "sf_modulating_torque_pct": "modulating_pct",
                "sf_thrust_pct": "seating_pct", "sf_modulating_thrust_pct": "modulating_pct"}


@dataclass(frozen=True)
class Requirement:
    """사이징에 쓰는 요구 — 밸브 줄 + 그 줄의 설정(Batch settings에 줄이 덮어쓴 값, line_settings)."""

    line: ValveLine
    settings: Settings

    # ── SST 속성 이름 그대로 ──
    @property
    def required_turn_type(self) -> str:
        return self.settings.turn_type

    @property
    def requires_gearbox(self) -> str:
        """Any · Yes · No (SST a_requires_gearbox) — 줄의 설정 값. 그 밖의 값은 Any로 본다."""
        return self.settings.requires_gearbox if self.settings.requires_gearbox in REQUIRES_GEARBOX else "Any"

    @property
    def modulating_duty(self) -> bool:
        return self.settings.duty == "Modulating"

    @property
    def safety(self) -> SafetyFactor:
        return self.settings.safety_for(self.settings.turn_type, self.settings.duty)

    def _safety_pct(self, cell: str) -> float | None:
        """줄의 안전율 칸 하나에 쓰는 값(%) — 줄에 적은 값이 먼저다. 없으면 Batch settings 안전율 표의 값(SAFETY_CELLS),
        그것도 없으면 None이다(0 %로 계산한다 — SST의 기본값)."""
        typed = getattr(self.line, cell)
        return typed if typed is not None else getattr(self.safety, SAFETY_CELLS[cell])

    @property
    def seating_safety_factor_pct(self) -> float:
        return self._safety_pct("sf_torque_pct") or 0.0

    @property
    def thrust_safety_factor_pct(self) -> float:
        return self._safety_pct("sf_thrust_pct") or 0.0

    @property
    def modulating_safety_factor_pct(self) -> float:
        return self._safety_pct("sf_modulating_torque_pct") or 0.0

    @property
    def modulating_thrust_safety_factor_pct(self) -> float:
        return self._safety_pct("sf_modulating_thrust_pct") or 0.0

    @property
    def computed(self) -> dict[str, float]:
        """적지 않아 다른 데서 온 값으로 사이징한 줄 칸 → 그 값 — 줄이 계산한 Turns · Stroke time(ValveLine.computed)과
        Batch settings 안전율 표에서 온 안전율(S–V열). 격자는 이 칸을 흐리게 보이고, 데이터시트 · 견적서는 이 값을 싣는다.
        쓰지 않은 값은 없다 — Modulating 안전율은 Modulating 줄에만 쓴다. 표의 칸도 비었으면 없다(0 %로 계산했다)."""
        used = {cell: self._safety_pct(cell) for cell, source in SAFETY_CELLS.items()
                if getattr(self.line, cell) is None and (self.modulating_duty or source != "modulating_pct")}
        return self.line.computed | {cell: pct for cell, pct in used.items() if pct is not None}

    @property
    def included_safety_factor_pct(self) -> float:
        """밸브 토크 · 추력에 이미 들어 있는 SF. Batch settings 안전율 표에만 있다 — 줄별 칸은 두지 않는다(사용자 결정 2026-12-02)."""
        return self.safety.included_pct or 0.0

    @property
    def coupling_text(self) -> str:
        """받은 Coupling type 글 (줄 값, 없으면 Batch settings 값)."""
        return str(self.line.coupling_type or self.settings.coupling_type or "").strip()

    @property
    def coupling_unknown(self) -> bool:
        """Coupling type 글이 있는데 아는 이름(COUPLING_KINDS)이 아니다 — 글자로 추측하지 않고 추력 요구로 정한다."""
        return bool(self.coupling_text) and coupling_kind(self.coupling_text) is None

    @property
    def coupling_type(self) -> str:
        """thrust(rising stem) / non-thrust. 아는 이름이면 그 뜻이고, 비었거나 모르는 이름이면 추력 요구가 있을 때 thrust다
        (SST는 비우면 어떤 커플링이든 낸다 — docs/sst.md. 이 도구는 베이스 하나를 정해 평가한다)."""
        return coupling_kind(self.coupling_text) or ("thrust" if self.line.seating_thrust_kn else "non-thrust")

    # ── 요구 값 (SF를 넣은 값) — SST 식, with_safety_factor ──
    @property
    def required_seating_torque_nm(self) -> float | None:
        return with_safety_factor(self.line.seating_torque_nm, self.seating_safety_factor_pct, self.included_safety_factor_pct)

    @property
    def required_seating_thrust_kn(self) -> float | None:
        return with_safety_factor(self.line.seating_thrust_kn, self.thrust_safety_factor_pct, self.included_safety_factor_pct)

    @property
    def required_modulating_torque_nm(self) -> float | None:
        return with_safety_factor(self.line.modulating_torque_nm, self.modulating_safety_factor_pct, self.included_safety_factor_pct)

    @property
    def required_modulating_thrust_kn(self) -> float | None:
        return with_safety_factor(self.line.modulating_thrust_kn, self.modulating_thrust_safety_factor_pct,
                                  self.included_safety_factor_pct)

    @property
    def stroke_time_window(self) -> tuple[float, float] | None:
        """SST: 요구 시간 × (1 − Time −%) … × (1 + Time +%) (docs/sst.md, Batch 939로 확인).
        요구 시간 = 적은 Stroke time, 없으면 밸브 크기로 낸 기본 시간(ValveLine.required_stroke_time_s)."""
        t = self.line.required_stroke_time_s
        if t is None:
            return None
        s = self.settings
        return t * (1 - s.stroke_time_tolerance_min_pct / 100), t * (1 + s.stroke_time_tolerance_max_pct / 100)
