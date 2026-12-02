"""Product options — 사이징이 고른 조합(Matching result)에 옵션을 붙여 Item name(NOAH 품명)과 원가를 낸다 (configuration.xlsx).

사용자 결정 (2026-12-02): 사이징 원본은 액추에이터 · 기어박스뿐이고, 옵션은 조합을 고른 뒤 Product options에서 붙인다.
사이징 엔진은 옵션을 모른다 — 순위 가격도 액추에이터 + 기어로만 매긴다.
- `OptionCatalog`: 옵션(쓸 수 있는 계열 · 크기 available_for · not_for), 옵션을 붙이는 규칙(OptionRules),
  함께 쓸 수 없는 옵션(Exclusions).
- `Configurator`: 기본 옵션 = 줄의 Control type + 규칙이 붙이는 옵션(OptionRules: 예 Modulating → PCU · Explosionproof →
  EXP · 옵션 전압 → HV600). 고를 수 있는 옵션 · 막힘 · Item name · 원가 줄을 낸다.
- Item name 꼴은 NOAH 관례 `크기/kW/RPM/제어/옵션…/기어` (볼트 `3_Resources/제품/기어박스.md`) — 정식 주문 코드 체계는 없다(확인필요).
  제어 자리는 고른 옵션의 Item name 표기(Options.item_name_token, 예: PCU → MODULATING)이고, 없으면 계열의 기본 제어 표기
  (ActuatorRanges.default_control, 예: ON-OFF)다. 표기가 없는 옵션은 코드로 붙는다. 코드는 옵션 이름을 모른다.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from sizing.domain.catalog import ActuatorModel, Tables, fmt, items, listed
from sizing.domain.evaluation import Evaluation
from sizing.domain.pricing import Bom, CostBreakdown, PriceBook
from sizing.domain.requirement import Requirement

@dataclass(frozen=True)
class Option:
    code: str
    group: str | None
    name: str | None
    description: str | None
    source: str | None
    available_for: Any = None  # 계열 · 크기 목록 (빈 칸 = 미확인)
    not_for: Any = None        # 쓸 수 없는 크기 (N/A = 없다)
    condition: str | None = None
    item_name_token: str | None = None  # Item name의 제어 자리 표기 (예: PCU → MODULATING). 없으면 코드로 붙는다
    modulating_rating: Any = None       # Y = 이 옵션은 모듈레이팅 정격(최대 토크 × 계열 비율)으로 다시 본다

    def availability(self, model: ActuatorModel) -> str | None:
        """'Y' · 'N' · None(미확인) — 쓸 수 없는 크기가 먼저다."""
        if model.size in items(self.not_for):
            return "N"
        allowed = items(self.available_for)
        return "Y" if model.size in allowed or (model.range is not None and model.range in allowed) else None


@dataclass(frozen=True)
class OptionRule:
    """어떤 요구가 어떤 옵션을 붙이나 (configuration OptionRules) — 예: supply=option → HV600."""

    rule: str
    when: str
    option: str
    reason: str | None
    source: str | None


@dataclass(frozen=True)
class Exclusion:
    """함께 쓸 수 없는 옵션 (configuration Exclusions)."""

    rule: str
    option: str
    excludes: str
    reason: str | None
    source: str | None


def _option_voltage(req: Requirement, e: Evaluation | None) -> bool:
    s = req.settings
    return e is not None and s.voltage_v is not None and \
        e.model.supply.availability(s.voltage_v, s.phase, s.frequency_hz) == "옵션"


# 옵션 규칙의 요구(OptionRules.when, schema RULE_TRIGGERS) → 그 요구가 이 줄 · 조합에 있는가
TRIGGERS: dict[str, Callable[[Requirement, Evaluation | None], bool]] = {
    "duty=Modulating": lambda req, e: req.modulating_duty,
    "enclosure=Explosionproof": lambda req, e: req.settings.enclosure_type == "Explosionproof",
    "supply=option": _option_voltage,
}


def _rows(tables: Tables, name: str) -> list[dict[str, Any]]:
    return list(tables.get(name, []))


class OptionCatalog:
    """구성 원본의 객체 — 옵션 · 옵션 규칙 · 배제."""

    def __init__(self, configuration: Tables) -> None:
        self.options = {r["option"]: Option(r["option"], r.get("group"), r.get("name"), r.get("description"), r.get("source"),
                                            listed(r.get("available_for")), listed(r.get("not_for")), r.get("condition"),
                                            r.get("item_name_token"), r.get("modulating_rating"))
                        for r in _rows(configuration, "Options")}
        self.rules = [OptionRule(r["rule"], r.get("when"), r.get("option"), r.get("reason"), r.get("source"))
                      for r in _rows(configuration, "OptionRules")]
        self.exclusions = [Exclusion(r["rule"], r.get("option"), r.get("excludes"), r.get("reason"), r.get("source"))
                           for r in _rows(configuration, "Exclusions")]

    def availability(self, code: str, model: ActuatorModel) -> str | None:
        """'Y' · 'N' · None(미확인 — 옵션이 없거나 그 크기에 적힌 것이 없다)."""
        o = self.options.get(code)
        return None if o is None else o.availability(model)

    def note(self, code: str, model: ActuatorModel) -> str | None:
        o = self.options.get(code)
        return o.condition if o is not None and o.availability(model) is not None else None

    def triggered(self, req: Requirement, evaluation: Evaluation | None) -> set[str]:
        """규칙이 붙이는 옵션 — 그 규칙의 요구가 이 줄 · 조합에 있을 때."""
        return {r.option for r in self.rules if TRIGGERS.get(r.when, lambda q, e: False)(req, evaluation)}


@dataclass(frozen=True)
class OptionChoice:
    code: str
    name: str
    group: str | None
    available: object  # 'Y' · 'N' · None
    blocked_by: str | None
    default: bool
    note: str | None


@dataclass
class FinalModel:
    match: Evaluation
    options: tuple[str, ...]
    handwheel: str | None
    name: str
    cost: CostBreakdown
    problems: list[str] = field(default_factory=list)


class Configurator:
    def __init__(self, options: OptionCatalog, prices: PriceBook) -> None:
        self.catalog = options
        self.prices = prices

    def defaults(self, req: Requirement, evaluation: Evaluation | None = None) -> set[str]:
        """기본 옵션 = Control type 카드 + 규칙이 붙이는 옵션(OptionRules)."""
        on = set(req.settings.option_cards) | self.catalog.triggered(req, evaluation)
        return {o for o in on if o in self.catalog.options}

    def blocked(self, chosen: set[str]) -> dict[str, str]:
        """Exclusions: 고른 옵션 때문에 못 쓰는 옵션 → 규칙."""
        out: dict[str, str] = {}
        for ex in self.catalog.exclusions:
            why = f"{ex.rule}: option={ex.option} → option={ex.excludes}" + (f" ({ex.reason})" if ex.reason else "")
            if ex.option in chosen:
                out[ex.excludes] = why
            if ex.excludes in chosen:
                out[ex.option] = why
        return out

    def choices(self, evaluation: Evaluation, req: Requirement, chosen: set[str] | None = None) -> list[OptionChoice]:
        model = evaluation.model
        defaults = self.defaults(req, evaluation)
        current = defaults if chosen is None else chosen
        blocked = self.blocked(current)
        return [OptionChoice(o.code, o.name or o.code, o.group, self.catalog.availability(o.code, model),
                             blocked.get(o.code), o.code in defaults, self.catalog.note(o.code, model))
                for o in self.catalog.options.values()]

    def final(self, evaluation: Evaluation, req: Requirement, options: set[str], handwheel: str | None = None) -> FinalModel:
        model, speed = evaluation.model, evaluation.speed
        size, kw = speed.size, speed.motor_kw
        problems: list[str] = []
        for code in sorted(options):
            avail = self.catalog.availability(code, model)
            if avail == "N":
                problems.append(f"{code}: {size}에서 쓸 수 없다")
            elif avail is None:
                problems.append(f"{code}: {size} 가능 여부 미확인 ({model.who})")
        for code, why in self.blocked(options).items():
            if code in options:
                problems.append(f"{code}: 함께 쓸 수 없다 — {why}")
        modulating = [c for c in sorted(options) if c in self.catalog.options and self.catalog.options[c].modulating_rating == "Y"]
        if modulating and not req.modulating_duty:
            # 엔진이 낸 모듈레이팅 정격(액추에이터 토크 × 계열 비율을 기어로 올린 값)과 모듈레이팅 요구(비면 시팅 요구)를 비교한다
            mod_rated = evaluation.performance.rated_modulating_torque
            mod_need = req.required_modulating_torque_nm
            if mod_need is None:
                mod_need = req.required_seating_torque_nm
            pct = model.modulating_torque_pct
            if mod_rated is None:
                problems.append(f"{', '.join(modulating)}: {model.range_name} 모듈레이팅 정격 비율 미확인 ({model.who})")
            elif mod_need is not None and mod_rated < mod_need:
                problems.append(f"{', '.join(modulating)}: 모듈레이팅 정격(최대 토크의 {fmt(pct)}%)으로 선정한다 — "
                                f"{mod_rated:.0f} < {mod_need:.0f} N·m. 줄의 Duty를 Modulating으로 바꿔 다시 Match한다 "
                                f"({model.spec.source('modulating_torque_pct')})")
        tokens = [self.catalog.options[c].item_name_token for c in sorted(options)
                  if c in self.catalog.options and self.catalog.options[c].item_name_token]
        default_control = model.actuator_range.default_control if model.actuator_range else None
        mode = tokens[0] if tokens else default_control
        extra = [c for c in sorted(options) if not (c in self.catalog.options and self.catalog.options[c].item_name_token)]
        gearbox = evaluation.gearbox.name if evaluation.gearbox else None
        parts = [size, f"{fmt(kw)}kW", f"{fmt(speed.rpm)}RPM", *([mode] if mode else []), *extra, *([gearbox] if gearbox else [])]
        cost = self.prices.cost(Bom(size, kw, gearbox, tuple(sorted(options)), model.range))
        return FinalModel(evaluation, tuple(sorted(options)), handwheel, "/".join(parts), cost, problems)
