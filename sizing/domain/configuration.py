"""Configuration(구성) — 사이징이 고른 조합(Matching result)에 옵션을 붙여 Item name(NOAH 품명)과 원가를 낸다 (sizing.xlsx Options).

사용자 결정 (2026-12-02): 사이징은 액추에이터 · 기어박스로만 하고, 옵션은 조합을 고른 뒤 구성에서 붙인다.
화면의 말(사용자 결정 2026-12-15): Configuration = Product options(고른 제품이 내는 것 가운데 고르기 — 핸들 · 플랜지 · 커플링 · 전원,
SST의 말) + Options(원본 Options의 옵션) → Item name. 가격은 그다음(Price)이다.
사이징 엔진은 옵션을 모른다 — 순위 가격도 액추에이터 + 기어로만 매긴다.
- `OptionCatalog`: 옵션 — 쓸 수 있는 계열 · 크기(available_for · not_for)와 그 옵션이 기본으로 붙는 요구(added_when).
- `Configurator`: 기본 옵션 = 줄의 Control type + 요구가 붙이는 옵션(Options.added_when: 예 Modulating → PCU · Explosionproof →
  EXP · 옵션 전압 → HV600). 고를 수 있는 옵션 · Item name · 원가 줄을 낸다. 기본 옵션이 빠져 있으면 Problems에 적는다
  (SST는 고른 제품을 바꾸면 Product options를 처음으로 돌린다 — docs/sst.md. 여기서는 기본 옵션을 늘 다시 계산한다).
- Item name 꼴은 NOAH 관례 `크기/kW/RPM/제어/옵션…/기어` (볼트 `3_Resources/제품/기어박스.md`) — 정식 주문 코드 체계는 없다(확인필요).
  제어 자리는 고른 옵션의 Item name 표기(Options.item_name_token, 예: PCU → MODULATING)이고, 없으면 계열의 기본 제어 표기
  (ActuatorRanges.default_control, 예: ON-OFF)다. 표기가 없는 옵션은 코드로 붙는다. 코드는 옵션 이름을 모른다.
"""

from __future__ import annotations

from collections.abc import Callable
from dataclasses import dataclass, field
from typing import Any

from sizing.domain.catalog import ActuatorModel, Tables, fmt, from_columns, items, listed
from sizing.domain.evaluation import Evaluation
from sizing.domain.pricing import Bom, CostBreakdown, PriceBook
from sizing.domain.requirement import Requirement
from sizing.domain.values import NA, at_least, known


@dataclass(frozen=True)
class Option:
    code: str
    group: str | None
    name: str | None
    description: str | None
    available_for: Any = None  # 계열 · 크기 목록 (빈 칸 = 미확인)
    not_for: Any = None        # 쓸 수 없는 크기 (N/A = 없다)
    condition: str | None = None
    item_name_token: str | None = None  # Item name의 제어 자리 표기 (예: PCU → MODULATING). 없으면 코드로 붙는다
    modulating_rating: Any = None       # Y = 이 옵션은 모듈레이팅 정격(최대 토크 × 계열 비율)으로 다시 본다
    added_when: Any = None              # 이 요구가 있으면 기본으로 붙는다 (예: supply=option). N/A = 저절로 붙지 않는다

    def availability(self, model: ActuatorModel) -> str | None:
        """'Y' · 'N' · None(미확인) — 쓸 수 없는 크기가 먼저다."""
        if model.size in items(self.not_for):
            return "N"
        allowed = items(self.available_for)
        return "Y" if model.size in allowed or (model.range is not None and model.range in allowed) else None


def option_title(code: str, name: str | None) -> str:
    """옵션을 보이는 글 — `코드 — 이름`. 이름이 없거나 코드와 같으면 코드만 적는다(`HART — HART`로 적지 않는다)."""
    return code if not name or name == code else f"{code} — {name}"


def _option_voltage(req: Requirement, e: Evaluation | None) -> bool:
    s = req.settings
    return e is not None and s.voltage_v is not None and \
        e.model.supply.availability(s.voltage_v, s.phase, s.frequency_hz) == "옵션"


# 옵션이 붙는 요구(Options.added_when, schema OPTION_TRIGGERS) → 그 요구가 이 줄 · 조합에 있는가
TRIGGERS: dict[str, Callable[[Requirement, Evaluation | None], bool]] = {
    "duty=Modulating": lambda req, e: req.modulating_duty,
    "enclosure=Explosionproof": lambda req, e: req.settings.enclosure_type == "Explosionproof",
    "supply=option": _option_voltage,
}
# 그 요구를 화면 글(Problems)에 적는 말
TRIGGER_WORDS = {"duty=Modulating": "Duty Modulating", "enclosure=Explosionproof": "Enclosure type Explosionproof",
                 "supply=option": "옵션 전압"}


def _rows(tables: Tables, name: str) -> list[dict[str, Any]]:
    return list(tables.get(name, []))


class OptionCatalog:
    """옵션 (sizing.xlsx Options)."""

    def __init__(self, sizing: Tables) -> None:
        self.options = {r["option"]: from_columns(Option, r, code=r["option"], available_for=listed(r.get("available_for")),
                                                  not_for=listed(r.get("not_for")))
                        for r in _rows(sizing, "Options")}

    def availability(self, code: str, model: ActuatorModel) -> str | None:
        """'Y' · 'N' · None(미확인 — 옵션이 없거나 그 크기에 적힌 것이 없다)."""
        o = self.options.get(code)
        return None if o is None else o.availability(model)

    def condition(self, code: str, model: ActuatorModel) -> str | None:
        """그 옵션을 쓸 때의 조건(원본 Options.condition, 예: S2-15분 정격) — 그 모델에 쓸 수 있는지 아는 옵션만."""
        o = self.options.get(code)
        return o.condition if o is not None and o.availability(model) is not None else None

    def triggered(self, req: Requirement, evaluation: Evaluation | None) -> set[str]:
        """요구가 붙이는 옵션 — 그 옵션의 added_when 요구가 이 줄 · 조합에 있을 때."""
        return {o.code for o in self.options.values() if o.added_when in TRIGGERS and TRIGGERS[o.added_when](req, evaluation)}


@dataclass(frozen=True)
class OptionChoice:
    code: str
    name: str
    group: str | None
    available: object  # 'Y' · 'N' · None
    default: bool
    condition: str | None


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
        """기본 옵션 = Control type 카드 + 요구가 붙이는 옵션(Options.added_when)."""
        on = set(req.settings.option_cards) | self.catalog.triggered(req, evaluation)
        return {o for o in on if o in self.catalog.options}

    def choices(self, evaluation: Evaluation, req: Requirement) -> list[OptionChoice]:
        model = evaluation.model
        defaults = self.defaults(req, evaluation)
        return [OptionChoice(o.code, o.name or o.code, o.group, self.catalog.availability(o.code, model),
                             o.code in defaults, self.catalog.condition(o.code, model))
                for o in self.catalog.options.values()]

    def final(self, evaluation: Evaluation, req: Requirement, options: set[str], handwheel: str | None = None) -> FinalModel:
        """고른 조합 + 옵션 + 핸들 → 최종 모델. 그대로 실을 수 없는 것은 Problems에 적는다 — 말없이 빼거나 싣지 않는다:
        쓸 수 없는 옵션, 빠진 기본 옵션, 원본에 없는 Control type 카드, 그 모델에 없는 핸들."""
        model, speed = evaluation.model, evaluation.speed
        size, kw = speed.size, speed.motor_kw
        problems: list[str] = []
        for code in sorted(options):
            avail = self.catalog.availability(code, model)
            if avail == "N":
                problems.append(f"{code}: {size}에서 사용 불가")
            elif avail is None:
                problems.append(f"{code}: {size} 가능 여부 미확인")
        modulating = [c for c in sorted(options) if c in self.catalog.options and self.catalog.options[c].modulating_rating == "Y"]
        if modulating and not req.modulating_duty:
            # 엔진이 낸 모듈레이팅 정격(액추에이터 토크 × 계열 비율을 기어로 올린 값)과 모듈레이팅 요구(비면 시팅 요구)를 비교한다
            mod_rated = evaluation.performance.rated_modulating_torque
            mod_need = req.required_modulating_torque_nm
            if mod_need is None:
                mod_need = req.required_seating_torque_nm
            pct = model.modulating_torque_pct
            if pct is NA:
                problems.append(f"{', '.join(modulating)}: {model.range_name} 모듈레이팅 정격 없음")
            elif mod_rated is None:
                problems.append(f"{', '.join(modulating)}: {model.range_name} 모듈레이팅 정격 비율 미확인")
            elif mod_need is not None and not at_least(mod_rated, mod_need):
                t = req.settings.units.quantity("torque")
                problems.append(f"{', '.join(modulating)}: 모듈레이팅 정격(최대 토크의 {fmt(pct)}%)으로 선정 필요 — "
                                f"{t.fixed(mod_rated, 0)} < {t.fixed(mod_need, 0)} {t.name}. "
                                "줄의 Duty를 Modulating으로 바꾼 뒤 [Match] 다시 실행")
        for code in sorted(self.defaults(req, evaluation) - set(options)):
            added_when = self.catalog.options[code].added_when
            why = "Control type" if code in req.settings.option_cards else TRIGGER_WORDS.get(added_when, added_when)
            problems.append(f"{code}: 이 줄의 요구({why})로 추가되는 옵션이 빠져 있음")
        for code in sorted(set(req.settings.option_cards) - set(self.catalog.options)):
            problems.append(f"{code}: Control type으로 선택한 옵션이 마스터 데이터 Options에 없음 — 추가하지 못함")
        if handwheel and handwheel not in {h.hw_type for h in model.handwheels}:
            problems.append(f"Handwheel {handwheel}: {size}에 없는 핸드휠 — 포함하지 않음")
            handwheel = None
        tokens = [self.catalog.options[c].item_name_token for c in sorted(options)
                  if c in self.catalog.options and self.catalog.options[c].item_name_token]
        modes = tokens or ([model.default_control] if model.default_control else [])  # 표기가 여럿이면 모두 적는다 — 하나만 남기지 않는다
        extra = [c for c in sorted(options) if not (c in self.catalog.options and self.catalog.options[c].item_name_token)]
        gearbox = evaluation.gearbox.name if evaluation.gearbox else None
        # 품명에 플랜지를 적는다(사용자 결정 2026-12-15): 크기 뒤에 그 모델의 플랜지, 기어 뒤에 그 조합의 출력 플랜지 — 모르면 적지 않는다
        own = [model.flange] if known(model.flange) else []
        out = [evaluation.output_flange] if gearbox and evaluation.output_flange else []
        parts = [size, *own, f"{fmt(kw)}kW", f"{fmt(speed.rpm)}RPM", *modes, *extra, *([gearbox, *out] if gearbox else [])]
        cost = self.prices.cost(Bom(size, kw, gearbox, tuple(sorted(options)), model.range))
        return FinalModel(evaluation, tuple(sorted(options)), handwheel, "/".join(parts), cost, problems)
