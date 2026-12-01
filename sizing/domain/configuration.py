"""구성 → 최종 모델 (SST Product options + NOAH 옵션).

깡통 모델(조합) + 고른 옵션 → 최종 모델(NOAH 품명) + 원가 줄. 옵션 가능 여부는 OptionAvailability, 함께 못 쓰는 것은
Exclusions(`option=A` → `option=B`)가 정한다. 품명 꼴은 NOAH 관례 `MA01/0.75kW/43RPM/ON-OFF/SBWG-35-1SM`
(볼트 `3_Resources/제품/기어박스.md`)을 따른다 — 정식 주문 코드 체계는 없다(확인필요).
"""

from __future__ import annotations

from dataclasses import dataclass, field

from sizing.domain.catalog import Catalog, fmt
from sizing.domain.matching import Match
from sizing.domain.pricing import CostBreakdown, PriceBook
from sizing.domain.requirement import Requirement

MODE_OPTIONS = {"INCHING": "INCHING", "PCU": "MODULATING"}


@dataclass(frozen=True)
class OptionChoice:
    code: str
    name: str
    group: str | None
    available: object  # 'Y' · 'N' · NA · None
    blocked_by: str | None
    default: bool
    note: str | None


@dataclass
class FinalModel:
    match: Match
    options: tuple[str, ...]
    handwheel: str | None
    name: str
    cost: CostBreakdown
    problems: list[str] = field(default_factory=list)


def _parse(expr: str | None) -> tuple[str, str] | None:
    if not expr or "=" not in expr:
        return None
    k, v = expr.split("=", 1)
    return k.strip(), v.strip()


class Configurator:
    def __init__(self, catalog: Catalog, prices: PriceBook) -> None:
        self.catalog = catalog
        self.prices = prices

    def defaults(self, req: Requirement) -> set[str]:
        """1단계 설정과 줄 요구가 켜는 옵션."""
        on: set[str] = set(req.settings.option_cards)
        if req.modulating_duty:
            on.add("PCU")
        if req.settings.enclosure_type == "Explosionproof":
            on.add("EXP")
        return {o for o in on if o in self.catalog.options}

    def blocked(self, chosen: set[str]) -> dict[str, str]:
        """Exclusions: 고른 옵션 때문에 못 쓰는 옵션 → 규칙."""
        out: dict[str, str] = {}
        for ex in self.catalog.exclusions:
            when, then = _parse(ex.when), _parse(ex.then_not)
            if not when or not then or when[0] != "option" or then[0] != "option":
                continue
            if when[1] in chosen:
                out[then[1]] = f"{ex.rule}: {ex.when} → {ex.then_not}" + (f" ({ex.reason})" if ex.reason else "")
            if then[1] in chosen:
                out[when[1]] = f"{ex.rule}: {ex.when} → {ex.then_not}" + (f" ({ex.reason})" if ex.reason else "")
        return out

    def choices(self, match: Match, req: Requirement, chosen: set[str] | None = None) -> list[OptionChoice]:
        size = match.speed.size
        defaults = self.defaults(req)
        current = defaults if chosen is None else chosen
        blocked = self.blocked(current)
        return [OptionChoice(o.code, o.name_ko or o.code, o.group, self.catalog.availability(size, o.code),
                             blocked.get(o.code), o.code in defaults, self.catalog.availability_note(size, o.code))
                for o in self.catalog.options.values()]

    def final(self, match: Match, req: Requirement, options: set[str], handwheel: str | None = None) -> FinalModel:
        size, kw = match.speed.size, match.speed.motor_kw
        problems: list[str] = []
        for code in sorted(options):
            avail = self.catalog.availability(size, code)
            if avail == "N":
                problems.append(f"{code}: {size}에서 쓸 수 없다")
            elif avail is None:
                problems.append(f"{code}: {size} 가능 여부 미확인 (NOAH 기술)")
        for code, why in self.blocked(options).items():
            if code in options:
                problems.append(f"{code}: 함께 쓸 수 없다 — {why}")
        if "PCU" in options and not req.modulating_duty:
            # 엔진이 낸 모듈레이팅 정격(액추에이터 50%를 기어로 올린 값)과 모듈레이팅 요구(비면 시팅 요구)를 비교한다
            mod_rated = match.values.get("CbRatedModulatingTorque")
            mod_need = req.required_modulating_torque_nm
            if mod_need is None:
                mod_need = req.required_seating_torque_nm
            if mod_rated is not None and mod_need is not None and mod_rated < mod_need:
                problems.append(f"PCU(비례제어)는 최대 토크의 50%로 선정한다: 모듈레이팅 정격 {mod_rated:.0f} < {mod_need:.0f} N·m — "
                                "1단계 Valve duty를 Modulating으로 바꿔 다시 계산한다 (MA-KR-2025 p.4)")
        mode = next((MODE_OPTIONS[o] for o in ("PCU", "INCHING") if o in options), "ON-OFF")
        extra = [o for o in sorted(options) if o not in MODE_OPTIONS]
        parts = [size, f"{fmt(kw)}kW", f"{fmt(match.speed.rpm)}RPM", mode, *extra]
        if match.gearbox:
            parts.append(match.gearbox.name)
        cost = CostBreakdown([self.prices.actuator(size, kw), *[self.prices.option(o, size) for o in sorted(options)]])
        if match.gearbox:
            cost.lines.append(self.prices.gearbox(match.gearbox.name))
        return FinalModel(match, tuple(sorted(options)), handwheel, "/".join(parts), cost, problems)
