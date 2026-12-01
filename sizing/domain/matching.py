"""조합 거르기와 순위 — SST Matching (docs/sst.md)과 AX2009 RQM Warnings (docs/rqm.md).

- 후보 = 조합(SST Combination). 이 단계는 MA·MS 직결(multi-turn)이다. 기어 조합은 3·4단계에서 더한다.
- 조합 값은 SST `Cb*` 이름으로 계산한다. 표에 저장하지 않는다(CLAUDE.md).
- 순위: 순위 가격(CbRankPrice) 오름차순, 같으면 동순위 "=n"(SST). 가격이 없으면 정격 토크 → kW. ⚠는 순위를 바꾸지 않는다.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Callable

from sizing.domain.catalog import Catalog, Coupling, Speed, fmt
from sizing.domain.requirement import Requirement
from sizing.domain.status import Status, worst
from sizing.domain.values import NA, known

MODULATING_TORQUE_FACTOR = 0.5  # MA 카탈로그 2025 p.4 각주: 비례제어 모델은 최대 토크의 50% 미만으로 선정


@dataclass(frozen=True)
class Check:
    """점검 하나의 결과. name은 RQM Warnings 이름을 쓴다(Low torque, Stroke time …)."""

    name: str
    status: Status
    message: str
    source: str | None = None


@dataclass(frozen=True)
class TraceLine:
    """계산 근거 한 줄: 무엇을 · 식 · 결과 · 출처. 화면과 데이터시트가 같은 줄을 쓴다."""

    label: str
    expr: str
    result: str
    source: str | None = None


@dataclass
class Match:
    """조합 하나와 그 계산 값 (SST SelectedMatchedProduct)."""

    speed: Speed
    coupling: Coupling | None
    gearbox: Any = None
    checks: list[Check] = field(default_factory=list)
    trace: list[TraceLine] = field(default_factory=list)
    values: dict[str, Any] = field(default_factory=dict)
    rank_price: float | None = None
    rank: str = ""

    @property
    def status(self) -> Status:
        return worst([c.status for c in self.checks])

    @property
    def label(self) -> str:
        """SST Matching result 꼴."""
        return self.speed.label + (f" / {self.gearbox}" if self.gearbox else "")

    @property
    def warnings(self) -> list[Check]:
        return [c for c in self.checks if c.status is not Status.OK]


@dataclass
class LineResult:
    line_id: str
    matches: list[Match]
    rejected: list[Match]
    input_issues: list[str]

    @property
    def best(self) -> Match | None:
        return self.matches[0] if self.matches else None


def _num(v: Any) -> float | None:
    return float(v) if known(v) else None


def _pct(part: float | None, whole: float | None) -> float | None:
    if part is None or not whole:
        return None
    return part / whole * 100


PriceFn = Callable[[Match], float | None]


class Matcher:
    """MA·MS 직결 후보를 만들고 점검하고 순위를 매긴다."""

    def __init__(self, catalog: Catalog, price_of: PriceFn | None = None) -> None:
        self.catalog = catalog
        self.price_of = price_of or (lambda m: None)

    # ── 후보 ──
    def candidates(self, req: Requirement) -> list[Match]:
        s = req.settings
        out: list[Match] = []
        if s.requires_gearbox == "Yes" or req.required_turn_type != "Multi":
            return out
        for act in self.catalog.sizes_in(s.actuator_ranges):
            couplings = self.catalog.couplings_for(act.size, req.coupling_type) or [None]
            for speed in self.catalog.speeds_for(act.size, s.phase, s.frequency_hz):
                for coupling in couplings:
                    out.append(Match(speed, coupling))
        return out

    # ── 한 줄 ──
    def match(self, req: Requirement) -> LineResult:
        issues = self.input_issues(req)
        evaluated = [self.evaluate(m, req) for m in self.candidates(req)]
        ok = [m for m in evaluated if m.status.selectable]
        rejected = [m for m in evaluated if not m.status.selectable]
        self.rank(ok, req)
        return LineResult(req.line.line_id, ok, rejected, issues)

    @staticmethod
    def input_issues(req: Requirement) -> list[str]:
        out = []
        if req.line.seating_torque_nm is None:
            out.append("Valve required torque가 없다")
        if req.required_turn_type == "Multi" and req.line.number_of_turns is None:
            out.append("Turns가 없다 — 작동시간을 계산할 수 없다")
        if req.included_safety_factor_pct:
            out.append(f"Included % {fmt(req.included_safety_factor_pct)} — 뜻을 확인하기 전까지 더하지 않고 확인필요로 둔다")
        return out

    def evaluate(self, m: Match, req: Requirement) -> Match:
        sp, cp, act = m.speed, m.coupling, self.catalog.actuators.get(m.speed.size)
        v = m.values
        add = m.checks.append
        trace = m.trace.append

        # 정격 토크 = 모터·속도 최대 토크, 베이스 최대 토크가 더 작으면 그 값 (MA 카탈로그 2025 p.4 토크 테이블, p.9 베이스)
        motor_t = _num(sp.max_torque_nm)
        base_t = _num(cp.max_torque_nm) if cp else None
        if motor_t is None:
            add(Check("Low torque", Status.NOT_EVALUABLE, f"{sp.label} 최대 토크가 비었다 (NOAH 기술)", sp.source))
            return m
        rated = min(motor_t, base_t) if base_t is not None else motor_t
        v["CbRatedTorque"] = rated
        trace(TraceLine("정격 토크 (CbRatedTorque)",
                        f"모터 최대 {fmt(motor_t)}" + (f", {cp.name} 최대 {fmt(base_t)} 중 작은 값" if base_t is not None else ""),
                        f"{fmt(rated)} N·m", sp.source))
        if cp is not None and base_t is None:
            add(Check("Low torque", Status.CHECK, f"{cp.name} 최대 토크 미확인 — 모터 최대 토크로 봤다 (NOAH 기술)", cp.source))
        for c in self.catalog.open_conflicts("ActuatorSpeeds", sp.row_key, "max_torque_nm"):
            add(Check("Low torque", Status.CHECK, f"출처 충돌: {c.value_a} ({c.source_a}) / {c.value_b} ({c.source_b})"))

        # 요구 토크 (Inside Sales Guide p.54–55: 지정된 SF만 더한다)
        need = req.required_seating_torque_nm
        if need is None:
            add(Check("Low torque", Status.CLARIFY, "Valve required torque가 없다"))
        else:
            trace(TraceLine("요구 토크", f"{fmt(req.line.seating_torque_nm)} × (1 + {fmt(req.seating_safety_factor_pct)}%)",
                            f"{need:.1f} N·m", "ISG-2026 p.54–55"))
            v["RatedTorqueSafetyFactorResult"] = _pct(rated, req.line.seating_torque_nm)
            if rated >= need:
                add(Check("Low torque", Status.OK, f"{fmt(rated)} ≥ {need:.1f} N·m"))
            else:
                short = (need - rated) / need * 100
                add(Check("Low torque", Status.FAIL, f"{fmt(rated)} < {need:.1f} N·m ({short:.1f}% 모자람)"))
        if req.included_safety_factor_pct:
            add(Check("Low torque", Status.CHECK, "Included % 뜻 확인필요 (SST·RQM 문서에 정의가 없다)", "docs/rqm.md"))

        # 모듈레이팅 (MA 카탈로그 2025 p.4 각주: 최대 토크의 50% 미만)
        mod_rated = rated * MODULATING_TORQUE_FACTOR
        v["CbRatedModulatingTorque"] = mod_rated
        if req.modulating_duty:
            mod_need = req.required_modulating_torque_nm or need
            if mod_need is not None:
                trace(TraceLine("모듈레이팅 정격", f"{fmt(rated)} × 50%", f"{mod_rated:.1f} N·m", "MA-KR-2025 p.4"))
                v["ModulatingTorqueSafetyFactorResult"] = _pct(mod_rated, req.line.modulating_torque_nm or req.line.seating_torque_nm)
                status = Status.OK if mod_rated >= mod_need else Status.FAIL
                add(Check("Low torque", status, f"모듈레이팅 {mod_rated:.1f} {'≥' if status is Status.OK else '<'} {mod_need:.1f} N·m",
                          "MA-KR-2025 p.4"))

        # 추력 (thrust 베이스) · resultant thrust (ISG p.67–72, SST로 확인)
        thrust_need = req.required_seating_thrust_kn
        base_f = _num(cp.max_thrust_kn) if cp else None
        v["CbRatedThrust"] = base_f
        if thrust_need is not None:
            if req.coupling_type != "thrust":
                add(Check("Low thrust", Status.FAIL, "추력 요구가 있는데 non-thrust 베이스다"))
            elif base_f is None:
                add(Check("Low thrust", Status.NOT_EVALUABLE, f"{sp.size} 베이스 최대 추력이 비었다 (NOAH 기술)"))
            else:
                trace(TraceLine("요구 추력", f"{fmt(req.line.seating_thrust_kn)} × (1 + {fmt(req.thrust_safety_factor_pct)}%)",
                                f"{thrust_need:.1f} kN", "ISG-2026 p.54–55"))
                v["RatedThrustSafetyFactorResult"] = _pct(base_f, req.line.seating_thrust_kn)
                ok = base_f >= thrust_need
                add(Check("Low thrust", Status.OK if ok else Status.FAIL,
                          f"베이스 {fmt(base_f)} {'≥' if ok else '<'} {thrust_need:.1f} kN", cp.source if cp else None))
            if req.line.seating_torque_nm:
                resultant = req.line.seating_thrust_kn * rated / req.line.seating_torque_nm
                v["ResultantThrustResult"] = resultant
                trace(TraceLine("Resultant thrust", f"{fmt(req.line.seating_thrust_kn)} × {fmt(rated)} ÷ {fmt(req.line.seating_torque_nm)}",
                                f"{resultant:.1f} kN", "ISG-2026 p.67–72"))
                if base_f is not None and resultant > base_f:
                    add(Check("Resultant thrust", Status.CHECK,
                              f"토크 스위치를 정격까지 쓰면 추력 {resultant:.1f} kN > 베이스 {fmt(base_f)} kN — 설정 토크를 낮춘다",
                              "ISG-2026 p.67–72"))

        # 작동시간 = turns ÷ rpm × 60 (ISG p.69–70)
        turns = req.line.number_of_turns
        v["CbOutputRPM"] = sp.rpm
        v["ActuatorSpeedRPM"] = sp.rpm
        v["GearboxRatio"] = 1.0
        if turns is None:
            add(Check("Stroke time", Status.CLARIFY, "Turns가 없어 작동시간을 계산할 수 없다"))
        else:
            t = turns / sp.rpm * 60
            v["StrokeTimeResult"] = t
            trace(TraceLine("작동시간", f"{fmt(turns)} turns ÷ {fmt(sp.rpm)} rpm × 60", f"{t:.1f} s", "ISG-2026 p.69–70"))
            window = req.stroke_time_window
            if window is None:
                add(Check("Stroke time", Status.CLARIFY, "Stroke time 요구가 없다 — 시간으로 거르지 않았다"))
            else:
                lo, hi = window
                inside = lo <= t <= hi
                status = Status.OK if inside else (Status.CHECK if req.settings.match_torque_only else Status.FAIL)
                add(Check("Stroke time", status, f"{t:.1f} s, 허용 {lo:.1f}–{hi:.1f} s"))

        # 커플링 치수 (SST Coupling Max/Min dimension)
        dim = req.line.coupling_dimension_mm
        if dim is not None:
            if cp is None:
                add(Check("Coupling dimension", Status.NOT_EVALUABLE, f"{sp.size} {req.coupling_type} 베이스 값이 없다"))
            else:
                mx, mn = _num(cp.max_dim_mm), _num(cp.min_dim_mm)
                if mx is None:
                    add(Check("Coupling dimension", Status.CHECK, f"{cp.name} 최대 치수 미확인 (NOAH 기술)"))
                else:
                    ok = dim <= mx and (mn is None or dim >= mn)
                    status = Status.OK if ok else (Status.CHECK if req.settings.match_torque_only else Status.FAIL)
                    add(Check("Coupling dimension", status, f"{fmt(dim)} mm, {cp.name} 허용 {fmt(mn) if mn else '-'}–{fmt(mx)} mm",
                              cp.source))

        # 출력 플랜지
        want = req.settings.output_flange
        if want and act is not None:
            if want in act.flanges:
                add(Check("Adaption", Status.OK, f"{want} = {sp.size} 플랜지"))
            elif req.settings.allow_adaption:
                add(Check("Adaption", Status.CHECK, f"{want} ≠ {', '.join(act.flanges)} — 어댑터가 필요하다"))
            else:
                add(Check("Adaption", Status.FAIL, f"{want} ≠ {', '.join(act.flanges) or '미확인'}"))

        # 전원 (PowerSupplies 카드)
        s = req.settings
        if act is not None and s.voltage_v is not None:
            sup = self.catalog.supply(act.range or "", s.voltage_v, s.phase, s.frequency_hz)
            name = f"{fmt(s.voltage_v)}-{s.phase}-{s.frequency_hz}"
            v["PowerSupplyName"] = name
            if sup is None or sup.availability in ("N", NA):
                add(Check("Power supply", Status.FAIL, f"{name}은 {act.range} 전원 사양에 없다"))
            elif sup.availability is None:
                add(Check("Power supply", Status.CHECK, f"{name} 가능 여부 미확인 (NOAH 기술)", sup.source))
            else:
                add(Check("Power supply", Status.OK, f"{name} {sup.availability}", sup.source))

        # 외함
        if s.enclosure_type == "Explosionproof":
            avail = self.catalog.availability(sp.size, "EXP")
            status = {"Y": Status.OK, "N": Status.FAIL}.get(avail, Status.CHECK)
            add(Check("Enclosure", status, f"방폭(EXP) 옵션 {avail or '미확인'}"))

        # starts/hour — NOAH 문서에 값이 없다
        if s.min_starts_per_hour:
            add(Check("Starts", Status.CHECK, f"요구 {fmt(s.min_starts_per_hour)}회/h — MA 최대 starts/hour 미확인 (NOAH 기술)"))

        # MAST (ISG p.56–57: NOAH 배수는 모른다 → 최대 토크와 비교, 확인필요)
        mast = req.line.mast_torque_nm
        if mast is not None:
            if rated > mast:
                add(Check("MAST", Status.CHECK, f"정격 {fmt(rated)} > MAST {fmt(mast)} N·m — 토크 스위치 설정을 MAST 아래로 (확인필요)",
                          "ISG-2026 p.56–57"))
            else:
                add(Check("MAST", Status.OK, f"정격 {fmt(rated)} ≤ MAST {fmt(mast)} N·m"))

        v["CbWeight"] = _num(act.weight_kg) if act else None
        v["ActuatorWeight"] = v["CbWeight"]
        v["Flange"] = ", ".join(act.flanges) if act else None
        m.rank_price = self.price_of(m)
        v["CbRankPrice"] = m.rank_price
        return m

    # ── 순위 (SST: 순위 가격 오름차순, 같으면 동순위 "=n") ──
    @staticmethod
    def rank(matches: list[Match], req: Requirement) -> None:
        """SST처럼 순위 가격(CbRankPrice) 오름차순이 먼저다. ⚠는 순위를 바꾸지 않고 열로만 보인다(docs/sst.md).

        순위 가격이 없으면 정격 토크 → kW로 세운다(작은 것부터). 같은 순위(같은 가격) 안에서는 요구 작동시간에 가장
        가까운 것 → 판정 수준 → 문제 무게 → rpm 순이다. SST 안의 동순위 순서는 확인하지 못했다. 요구 시간에 가까운 것을
        먼저 두면 "허용 상한 안에서 가장 느린 속도"가 되어 NOAH 견적서 양식-2의 고른 속도와 맞는다(tests/test_form2.py).
        """
        target = req.line.stroke_time_s

        def penalty(m: Match) -> int:
            return sum(c.status.severity for c in m.checks)

        def key(m: Match) -> tuple:
            known_price = m.rank_price is not None
            price = m.rank_price if known_price else float("inf")
            size_key = (0, 0) if known_price else (m.values.get("CbRatedTorque", 0), m.speed.motor_kw)
            closeness = abs(m.values.get("StrokeTimeResult", 0) - target) if target else 0
            return (price, *size_key, closeness, m.status.severity, penalty(m), m.speed.rpm)

        matches.sort(key=key)

        def tier(m: Match) -> tuple:
            if m.rank_price is not None:
                return (m.rank_price,)
            return (m.values.get("CbRatedTorque"), m.speed.motor_kw)

        groups: dict[tuple, int] = {}
        for i, m in enumerate(matches):
            groups.setdefault(tier(m), i + 1)
        sizes: dict[tuple, int] = {}
        for m in matches:
            sizes[tier(m)] = sizes.get(tier(m), 0) + 1
        for m in matches:
            t = tier(m)
            m.rank = (f"={groups[t]}" if sizes[t] > 1 else str(groups[t]))
