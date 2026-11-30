"""독립 검증기 — 최종 선택을 엔진과 다른 코드로 다시 계산한다.

엔진·Drive·Check 코드를 부르지 않고, 원본 표의 행(문자열 dict)과 공식만 쓴다. 엔진에 버그가 있어도
여기서 걸러 내기 위해서다. 사용자가 결과에서 모델을 바꿨을 때도 이 검증을 다시 돈다.
견적서는 이 검증을 통과해야 만든다(3단계).

하드 제약 5개: ① 토크 ② 추력 ③ 작동시간 ④ 플랜지 ⑤ 스템(multi-turn). 기어 입력 한도는 4단계에 더한다.
"""
from __future__ import annotations

from dataclasses import dataclass

# 상수는 quantity.py 한 곳에만 둔다(CLAUDE.md). 계산 코드는 엔진과 따로 쓴다.
from .quantity import KGF_N as KGF


@dataclass(frozen=True)
class VCheck:
    name: str
    result: str        # PASS | FAIL | UNKNOWN | SKIP
    detail: str


@dataclass(frozen=True)
class VerifyResult:
    tag: str
    selection: str
    checks: tuple[VCheck, ...]

    @property
    def failed(self) -> list[VCheck]:
        return [c for c in self.checks if c.result == "FAIL"]

    @property
    def unknown(self) -> list[VCheck]:
        return [c for c in self.checks if c.result == "UNKNOWN"]

    @property
    def passed(self) -> bool:
        return not self.failed


def _f(x):
    if x in (None, "", "N/A"):
        return None
    return float(x)


def verify(tag_input: dict, identity: dict, tables: dict[str, list[dict]], policy: dict) -> VerifyResult:
    """tag_input: 원래 단위의 입력 숫자 (torque_kgm, thrust_kgf, lift_mm, pitch_mm, starts, turns,
    op_time_max_s, op_time_lo_s, op_time_hi_s, flange, stem_mm, stem_drive, rising, mode)
    identity: Candidate.identity()  /  tables: CatalogRepository.raw_tables()
    policy: {"sf", "torque_margin", "op_time_margin"}"""
    out = []
    sf = policy.get("sf") or 1.0
    margin = policy.get("torque_margin") or 0.0
    tmargin = policy.get("op_time_margin") or 0.0
    tol = policy.get("shortfall_tol") or 0.0
    floor = policy.get("min_design_kgm") or 0.0
    mt = identity["table"] == "actuator_ma"
    if mt:
        row = next((r for r in tables["actuator_ma"] if r["model"] == identity["model"]
                    and _f(r["motor_kw"]) == identity["motor_kw"] and int(r["hz"]) == identity["hz"]
                    and _f(r["rpm"]) == identity["rpm"]), None)
        label = f"{identity['model']} {identity['motor_kw']:g}kW {identity['rpm']:g}rpm"
    else:
        row = next((r for r in tables[identity["table"]] if r["code"] == identity["code"]
                    and r.get("type", "") == identity.get("type", "")), None)
        label = f"{identity['code']} {identity.get('type', '')}".strip()
    if row is None:
        return VerifyResult(tag_input.get("tag", ""), label, (VCheck("행 찾기", "FAIL", "원본 표에 없는 선택"),))

    # ① 토크
    cap = _f(row["max_torque_nm"] if mt else row["torque_nm"])
    # modulating 50% 기준: NA(볼트 Noah NA.md Duty)와 MA(GECK p.6 주석). SA는 PCU 타입 정격 그대로.
    derate = mt or identity.get("code", "").startswith("NA")
    if tag_input.get("mode") == "MODULATING" and derate:
        cap = None if cap is None else cap * 0.5
    need = max(tag_input["torque_kgm"] * sf, floor) * KGF / (1 - margin)
    if cap is None:
        out.append(VCheck("토크", "UNKNOWN", "최대 토크 빈 칸"))
    else:
        out.append(VCheck("토크", "PASS" if cap >= need * (1 - tol) - 1e-9 else "FAIL",
                          f"{cap:.0f} vs 필요 {need:.0f} N·m (허용오차 {tol:.0%})"))

    # ② 추력 (multi-turn)
    bases = [b for b in tables.get("actuator_ma_base", []) if mt and b["model"] == identity["model"]]
    base = None
    if mt:
        fl = tag_input.get("flange")
        if fl:
            base = next((b for b in bases if b["flange"] == fl), None)
        elif len(bases) == 1:
            base = bases[0]
        elif bases:
            base = next((b for b in sorted(bases, key=lambda b: _f(b["base_max_torque_nm"]) or 0)
                         if cap is not None and (_f(b["base_max_torque_nm"]) or 0) >= cap), bases[-1])
    thr = tag_input.get("thrust_kgf")
    if mt and thr:
        mx = _f(base["max_thrust_kn"]) if base else None
        d = thr * KGF / 1000 * sf
        out.append(VCheck("추력", "UNKNOWN" if mx is None else ("PASS" if d <= mx * (1 + tol) + 1e-9 else "FAIL"),
                          f"{d:.1f} vs 최대 {mx} kN"))
    else:
        out.append(VCheck("추력", "SKIP", "해당 없음"))

    # ③ 작동시간
    if mt:
        turns = tag_input.get("turns")
        if turns is None and tag_input.get("lift_mm") and tag_input.get("pitch_mm"):
            turns = tag_input["lift_mm"] / (tag_input["pitch_mm"] * (tag_input.get("starts") or 1))
        t = None if turns is None else turns / _f(row["rpm"]) * 60
    else:
        t = _f(row["op_time_60hz_s"] if int(tag_input.get("hz", 60)) == 60 else row["op_time_50hz_s"])
    hi, lo = tag_input.get("op_time_max_s"), tag_input.get("op_time_lo_s")
    if tag_input.get("op_time_target_s") is not None:
        tt, ttol = tag_input["op_time_target_s"], policy.get("op_time_tol") or 0.2
        lo, hi = tt * (1 - ttol), tt * (1 + ttol)
    if hi is not None and tag_input.get("op_time_kind") == "max":
        hi = hi * (1 - tmargin)
    if t is None:
        out.append(VCheck("작동시간", "UNKNOWN", "계산 불가"))
    elif hi is None and lo is None:
        out.append(VCheck("작동시간", "SKIP", f"{t:.1f}초, 요구 없음"))
    else:
        ok = (hi is None or t <= hi + 1e-9) and (lo is None or t >= lo - 1e-9)
        rng = f"{'' if lo is None else f'{lo:.1f}'}~{'' if hi is None else f'{hi:.1f}'}초"
        out.append(VCheck("작동시간", "PASS" if ok else "FAIL", f"{t:.1f}초, 허용 {rng}"))

    # ④ 플랜지
    fl = tag_input.get("flange")
    if not fl:
        out.append(VCheck("플랜지", "SKIP", "밸브 플랜지 미입력"))
    else:
        if mt:
            have = [b["flange"] for b in bases]
        elif identity["table"] == "actuator_sa":
            have = [x for x in row["flanges"].split("|") if x]
        else:
            have = [row["flange_std"]] + [x for x in row["flange_alt"].split("|") if x]
            have = [x for x in have if x]
        if not have:
            out.append(VCheck("플랜지", "UNKNOWN", "액추에이터 플랜지 빈 칸"))
        else:
            out.append(VCheck("플랜지", "PASS" if fl in have else "FAIL", f"밸브 {fl}, 액추에이터 {'/'.join(have)}"))

    # ⑤ 스템 (multi-turn만 하드 제약. part-turn은 bracket으로 풀 수 있어 Deviation)
    stem = tag_input.get("stem_mm")
    if mt and stem:
        col = "stem_screw_max_mm" if (tag_input.get("rising") or (tag_input.get("rising") is None and tag_input.get("lift_mm"))) else "stem_key_max_mm"
        lim = _f(base[col]) if base else None
        out.append(VCheck("스템", "UNKNOWN" if lim is None else ("PASS" if stem <= lim + 1e-9 else "FAIL"),
                          f"{stem:g} vs {lim} mm ({col})"))
    else:
        out.append(VCheck("스템", "SKIP", "part-turn 또는 미입력"))
    return VerifyResult(tag_input.get("tag", ""), label, tuple(out))
