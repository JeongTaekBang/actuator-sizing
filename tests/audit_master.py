"""현재 master/의 한정된 검증. python -X utf8 -m tests.audit_master (저장 · 실견적 개별 줄 출력 없음).

회귀 시험은 고정본을 유지한다. 여기서는 문서 조건 A를 현재 원본으로 재생하고, 선정 가능한 조합을
원본의 숫자로 검산한다. 견적에는 MA04의 플랜지가 특정되지 않아 이 대조의 '같음'은 크기 · kW · rpm · 기어까지만 뜻한다.
"""

from collections import Counter
from math import isclose
from pathlib import Path

from openpyxl import load_workbook

from sizing.domain.status import Status
from sizing.service import SizingSession
from tests.conftest import batch_bytes
from tests.quote_lines_all import CONDITIONS, Line, cells, load, near_rpm

MASTER = Path(__file__).resolve().parents[1] / "master"


def raw_tables() -> tuple[dict, dict, dict]:
    """서비스가 가공하기 전 숫자. 기어비와 기계적 이득을 따로 읽는다."""
    book = load_workbook(MASTER / "sizing.xlsx", data_only=True)

    def rows(sheet):
        return book[sheet].iter_rows(min_row=3, values_only=True)

    torque = {(size, str(ph), kw, str(hz), rpm): maximum for size, ph, kw, hz, rpm, maximum, _ in rows("ActuatorSpeeds")}
    thrust = {(size, flange): limit for size, flange, limit, *_ in rows("Actuators")}
    gears = {name: (ratio, ma, tin, tout, force) for name, _, ratio, ma, tin, tout, force, *_ in rows("Gearboxes")}
    return torque, thrust, gears


def prepare(lines: list[Line], session: SizingSession) -> None:
    session.apply_settings(session.settings.with_(safety={}))
    data = batch_bytes([cells(ln, CONDITIONS["A"], i) for i, ln in enumerate(lines, 1)])
    session.import_batch(data, "audit.xlsx")
    if session.project.batch_errors:
        raise ValueError("견적 입력 변환 실패")


def original_limits(ln: Line, rpm: float, torque: dict, thrust: dict, gears: dict) -> set[str] | None:
    """현재 표에 있는 과거 조합의 토크 · 추력 · 문서 시간 범위만 별도로 비교한다."""
    motor = torque.get((ln.model, "3", ln.kw, ln.hz, rpm))
    if motor is None or (ln.gear and ln.gear not in gears):
        return None
    if ln.gear:
        ratio, ma, tin, tout, capacity = gears[ln.gear]
        rated = min(min(motor, tin) * ma, tout)
        turns = ratio * (0.25 if ln.turn == "part" else ln.turns)
    else:
        rated, turns = motor, ln.turns
        # 과거 조합에서 베이스를 알 수 없으므로 모든 베이스가 부족할 때만 부족으로 센다.
        capacity = max(limit for (size, _), limit in thrust.items() if size == ln.model)
    duration = turns * 60 / rpm
    lo, hi = ln.window
    reasons = set()
    if rated + 1e-7 < ln.torque_nm * ln.margin:
        reasons.add("Low torque")
    if ln.thrust_kn and capacity + 1e-7 < ln.thrust_kn * ln.margin:
        reasons.add("Low thrust")
    if (lo is not None and duration < lo - 1e-7) or (hi is not None and duration > hi + 1e-7):
        reasons.add("Stroke time")
    return reasons


def audit() -> int:
    lines = load()
    s = SizingSession(master_dir=MASTER, persist=False)
    prepare(lines, s)
    torque, thrust, gears = raw_tables()
    counts, warnings, failures = Counter(), Counter(), Counter()
    results, by_rows, dropped = Counter(), Counter(), Counter()

    def check(label: str, ok: bool) -> None:
        if not ok:
            failures[label] += 1

    for i, ln in enumerate(lines, 1):
        key = str(i)
        if not s.match([key]):
            raise RuntimeError("계산 중 변경 발생")
        result, req = s.results[key], s.requirement(key)
        best = result.best
        rpm = near_rpm(s, ln)
        counts["rpm 근사"] += rpm != ln.rpm
        counts["전압 기본값"] += ln.volts is None
        counts["운전 모드 " + ln.mode] += 1
        counts["첫 후보 기어 조합"] += bool(best and best.gearbox)
        counts["시간 요구 없음"] += not ln.required_time
        if best:
            counts["첫 후보 " + best.status.english] += 1
            warnings.update({c.name for c in best.warnings})
            counts["첫 후보 단가 미확인"] += s.quote(key).unit_price is None
            counts["첫 후보 기어 중 OK"] += bool(best.gearbox and not best.warnings)
            counts["동순위 OK 대안이 있는 Check"] += best.status is Status.CHECK and any(
                m.rank == best.rank and m.status is Status.OK for m in result.matches)
            counts["모든 후보 중 OK 없음"] += not any(m.status is Status.OK for m in result.matches)
        else:
            counts["첫 후보 없음"] += 1

        def same(m, speed: float) -> bool:
            return (m.model.size, m.speed.motor_kw, m.speed.rpm, m.gearbox.name if m.gearbox else "") == (
                ln.model, ln.kw, speed, ln.gear)

        actual = next((m for m in result.matches if same(m, rpm)), None)
        counts["원문 rpm 그대로 통과"] += any(same(m, ln.rpm) for m in result.matches)
        limits = original_limits(ln, rpm, torque, thrust, gears)
        if actual:
            kind = "첫 후보" if actual is best else "동순위" if actual.rank == best.rank else "다른 통과 후보"
            check("과거 통과 조합의 한도", limits == set())
        else:
            rejected = [m for m in result.rejected if same(m, rpm)]
            kind = "탈락" if rejected else "후보 목록 밖"
            failed = [{c.name for c in m.checks if not c.status.selectable} for m in rejected]
            if failed and limits is not None:
                # 복수 베이스가 모두 탈락한 경우 공통된 탈락 이유만 비교한다.
                common = set.intersection(*failed) & {"Low torque", "Low thrust", "Stroke time"}
                check("과거 탈락 조합의 한도", limits == common)
                counts["과거 탈락 조합 검산"] += 1
            reasons = {" + ".join(sorted(why)) for why in failed}
            dropped[" / ".join(sorted(reasons)) or kind] += 1
        results[kind] += 1
        by_rows[kind] += ln.lines

        need = ln.torque_nm * ln.margin
        if ln.turn == "part":
            # 카탈로그의 MA ±10%를 적용한 민감도만 센다. 실제 선정에서 쓰는 명목 MA는 변경하지 않는다.
            for which, m in (("첫 후보", best), ("과거 통과 조합", actual)):
                if m and m.gearbox:
                    _, ma, tin, tout, _ = gears[m.gearbox.name]
                    motor = torque[m.model.size, str(req.settings.phase), m.speed.motor_kw, ln.hz, m.speed.rpm]
                    counts[which + " 웜"] += 1
                    counts[which + " 웜 MA -10%에서 부족"] += min(min(motor, tin) * ma * 0.9, tout) + 1e-7 < need
        check("요구 토크", isclose(req.required_seating_torque_nm, need))
        if ln.thrust_kn:
            check("요구 추력", isclose(req.required_seating_thrust_kn, ln.thrust_kn * ln.margin))
        for m in result.matches:
            counts["검산한 통과 후보"] += 1
            p, motor = m.performance, torque[m.model.size, str(req.settings.phase), m.speed.motor_kw, ln.hz, m.speed.rpm]
            if m.gearbox:
                ratio, ma, tin, tout, capacity = gears[m.gearbox.name]
                rated = min(min(motor, tin) * ma, tout)
                turns = ratio * (0.25 if ln.turn == "part" else ln.turns)
                counts["기어 통과 후보"] += 1
                counts["기본 출력이 F20인 후보"] += m.output_flange == "F20"
                counts["순위 가격 미확인 후보"] += m.rank_price is None
                check("기어 입력", need / ma <= tin + 1e-7)
            else:
                ma, rated, turns = 1, motor, ln.turns
                capacity = thrust[m.model.size, m.model.flange]
            check("정격 토크", isclose(p.rated_torque, rated) and rated + 1e-7 >= need)
            check("계산상 설정 범위", isclose(p.torque_setting, need / ma) and isclose(p.torque_setting_max, rated / ma))
            duration = turns * 60 / m.speed.rpm
            check("작동시간", isclose(p.stroke_time, duration))
            lo, hi = ln.window
            check("원문 시간 범위", (lo is None or duration >= lo - 1e-7) and (hi is None or duration <= hi + 1e-7))
            if ln.thrust_kn:
                counts["추력 검산 후보"] += 1
                check("추력 한도", isclose(p.rated_thrust, capacity) and capacity + 1e-7 >= ln.thrust_kn * ln.margin)
                check("결과 추력", isclose(p.resultant_thrust, ln.thrust_kn * rated / ln.torque_nm))
        # 원문 A는 모두 Isolating이다. 유일한 Modulating 사례는 운전 모드를 반영해 한 번 더 비교한다.
        if ln.mode == "MODULATING":
            s.set_input(key, "duty", "Modulating")
            if not s.match([key]):
                raise RuntimeError("계산 중 변경 발생")
            revised = s.results[key]
            counts["Modulating 전환 시 첫 후보 변경"] += bool(best and (not revised.best or best.label != revised.best.label))
            counts["Modulating 전환 후 과거 조합 통과"] += any(same(m, rpm) for m in revised.matches)
        # 모든 줄의 후보를 함께 보관하면 수 GB를 쓴다.
        del s.results[key]

    for name, tally in (("서로 다른 줄", results), ("전체 줄", by_rows), ("원문 조합 탈락", dropped),
                        ("검산 범위", counts), ("첫 후보 경고 (중복 가능)", warnings), ("검산 불일치", failures)):
        print(name, dict(sorted(tally.items())))
    return int(bool(failures))


if __name__ == "__main__":
    raise SystemExit(audit())
