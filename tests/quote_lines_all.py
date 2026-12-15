"""실견적 줄 전부를 엔진과 비교한다 — 줄마다 "엔진 맨 위 = 실제 선정인가, 아니면 어디서 갈리는가"를 나눈다. 예제는 시험에서만 쓴다.

줄은 tests/fixtures/quotes/lines.csv(`tests/quote_extract.py`가 원문에서 뽑은 것), 원본은 고정본 tests/fixtures/master_backdata다.
센 수는 완전성의 잣대다 — 규칙을 이 숫자에 맞추지 않는다.

조건(CONDITIONS) — 엔진 규칙은 같고 줄에 넣는 요구만 다르다. 어느 조건이 실제 선정을 설명하는지 보려는 것이다:
- A: 문서에 적힌 그대로 — 토크 · 추력 × 문서의 배수(1.5 · 1.3), 작동시간은 적힌 구간, Requires gearbox Any
- B: A + 토크 ÷ 0.9 (설정 90 % 이하)
- C: B + 작동시간은 상한의 90 % 안 — 예제 E1(tests/test_examples.py)이 쓴 조건
- G: A + 실제로 기어를 쓴 줄은 Requires gearbox Yes — 예제 E3이 쓴 조건 (기어를 쓴 줄만 돌린다)

줄을 넣는 방식은 예제 E1–E3과 같다: multi-turn은 Thrust Base - Threaded · 스템 지름 · Turns, part-turn은 Turn type Part · 기어 계열 SBWG.
MODE(ON-OFF · INCHING · MODULATING)는 견적이 토크를 가르지 않아 모두 Isolating으로 넣는다(tests/test_quote_lines.py와 같다).
전압이 적히지 않은 문서는 380 V로 넣는다 — MA 표준 전압이면 어느 것이든 순위가 같다.

`python -X utf8 -m tests.quote_lines_all` — 표를 찍고 줄마다의 결과를 output/quote_compare.csv에 쓴다(1분쯤 걸린다).
"""

from __future__ import annotations

import csv
import re
import statistics
import sys
from collections import Counter
from dataclasses import dataclass, fields
from pathlib import Path
from typing import Any

from sizing.domain.catalog import fmt
from sizing.domain.combination import GearedDrive
from sizing.domain.evaluation import Evaluation
from sizing.domain.units import KGF_N
from sizing.service import SizingSession
from tests.conftest import BACKDATA_MASTER, batch_bytes

REPO = Path(__file__).resolve().parents[1]
LINES_CSV = REPO / "tests" / "fixtures" / "quotes" / "lines.csv"
COMPARE_CSV = REPO / "output" / "quote_compare.csv"

OPEN_END_PCT = 100000.0      # "20 Sec 이상" — 느린 쪽은 열려 있다
DEFAULT_VOLTS = 380.0
RPM_NEAR = 0.05              # 옛 표의 rpm(19.2 · 57.1)은 지금 표의 가까운 단(19 · 56)으로 읽는다
LIMIT = 0.9                  # 설정 % · 작동시간 ÷ 상한을 비교하는 값


@dataclass(frozen=True)
class Condition:
    """줄에 넣는 요구를 어떻게 정하는가."""
    setting: float | None = None     # 설정 한도 — 토크를 이 값으로 나눈다 (0.9 = 설정 90 % 이하)
    time: float | None = None        # 작동시간 상한에 곱하는 값 (0.9 = 상한의 90 % 안)
    gear_known: bool = False         # 실제로 기어를 쓴 줄은 Requires gearbox Yes
    words: str = ""


CONDITIONS = {
    "A": Condition(words="문서에 적힌 그대로"),
    "B": Condition(setting=LIMIT, words="A + 토크 ÷ 0.9"),
    "C": Condition(setting=LIMIT, time=LIMIT, words="B + 작동시간 상한의 90 %"),
    "G": Condition(gear_known=True, words="A + 기어를 쓴 줄은 Requires gearbox Yes"),
}

# 결과 — 차례가 곧 "얼마나 가까운가"
SAME, TIED, LOWER, REJECTED, ABSENT, NO_INPUT = "같다", "동순위", "Matched 안 · 맨 위 아님", "엔진이 떨어뜨림", "후보가 아님", "넣을 수 없음"
KINDS = (SAME, TIED, LOWER, REJECTED, ABSENT, NO_INPUT)


@dataclass(frozen=True)
class Line:
    """뽑은 줄 하나 — 적힌 그대로의 값(tests/quote_extract.py FIELDS)."""
    doc: str
    row: int
    lines: int
    tag: str
    turn: str
    valve_type: str
    valve_class: str
    size: str
    size_unit: str
    torque: float | None
    torque_unit: str
    thrust: float | None
    thrust_unit: str
    margin: float
    required_time: str
    time_per_inch_s: float | None
    mode: str
    stem_mm: float | None
    pitch_mm: float | None
    starts: float | None
    lift_mm: float | None
    rising: str
    turns: float | None
    volts: float | None
    hz: str
    supply: str
    model: str
    kw: float
    rpm: float
    rated: float | None       # 문서에 적힌 액추에이터 정격(최대) 토크 — torque_unit
    setting: float | None
    gear: str
    gear_ratio: float | None
    op_time_s: float | None

    @property
    def torque_nm(self) -> float | None:
        return None if self.torque is None else self.torque * (KGF_N if self.torque_unit == "kgf.m" else 1)

    @property
    def rated_nm(self) -> float | None:
        return None if self.rated is None else self.rated * (KGF_N if self.torque_unit == "kgf.m" else 1)

    @property
    def thrust_kn(self) -> float | None:
        if self.thrust is None:
            return None
        return self.thrust * (KGF_N if self.thrust_unit == "kgf" else 1) / 1000

    @property
    def window(self) -> tuple[float | None, float | None]:
        """요구 시간 글 → (가장 빠른, 가장 느린). "10 ~ 120" · "< 30" · "≤ 60" · "70" · "20 Sec 이상"."""
        found = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", self.required_time)]
        if not found:
            return None, None
        if len(found) >= 2:
            return found[0], found[1]
        return (found[0], None) if "이상" in self.required_time else (None, found[0])


def load(path: Path = LINES_CSV) -> list[Line]:
    types = {f.name: f.type for f in fields(Line)}
    out = []
    with path.open(encoding="utf-8", newline="") as f:
        for row in csv.DictReader(f):
            values: dict[str, Any] = {}
            for name, kind in types.items():
                raw = row[name]
                values[name] = raw if kind == "str" else int(raw) if kind == "int" else float(raw) if raw != "" else None
            out.append(Line(**values))
    return out


def cells(line: Line, condition: Condition, line_id: int) -> dict[str, Any]:
    """줄 하나를 입력 양식의 칸으로 — 열 글자는 sizing/batch.py(INPUT_COLUMNS · LINE_COLUMNS)."""
    c: dict[str, Any] = {
        "A": line_id, "B": line.tag, "C": 1, "D": line.valve_type or "QUARTER-TURN",
        "E": f"DN{line.size}" if line.size_unit == "DN" else f"{line.size}in", "F": line.valve_class,
        "I": line.torque_nm, "S": (line.margin / (condition.setting or 1) - 1) * 100,
        "BH": "Part" if line.turn == "part" else "Multi", "BK": line.volts or DEFAULT_VOLTS, "BL": line.hz,
    }
    if line.turn == "part":
        c["BT"] = "SBWG"
    else:
        c["O"] = line.turns
        if line.thrust_kn:
            c |= {"K": line.thrust_kn, "U": (line.margin - 1) * 100, "M": "Thrust Base - Threaded", "N": line.stem_mm}
    lo, hi = line.window
    if hi is not None:       # 상한을 줄이면 E1의 "0 ~ 27 s"와 같은 구간이 된다
        limit = hi * (condition.time or 1)
        c |= {"Q": limit, "BQ": (limit - (lo or 0)) / limit * 100, "BR": 0}
    elif lo is not None:
        c |= {"Q": lo, "BQ": 0, "BR": OPEN_END_PCT}
    if condition.gear_known and line.gear:
        c["BU"] = "Yes"
    return c


@dataclass(frozen=True)
class Outcome:
    line: Line
    condition: str
    kind: str                 # KINDS
    why: str                  # 무엇이 다른가 · 어느 판정 · 왜 후보가 아닌가
    actual: str               # 실제 선정을 엔진의 Matching result 꼴로
    first: str                # 엔진 맨 위 ("" = No match)
    need_nm: float | None = None           # 요구 토크 (배수 · 설정 한도를 넣은 값)
    actual_rank: str = ""
    price_ratio: float | None = None       # 실제 선정의 순위 가격 ÷ 엔진 맨 위의 순위 가격
    actual_nm: float | None = None         # 실제 선정의 정격 토크 · 작동시간 (엔진이 계산한 값)
    actual_time: float | None = None
    first_nm: float | None = None
    first_time: float | None = None
    speed_choice: str = ""                 # 같은 가격의 속도들 가운데 실제 선정의 자리 (같다 · 동순위일 때)
    rpm_read_as: float | None = None       # 옛 표의 rpm을 지금 표의 단으로 읽었으면 그 단


def near_rpm(session: SizingSession, line: Line) -> float:
    """실제 선정의 rpm — 지금 토크표에 없는 값은 5 % 안의 가까운 단으로 읽는다."""
    steps = {s.rpm for s in session.catalog.speeds if s.frequency_hz == line.hz}
    best = min(steps, key=lambda r: abs(r - line.rpm))
    return best if abs(best - line.rpm) <= RPM_NEAR * line.rpm else line.rpm


def difference(first: Evaluation, actual: Evaluation) -> str:
    """엔진 맨 위와 실제 선정이 무엇에서 다른가 — 큰 차이부터 하나만 댄다."""
    if (first.gearbox is None) != (actual.gearbox is None):
        return "엔진은 직결 · 실제는 기어" if first.gearbox is None else "엔진은 기어 · 실제는 직결"
    if first.gearbox is not None and first.gearbox.name != actual.gearbox.name:
        return "다른 기어"
    if first.speed.size != actual.speed.size:
        return "엔진이 작은 크기" if first.speed.size < actual.speed.size else "엔진이 큰 크기"
    if first.speed.motor_kw != actual.speed.motor_kw:
        return "같은 크기 · 엔진이 작은 모터" if first.speed.motor_kw < actual.speed.motor_kw else "같은 크기 · 엔진이 큰 모터"
    return "속도만 다름 · 엔진이 느리다" if first.speed.rpm < actual.speed.rpm else "속도만 다름 · 엔진이 빠르다"


def speed_choice(matches: list[Evaluation], found: Evaluation) -> str:
    """맨 위와 가격이 같고 모터 · 기어가 실제 선정과 같은 조합들 가운데, 실제 선정은 어느 속도인가."""
    gear = found.gearbox.name if found.gearbox else None
    same = sorted(m.speed.rpm for m in matches if m.rank == matches[0].rank and m.speed.size == found.speed.size
                  and m.speed.motor_kw == found.speed.motor_kw and (m.gearbox.name if m.gearbox else None) == gear)
    if len(same) <= 1:
        return "속도가 하나"
    return "가장 느린" if found.speed.rpm == same[0] else "가장 빠른" if found.speed.rpm == same[-1] else "가운데"


def not_a_candidate(session: SizingSession, line: Line, line_id: str, rpm: float) -> tuple[str, str]:
    """실제 선정이 Matched에도 떨어진 것에도 없다 — 원본에 없는가, 평가 전에 걸렀는가."""
    catalog = session.catalog
    models = [m for m in catalog.models if m.size == line.model]
    if not models:
        return ABSENT, "원본에 모델 행 없음"
    if line.gear and line.gear not in catalog.gearboxes:
        return ABSENT, "원본에 없는 기어"
    speeds = [s for s in catalog.speeds_for(line.model, "3", line.hz) if s.motor_kw == line.kw and s.rpm == rpm]
    if not speeds:
        return ABSENT, "토크표에 없는 kW · rpm"
    if line.gear:
        reason = GearedDrive(models[0], speeds[0], "", catalog.gearboxes[line.gear]).screen(session.requirement(line_id))
        if reason:
            return REJECTED, f"평가 전에 거름: {reason}"
    return ABSENT, "후보로 만들지 않음"


def outcome(session: SizingSession, line: Line, line_id: str, condition: str) -> Outcome:
    res = session.results[line_id]
    need = session.requirement(line_id).required_seating_torque_nm
    rpm = near_rpm(session, line)
    actual = f"{line.model} {fmt(line.kw)}kW {fmt(rpm)}rpm" + (f" / {line.gear}" if line.gear else "")
    first = res.best
    base: dict[str, Any] = dict(line=line, condition=condition, actual=actual, first=first.label if first else "", need_nm=need,
                                rpm_read_as=rpm if rpm != line.rpm else None)
    if first is not None:
        base |= dict(first_nm=first.values.get("CbRatedTorque"), first_time=first.values.get("StrokeTimeResult"))
    if res.input_issues:
        return Outcome(kind=NO_INPUT, why=" / ".join(res.input_issues), **base)
    found = next((m for m in res.matches if m.label == actual), None)
    if found is not None:
        base |= dict(actual_nm=found.values.get("CbRatedTorque"), actual_time=found.values.get("StrokeTimeResult"),
                     actual_rank=found.rank,
                     price_ratio=found.rank_price / first.rank_price if found.rank_price and first.rank_price else None)
        if found is first:
            return Outcome(kind=SAME, why="", speed_choice=speed_choice(res.matches, found), **base)
        if found.rank == first.rank:
            return Outcome(kind=TIED, why=difference(first, found), speed_choice=speed_choice(res.matches, found), **base)
        return Outcome(kind=LOWER, why=difference(first, found), **base)
    dropped = next((m for m in res.rejected if m.label == actual), None)
    if dropped is not None:
        failed = [c.name for c in dropped.checks if not c.status.selectable]
        base |= dict(actual_nm=dropped.values.get("CbRatedTorque"), actual_time=dropped.values.get("StrokeTimeResult"))
        return Outcome(kind=REJECTED, why=" · ".join(dict.fromkeys(failed)), **base)
    kind, why = not_a_candidate(session, line, line_id, rpm)
    return Outcome(kind=kind, why=why, **base)


def sized(condition: str, lines: list[Line]) -> SizingSession:
    """줄 전부를 한 배치로 사이징한다 — 줄 번호는 1부터의 차례다. 프로젝트 파일은 쓰지 않는다."""
    s = SizingSession(master_dir=BACKDATA_MASTER, persist=False)
    s.apply_settings(s.settings.with_(safety={}))            # 안전율은 줄의 칸(S · U)만 쓴다
    s.import_batch(batch_bytes([cells(ln, CONDITIONS[condition], i) for i, ln in enumerate(lines, start=1)]), "quotes.xlsx")
    if s.project.batch_errors:
        raise ValueError("\n".join(s.project.batch_errors))
    if not s.match():
        raise ValueError(s.match_blocked() or "Match가 돌지 않았다")
    return s


def run(condition: str, lines: list[Line] | None = None) -> list[Outcome]:
    """줄마다 결과를 나눈다. 조건 G는 기어를 쓴 줄만 돌린다(다른 줄은 A와 같다)."""
    lines = load() if lines is None else lines
    if CONDITIONS[condition].gear_known:
        lines = [ln for ln in lines if ln.gear]
    s = sized(condition, lines)
    return [outcome(s, ln, str(i), condition) for i, ln in enumerate(lines, start=1)]


# ── 세기 ──
def tally(outcomes: list[Outcome], by_lines: bool = False) -> dict[str, tuple[int, ...]]:
    """문서 → 결과별 수(KINDS 차례), "모두" 포함. by_lines = 묶기 전의 줄 수로 센다."""
    counts: dict[str, Counter] = {}
    for o in outcomes:
        for key in (o.line.doc, "모두"):
            counts.setdefault(key, Counter())[o.kind] += o.line.lines if by_lines else 1
    return {doc: tuple(c[k] for k in KINDS) for doc, c in counts.items()}


def reasons(outcomes: list[Outcome]) -> dict[tuple[str, str], int]:
    """맨 위가 아닌 줄의 까닭 — (결과, 까닭) → 서로 다른 줄 수."""
    return dict(Counter((o.kind, o.why) for o in outcomes if o.kind != SAME))


def speed_choices(outcomes: list[Outcome]) -> dict[str, int]:
    """같다 · 동순위인 줄에서 NOAH가 고른 속도의 자리."""
    return dict(Counter(o.speed_choice for o in outcomes if o.speed_choice))


def table_torque(session: SizingSession, line: Line) -> float | None:
    """고정본 토크표의 최대 토크 — 실제 선정의 크기 · kW · rpm."""
    rpm = near_rpm(session, line)
    return next((s.torque for s in session.catalog.speeds
                 if (s.size, s.frequency_hz, s.motor_kw, s.rpm) == (line.model, line.hz, line.kw, rpm)), None)


def thrust_limit(session: SizingSession, model: Any) -> float:
    """직결 모델의 추력 한도 — 엔진과 같이 Thrust 베이스 최대 추력과 그 플랜지의 ISO 5210 추력 가운데 작은 값(고정본에는 둘 다 있다)."""
    flange = session.catalog.flanges[("ISO5210", model.flange)]
    return min(model.thrust_base.max_thrust_kn, flange.max_thrust_kn)


def facts(lines: list[Line], session: SizingSession | None = None) -> dict[str, dict[str, Any]]:
    """실제 선정 쪽의 사실 — 엔진을 돌리지 않고 문서의 값과 고정본만 본다. 문서 → 값, "모두" 포함.

    setting_over · time_over: 설정 % · 작동시간 ÷ 상한이 0.9를 넘는 줄 / 그 값이 있는 줄
    faster_than_window: 실제 작동시간이 요구 구간의 아래쪽보다 빠른 줄
    thrust_over: 직결 선정에서 추력 × 배수가 그 크기의 추력 한도를 넘는 줄, 배수 없이도 넘는 줄 / 추력이 있는 직결 줄.
        추력 한도는 엔진과 같다 — Thrust 베이스 최대 추력과 그 플랜지의 ISO 5210 추력 가운데 작은 값(rules.Evaluating.thrust_limit)
    thrust_over_base: 같은 것을 베이스 최대 추력만으로 센 수 — 규격 값을 같이 보기 전(2026-12-15 전)의 한도
    rated_differs: 문서에 적힌 정격 토크가 고정본 토크표와 2 % 넘게 다른 줄 / 정격이 적힌 줄
    """
    session = session or SizingSession(master_dir=BACKDATA_MASTER, persist=False)
    models = {m.size: m for m in session.catalog.models}
    out: dict[str, dict[str, Any]] = {}
    for doc in [*dict.fromkeys(ln.doc for ln in lines), "모두"]:
        rows = [ln for ln in lines if doc in (ln.doc, "모두")]
        settings = [ln.setting for ln in rows if ln.setting is not None]
        ratios = [ln.op_time_s / ln.window[1] for ln in rows if ln.op_time_s and ln.window[1]]
        direct = [ln for ln in rows if not ln.gear and ln.model in models]
        thrust = [(ln.thrust_kn, ln.thrust_kn * ln.margin, thrust_limit(session, models[ln.model])) for ln in direct if ln.thrust_kn]
        on_base = [(ln.thrust_kn, ln.thrust_kn * ln.margin, models[ln.model].thrust_base.max_thrust_kn) for ln in direct if ln.thrust_kn]
        rated = [(ln.rated_nm, table_torque(session, ln)) for ln in rows if ln.rated_nm is not None and not ln.gear.startswith("SBWG")]
        out[doc] = {
            "n": len(rows),
            "setting": (min(settings), statistics.median(settings), max(settings)) if settings else None,
            "setting_over": (sum(x > LIMIT + 1e-9 for x in settings), len(settings)),
            "time": (min(ratios), statistics.median(ratios), max(ratios)) if ratios else None,
            "time_over": (sum(x > LIMIT + 1e-9 for x in ratios), len(ratios)),
            "faster_than_window": sum(1 for ln in rows if ln.window[0] and ln.op_time_s and ln.op_time_s < ln.window[0] - 1e-6),
            "thrust_over": (sum(need > limit for _, need, limit in thrust), sum(raw > limit for raw, _, limit in thrust), len(thrust)),
            "thrust_over_base": (sum(need > limit for _, need, limit in on_base), sum(raw > limit for raw, _, limit in on_base), len(on_base)),
            "rated_differs": (sum(t is None or abs(t - r) > 0.02 * t for r, t in rated), len(rated)),
        }
    return out


def spread(x: tuple[float, float, float] | None) -> str:
    return "없음" if not x else "{:.2f} · {:.2f} · {:.2f}".format(*x)


def report(results: dict[str, list[Outcome]], lines: list[Line]) -> str:
    out = []
    docs = [*dict.fromkeys(ln.doc for ln in lines), "모두"]
    for condition, outcomes in results.items():
        counts, by_lines = tally(outcomes), tally(outcomes, by_lines=True)
        out.append(f"\n조건 {condition} ({CONDITIONS[condition].words}) — 서로 다른 줄 (괄호는 묶기 전 줄 수)")
        out.append("  " + " | ".join(["문서".ljust(10), *KINDS]))
        for doc in docs:
            if doc in counts:
                out.append("  " + " | ".join([doc.ljust(10), *(f"{n} ({m})" for n, m in zip(counts[doc], by_lines[doc]))]))
        out.append("  까닭:")
        for (kind, why), n in sorted(reasons(outcomes).items(), key=lambda kv: (KINDS.index(kv[0][0]), -kv[1])):
            out.append(f"    {n:3d}  {kind} — {why}")
        out.append(f"  같은 가격의 속도들 가운데 실제 선정: {speed_choices(outcomes)}")
    out.append("\n실제 선정의 사실 (최소 · 중앙 · 최대)")
    for doc, f in facts(lines).items():
        out.append(f"  {doc.ljust(10)} 설정 % {spread(f['setting'])} (0.9 넘음 {f['setting_over'][0]}/{f['setting_over'][1]})"
                   f" | 시간 ÷ 상한 {spread(f['time'])} (0.9 넘음 {f['time_over'][0]}/{f['time_over'][1]})"
                   f" | 구간보다 빠름 {f['faster_than_window']}"
                   f" | 추력 한도 넘음 {f['thrust_over'][0]}/{f['thrust_over'][2]} (배수 없이 {f['thrust_over'][1]})"
                   f" | 베이스 최대 추력만으로는 {f['thrust_over_base'][0]} (배수 없이 {f['thrust_over_base'][1]})"
                   f" | 정격이 토크표와 다름 {f['rated_differs'][0]}/{f['rated_differs'][1]}")
    return "\n".join(out)


def write_compare(results: dict[str, list[Outcome]], path: Path = COMPARE_CSV) -> None:
    def n(x: float | None, digits: int = 1) -> Any:
        return "" if x is None else round(x, digits)

    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(["조건", "문서", "행", "줄 수", "Tag", "종류", "MODE", "요구 시간", "요구 토크 N·m", "실제 선정", "설정 %",
                    "실제 정격 N·m", "실제 작동시간 s", "결과", "까닭", "엔진 맨 위", "맨 위 정격 N·m", "맨 위 작동시간 s",
                    "실제 선정의 순위", "가격 비(실제 ÷ 맨 위)", "속도의 자리"])
        for condition, outcomes in results.items():
            for o in outcomes:
                ln = o.line
                w.writerow([condition, ln.doc, ln.row, ln.lines, ln.tag, ln.valve_type, ln.mode, ln.required_time, n(o.need_nm),
                            o.actual, n(ln.setting, 2), n(o.actual_nm), n(o.actual_time), o.kind, o.why, o.first or "No match",
                            n(o.first_nm), n(o.first_time), o.actual_rank, n(o.price_ratio, 3),
                            o.speed_choice])


def main() -> None:
    lines = load()
    results = {c: run(c, lines) for c in CONDITIONS}
    print(report(results, lines))
    write_compare(results)
    print(f"\n→ {COMPARE_CSV.relative_to(REPO)}")


if __name__ == "__main__":
    sys.exit(main())
