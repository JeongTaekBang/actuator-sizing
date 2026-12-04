"""Golden — 다시 짓는 동안(2026-12-04 계획 P1–P6) 엔진 결과가 그대로인지 지킨다. 다시 짓기가 끝나면 지운다.

예제 세 줄(E1–E3, tests/test_examples.py)과 지어낸 변형 줄(규칙마다 한 번은 지나가게)을 한 배치로 Match하고,
줄마다 Matched · Rejected · 계산 근거 · 기본 옵션 · Item name · 원가 · 견적과 데이터시트 칸을 떠서
tests/fixtures/golden.json과 비교한다. 출처 글은 뜨지 않는다.

다시 뜨기(뜻한 변경일 때만): 환경 변수 GOLDEN_UPDATE=1로 이 시험을 돌린다.
"""

from __future__ import annotations

import hashlib
import json
import os
from io import BytesIO
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from sizing.domain.requirement import SafetyFactor
from sizing.service import SizingSession
from tests.conftest import GATE, batch_bytes
from tests.test_examples import E1_LINE, E2_LINE, E3_LINE, TIME_10_120

GOLDEN = Path(__file__).parent / "fixtures" / "golden.json"
SHOWN = 8  # Matched · Rejected는 앞의 몇 개만 그대로 두고, 전체는 해시로 지킨다 (파일이 커지지 않게)

TOL_E1 = {"stroke_time_tolerance_min_pct": 100.0, "stroke_time_tolerance_max_pct": -10.0}
TOL_E2 = {"stroke_time_tolerance_min_pct": TIME_10_120, "stroke_time_tolerance_max_pct": 0.0}

# (엑셀 칸, 줄 입력) — Batch settings는 기본값(380 V · 3상 · 60 Hz · Multi · Isolating · Watertight · 허용 ±50 %)
LINES: tuple[tuple[dict[str, Any], dict[str, Any]], ...] = (
    (E1_LINE, TOL_E1),                                                                           # 1 직결
    (E2_LINE, {"turn_type": "Part", "voltage_v": 440.0, "gearbox_ranges": ["SBWG"], **TOL_E2}),  # 2 웜
    (E3_LINE, {"voltage_v": 415.0, "frequency_hz": "50", "requires_gearbox": "Yes", **TOL_E2}),  # 3 베벨
    (GATE, {}),                                                                                  # 4 기본
    ({**GATE, "J": 300, "T": 20}, {"duty": "Modulating"}),                                       # 5 모듈레이팅 + Included SF
    (GATE, {"enclosure_type": "Explosionproof"}),                                                # 6 방폭 직결
    (GATE, {"enclosure_type": "Explosionproof", "requires_gearbox": "Yes"}),                     # 7 방폭 기어
    (GATE, {"min_starts_per_hour": 60}),                                                         # 8 Starts
    ({**GATE, "G": 900, "H": 150}, {}),                                                          # 9 MAST
    (GATE, {"output_flange": "F14"}),                                                            # 10 출력 플랜지
    (GATE, {"output_flange": "F10", "allow_adaption": True}),                                    # 11 어댑터
    (GATE, {"voltage_v": 550.0}),                                                                # 12 옵션 전압
    ({"B": "BFV-1", "C": 1, "D": "Butterfly", "I": 300, "N": 25, "Q": 30}, {"turn_type": "Part"}),   # 13 part-turn
    ({**GATE, "I": 50000}, {}),                                                                  # 14 맞는 것 없음
    ({**GATE, "N": 80, "Q": 5}, {"match_torque_only": True}),                                    # 15 Match torque only
    (GATE, {"option_cards": ["PCU"]}),                                                           # 16 Control type
    ({**GATE, "M": "Non-Thrust (Bore and Key)"}, {}),                                            # 17 추력 + non-thrust
    (GATE, {"voltage_v": 123.0}),                                                                # 18 없는 전원
    ({**GATE, "O": None, "Q": None}, {}),                                                        # 19 Turns · 시간 없음
    (GATE, {"requires_gearbox": "No"}),                                                          # 20 기어 없이
    ({**GATE, "C": 3}, {"frequency_hz": "50", "requires_gearbox": "Yes"}),                       # 21 50 Hz 기어, 수량 3
)


def session() -> SizingSession:
    s = SizingSession()
    s.accept_master()
    s.apply_settings(s.settings.with_(safety={("Multi", "Modulating"): SafetyFactor(30.0, 20.0, 10.0)}))
    cells = [{**c, "A": i} for i, (c, _) in enumerate(LINES, start=1)]
    assert s.import_batch(batch_bytes(cells), "golden.xlsx") == []
    for i, (_, inputs) in enumerate(LINES, start=1):
        for name, value in inputs.items():
            s.set_input(str(i), name, value)
    assert s.match()
    return s


def _plain(v: Any) -> Any:
    """JSON으로 견줄 수 있는 값 — 소수는 여섯 자리, 집합은 정렬, 그 밖의 객체(N/A)는 글자."""
    if isinstance(v, bool) or v is None or isinstance(v, (str, int)):
        return v
    if isinstance(v, float):
        return round(v, 6)
    if isinstance(v, dict):
        return {str(k): _plain(x) for k, x in v.items()}
    if isinstance(v, (set, frozenset)):
        return sorted(_plain(x) for x in v)
    if isinstance(v, (list, tuple)):
        return [_plain(x) for x in v]
    return str(v)


def _evaluation(e: Any, full: bool = True) -> dict[str, Any]:
    out = {"label": e.label, "rank": e.rank, "rank_price": e.rank_price, "status": e.status.name,
           "checks": [[c.name, c.status.name, c.message] for c in e.checks]}
    if full:
        out.update(values=e.values, trace=[[t.label, t.expr, t.result] for t in e.trace])
    return out


def _item(s: SizingSession, line_id: str) -> dict[str, Any]:
    f = s.final(line_id)
    if f is None:
        return {}
    p = s.proposal(line_id)
    return {"name": f.name, "options": list(f.options), "handwheel": f.handwheel, "problems": list(f.problems),
            "cost": [[x.item, x.price_krw, x.note] for x in f.cost.lines], "total": f.cost.total, "missing": f.cost.missing,
            "multiplier": p["multiplier"], "multiplier_from": p["multiplier_from"], "proposal": p["proposal"],
            "quantity": p["quantity"], "amount": p["amount"]}


def _cells(content: bytes) -> dict[str, dict[str, Any]]:
    wb = load_workbook(BytesIO(content))
    return {ws.title: {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None} for ws in wb.worksheets}


def _digest(items: list[Any]) -> str:
    return hashlib.sha256(json.dumps(items, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()


def snapshot() -> dict[str, Any]:
    s = session()
    lines: dict[str, Any] = {}
    for ln in s.project.lines:
        i, res = ln.line_id, s.results[ln.line_id]
        matches = [_plain(_evaluation(m)) for m in res.matches]
        rejected = [_plain(_evaluation(m, full=False)) for m in res.rejected]
        lines[i] = {"status": s.line_status(i), "input_issues": res.input_issues, "screened": res.screened,
                    "matches": matches[:SHOWN], "matches_count": len(matches), "matches_sha256": _digest(matches),
                    "rejected": rejected[:SHOWN], "rejected_count": len(rejected), "rejected_sha256": _digest(rejected),
                    "default_options": s.selected_options(i), "item": _item(s, i)}
    out: dict[str, Any] = {"lines": lines, "datasheet": _cells(s.datasheet())}
    # 고른 것이 바뀐 뒤 — 옵션을 붙이고(E4), 대안을 고르고, 핸들을 바꾼다
    s.set_options("1", {"PCU"})
    s.select("4", s.results["4"].matches[1].label)
    s.set_handwheel("1", "top")
    out["after_choices"] = {"items": {i: _item(s, i) for i in ("1", "4")}, "alternative": [s.is_alternative(i) for i in ("1", "4")],
                            "datasheet": _cells(s.datasheet())}
    return json.loads(json.dumps(_plain(out), ensure_ascii=False))


def test_engine_results_match_the_golden_snapshot() -> None:
    got = snapshot()
    if os.environ.get("GOLDEN_UPDATE"):
        GOLDEN.write_text(json.dumps(got, ensure_ascii=False, indent=1, sort_keys=True), encoding="utf-8")
    want = json.loads(GOLDEN.read_text(encoding="utf-8"))
    assert sorted(got["lines"]) == sorted(want["lines"])
    for line_id in sorted(want["lines"], key=int):
        assert got["lines"][line_id] == want["lines"][line_id], f"Line {line_id}"
    assert got["datasheet"] == want["datasheet"]
    assert got["after_choices"] == want["after_choices"]
