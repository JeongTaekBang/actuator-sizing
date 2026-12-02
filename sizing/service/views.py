"""3단계 결과 화면의 줄 — 통과 조합 · 탈락 조합 · 고른 조합의 판정과 계산 근거 (화면은 보이기만 한다)."""

from __future__ import annotations

from typing import Any

from sizing.domain.evaluation import Evaluation, LineResult
from sizing.output.content import match_row


def match_rows(res: LineResult | None) -> list[dict[str, Any]]:
    return [match_row(m) for m in res.matches] if res else []


def rejected_rows(res: LineResult | None, limit: int = 10) -> list[dict[str, Any]]:
    if not res:
        return []
    rows = []
    for m in res.rejected[:limit]:
        reasons = [c.message for c in m.checks if not c.status.selectable]
        rows.append({"matching_result": m.label, "status": str(m.status), "reasons": "; ".join(reasons)})
    return rows


def detail(m: Evaluation | None, res: LineResult | None) -> dict[str, Any]:
    if not m:
        return {"input_issues": res.input_issues if res else []}
    return {
        "matching_result": m.label, "status": str(m.status),
        "checks": [{"name": c.name, "status": str(c.status), "message": c.message, "source": c.source or ""} for c in m.checks],
        "trace": [{"label": t.label, "expr": t.expr, "result": t.result, "source": t.source or ""} for t in m.trace],
        "values": m.values, "input_issues": res.input_issues if res else [],
    }
