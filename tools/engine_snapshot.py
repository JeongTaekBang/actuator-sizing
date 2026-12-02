r"""엔진 스냅숏 — 인수 시험 세 묶음(양식-2 · SJV · SABIYA)의 엔진 출력 전체를 떠 두고, 구조를 바꾼 뒤 한 칸도 다르지 않은지 본다.

    python -X utf8 tools/engine_snapshot.py --write output/golden/p0      # 뜨기
    python -X utf8 tools/engine_snapshot.py --compare output/golden/p0    # 지금 코드와 비교 (다르면 종료 코드 1)

줄마다: 입력 문제 · 미리 거른 수 · 통과 조합과 탈락 조합 전부(이름 · 순위 · 순위 가격 · 판정 · 점검 · 근거 · 값).
조합마다 전체 내용의 해시를 남기고, 순위 앞 20개와 탈락 앞 20개는 내용까지 남긴다(다를 때 무엇이 바뀌었는지 보이게).
양식-2 · SJV는 데이터시트(Table · 구성·가격 시트)의 칸도 남긴다. 실제 앱 홈은 건드리지 않는다(임시 홈).
결과 파일은 output/golden/ (git이 무시한다).
옵션(RequiredOptions)은 엔진 출력이 아니다 — 구성 단계가 정한다(P6). 그래서 값에서 뺀다(기준 p5부터).
"""

from __future__ import annotations

import argparse
import gzip
import hashlib
import json
import math
import os
import sys
import tempfile
import time
from io import BytesIO
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

DETAIL = 20
TOL = 1e-9
NOT_ENGINE = {"RequiredOptions"}  # 엔진 출력이 아닌 값 (구성 단계가 정한다)


def _plain(v: Any) -> Any:
    """JSON으로 남길 꼴 — 튜플은 목록, N/A는 글자, 그 밖의 객체는 repr."""
    if v is None or isinstance(v, (bool, int, str)):
        return v
    if isinstance(v, float):
        return v if math.isfinite(v) else repr(v)
    if isinstance(v, (list, tuple)):
        return [_plain(x) for x in v]
    if isinstance(v, dict):
        return {str(k): _plain(x) for k, x in sorted(v.items(), key=lambda kv: str(kv[0]))}
    return repr(v)


def _match(m: Any) -> dict:
    return {"label": m.label, "rank": m.rank, "rank_price": _plain(m.rank_price), "status": str(m.status),
            "checks": [[c.name, str(c.status), c.message, c.source] for c in m.checks],
            "trace": [[t.label, t.expr, t.result, t.source] for t in m.trace],
            "values": {k: _plain(v) for k, v in sorted(m.values.items()) if v is not None and k not in NOT_ENGINE}}


def _digest(rec: dict) -> str:
    return hashlib.sha1(json.dumps(rec, ensure_ascii=False, sort_keys=True).encode("utf-8")).hexdigest()[:16]


def _line(res: Any) -> dict:
    ok = [_match(m) for m in res.matches]
    bad = [_match(m) for m in res.rejected]
    return {"line": res.line_id, "issues": list(res.input_issues), "screened": _plain(dict(res.screened)),
            "matches": [[r["label"], r["rank"], r["status"], _digest(r)] for r in ok],
            "rejected": [[r["label"], r["status"], _digest(r)] for r in bad],
            "top": ok[:DETAIL], "top_rejected": bad[:DETAIL]}


def _sheet_cells(content: bytes) -> dict[str, dict[str, Any]]:
    from openpyxl import load_workbook
    wb = load_workbook(BytesIO(content))
    return {ws.title: {c.coordinate: _plain(c.value) for row in ws.iter_rows() for c in row if c.value is not None}
            for ws in wb.worksheets}


def take() -> dict[str, Any]:
    """지금 코드로 스냅숏을 만든다."""
    from sizing.domain.matching import Matcher
    from sizing.service import SizingSession
    from tests import acceptance

    session = SizingSession()
    matcher = Matcher(session.catalog, session._price_of)
    out: dict[str, Any] = {"timing_s": {}}
    for name, cases in acceptance.cases(session.settings).items():
        t0 = time.perf_counter()
        out[name] = [_line(matcher.match(req)) for _row, req in cases]
        out["timing_s"][name] = round(time.perf_counter() - t0, 2)
    for name, settings, lines in (
            ("form2", acceptance.form2_settings(session.settings), [acceptance.form2_line(r) for r in acceptance.rows("form2_ma")]),
            ("sjv", acceptance.sjv_settings(session.settings), [acceptance.sjv_line(r) for r in acceptance.rows("sjv_worm")])):
        s = SizingSession()
        s.apply_settings(settings)
        s.project.lines = lines
        s.run()
        out[f"{name}_datasheet"] = _sheet_cells(s.datasheet())
    return out


def _diff(a: Any, b: Any, path: str, out: list[str], limit: int = 40) -> None:
    if len(out) >= limit:
        return
    if isinstance(a, float) and isinstance(b, float):
        if not math.isclose(a, b, rel_tol=TOL, abs_tol=TOL):
            out.append(f"{path}: {a!r} → {b!r}")
        return
    if type(a) is not type(b):
        out.append(f"{path}: {a!r} → {b!r}")
        return
    if isinstance(a, dict):
        for k in sorted(set(a) | set(b)):
            if k not in a or k not in b:
                out.append(f"{path}.{k}: {'없음' if k not in a else a[k]!r} → {'없음' if k not in b else b[k]!r}")
            else:
                _diff(a[k], b[k], f"{path}.{k}", out, limit)
        return
    if isinstance(a, list):
        if len(a) != len(b):
            out.append(f"{path}: 길이 {len(a)} → {len(b)}")
        for i, (x, y) in enumerate(zip(a, b)):
            _diff(x, y, f"{path}[{i}]", out, limit)
        return
    if a != b:
        out.append(f"{path}: {a!r} → {b!r}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("--write", type=Path)
    group.add_argument("--compare", type=Path)
    args = parser.parse_args(argv)
    with tempfile.TemporaryDirectory() as home:
        os.environ["ACTUATOR_SIZING_HOME"] = home  # 실제 앱 홈(불러온 기록 · 프로젝트)은 건드리지 않는다
        now = take()
    timing = now.pop("timing_s")
    print("시간(초):", timing)
    if args.write:
        args.write.parent.mkdir(parents=True, exist_ok=True)
        path = args.write.with_suffix(".json.gz")
        with gzip.open(path, "wt", encoding="utf-8") as f:
            json.dump(now, f, ensure_ascii=False)
        print(f"썼다: {path} ({path.stat().st_size // 1024} KB)")
        return 0
    with gzip.open(args.compare.with_suffix(".json.gz"), "rt", encoding="utf-8") as f:
        golden = json.load(f)
    found: list[str] = []
    _diff(golden, now, "", found)
    if not found:
        print("같다: 엔진 출력 · 데이터시트가 한 칸도 다르지 않다")
        return 0
    print(f"다르다 (앞 {len(found)}건):")
    for line in found:
        print("  " + line)
    return 1


if __name__ == "__main__":
    raise SystemExit(main())
