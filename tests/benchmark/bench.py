"""벤치마크 — 도구의 선정을 실제 선정 사례와 비교한다.

1. MA 직결 72개 태그 (견적서 양식-2, NOAH 25-2633). 이 벤치마크가 검증하는 범위는 MA 직결뿐이다.
   ① 도구의 선정이 NOAH 규칙을 모두 만족하는가 (독립 검증기 통과)
   ② 모델·kW·rpm이 NOAH 선택과 같은가
   ③ 출력 설정 %가 같은가
2. part-turn 정답 (tests/fixtures/part_turn_golden.csv): 볼트 케이스 노트에서 밸브 토크와 실제 선정 모델이
   함께 적힌 건. 반례(맞는 모델 없음, modulating 50% 기준)도 함께 본다.
3. 에스제이브이 수원 EPC (버터플라이 15대, MA + 삼보 웜기어, tests/fixtures/sjv_*): 도구 선정과 NOAH 최종
   (발주 정리 1125)을 나란히 두고, NOAH 조합을 도구 점검으로 평가하고 견적에 적힌 설정 %까지 독립 검증한다.

사용: python -X utf8 -m tests.benchmark.bench   → output/benchmark/report.md
"""
from __future__ import annotations

import csv
import json
from collections import Counter
from dataclasses import dataclass, field, replace
from pathlib import Path

from sizing.domain.checks import CheckContext
from sizing.domain.project import (POLICY_NOAH_MOV, ExReq, Motion, OpTimeReq, PowerSupply, Project, Requirement,
                                   SizingPolicy, Stem, Valve, ValveTag, parse_fail_action, parse_mode)
from sizing.domain.quantity import Torque
from sizing.domain.verifier import verify
from sizing.engine import SizingEngine
from sizing.project_parse import default_settings, load_project
from sizing.repository import CatalogRepository, ValveWorkbook
from sizing.service import policy_dict, verifier_input

ROOT = Path(__file__).resolve().parents[2]
FIX = ROOT / "tests" / "fixtures"


def _rows(path: Path) -> list[dict]:
    with path.open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


@dataclass
class MA72Result:
    total: int
    model_match: int
    setting_match: int
    verify_pass: int
    diffs: list[str]
    setting_diffs: list[str]
    diff_rows: list[int] = field(default_factory=list)          # 모델이 다른 줄 (양식-2 행 번호)
    setting_diff_rows: list[int] = field(default_factory=list)  # 모델은 같고 설정 %가 다른 줄


def run_ma72(repo: CatalogRepository | None = None, tol: float = 0.0) -> MA72Result:
    repo = repo or CatalogRepository()
    cat = repo.load()
    imp = ValveWorkbook.read(FIX / "ma72_project.xlsx")          # 옛 워크북: Project 시트 = 일반 설정
    loaded = load_project({**default_settings(), **imp.settings}, imp.records, imp.decisions)
    proj = replace(loaded.project, policy_multi=replace(loaded.project.policy_multi, shortfall_tol=tol))
    exp = {r["Tag No"] + "|" + r["row"]: r for r in _rows(FIX / "ma72_expected.csv")}
    exp_list = list(exp.values())
    eng = SizingEngine(cat)
    sels = eng.run(proj, loaded.power_for)
    tables = repo.raw_tables()
    pol = proj.policy_multi
    model_ok = set_ok = ver_ok = 0
    diffs, sdiffs, diff_rows, sdiff_rows = [], [], [], []
    for s, e in zip(sels, exp_list):
        if s.tag.tag != e["Tag No"]:
            raise ValueError(f"입력과 정답의 순서가 다르다: {s.tag.tag} / {e['Tag No']} (행 {e['row']})")
        b = s.best
        got = (b.drive.actuator.model, b.drive.actuator.motor_kw, b.drive.actuator.rpm) if b else None
        want = (e["model"], float(e["motor_kw"]), float(e["rpm"]))
        if got == want:
            model_ok += 1
        else:
            diff_rows.append(int(e["row"]))
            diffs.append(f"| {s.tag.tag} (행 {e['row']}) | {' '.join(map(str, want))} | "
                         f"{' '.join(map(str, got)) if got else '선정 없음'} | "
                         f"{'; '.join(v.message for v in b.problems) if b else s.input_errors} |")
        if b:
            v = verify(verifier_input(s.tag, proj.hz), b.identity(), tables,
                       policy_dict(pol))
            ver_ok += v.passed
            ratio = b.data("setting_ratio")
            if ratio is not None and round(ratio * 100) == int(e["setting_pct"]):
                set_ok += 1
            elif got == want:
                sdiff_rows.append(int(e["row"]))
                sdiffs.append(f"| {s.tag.tag} (행 {e['row']}) | {e['setting_pct']}% | "
                              f"{round(ratio * 100) if ratio is not None else '-'}% | "
                              f"{pol.design(s.tag.req.torque).kgm / b.data('capacity').kgm:.4f} |")
    return MA72Result(len(sels), model_ok, set_ok, ver_ok, diffs, sdiffs, diff_rows, sdiff_rows)


# ----------------------------------------------------------------------
@dataclass
class GoldenCase:
    case: str
    expected: str           # 기대 모델 코드, 또는 'NONE'(맞는 모델 없음)
    got: str
    status: str
    match: bool
    note: str


def run_part_turn(repo: CatalogRepository | None = None, tol: float = 0.0) -> list[GoldenCase]:
    repo = repo or CatalogRepository()
    cat = repo.load()
    eng = SizingEngine(cat)
    out = []
    for r in _rows(FIX / "part_turn_golden.csv"):
        sf = float(r["sf"]) if r["sf"] else None
        pol = SizingPolicy(name=f"SF {r['sf'] or '미지정'}", sf=sf, shortfall_tol=tol)
        stem = Stem(r["stem_type"] or None, float(r["stem_mm"]) if r["stem_mm"] else None)
        valve = Valve(r["valve_type"], Motion.PART_TURN, r["size"], "", r["flange"] or None, stem)
        pw = PowerSupply.parse(r["power"]) if r["power"] else None
        req = Requirement(Torque(float(r["torque_nm"])), None, OpTimeReq.parse(r["op_time"]),
                          parse_mode(r["mode"]), pw, r["ip"] or None, ExReq.parse(r["ex"]),
                          fail_action=parse_fail_action(r["fail"]))
        tag = ValveTag(0, "golden", r["case"], 1, valve, req)
        s = eng.select(tag, Project(policy_part=pol, tags=(tag,)), pw)
        got = s.best.drive.actuator.code if s.best else "NONE"
        exp = r["expected"]
        note = "; ".join(f"{v.status.icon} {v.row.item}: {v.message}" for v in s.best.problems) if s.best else ""
        out.append(GoldenCase(r["case"], exp, got, str(s.status), got == exp, note))
    return out


@dataclass
class SJVLine:
    tag: str
    mode: str
    torque_nm: float
    tool: str
    tool_pct: int
    noah: str                    # NOAH 최종 조합
    noah_pct: float              # NOAH 최종 설정 %
    noah_status: str             # NOAH 조합을 도구 점검으로 평가한 판정 (설정 %는 도구가 계산)
    noah_failed: list[str]       # NOAH 조합 + 견적 설정 %를 독립 검증해 걸린 항목

    @property
    def noah_passed(self) -> bool:
        return not self.noah_failed


def run_sjv(repo: CatalogRepository | None = None) -> list[SJVLine]:
    """에스제이브이 수원 EPC: 밸브 엑셀 + 일반 설정 JSON → 도구 선정, NOAH 최종(sjv_noah.csv)과 비교."""
    repo = repo or CatalogRepository()
    cat = repo.load()
    imp = ValveWorkbook.read(FIX / "sjv_valves.xlsx")
    settings = json.loads((FIX / "sjv_settings.json").read_text(encoding="utf-8"))
    loaded = load_project({**default_settings(), **settings}, imp.records, imp.decisions)
    proj = loaded.project
    pol, hz = proj.policy_part, proj.hz
    noah = {r["tag"]: r for r in _rows(FIX / "sjv_noah.csv")}
    eng = SizingEngine(cat)
    tables = repo.raw_tables()
    out = []
    for s in eng.run(proj, loaded.power_for):
        n = noah[s.tag.tag]
        label = f"{n['final_model']} {float(n['final_kw']):g}kW {float(n['final_rpm']):g}rpm + {n['final_gearbox']}"
        c = eng.evaluate(CheckContext(s.tag, eng.drive_for_label(label, hz), pol, hz, cat, loaded.power_for(s.tag)))
        pct = float(n["final_setting_pct"])
        v = verify(verifier_input(s.tag, hz), {**c.identity(), "setting_pct": pct}, tables, policy_dict(pol))
        b = s.best
        out.append(SJVLine(s.tag.tag, s.tag.req.mode, s.tag.req.torque.nm, b.label if b else "NONE",
                           round(b.data("setting_ratio") * 100) if b else 0, c.label, pct, str(c.status),
                           [x.name for x in v.failed]))
    return out


def _sjv_section(lines: list[SJVLine]) -> list[str]:
    same = sum(l.tool == l.noah for l in lines)
    passed = sum(l.noah_passed for l in lines)
    out = ["## 3. 에스제이브이 수원 EPC (버터플라이 15대, MA + 삼보 웜기어)", "",
           "일반 설정: 440V 3상 60Hz, IP68, Part-turn 계열 MA+웜기어, SF 1.0 · 토크 마진 10% · 설정 단위 5%",
           "(견적의 'Torque X1'·'10% 토크 마진'). NOAH = 발주 정리 1125(최종). NOAH 조합은 도구 점검으로 평가하고",
           "(설정 %는 도구가 계산), 견적에 적힌 설정 %까지 독립 검증했다.", "",
           f"- 도구와 NOAH 최종이 같은 조합: **{same}/{len(lines)}**",
           f"- NOAH 최종(설정 % 포함) 독립 검증 통과: **{passed}/{len(lines)}**", "",
           "| 태그 | MODE | 밸브 토크 (N·m) | 도구 | 설정 | NOAH 최종 | 설정 | NOAH 조합 판정 | NOAH 독립 검증 불충족 |",
           "|---|---|---|---|---|---|---|---|---|"]
    for l in lines:
        out.append(f"| {l.tag} | {l.mode} | {l.torque_nm:,.0f} | {l.tool} | {l.tool_pct}% | {l.noah} | {l.noah_pct:g}% "
                   f"| {l.noah_status} | {', '.join(l.noah_failed) or '—'} |")
    return out + [""]


def _ma_section(m: MA72Result, title: str) -> list[str]:
    lines = [f"### {title}", "",
             f"- ① 독립 검증 통과: **{m.verify_pass}/{m.total}**",
             f"- ② 모델·kW·rpm 일치: **{m.model_match}/{m.total}**",
             f"- ③ 출력 설정 % 일치: **{m.setting_match}/{m.total}**", ""]
    if m.diffs:
        lines += ["모델이 다른 줄:", "", "| 태그 | NOAH | 도구 | 도구 쪽 판정 |", "|---|---|---|---|", *m.diffs, ""]
    if m.setting_diffs:
        lines += ["설정 %가 다른 줄 (모델은 같음):", "", "| 태그 | NOAH | 도구 | 설계 토크 ÷ 최대 토크 |",
                  "|---|---|---|---|", *m.setting_diffs, ""]
    return lines


def _pt_section(p: list[GoldenCase], title: str) -> list[str]:
    ok = sum(c.match for c in p)
    lines = [f"### {title}", "", f"- 일치: **{ok}/{len(p)}**", "",
             "| 사례 | 기대 | 도구 | 판정 | 일치 | 도구 쪽 문제·확인 |", "|---|---|---|---|---|---|"]
    for c in p:
        lines.append(f"| {c.case} | {c.expected} | {c.got} | {c.status} | {'✅' if c.match else '❌'} | {c.note} |")
    return lines + [""]


def report() -> str:
    lines = ["# 사이징 벤치마크 보고서", "",
             "같은 입력으로 허용오차 0%(엄격)와 1%를 나란히 돌렸다. 허용오차는 출력이 기준보다 그만큼 모자라거나",
             "추력이 그만큼 넘쳐도 '확인필요'로 받는 값이다(SizingPolicy.shortfall_tol).", "",
             "## 1. MA 직결 72개 태그 (견적서 양식-2, NOAH 25-2633)", "",
             "이 벤치마크는 MA 직결만 검증한다. 사이징 상수: NOAH MOV 관행 (SF 1.5, 토크 마진 10%, 설정 5% 올림,",
             "작동시간 여유 10%, 설계 토크 최소 2 kg·m).", ""]
    lines += _ma_section(run_ma72(tol=0.0), "허용오차 0%")
    lines += _ma_section(run_ma72(tol=0.01), "허용오차 1%")
    lines += ["## 2. Part-turn 정답 사례 (볼트 케이스 노트)", ""]
    lines += _pt_section(run_part_turn(tol=0.0), "허용오차 0%")
    lines += _pt_section(run_part_turn(tol=0.01), "허용오차 1%")
    lines += _sjv_section(run_sjv())
    return "\n".join(lines) + "\n"


if __name__ == "__main__":
    out = ROOT / "output" / "benchmark"
    out.mkdir(parents=True, exist_ok=True)
    text = report()
    (out / "report.md").write_text(text, encoding="utf-8")
    print(text)
