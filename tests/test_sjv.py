"""에스제이브이 수원 EPC 견적 — 버터플라이 15대, MA + 삼보 웜기어. 실제 견적을 시험 입력으로 쓴다.

입력: fixtures/sjv_valves.xlsx (밸브 데이터 양식 Part-turn 15줄) + sjv_settings.json (일반 설정: 440V 3상 60Hz, IP68,
Part-turn 계열 MA+웜기어, SF 1.0 · 토크 마진 10% · 설정 단위 5% — 견적의 'Torque X1'·'10% 토크 마진').
비교: sjv_noah.csv — NOAH 최종(발주 정리 1125)·1R·원 견적의 조합과 설정 %. 셋 다 tools/extract_sjv_fixture.py가
볼트의 견적 파일에서 만든다(원본은 읽기만 한다).

도구가 NOAH 최종과 다르게 고른 줄은 이유를 단정한다.
- 4,808 N·m ON-OFF·INCHING 5대: 같은 SBWG-35-1SM에 MA01 0.4 kW. NOAH의 0.75 kW(180 N·m)는 기어 최대 입력
  150.4 N·m를 넘어 토크 스위치로만 보호된다(⚠). 0.4 kW(150 N·m)로도 토크가 된다.
- MODULATING 6대: 비례제어는 액추에이터 토크의 50%로 고른다(GECK-Ver.A p.6 주석). NOAH 조합은 그 출력이 모자란다.
- FCV-26001·26002: 게다가 SBWG-35-1SM 최대 출력 6,100 < 기준 6,060 ÷ 0.9 = 6,733 N·m.
- 설정 %: NOAH 최종은 15대 모두 설정에서의 밸브 쪽 출력이 밸브 토크보다 작다(토크 스위치가 먼저 끊긴다).
"""
from __future__ import annotations

from dataclasses import replace

import pytest

from size import main
from sizing.domain.checks import CheckContext
from sizing.domain.status import Status
from sizing.domain.verifier import verify
from sizing.engine import SizingEngine
from sizing.service import SizingSession, policy_dict, tag_id, verifier_input
from tests.benchmark.bench import run_sjv
from tests.helpers import FIX, find, fixture_settings, read_rows, selection_sheet

VALVES = FIX / "sjv_valves.xlsx"
NOAH = {r["tag"]: r for r in read_rows(FIX / "sjv_noah.csv")}
MODULATING = {"FCV-10554", "FCV-10557", "FCV-26014", "FCV-26013", "FCV-26001", "FCV-26002"}
DN300 = {"HV-10808", "HV-10818", "HV-10828"}

# 도구 선정과 설정 % (설정 = 올림(밸브 토크 × SF ÷ MA ÷ 액추에이터 최대 토크, 5%) — 토크 스위치 눈금)
PICKS = {
    "HV-10504": ("MA01 0.4kW 19rpm + SBWG-35-1SM", 80),      # 4,808 ÷ 40.6 ÷ 150 = 79%
    "HV-10511": ("MA02 1.5kW 24.5rpm + SBWG-55-1SM", 65),    # 19,075 ÷ 57.4 ÷ 540 = 61.5%
    "HV-10514": ("MA01 0.4kW 19rpm + SBWG-35-1SM", 80),
    "FV-10516": ("MA01 0.4kW 19rpm + SBWG-35-1SM", 80),      # INCHING
    "FCV-10554": ("MA02 0.75kW 19rpm + SBWG-35-1SM", 35),    # 390 × 0.5 = 195 > 최대 입력 150.4 → 6,100 ≥ 5,342
    "HV-10556": ("MA01 0.4kW 19rpm + SBWG-35-1SM", 80),
    "FCV-10557": ("MA02 0.75kW 19rpm + SBWG-35-1SM", 35),
    "HV-10808": ("MA01 0.2kW 19rpm + SBWG-0M", 55),          # 540 ÷ 13.4 ÷ 75 = 53.7%
    "HV-10818": ("MA01 0.2kW 19rpm + SBWG-0M", 55),
    "HV-10828": ("MA01 0.2kW 19rpm + SBWG-0M", 55),
    "HV-26012": ("MA01 0.4kW 19rpm + SBWG-35-1SM", 80),
    "FCV-26014": ("MA01 0.4kW 19rpm + SBWG-01-1SM", 30),     # 150 × 0.5 = 75 > 최대 입력 71.8 → 1,996 ≥ 1,280
    "FCV-26013": ("MA01 0.4kW 19rpm + SBWG-01-1SM", 30),
    "FCV-26001": ("MA02 0.75kW 24.5rpm + SBWG-04-1SM", 40),  # 333 × 0.5 × 50.4 = 8,392 ≥ 6,733, 42 turns ÷ 24.5 rpm
    "FCV-26002": ("MA02 0.75kW 24.5rpm + SBWG-04-1SM", 40),
}


def _session() -> SizingSession:
    s = SizingSession()
    s.import_path(VALVES)
    s.set_settings(fixture_settings(VALVES.name))
    s.run()
    return s


@pytest.fixture(scope="module")
def sjv() -> SizingSession:
    return _session()


def _sel(s: SizingSession, tag: str):
    return next(x for x in s.selections if x.tag.tag == tag)


def _picks(s: SizingSession) -> dict:
    return {x.tag.tag: (x.best.label, round(x.best.data("setting_ratio") * 100)) for x in s.selections}


def _label(n: dict, which: str = "final") -> str:
    return f"{n[which + '_model']} {float(n[which + '_kw']):g}kW {float(n[which + '_rpm']):g}rpm + {n[which + '_gearbox']}"


def _evaluate(catalog, s: SizingSession, tag, label: str):
    """NOAH가 고른 조합을 도구와 같은 점검으로 평가한다 (설정 %는 도구가 계산한다)."""
    eng = SizingEngine(catalog)
    return eng.evaluate(CheckContext(tag, eng.drive_for_label(label, 60), s.loaded.project.policy_part, 60, catalog,
                                     s.loaded.power_for(tag)))


def _verify_quoted(repo, s: SizingSession, tag, cand, pct: float):
    """견적에 적힌 설정 %까지 독립 검증한다."""
    return verify(verifier_input(tag, 60), {**cand.identity(), "setting_pct": pct}, repo.raw_tables(),
                  policy_dict(s.loaded.project.policy_part))


def _row(cand, item: str):
    return next(v for v in cand.verdicts if v.row.item.startswith(item))


# ---------------------------------------------------------------- 가져오기와 도구 선정
def test_import_reads_15_part_turn_lines_without_errors(sjv):
    tags = sjv.loaded.project.tags
    assert [t.tag for t in tags] == list(NOAH) and {t.motion.value for t in tags} == {"part-turn"}
    assert not any(sjv.errors_for(t) for t in tags)
    assert {t.tag for t in tags if t.req.mode == "MODULATING"} == MODULATING
    assert {t.tag for t in tags if t.req.mode == "INCHING"} == {"FV-10516"}
    assert sjv.settings_summary()[1].startswith("Part-turn 계열: MA + 웜기어 (삼보 SBWG)")


def test_tool_picks_and_settings(sjv):
    assert _picks(sjv) == PICKS


def test_every_pick_passes_the_verifier_and_waits_only_for_the_valve_flange(sjv):
    # ❓ 하나 = 밸브 플랜지 미입력(SJV 견적에 플랜지가 없다). 나머지는 ⚠: MA 토크표 출처 충돌, 기어 IP68 미확인(삼보),
    # 기어 입력 한도를 토크 스위치로 보호(NOAH 확인), MODULATING의 PCU+PIU 옵션 미확인
    for i, x in enumerate(sjv.selections):
        assert sjv.verifications[i].passed, x.tag.tag
        assert x.status is Status.CLARIFY
        clarify = [v for v in x.best.problems if v.status is Status.CLARIFY]
        assert [v.row.item for v in clarify] == ["마운팅·스템"] and "밸브 플랜지 미입력" in clarify[0].message
        assert {v.status for v in x.best.problems} == {Status.CLARIFY, Status.UNVERIFIED}


# ---------------------------------------------------------------- NOAH 최종과 다른 줄의 이유
def test_same_combination_as_noah_but_a_setting_that_covers_the_valve(sjv):
    # HV-10511·DN300 3대는 NOAH 최종과 같은 조합이다. 설정만 다르다 (도구 65%·55%, NOAH 60%·45%)
    same = {t for t, (label, _pct) in PICKS.items() if label == _label(NOAH[t])}
    assert same == {"HV-10511"} | DN300
    assert all(PICKS[t][1] > float(NOAH[t]["final_setting_pct"]) for t in same)


@pytest.mark.parametrize("tag", ["HV-10504", "HV-10514", "FV-10516", "HV-10556", "HV-26012"])
def test_on_off_4808_takes_the_actuator_the_gear_input_can_carry(sjv, catalog, tag):
    # NOAH: MA01 0.75 kW(180 N·m) + SBWG-35-1SM — 180 > 기어 최대 입력 150.4라 토크 스위치로만 보호한다(⚠).
    # 도구: 같은 기어에 MA01 0.4 kW(150 ≤ 150.4) — 150 × 40.6 = 6,090 ≥ 5,342 N·m로 토크도 된다
    x = _sel(sjv, tag)
    noah = _evaluate(catalog, sjv, x.tag, _label(NOAH[tag]))
    assert noah.status.selectable and noah.label in [c.label for c in x.alternatives]
    assert _row(noah, "기어박스").status is Status.UNVERIFIED and "토크 스위치" in _row(noah, "기어박스").message
    assert "≤ 기어 최대 입력" in _row(x.best, "기어박스").message
    assert x.best.drive.gearbox.code == noah.drive.gearbox.code
    assert x.best.drive.actuator.motor_kw < noah.drive.actuator.motor_kw


@pytest.mark.parametrize("tag", sorted(MODULATING))
def test_modulating_noah_combinations_fail_on_the_50_percent_rule(sjv, catalog, tag):
    # 비례제어는 액추에이터 토크의 50%로 고른다 (GECK-Ver.A p.6 주석). NOAH는 이 규칙을 쓰지 않았다(NOAH 확인)
    t, label = _sel(sjv, tag).tag, _label(NOAH[tag])
    mod = _evaluate(catalog, sjv, t, label)
    assert mod.status is Status.FAIL and "액추에이터 토크 × MA에 묶임" in _row(mod, "토크").message
    on_off = _row(_evaluate(catalog, sjv, replace(t, req=replace(t.req, mode="ON-OFF")), label), "토크")
    if tag in ("FCV-26001", "FCV-26002"):
        # ON-OFF로 쳐도 SBWG-35-1SM 최대 출력 6,100 < 6,733 N·m — NOAH 가격표의 자체 검증 칸도 이 두 줄만 FALSE
        assert on_off.status is Status.FAIL and "6,100 < 6,733 N·m" in on_off.message
    else:
        assert on_off.status is not Status.FAIL


def test_noah_final_settings_trip_before_the_valve_torque(sjv, repo, catalog):
    # 견적에 적힌 설정 %까지 독립 검증하면 15대 모두 '설정 출력'이 걸린다 — 설정에서의 밸브 쪽 출력 = 밸브 토크의
    # 81~98%. '토크'는 MODULATING 6대만. SJV 값이 필요 토크인지 허용 최대(MAST)인지 SJV에 확인한다(PROGRESS.md)
    failed, ratio = {}, {}
    for x in sjv.selections:
        n = NOAH[x.tag.tag]
        cand = _evaluate(catalog, sjv, x.tag, _label(n))
        pct = float(n["final_setting_pct"])
        failed[x.tag.tag] = {c.name for c in _verify_quoted(repo, sjv, x.tag, cand, pct).failed}
        a, g = cand.drive.actuator, cand.drive.gearbox
        ratio[x.tag.tag] = pct / 100 * a.max_torque_nm * g.mech_advantage / x.tag.req.torque.nm
    assert all(f in ({"설정 출력"}, {"설정 출력", "토크"}) for f in failed.values())
    assert {t for t, f in failed.items() if "토크" in f} == MODULATING
    assert 0.81 < min(ratio.values()) and max(ratio.values()) < 0.98


def test_noah_1r_and_the_original_quote(sjv, repo, catalog):
    # 1R도 15대 모두 '설정 출력'. 원 견적은 HV-10504·HV-26012(70%)만 통과하고, HV-10511 SBWG-05-1SM은 기어가 작다
    # (15,900 < 21,194 N·m, 설정 378 > 최대 입력 294.6 N·m) — 1R에서 SBWG-55-1SM으로 고쳤다
    def failures(which):
        out = {}
        for x in sjv.selections:
            n = NOAH[x.tag.tag]
            cand = _evaluate(catalog, sjv, x.tag, _label(n, which))
            v = _verify_quoted(repo, sjv, x.tag, cand, float(n[which + "_setting_pct"]))
            out[x.tag.tag] = {c.name for c in v.failed}
        return out

    r1, orig = failures("r1"), failures("orig")
    assert all("설정 출력" in f for f in r1.values())
    assert {t for t, f in orig.items() if not f} == {"HV-10504", "HV-26012"}
    assert orig["HV-10511"] == {"토크", "기어 입력 한도", "설정 출력"}


def test_original_quote_overwrote_actuator_torque_cells(catalog):
    # 원 견적 AB칸(액추에이터 토크)이 Rev G와 다른 줄: MA01 0.2 kW를 150 N·m(Rev G 75)로, FCV-10557 MA01 0.75 kW를
    # 150 N·m(Rev G 180)로 적었다. 1R·최종은 도구와 같은 Rev G 값이다(견적 TORQUE BACK DATA)
    def act(n):
        return find(catalog, f"{n['orig_model']} {float(n['orig_kw']):g}kW {float(n['orig_rpm']):g}rpm")
    diff = {t: (float(n["orig_actuator_torque_nm"]), act(n).max_torque_nm) for t, n in NOAH.items()}
    assert {t: v for t, v in diff.items() if v[0] != v[1]} == {"HV-10808": (150, 75), "HV-10818": (150, 75),
                                                               "FCV-10557": (150, 180)}


# ---------------------------------------------------------------- 변경 요구·이름으로 고르기
def test_changed_operating_time_moves_only_the_dn300_lines():
    # SJV 변경 요구 40~120초 (NOAH 비고: 승인 도서 때 다시 본다). SBWG-0M(36:1)은 9 turns ÷ 19 rpm = 28.4초라
    # 못 맞추고 SBWG-00-1SM(80:1)이 63.2초로 들어온다. 나머지 12대는 그대로다
    s = _session()
    tab = s.lines_table("PT")
    edits = {i: {"Required Operating time (sec)": "40~120"} for i in range(len(tab.rows))}
    assert s.apply_line_edits("PT", tab.revision, edits) == 15
    s.run()
    got = _picks(s)
    assert {t: got[t] for t in DN300} == {t: ("MA01 0.2kW 19rpm + SBWG-00-1SM", 30) for t in DN300}
    assert {t: v for t, v in got.items() if t not in DN300} == {t: v for t, v in PICKS.items() if t not in DN300}
    assert all(x.best.data("op_time_s") == pytest.approx(63.2, abs=0.05) for x in s.selections if x.tag.tag in DN300)


def test_choosing_the_noah_combination_for_fcv26001_by_name():
    # 평가 전에 걸러진 조합도 이름으로 고르면 평가한다 → ❌와 이유가 화면 상세·독립 검증에 나온다
    s = _session()
    tid = tag_id(_sel(s, "FCV-26001").tag)
    sel = s.choose(tid, "ma01 0.75kw 19rpm + sbwg-35-1sm")
    assert sel.chosen_by_user and sel.best.label == "MA01 0.75kW 19rpm + SBWG-35-1SM" and sel.status is Status.FAIL
    d = s.detail(tid)
    assert d.model == sel.best.label and d.verify_text == "불충족"
    assert {r["항목"] for r in d.verify if r["결과"] != "통과"} >= {"토크", "기어 입력 한도", "설정 출력"}
    assert any(st.verdict == "❌" for st in d.explanation.steps)
    assert "SBWG-35-1SM 6,100 N·m < 기준 6,733 N·m" in [st.calc for st in d.explanation.steps]
    # '왜'는 고른 기어가 작다고 적고 통과한 가장 작은 기어를 알린다. 고른 후보 자신은 가까운 탈락에 넣지 않는다
    # (2026-12-01 브라우저 확인에서 "6,100 ≥ 기준 6,733", "한 크기 아래 SBWG-35-1SM"으로 나와 고쳤다)
    why = d.explanation.why
    assert any(x.startswith("기어 크기: SBWG-35-1SM 최대 출력 6,100 N·m < 기준 6,733 N·m") and "SBWG-04-1SM" in x
               for x in why)
    assert not any("≥ 기준 6,733" in x or "한 크기 아래 SBWG-35-1SM" in x for x in why)
    assert not any(x.startswith(sel.best.label) for x in d.nearest)
    assert s.state["decisions"][tid]["selected"] == sel.best.label           # 프로젝트 파일에 남는다
    back = s.choose(tid, None)
    assert back.best.label == PICKS["FCV-26001"][0] and not back.chosen_by_user and tid not in s.state["decisions"]


# ---------------------------------------------------------------- 거르기·명령줄·벤치마크
@pytest.mark.parametrize("tag", ["FV-10516", "FCV-10554", "FCV-26001"])     # test_geared에 없는 INCHING·MODULATING
def test_screening_matches_exhaustive(sjv, catalog, tag):
    t = _sel(sjv, tag).tag
    proj, pw = sjv.loaded.project, sjv.loaded.power_for(t)
    fast = SizingEngine(catalog).select(t, proj, pw)
    full = SizingEngine(catalog, screen=False).select(t, proj, pw)
    assert fast.best.label == full.best.label and str(fast.status) == str(full.status)
    assert [c.label for c in fast.alternatives[:10]] == [c.label for c in full.alternatives[:10]]


def test_each_tag_evaluates_at_most_200_combinations(sjv):
    # 다 평가하면 태그마다 약 5,700 조합 (60 Hz MA 행 × 웜기어 30행). 거르면 52~79개
    assert all(len(x.alternatives) + len(x.rejected) + len(x.not_evaluable) <= 200 for x in sjv.selections)


def test_cli_writes_the_sjv_results(tmp_path, capsys):
    out = tmp_path / "sjv_result.xlsx"
    code = main([str(VALVES), "--settings", str(FIX / "sjv_settings.json"), "--out", str(out)])
    assert code == 0, capsys.readouterr().out
    sel = selection_sheet(out)
    assert {t: (f"{r['Model']} + {r['Gear Box']}", r["OUTPUT SETTING TORQUE (%)"]) for t, r in sel.items()} == PICKS


def test_benchmark_section(repo):
    lines = run_sjv(repo)
    assert {l.tag: (l.tool, l.tool_pct) for l in lines} == PICKS
    assert sum(l.tool == l.noah for l in lines) == 4 and not any(l.noah_passed for l in lines)
