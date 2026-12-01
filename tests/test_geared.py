"""기어 조합 — part-turn 밸브에 MA + 삼보 웜기어 (볼트 기어박스.md, 전동 가이드 p.80–81·86, IW Mk2 p.7).

숫자의 근거: MA 토크 = Rev G(actuator_ma.csv), 웜기어 = 삼보산업 카다로그 2020 p.194–201(gearbox_worm.csv).
에스제이브이 수원 EPC 견적(NOAH)의 조합으로 확인한다.
"""
import dataclasses

import pytest

from sizing.domain.checks import CheckContext, GearboxCheck, TorqueThrustCheck
from sizing.domain.drive import GearedDrive, geared_numbers
from sizing.domain.pricing import cost_for_drive
from sizing.domain.project import Project, SizingPolicy
from sizing.domain.status import Status
from sizing.domain.verifier import verify
from sizing.engine import FAMILY_WORM, SizingEngine
from sizing.service import policy_dict, verifier_input
from tests.helpers import find, pt_tag

SJV = SizingPolicy(name="직접 입력", sf=1.0, torque_margin=0.10, setting_step=0.05)     # SJV 견적: Torque X1, 10% 마진


def gear(catalog, code):
    return next(g for g in catalog.worm_gearboxes if g.code == code)


def drive(catalog, act, code):
    return GearedDrive(find(catalog, act), gear(catalog, code))


def ctx(catalog, tag, d, pol=SJV):
    return CheckContext(tag, d, pol, 60, catalog, tag.req.power)


# ---------------------------------------------------------------- GearedDrive
@pytest.mark.parametrize("act, code, out, binding", [
    ("MA01 0.4kW 19rpm", "SBWG-35-1SM", 150 * 40.6, "액추에이터"),            # 150 ≤ 최대 입력 150.4
    ("MA01 0.75kW 19rpm", "SBWG-35-1SM", 6100, "기어 최대 출력"),             # 150.4 × 40.6 = 6,106 > 6,100
    ("MA02 0.75kW 19rpm", "SBWG-0M", 58.1 * 13.4, "기어 최대 입력"),           # 390 > 58.1, 58.1 × 13.4 = 778.5 ≤ 780
])
def test_capacity_and_what_binds_it(catalog, act, code, out, binding):
    cap = drive(catalog, act, code).capacity("ON-OFF")
    assert cap.torque.nm == pytest.approx(out) and cap.binding == binding


def test_modulating_halves_the_actuator_before_the_gear(catalog):
    cap = drive(catalog, "MA01 0.75kW 19rpm", "SBWG-35-1SM").capacity("MODULATING")
    assert cap.torque.nm == pytest.approx(90 * 40.6) and cap.factor == 0.5    # GECK-Ver.A p.6 주석


@pytest.mark.parametrize("act, code, angle, sec", [
    ("MA01 0.2kW 19rpm", "SBWG-0M", 90, 9 / 19 * 60),              # 견적 28.4초
    ("MA01 0.75kW 19rpm", "SBWG-35-1SM", 90, 32.9 / 19 * 60),      # 견적 103.9초
    ("MA02 1.5kW 24.5rpm", "SBWG-55-1SM", 90, 46.5 / 24.5 * 60),   # 견적 113.9초
    ("MA01 0.75kW 19rpm", "SBWG-35-1SM", 100, 32.9 * 100 / 90 / 19 * 60),
])
def test_operating_time_is_turns_to_close_over_rpm(catalog, act, code, angle, sec):
    v = pt_tag(100, valve="BUTTERFLY", angle=angle).valve
    assert drive(catalog, act, code).operating_time(v, 60).seconds == pytest.approx(sec)


def test_flanges_and_stem_limit_are_the_gearbox(catalog):
    d = drive(catalog, "MA01 0.4kW 19rpm", "SBWG-35-1SM")
    v = pt_tag(100).valve
    assert d.output_flanges(v) == ("F25", "F20", "F16") and d.stem_limit(v).limit_mm == 80
    assert d.motion.value == "part-turn" and not d.is_direct and d.label == "MA01 0.4kW 19rpm + SBWG-35-1SM"


def test_blank_gear_values_are_reported_against_the_gear_table(catalog):
    g = dataclasses.replace(gear(catalog, "SBWG-35-1SM"), mech_advantage=None)
    d = GearedDrive(find(catalog, "MA01 0.4kW 19rpm"), g)
    v = TorqueThrustCheck().evaluate(ctx(catalog, pt_tag(4808, valve="BUTTERFLY"), d))
    assert v.status is Status.NOT_EVALUABLE
    assert [(m.table, m.key, m.column) for m in v.missing] == [("gearbox_worm", "SBWG-35-1SM", "mech_advantage")]


# ---------------------------------------------------------------- 점검
def test_torque_path_for_sjv_hv10504(catalog):
    # 4,808 N·m × 1.0 ÷ 0.9 = 5,342 ≤ SBWG-35-1SM 6,100. 설정 = 올림(4,808 ÷ 40.6 ÷ 150, 5%) = 80%
    d = drive(catalog, "MA01 0.4kW 19rpm", "SBWG-35-1SM")
    v = TorqueThrustCheck().evaluate(ctx(catalog, pt_tag(4808, valve="BUTTERFLY"), d))
    assert v.status is Status.UNVERIFIED and "출처 충돌" in v.message          # MA 토크표 충돌(conflicts.csv) — 지금 그대로
    assert v.data["setting_ratio"] == pytest.approx(0.80)
    assert v.data["setting_out"].nm == pytest.approx(120 * 40.6)
    assert [tl.key for tl in v.trace] == ["design", "need", "gear_out", "need_in", "act_torque", "gear_capacity",
                                          "actual_sf", "gear_setting"]


def test_gear_too_small_for_fcv26001(catalog):
    # 6,060 ÷ 0.9 = 6,733 > SBWG-35-1SM 6,100 — NOAH 가격표의 자체 검증 칸도 FALSE
    d = drive(catalog, "MA01 0.75kW 19rpm", "SBWG-35-1SM")
    v = TorqueThrustCheck().evaluate(ctx(catalog, pt_tag(6060, valve="BUTTERFLY"), d))
    assert v.status is Status.FAIL and "6,100 < 6,733 N·m" in v.message and "기어 최대 출력에 묶임" in v.message
    assert next(tl.expr for tl in v.trace if tl.key == "gear_out") == "SBWG-35-1SM 6,100 N·m < 기준 6,733 N·m"
    # 실제 FCV-26001은 MODULATING이라 액추에이터 토크 90 N·m × 40.6이 먼저 묶는다 (GECK-Ver.A p.6 주석)
    v = TorqueThrustCheck().evaluate(ctx(catalog, pt_tag(6060, valve="BUTTERFLY", mode="MODULATING"), d))
    assert v.status is Status.FAIL and "3,654 < 6,733 N·m" in v.message and "액추에이터 토크 × MA에 묶임" in v.message


@pytest.mark.parametrize("act, status, words", [
    ("MA01 0.4kW 19rpm", Status.OK, "≤ 기어 최대 입력"),                        # 150 ≤ 150.4
    ("MA01 0.75kW 19rpm", Status.UNVERIFIED, "토크 스위치"),                     # 180 > 150.4, 설정 70% = 126 ≤ 150.4
])
def test_input_limit_tiers(catalog, act, status, words):
    v = GearboxCheck().evaluate(ctx(catalog, pt_tag(4808, valve="BUTTERFLY"), drive(catalog, act, "SBWG-35-1SM")))
    assert v.status is status and words in v.message


def test_input_limit_exceeded_for_the_original_hv10511(catalog):
    # 원 견적: MA02 1.5 kW 24.5 rpm + SBWG-05-1SM. 설정 70% = 378 > 최대 입력 294.6 N·m
    d = drive(catalog, "MA02 1.5kW 24.5rpm", "SBWG-05-1SM")
    v = GearboxCheck().evaluate(ctx(catalog, pt_tag(19075, valve="BUTTERFLY"), d))
    assert v.status is Status.FAIL and "설정 토크 378.0 > 기어 최대 입력 294.6" in v.message


def test_setting_output_above_the_gear_rating_fails(catalog):
    # 단위가 없으면 올림 없이: 설정 = 6,102 ÷ 40.6 = 150.3 ≤ 150.4 이지만 밸브 쪽 6,102 > 6,100
    pol = SizingPolicy(name="시험")
    v = GearboxCheck().evaluate(ctx(catalog, pt_tag(6102, valve="BUTTERFLY"),
                                    drive(catalog, "MA01 0.75kW 19rpm", "SBWG-35-1SM"), pol))
    assert v.status is Status.FAIL and "기어 최대 출력" in v.message
    assert "> 기어 최대 출력 6,100 N·m" in next(tl.expr for tl in v.trace if tl.key == "setting_out")


def test_fast_stroke_odd_angle_and_unknown_gear_ip(catalog):
    d = drive(catalog, "MA01 0.75kW 146rpm", "SBWG-BFM")                       # 8 turns ÷ 146 rpm = 3.3초
    v = GearboxCheck().evaluate(ctx(catalog, pt_tag(100, valve="BUTTERFLY"), d))
    assert v.status is Status.UNVERIFIED and "5초" in v.message
    v = GearboxCheck().evaluate(ctx(catalog, pt_tag(4808, valve="BUTTERFLY", angle=100),
                                    drive(catalog, "MA01 0.4kW 19rpm", "SBWG-35-1SM")))
    assert v.status is Status.UNVERIFIED and "90° ± 5°" in v.message
    v = GearboxCheck().evaluate(ctx(catalog, pt_tag(4808, valve="BUTTERFLY", ip="IP68"),
                                    drive(catalog, "MA01 0.4kW 19rpm", "SBWG-35-1SM")))
    assert v.status is Status.UNVERIFIED and v.ranking_status is Status.OK        # IP 미확인은 순위에 쓰지 않는다
    assert [(m.table, m.column) for m in v.missing] == [("gearbox_worm", "ip_std")]


def test_gearbox_check_only_for_geared_drives(catalog):
    from sizing.domain.drive import DirectDrive
    assert not GearboxCheck().applies(ctx(catalog, pt_tag(100), DirectDrive(find(catalog, "NA015"))))


def test_cost_adds_the_gearbox_line(catalog):
    c = cost_for_drive(drive(catalog, "MA01 0.4kW 19rpm", "SBWG-35-1SM"), (), catalog.price_book)
    assert [l.item for l in c.lines] == ["MA01 0.4kW", "SBWG-35-1SM"] and c.total is None
    assert c.lines[1].status == "요청"                                          # 보충표 빈 칸 — NOAH 영업 요청


# ---------------------------------------------------------------- 엔진
def _project(families, pol=SJV, **tag_kw):
    tag = pt_tag(**{"torque_nm": 4808, "valve": "BUTTERFLY", "op_time": "10~120", **tag_kw})
    return tag, Project(policy_part=pol, tags=(tag,), pt_families=frozenset(families))


def test_default_families_have_no_gear_candidates(catalog):
    tag, proj = _project({"NA", "SA"})
    s = SizingEngine(catalog).select(tag, proj)
    assert s.best is None and all(c.drive.is_direct for c in s.rejected)        # 4,808 N·m는 NA350(3,500)을 넘는다


def test_worm_family_picks_the_smallest_gear_then_the_smallest_actuator(catalog):
    tag, proj = _project({FAMILY_WORM})
    s = SizingEngine(catalog).select(tag, proj)
    assert s.best.label == "MA01 0.4kW 19rpm + SBWG-35-1SM"
    assert s.screened and any("평가 전에 걸렀다" in n for n in s.notes)


def test_direct_ranks_before_geared(catalog):
    tag, proj = _project({"NA", "SA", FAMILY_WORM}, torque_nm=217, pol=SizingPolicy(name="SF", sf=1.3))
    s = SizingEngine(catalog).select(tag, proj)
    assert s.best.drive.is_direct and s.best.label == "NA038"
    assert any(not c.drive.is_direct for c in s.alternatives)


@pytest.mark.parametrize("torque, mode", [(4808, "ON-OFF"), (540, "ON-OFF"), (1152, "MODULATING"), (19075, "ON-OFF")])
@pytest.mark.parametrize("pol", [SJV, SizingPolicy(name="미지정")])
def test_screening_matches_exhaustive(catalog, torque, mode, pol):
    tag, proj = _project({FAMILY_WORM}, pol=pol, torque_nm=torque, mode=mode)
    fast = SizingEngine(catalog).select(tag, proj)
    full = SizingEngine(catalog, screen=False).select(tag, proj)
    assert fast.best.label == full.best.label and str(fast.status) == str(full.status)
    assert [c.label for c in fast.alternatives[:10]] == [c.label for c in full.alternatives[:10]]
    assert len(fast.alternatives) + len(fast.rejected) + len(fast.not_evaluable) <= 200


def test_a_screened_combination_can_be_chosen_by_name(catalog):
    # FCV-26001: NOAH가 고른 MA01 0.75kW 19rpm + SBWG-35-1SM은 기어 최대 출력 부족으로 걸러지지만, 이름으로 고르면 평가한다
    tag, proj = _project({FAMILY_WORM}, torque_nm=6060, mode="MODULATING",
                         selected="MA01 0.75kW 19rpm + SBWG-35-1SM")
    s = SizingEngine(catalog).select(tag, proj)
    assert s.chosen_by_user and s.best.label == "MA01 0.75kW 19rpm + SBWG-35-1SM" and s.status is Status.FAIL


# ---------------------------------------------------------------- 독립 검증기
def _verify(repo, catalog, tag, label, pol=SJV, setting_pct=None):
    d = SizingEngine(catalog).drive_for_label(label, 60)
    c = SizingEngine(catalog).evaluate(ctx(catalog, tag, d, pol))
    ident = {**c.identity(), **({"setting_pct": setting_pct} if setting_pct is not None else {})}
    return verify(verifier_input(tag, 60), ident, repo.raw_tables(), policy_dict(pol))


def _result(v, name):
    return next(c for c in v.checks if c.name == name)


def test_verifier_passes_the_engine_pick(repo, catalog):
    tag, proj = _project({FAMILY_WORM})
    s = SizingEngine(catalog).select(tag, proj)
    v = verify(verifier_input(tag, 60), s.best.identity(), repo.raw_tables(), policy_dict(SJV))
    assert v.passed and [c.name for c in v.checks] == ["토크", "추력", "작동시간", "플랜지", "스템", "기어 입력 한도",
                                                       "설정 출력"]


@pytest.mark.parametrize("torque, mode, label, kw, failing", [
    # NOAH 최종 FCV-26001: 기어 최대 출력 부족, 설정 85% = 153 > 최대 입력 150.4, 153 × 40.6 = 6,212 > 6,100
    (6060, "MODULATING", "MA01 0.75kW 19rpm + SBWG-35-1SM", {}, {"토크", "기어 입력 한도", "설정 출력"}),
    # 원 견적 HV-10511: 15,900 < 21,194, 설정 70% = 378 > 294.6, 378 × 54 = 20,412 > 15,900
    (19075, "ON-OFF", "MA02 1.5kW 24.5rpm + SBWG-05-1SM", {}, {"토크", "기어 입력 한도", "설정 출력"}),
    (540, "ON-OFF", "MA01 0.2kW 19rpm + SBWG-0M", {"op_time": "40~120"}, {"작동시간"}),   # 28.4초 < 40초
    (4808, "ON-OFF", "MA01 0.4kW 19rpm + SBWG-35-1SM", {"flange": "F14"}, {"플랜지"}),
])
def test_verifier_catches_wrong_geared_choices(repo, catalog, torque, mode, label, kw, failing):
    tag = pt_tag(**{"torque_nm": torque, "valve": "BUTTERFLY", "op_time": "10~120", "mode": mode, **kw})
    v = _verify(repo, catalog, tag, label)
    assert {c.name for c in v.failed} == failing


def test_verifier_with_the_quoted_setting(repo, catalog):
    # 최종 발주 HV-10504: MA01 0.75 kW + SBWG-35-1SM, 설정 60% = 108 N·m × 40.6 = 4,385 < 밸브 4,808 N·m
    tag = pt_tag(4808, valve="BUTTERFLY", op_time="10~120")
    v = _verify(repo, catalog, tag, "MA01 0.75kW 19rpm + SBWG-35-1SM", pol=SizingPolicy(name="SF 1", sf=1.0),
                setting_pct=60)
    assert {c.name for c in v.failed} == {"설정 출력"} and "끊긴다" in _result(v, "설정 출력").detail


def test_geared_explanation_is_complete(catalog):
    from sizing.output.explain import STEPS, VARS, build_explanation
    tag, proj = _project({FAMILY_WORM}, ip="IP68")
    s = SizingEngine(catalog).select(tag, proj)
    keys = {tl.key for v in s.best.verdicts for tl in v.trace}
    assert keys <= set(STEPS) and {var.key for v in s.best.verdicts for tl in v.trace for var in tl.vars} <= set(VARS)
    ex = build_explanation(s)
    model = {v.name: v for v in ex.group("모델 값")}
    assert model["기계적 이득 MA"].value == "40.6" and "p.196" in model["기계적 이득 MA"].where
    assert any(x.startswith("기어박스: SBWG-35-1SM") for x in ex.config)
    assert any(x.startswith("기어 크기: SBWG-35-1SM") and "SBWG-03-1SM" in x for x in ex.why)
    assert any("평가 전에 걸렀다" in x for x in ex.why)


# ---------------------------------------------------------------- 결과 행·가격 (⑥)
def test_selection_row_splits_actuator_and_gearbox(catalog):
    from sizing.output.content import SELECTION_COLUMNS, ResultRow, selection_values
    tag, proj = _project({FAMILY_WORM})
    s = SizingEngine(catalog).select(tag, proj)
    row = dict(zip(SELECTION_COLUMNS, selection_values(ResultRow(s, None, []))))
    assert (row["Model"], row["Gear Box"]) == ("MA01 0.4kW 19rpm", "SBWG-35-1SM")
    assert (row["Motor Power (kW)"], row["RPM"], row["Number of Turn"]) == (0.4, 19, 32.9)
    assert row["OUTPUT SETTING TORQUE (%)"] == 80 and row["설정 시 밸브 쪽 출력 (N·m)"] == 4872


def test_past_sales_for_a_geared_pick_are_the_same_gearbox(catalog):
    from sizing.domain.pricing import CustomerTerms, PastSale, PriceProposal
    sales = (PastSale("S1", "1", "2026-09-03", "A", "MA02/0.75kW/43RPM/ON-OFF/SBWG-04-1SM", 1, 2_600_000),
             PastSale("S2", "1", "2026-09-04", "B", "MA02_0.75kW_19RPM_SBWG-35-1SM", 1, 2_400_000),
             PastSale("S3", "1", "2026-09-05", "C", "MA02 0.75kW", 1, 1_900_000))
    terms = CustomerTerms("*", 1.25)
    geared = PriceProposal("pt-2", "T", "Part-turn", 2, 1, "MA02 0.75kW 24.5rpm + SBWG-04-1SM", None, terms, sales,
                           gearbox="SBWG-04-1SM")
    direct = PriceProposal("mt-2", "T", "Multi-turn", 2, 1, "MA02 0.75kW 24.5rpm", None, terms, sales)
    assert [s.so_id for s in geared.comparable] == ["S1"]                       # 같은 기어가 든 판매만
    assert [s.so_id for s in direct.comparable] == ["S3"]                       # 직결은 단품 판매만
