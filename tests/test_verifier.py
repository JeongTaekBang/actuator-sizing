"""독립 검증기 — 엔진이 고른 것은 모두 통과하고, 일부러 틀린 선택은 모두 잡는다.

하드 제약 5개: 토크, 추력, 작동시간, 플랜지, 스템(multi-turn). 기어 입력 한도는 4단계(GearedDrive)에 더한다.
"""
from dataclasses import replace

import pytest

from sizing.domain.project import POLICY_NOAH_MOV, Project, SizingPolicy
from sizing.domain.verifier import verify
from sizing.engine import SizingEngine
from sizing.service import policy_dict, verifier_input
from tests.helpers import mt_tag, pt_tag

MOV = policy_dict(POLICY_NOAH_MOV)
MOV_TOL1 = policy_dict(replace(POLICY_NOAH_MOV, shortfall_tol=0.01))


def ma(model, kw, rpm, hz=60):
    return {"table": "actuator_ma", "model": model, "motor_kw": kw, "hz": hz, "rpm": rpm}


def pt(table, code, type_=""):
    return {"table": table, "code": code, "type": type_}


def failed(result):
    return {c.name for c in result.failed}


@pytest.fixture(scope="module")
def tables(repo):
    return repo.raw_tables()


# ---------------------------------------------------------------- 엔진이 고른 것은 통과
def test_engine_picks_for_72_tags_all_pass(catalog, ma72, tables):
    sels = SizingEngine(catalog).run(ma72.project, ma72.power_for)
    assert all(s.best for s in sels)
    for s in sels:
        r = verify(verifier_input(s.tag, 60), s.best.identity(), tables, policy_dict(ma72.project.policy_multi))
        assert r.passed, (s.tag.tag, [c.detail for c in r.failed])


def test_engine_picks_for_part_turn_cases_pass(catalog, part_turn, tables):
    sels = SizingEngine(catalog).run(part_turn.project, part_turn.power_for)
    picked = [s for s in sels if s.best]
    assert len(picked) == 8          # 허용오차 0%에서 Flomatic 20in·24in은 맞는 모델이 없다
    for s in picked:
        pw = part_turn.power_for(s.tag)
        r = verify(verifier_input(s.tag, pw.hz or 60), s.best.identity(), tables,
                   policy_dict(part_turn.project.policy_part))
        assert r.passed, (s.tag.tag, [c.detail for c in r.failed])


# ---------------------------------------------------------------- 일부러 틀린 선택
def test_catches_torque_short(ma72_tags, tables):
    # 행 14: MA02 0.75 kW 19 rpm 390 N·m < 기준 390.4 N·m (0.08% 부족)
    tag = ma72_tags["10LBA01-AA101"]
    assert failed(verify(verifier_input(tag, 60), ma("MA02", 0.75, 19), tables, MOV)) == {"토크"}
    # 허용오차 1%면 통과 (2026-11-30 결정: 프로젝트 칸으로 켠다)
    assert verify(verifier_input(tag, 60), ma("MA02", 0.75, 19), tables, MOV_TOL1).passed


def test_catches_thrust_over(ma72_tags, tables):
    # 행 57: NOAH가 고른 MA05 22 kW 72.5 rpm — 설계 추력 677 kN > F35 670 kN (GECK-Ver.A p.7)
    tag = ma72_tags["11LAB02-AA002"]
    assert failed(verify(verifier_input(tag, 60), ma("MA05", 22.0, 72.5), tables, MOV)) == {"추력"}
    assert failed(verify(verifier_input(tag, 60), ma("MA05", 22.0, 72.5), tables, MOV_TOL1)) == {"추력"}


def test_catches_op_time_over(tables):
    tag = mt_tag(23.9, lift_mm=35.6, pitch_mm=6, op_time="< 10")        # 18.7초 > 9초
    assert failed(verify(verifier_input(tag, 60), ma("MA02", 1.5, 19), tables, MOV)) == {"작동시간"}


def test_catches_flange_mismatch(tables):
    tag = mt_tag(23.9, lift_mm=35.6, pitch_mm=6, flange="F10")          # MA02는 F14
    assert "플랜지" in failed(verify(verifier_input(tag, 60), ma("MA02", 1.5, 19), tables, MOV))
    # part-turn: NA019는 F07·F10뿐 (볼트 MRC Global (UK) 견적)
    tag = pt_tag(160, flange="F12")
    assert "플랜지" in failed(verify(verifier_input(tag, 50), pt("actuator_na", "NA019"), tables, policy_dict(SizingPolicy())))


def test_catches_multi_turn_stem_over(tables):
    tag = mt_tag(23.9, lift_mm=35.6, pitch_mm=6, stem_mm=60, rising=True)   # MA02 thrust 베이스 screw 58
    assert failed(verify(verifier_input(tag, 60), ma("MA02", 1.5, 19), tables, MOV)) == {"스템"}


def test_catches_part_turn_torque_short_and_modulating(tables):
    sf13 = policy_dict(SizingPolicy(sf=1.3))
    tag = pt_tag(217)
    assert failed(verify(verifier_input(tag, 60), pt("actuator_na", "NA028"), tables, sf13)) == {"토크"}
    assert verify(verifier_input(tag, 60), pt("actuator_na", "NA028"), tables,
                  policy_dict(SizingPolicy(sf=1.3, shortfall_tol=0.01))).passed
    mod = pt_tag(217, mode="MODULATING")                                   # NA modulating 50% (볼트 Noah NA.md)
    assert failed(verify(verifier_input(mod, 60), pt("actuator_na", "NA028"), tables, sf13)) == {"토크"}
    assert verify(verifier_input(mod, 60), pt("actuator_na", "NA060"), tables, sf13).passed


def test_unknown_row_fails(tables):
    tag = mt_tag(10, lift_mm=30, pitch_mm=5)
    r = verify(verifier_input(tag, 60), ma("MA02", 1.5, 999), tables, MOV)
    assert not r.passed and r.checks[0].name == "행 찾기"


def test_user_choice_of_short_model_is_caught_after_engine(catalog, ma72_tags, tables):
    # 사용자가 결정 열에서 모자란 모델을 골라도 검증기가 다시 잡는다 (docs/DESIGN.md 사이징 검증 2)
    tag = replace(ma72_tags["10LBA01-AA101"], decision=replace(ma72_tags["10LBA01-AA101"].decision,
                                                               selected="MA02 0.75kW 19rpm"))
    s = SizingEngine(catalog).select(tag, Project(policy_multi=POLICY_NOAH_MOV, tags=(tag,)), tag.req.power)
    assert s.chosen_by_user and s.best.label == "MA02 0.75kW 19rpm"
    assert failed(verify(verifier_input(tag, 60), s.best.identity(), tables, MOV)) == {"토크"}
