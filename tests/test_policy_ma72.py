"""NOAH MOV 관행(SizingPolicy)이 견적서 양식-2(NOAH 25-2633) 72개 태그를 재현하는가.

근거: docs/DESIGN.md '사이징 상수', sizing/domain/project.py POLICY_NOAH_MOV 주석.
정답은 tests/fixtures/ma72_expected.csv(양식-2 U~AA열)다.
"""
import pytest

from sizing.domain.project import POLICY_NOAH_MOV
from sizing.domain.quantity import Torque
from tests.helpers import FIX, find, read_rows


@pytest.fixture(scope="module")
def pairs(ma72, catalog):
    exp = read_rows(FIX / "ma72_expected.csv")
    tags = ma72.project.tags
    assert len(tags) == len(exp) == 72
    out = []
    for t, e in zip(tags, exp):
        assert t.tag == e["Tag No"]
        a = find(catalog, f"{e['model']} {float(e['motor_kw']):g}kW {float(e['rpm']):g}rpm", 60)
        out.append((t, e, a))
    return out


def test_revg_torque_is_what_noah_used(pairs):
    # 양식-2 Z열(kg·m) = Rev G 최대 토크 ÷ 9.8
    for t, e, a in pairs:
        assert Torque(a.max_torque_nm).kgm == pytest.approx(float(e["torque_kgm"]), abs=5e-4), e["row"]


def test_every_noah_choice_meets_selection_rule(pairs):
    # 72개 모두 최대 토크 ≥ 토크 × 1.5 ÷ 0.9 (설계 토크 최소 2 kg·m)
    for t, e, a in pairs:
        assert a.max_torque_nm >= POLICY_NOAH_MOV.required_capacity(t.req.torque).nm - 1e-9, e["row"]


def test_turns_and_op_time_reproduce_form2(pairs):
    # X열 turns = lift ÷ (pitch × start), Y열 작동시간 = turns ÷ rpm × 60
    for t, e, a in pairs:
        assert t.valve.turns == pytest.approx(float(e["turns"]), abs=1e-4), e["row"]
        assert t.valve.turns / a.rpm * 60 == pytest.approx(float(e["op_time_s"]), abs=1e-3), e["row"]


def test_noah_kept_10pct_op_time_margin(pairs):
    # NOAH는 작동시간 ≤ 요구 상한 × 0.9 인 rpm을 골랐다
    for t, e, a in pairs:
        assert t.req.op_time.kind == "max"
        assert float(e["op_time_s"]) <= t.req.op_time.hi * 0.9 + 1e-9, e["row"]


def test_setting_ceil_rule_matches_71_of_72(pairs):
    mismatched = [int(e["row"]) for t, e, a in pairs
                  if round(POLICY_NOAH_MOV.setting_ratio(t.req.torque, Torque(a.max_torque_nm)) * 100)
                  != int(e["setting_pct"])]
    assert mismatched == [14]   # 65.06% → NOAH 65%, 올림 규칙 70% (docs/PROGRESS.md NOAH에 물을 것)


def test_fourteen_rows_use_the_2kgm_floor(pairs):
    assert sum(t.req.torque.kgm * 1.5 < 2.0 for t, e, a in pairs) == 14
