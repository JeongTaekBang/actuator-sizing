"""사이징 엔진 — 후보·순위·사용자 결정."""
from sizing.domain.project import Project, SizingPolicy
from sizing.domain.status import Status, worst
from sizing.engine import SizingEngine
from tests.helpers import pt_tag

SF13 = SizingPolicy(name="SF 1.3", sf=1.3)


def _select(catalog, tag, policy=SizingPolicy()):
    return SizingEngine(catalog).select(tag, Project(policy_part=policy, tags=(tag,)), tag.req.power)


def test_missing_torque_is_input_error(catalog):
    s = _select(catalog, pt_tag(None))
    assert s.best is None and s.input_errors and s.status is Status.CLARIFY


def test_no_model_fits_is_fail(catalog):
    # Flomatic 24in: 4,241 N·m는 NA350 3,500 N·m를 넘는다 (볼트 Flomatic 8·20·24인치 BFV 견적.md)
    s = _select(catalog, pt_tag(4241, valve="BUTTERFLY", flange="F16", power="110V 1상 60Hz"))
    assert s.best is None and s.status is Status.FAIL and s.rejected


def test_stem_deviation_does_not_push_up_the_model(catalog):
    # MRC UK KITZ F14D: NA028 + 스템 27 > SQ26 (bracket은 고객 scope). 스템 때문에 NA060으로 올리지 않는다
    tag = pt_tag(160, flange="F12", stem_type="SQUARE", stem_mm=27, power="230V 1상 50Hz")
    s = _select(catalog, tag)
    assert s.best.label == "NA028"
    assert s.best.status is Status.DEVIATION and s.best.rank_status is Status.OK
    assert any(c.label == "NA060" and c.status is Status.OK for c in s.alternatives)


def test_status_comes_before_price(catalog):
    # 판정 수준이 언제나 먼저다: 충족 후보가 있으면 더 싼 확인필요 후보보다 앞선다 (sizing/domain/ranking.py)
    s = _select(catalog, pt_tag(217, valve="BUTTERFLY", flange="F12", power="110V 1상 60Hz"),
                SizingPolicy(sf=1.3, shortfall_tol=0.01))
    assert s.best.label == "NA038" and s.best.status is Status.OK
    na028 = next(c for c in s.alternatives if c.label == "NA028")
    assert na028.status is Status.UNVERIFIED


def test_unneeded_features_rank_later(catalog):
    # 필요 없는 기능(PCU·SCP·방폭형)이 붙은 SA 타입은 뒤로 (sizing/domain/ranking.py)
    s = _select(catalog, pt_tag(40, flange="F05", power="220V 1상"))
    assert s.best.drive.actuator.features() == frozenset()
    s = _select(catalog, pt_tag(40, flange="F05", power="220V 1상", mode="MODULATING"))
    assert "modulating" in s.best.drive.actuator.features() or s.best.drive.actuator.family == "NA"


def test_user_decision_picks_alternative(catalog):
    tag = pt_tag(217, valve="BUTTERFLY", flange="F12", power="110V 1상 60Hz", selected="NA050")
    s = _select(catalog, tag, SF13)
    assert s.chosen_by_user and s.best.label == "NA050"
    assert any("사용자 선택" in n for n in s.notes)


def test_user_decision_unknown_model_is_noted(catalog):
    tag = pt_tag(217, valve="BUTTERFLY", flange="F12", power="110V 1상 60Hz", selected="NA999")
    s = _select(catalog, tag, SF13)
    assert not s.chosen_by_user and s.best.label == "NA038"
    assert any("찾지 못했다" in n for n in s.notes)


def test_candidate_status_is_worst_verdict(catalog):
    s = _select(catalog, pt_tag(217, valve="BUTTERFLY", flange="F12", power="460V 3상 60Hz"), SF13)
    for c in (s.best, *s.alternatives, *s.rejected):
        assert c.status is worst(v.status for v in c.verdicts)


def test_user_decision_by_code_takes_the_best_ranked_row(catalog):
    # 결정 열에 코드만 적으면(SA005L) 표 순서의 첫 행(SA005L PCU)이 아니라 그 코드 후보 가운데 순위가 가장 높은 것
    tag = pt_tag(40, flange="F05", power="220V 1상", fail="F/C", selected="SA005L")
    s = _select(catalog, tag)
    assert [a.label for a in catalog.part_turn if a.code == "SA005L"][0] == "SA005L PCU"
    assert s.chosen_by_user and s.best.label == "SA005L SCP"      # fail-safe(F/C)는 SCP 타입이 맞는다


def test_user_decision_full_label_wins_over_code(catalog):
    tag = pt_tag(40, flange="F05", power="220V 1상", fail="F/C", selected="sa005l  pcu")
    s = _select(catalog, tag)
    assert s.best.label == "SA005L PCU"                           # 전체 라벨(대소문자·공백 무시)이 먼저
