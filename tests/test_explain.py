"""산출 근거 (sizing/output/explain.py) — 사이징하는 사람이 결과를 따라 읽을 수 있는가.

- 변수마다 어디서 왔는지(입력 줄·열 / 일반 설정 칸 / 모델 표 칸·출처)와 역할이 붙는다.
- 계산 단계의 숫자는 점검이 낸 값 그대로다(설명 층은 다시 계산하지 않는다).
- 용어집에 빠진 단계·변수가 없다.
"""
import pytest

from sizing.domain.checks import TorqueThrustCheck
from sizing.domain.project import SizingPolicy
from sizing.engine import SizingEngine
from sizing.output.explain import STEPS, VARS, build_explanation
from tests.helpers import context, find, mt_tag


@pytest.fixture(scope="module")
def engine(catalog):
    return SizingEngine(catalog)


def _sel(engine, loaded, tag_name):
    tag = next(t for t in loaded.project.tags if t.tag == tag_name)
    return engine.select(tag, loaded.project, loaded.power_for(tag))


def test_glossary_covers_every_step_and_variable(engine, part_turn, ma72):
    missing = set()
    for loaded in (part_turn, ma72):
        for s in engine.run(loaded.project, loaded.power_for):
            for c in ([s.best] if s.best else []) + list(s.alternatives[:3]) + list(s.rejected[:3]):
                for v in c.verdicts:
                    for tl in v.trace:
                        if tl.key not in STEPS:
                            missing.add(("단계", tl.key, tl.label))
                        missing |= {("변수", var.key, tl.label) for var in tl.vars if var.key not in VARS}
    assert missing == set()


def test_flomatic_8in_explained(engine, part_turn):
    # Flomatic 8in 460V: 217 N·m × SF 1.3 = 282.1 N·m → NA038 380 N·m (볼트 Flomatic 6·8·12인치 BFV 460VAC 견적.md)
    s = _sel(engine, part_turn, "Flomatic 8in 460V (P/N 450000100)")
    ex = build_explanation(s)
    assert s.best.label == "NA038" and ex.headline.startswith("Flomatic 8in 460V")
    inp = {v.name: v for v in ex.group("입력")}
    assert inp["밸브 토크 T"].value == "217 N·m" and inp["밸브 토크 T"].where == "Part-turn 3행 · Torque (N.m)"
    assert "토크 계산의 출발점" in inp["밸브 토크 T"].role
    setting = {v.name: v for v in ex.group("설정")}
    assert setting["SF (안전율)"].value == "1.3" and setting["SF (안전율)"].where == "일반 설정 · Part-turn SF"
    model = {v.name: v for v in ex.group("모델 값")}
    tmax = model["액추에이터 최대 토크 Tmax"]
    assert tmax.value == "380 N·m" and tmax.where.startswith("actuator_na.csv · NA038 · torque_nm") and "GECK" in tmax.where
    steps = {st.title: st for st in ex.steps}
    assert steps["설계 토크"].calc == "217.0 N·m × 1.3 (SF 1.3)" and steps["설계 토크"].formula == "T × SF"
    assert steps["설계 토크"].result == "282.1 N·m (28.79 kg·m)"
    assert steps["출력 토크"].verdict == "✅" and steps["출력 토크"].result.startswith("380.0 N·m")
    assert any("NA038" in line for line in ex.config) and any(line.startswith("필요 옵션") for line in ex.config)
    assert any(line.startswith("순위 규칙") and "ICO 원가" in line for line in ex.why)
    assert any(line.startswith("더 작은 후보 NA028") and "토크 부족" in line for line in ex.why)


def test_step_numbers_are_the_checks_numbers(engine, part_turn):
    s = _sel(engine, part_turn, "Flomatic 12in 460V (P/N 450000120)")
    ex = build_explanation(s)
    trace = [tl for v in s.best.verdicts for tl in v.trace]
    assert [(st.calc, st.result) for st in ex.steps] == [(tl.expr, tl.result) for tl in trace]


def test_ma72_row14_setting_step(engine, ma72):
    s = _sel(engine, ma72, "10LBA01-AA101")
    ex = build_explanation(s)
    steps = {st.title: st for st in ex.steps}
    assert steps["출력 설정 토크"].result.startswith("70%")
    where = {v.name: v.where for v in ex.group("설정")}
    assert where["SF (안전율)"] == "일반 설정 · Multi-turn 사이징 상수"          # NOAH MOV 관행 프리셋
    assert any("rpm" in line for line in ex.why if line.startswith("순위 규칙"))
    assert {v.name for v in ex.group("입력")} >= {"밸브 토크 T", "Lift L", "Pitch P", "Start n", "요구 작동시간"}


def test_modulating_setting_is_on_the_catalog_scale(catalog):
    # 토크 스위치 눈금은 카탈로그 최대 토크 기준이다. MA01 0.75 kW 19 rpm = 180 N·m, MODULATING 출력은 90 N·m
    a = find(catalog, "MA01 0.75kW 19rpm")
    pol = SizingPolicy(name="시험", setting_step=0.05)
    tag = mt_tag(5.0, mode="MODULATING", lift_mm=50, pitch_mm=5)          # 설계 5 kg·m = 49.03 N·m
    v = TorqueThrustCheck().evaluate(context(catalog, tag, a, pol))
    assert v.data["capacity"].nm == pytest.approx(90.0)
    assert v.data["setting_ratio"] == pytest.approx(0.30)                  # 올림(49.03 ÷ 180) = 30% (90 기준이면 55%)
    assert v.data["setting_torque"].nm == pytest.approx(54.0)
