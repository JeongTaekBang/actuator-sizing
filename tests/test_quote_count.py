"""실견적 9건 · 510줄(서로 다른 줄 186)을 엔진과 비교한 수 — 완전성의 잣대다. 예제는 시험에서만 쓴다.

줄은 tests/fixtures/quotes/lines.csv, 세는 방법 · 조건(A · B · C · G) · 결과의 뜻은 tests/quote_lines_all.py에 있다.
원본은 고정본 tests/fixtures/master_backdata다 — 사람이 master/를 고쳐도 이 숫자는 움직이지 않는다.
규칙을 이 숫자에 맞추지 않는다. 규칙 · 고정본이 바뀌어 숫자가 달라지면 여기서 보인다.

센 것 (서로 다른 줄 186):
- 문서에 적힌 그대로(A): 엔진 맨 위 = 실제 선정 90, 가격이 같은 동순위 30, Matched 안이지만 맨 위가 아님 43,
  엔진이 떨어뜨림 15, 후보가 아님 8(원본에 MA04–06 모델 행이 없다).
- 토크 ÷ 0.9(B)면 96 · 34 · 26 · 22 · 8, 작동시간 상한의 90 %까지(C)면 96 · 27 · 20 · 35 · 8.
  설정 90 % 이하는 실제 선정 162줄 가운데 156줄이 지키지만, 작동시간 90 %는 157줄 가운데 139줄만 지킨다.
- 기어를 쓴 줄 23개는 Requires gearbox Yes(G)를 줘도 6 · 17 그대로다 — 갈리는 것은 "기어를 쓰느냐"가 아니라 "어느 기어냐"다.

갈리는 까닭 (A):
- 동순위 30 — 가격은 크기 · kW로 정해져 속도가 달라도 같다. 엔진은 요구 시간에 가까운(느린) 속도를 먼저 놓고, 실제 선정은 더 빠르다(27).
  요구 시간이 없는 줄(Hajar)은 가까움이 모두 같아 경고가 적은 속도가 앞에 온다. Flange rating(2026-12-10)이 생기면서 Resultant thrust가
  플랜지의 규격 추력을 넘는 느린 속도(토크가 크다)가 뒤로 가, 그런 줄 12개의 맨 위가 바뀌었다 — 동순위 → 같다 8, 같다 → 동순위 2,
  결과는 그대로이고 맨 위만 바뀐 줄 2(엔진이 더 빠른 동순위 3이 여기서 나왔다). 가격 · 순위(=1)는 그대로다. 그 전의 수는 84 · 36이었다.
- 같은 크기의 더 큰 모터 23 — 그 가운데 14는 "설정 90 % 이하"(B)로 풀린다.
- 다른 기어 14 — 엔진이 더 싼 기어 조합을 먼저 고른다(스퍼 단이 없는 기어, 작은 액추에이터 + 큰 기어). 기어 입력 플랜지 · 축이
  빈 칸이라 그 조합이 실제로 맞물리는지는 엔진이 모른다.
- Stroke time 10 — 실제 선정이 요구 구간의 아래쪽("40 ~ 120"의 40)보다 빠르다. 엔진은 떨어뜨리고 베벨 기어로 늦춘 조합을 고른다.
- Low thrust 4 — 추력 × 1.5가 그 크기의 추력 한도를 넘는다(배수 없이는 넘는 줄이 없다).
  한도는 thrust 베이스의 정격(베이스 최대 추력 67 · 125 · 160 kN)이다(ISG p.84). 그 플랜지의 ISO 5210 추력(F10 40 · F14 100 · F16 150 kN)을
  넘는 실제 선정은 15줄이고, 엔진은 그 줄에 Flange rating ⚠를 낸다 — 떨어뜨리지 않는다(ISG p.66–67 · p.88).

2026-12-15: 액추에이터 토크를 베이스 표의 최대토크로 제한하지 않는다(그 값은 옛 정보다 — 토크 테이블이 맞다). 엔진 맨 위의 정격이
요구보다 작은데 ⚠로 남던 줄(11)은 이제 없다 — 통과한 조합은 모두 정격이 요구 이상이다. 아래 수(COUNTS · REASONS · SPEEDS)는 움직이지 않았다.

186줄을 네 조건으로 세는 시험은 1분쯤 걸려 `quotes` 표시를 달았다 — 기본 실행에서 건너뛰고 `python -m pytest -m quotes`로 돌린다.
판단 규칙이나 고정본을 고친 뒤에는 돌려서 숫자가 어떻게 움직였는지 본다.
"""

import pytest

from sizing.domain.values import at_least
from tests.quote_lines_all import (ABSENT, KINDS, LOWER, REJECTED, SAME, TIED, Line, facts, load, reasons, run, speed_choices,
                                   tally)

DOCS = {"양식-2": (12, 72), "양식-1": (12, 72), "SABIYA": (28, 46), "광양": (28, 103), "Hajar": (27, 60), "고성": (17, 29),
        "공주": (32, 62), "수원 HRSG": (18, 28), "묘도": (12, 38)}   # 문서 → (서로 다른 줄, 묶기 전 줄 수)

# 조건 → 문서 → (같다, 동순위, Matched 안 · 맨 위 아님, 엔진이 떨어뜨림, 후보가 아님, 넣을 수 없음) — 서로 다른 줄
COUNTS = {
    "A": {"양식-2": (7, 2, 2, 0, 1, 0), "양식-1": (6, 1, 3, 0, 2, 0), "SABIYA": (13, 6, 6, 3, 0, 0), "광양": (18, 1, 9, 0, 0, 0),
          "Hajar": (14, 5, 7, 1, 0, 0), "고성": (10, 1, 3, 0, 3, 0), "공주": (15, 9, 6, 1, 1, 0), "수원 HRSG": (2, 5, 0, 10, 1, 0),
          "묘도": (5, 0, 7, 0, 0, 0), "모두": (90, 30, 43, 15, 8, 0)},
    "B": {"양식-2": (8, 2, 1, 0, 1, 0), "양식-1": (6, 2, 2, 0, 2, 0), "SABIYA": (13, 6, 5, 4, 0, 0), "광양": (21, 1, 6, 0, 0, 0),
          "Hajar": (17, 6, 3, 1, 0, 0), "고성": (11, 2, 0, 1, 3, 0), "공주": (15, 10, 3, 3, 1, 0), "수원 HRSG": (2, 5, 0, 10, 1, 0),
          "묘도": (3, 0, 6, 3, 0, 0), "모두": (96, 34, 26, 22, 8, 0)},
    "C": {"양식-2": (10, 0, 1, 0, 1, 0), "양식-1": (8, 0, 1, 1, 2, 0), "SABIYA": (11, 5, 4, 8, 0, 0), "광양": (22, 0, 6, 0, 0, 0),
          "Hajar": (17, 6, 3, 1, 0, 0), "고성": (11, 2, 0, 1, 3, 0), "공주": (15, 9, 2, 5, 1, 0), "수원 HRSG": (2, 5, 0, 10, 1, 0),
          "묘도": (0, 0, 3, 9, 0, 0), "모두": (96, 27, 20, 35, 8, 0)},
    "G": {"SABIYA": (1, 0, 3, 0, 0, 0), "광양": (0, 0, 2, 0, 0, 0), "Hajar": (0, 0, 3, 0, 0, 0), "공주": (0, 0, 2, 0, 0, 0),
          "묘도": (5, 0, 7, 0, 0, 0), "모두": (6, 0, 17, 0, 0, 0)},
}
BY_LINES = {"A": (245, 110, 105, 27, 23, 0), "B": (256, 117, 68, 46, 23, 0), "C": (301, 53, 57, 76, 23, 0),
            "G": (18, 0, 54, 0, 0, 0)}   # 조건 → 묶기 전 줄 수로 센 "모두"
REASONS = {   # 조건 → (결과, 까닭) → 서로 다른 줄
    "A": {(TIED, "속도만 다름 · 엔진이 느리다"): 27, (TIED, "속도만 다름 · 엔진이 빠르다"): 3,
          (LOWER, "같은 크기 · 엔진이 작은 모터"): 23, (LOWER, "다른 기어"): 14, (LOWER, "엔진이 작은 크기"): 5,
          (LOWER, "엔진은 직결 · 실제는 기어"): 1,
          (REJECTED, "Stroke time"): 10, (REJECTED, "Low thrust"): 4, (REJECTED, "Low torque"): 1,
          (ABSENT, "원본에 모델 행 없음"): 8},
    "B": {(TIED, "속도만 다름 · 엔진이 느리다"): 30, (TIED, "속도만 다름 · 엔진이 빠르다"): 4,
          (LOWER, "다른 기어"): 13, (LOWER, "같은 크기 · 엔진이 작은 모터"): 9, (LOWER, "엔진이 작은 크기"): 3,
          (LOWER, "엔진은 직결 · 실제는 기어"): 1,
          (REJECTED, "Stroke time"): 9, (REJECTED, "Low torque"): 5, (REJECTED, "Low thrust"): 4,
          (REJECTED, "평가 전에 거름: 토크 부족"): 3, (REJECTED, "Low torque · Stroke time"): 1,
          (ABSENT, "원본에 모델 행 없음"): 8},
}
SPEEDS = {"A": {"가장 느린": 76, "가운데": 31, "가장 빠른": 5, "속도가 하나": 8},   # 같은 가격의 속도들 가운데 실제 선정의 자리
          "B": {"가장 느린": 82, "가운데": 34, "가장 빠른": 5, "속도가 하나": 9}}


@pytest.fixture(scope="module")
def lines() -> list[Line]:
    return load()


def one(lines: list[Line], doc: str, row: int) -> Line:
    return next(ln for ln in lines if (ln.doc, ln.row) == (doc, row))


# ── 뽑은 줄 ──
def test_the_lines_file_holds_nine_documents(lines: list[Line]) -> None:
    assert {doc: (sum(1 for ln in lines if ln.doc == doc), sum(ln.lines for ln in lines if ln.doc == doc)) for doc in DOCS} == DOCS
    assert (len(lines), sum(ln.lines for ln in lines)) == (186, 510)
    assert {ln.model for ln in lines} == {"MA01", "MA02", "MA03", "MA04", "MA05", "MA06"}
    assert all(ln.torque for ln in lines)                                          # 토크가 없는 줄은 없다


def test_the_turns_in_the_documents_are_lift_over_lead(lines: list[Line]) -> None:
    """multi-turn 172줄 모두: 문서의 Number of Turn = lift ÷ (pitch × start). 엔진에는 문서의 Turns를 넣는다."""
    multi = [ln for ln in lines if ln.turn == "multi"]
    assert len(multi) == 172
    assert all(ln.turns == pytest.approx(ln.lift_mm / (ln.pitch_mm * ln.starts), rel=0.01) for ln in multi)


def test_what_the_real_selections_keep_to(lines: list[Line]) -> None:
    """실제 선정 쪽의 사실 — 엔진을 돌리지 않는다. 열린 질문(여유 · 추력 한도)에 닿는 수다."""
    f = facts(lines)["모두"]
    assert f["setting_over"] == (6, 162)        # 설정 90 % 이하: 162줄 가운데 156줄이 지킨다
    assert f["time_over"] == (18, 157)          # 작동시간이 상한의 90 % 안: 157줄 가운데 139줄만 지킨다
    assert f["faster_than_window"] == 10        # 요구 구간의 아래쪽보다 빠른 선정이 10줄 있다
    assert f["thrust_over"] == (4, 0, 155)      # 직결 155줄: 추력 × 배수가 한도(베이스 정격)를 넘는 선정 4, 배수 없이 넘는 선정 0
    assert f["thrust_over_flange"] == (15, 0, 155)   # 그 플랜지의 ISO 5210 추력을 넘는 선정 15 — 엔진은 Flange rating ⚠로 알린다
    assert f["rated_differs"] == (4, 172)       # 문서에 적힌 정격 토크 172줄 가운데 168줄이 고정본 토크표와 같다
    by_doc = {doc: v["rated_differs"][0] for doc, v in facts(lines).items() if v["rated_differs"][0]}
    assert by_doc == {"양식-1": 1, "광양": 3, "모두": 4}   # 광양은 토크를 올리기 전의 표, 양식-1 한 줄은 MA01 0.75 kW 72.5 rpm(문서 180 · 표 144 N·m)


def test_the_two_examples_come_out_as_in_the_example_tests(lines: list[Line]) -> None:
    """뽑은 줄과 넣는 방식이 맞는지 — 예제 E1 · E3(tests/test_examples.py)의 줄이 그 조건에서 같은 조합을 맨 위로 낸다."""
    e1 = run("C", [one(lines, "양식-2", 63)])[0]
    assert (e1.kind, e1.first, e1.actual_rank) == (SAME, "MA02 2.2kW 56rpm", "1")
    e3 = run("G", [one(lines, "SABIYA", 33)])[0]
    assert (e3.kind, e3.first, e3.actual_rank) == (SAME, "MA03 3.7kW 60rpm / SB-V2HM", "=1")


# ── 세기 (1분쯤 걸린다 — `-m quotes`) ──
@pytest.mark.quotes
@pytest.mark.parametrize("condition", list(COUNTS))
def test_how_often_the_engine_puts_the_real_selection_first(lines: list[Line], condition: str) -> None:
    outcomes = run(condition, lines)
    assert tally(outcomes) == COUNTS[condition]
    assert tally(outcomes, by_lines=True)["모두"] == BY_LINES[condition]
    assert all(at_least(o.first_nm, o.need_nm) for o in outcomes if o.first_nm is not None and o.need_nm)   # 맨 위의 정격은 늘 요구 이상이다
    if condition in REASONS:
        assert reasons(outcomes) == REASONS[condition]
        assert speed_choices(outcomes) == SPEEDS[condition]
    assert len(KINDS) == len(COUNTS[condition]["모두"])
