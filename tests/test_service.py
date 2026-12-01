from sizing.service import STEPS, SizingSession


def test_six_steps_in_rqm_order() -> None:
    assert [title for _, title in STEPS] == [
        "데이터", "기본 설정", "밸브 데이터", "계산 · 깡통 모델", "구성 · 최종 모델", "데이터시트",
    ]


def test_only_first_step_open_at_start() -> None:
    steps = SizingSession().steps()
    assert [s.enabled for s in steps] == [True, False, False, False, False, False]
    assert not any(s.done for s in steps)


def test_next_step_opens_when_previous_done() -> None:
    session = SizingSession()
    session._done.add("data")
    assert [s.enabled for s in session.steps()] == [True, True, False, False, False, False]
