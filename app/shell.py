"""화면 틀: 머리줄 + 왼쪽 단계 목록(✓ · 잠김) + 단계 화면(ui.sub_pages).

단계 상태는 `SizingSession.steps()`가 정한다. 화면은 그대로 그리기만 한다.
"""

from __future__ import annotations

from collections.abc import Callable

from nicegui import ui

from sizing.service import SizingSession, StepState

TITLE = "NOAH MA·MS + 삼보 기어박스 사이징"
PATHS: dict[str, str] = {
    "data": "/",
    "settings": "/settings",
    "valves": "/valves",
    "results": "/results",
    "configure": "/configure",
    "datasheet": "/datasheet",
}


def _placeholder(step: StepState) -> Callable[[SizingSession], None]:
    def page(session: SizingSession) -> None:
        current = session.steps()[step.index]
        ui.label(f"{current.index} · {current.title}").classes("text-h6")
        if not current.enabled:
            ui.label("앞 단계를 마쳐야 열린다.").classes("text-grey-7")
        else:
            ui.label("만드는 중이다.").classes("text-grey-7")

    return page


def _step_list(session: SizingSession) -> None:
    for step in session.steps():
        mark = "✓" if step.done else ("○" if step.enabled else "🔒")
        link = ui.link(f"{mark} {step.index} {step.title}", PATHS[step.key])
        link.classes("block py-1 no-underline" + ("" if step.enabled else " text-grey-5 pointer-events-none"))


def root() -> None:
    """클라이언트(브라우저 창)마다 한 번 돈다. 세션은 창마다 하나다."""
    session = SizingSession()
    with ui.header().classes("items-center"):
        ui.label(TITLE).classes("text-h6")
    with ui.left_drawer(value=True).classes("bg-grey-1"):
        ui.label("단계").classes("text-subtitle2 text-grey-8")
        _step_list(session)
    routes = {PATHS[s.key]: _placeholder(s) for s in session.steps()}
    ui.sub_pages(routes, data={"session": session})
