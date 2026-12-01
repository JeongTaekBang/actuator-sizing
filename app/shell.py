"""화면 틀: 머리줄 + 왼쪽 단계 목록(✓ · ○ · 🔒) + 단계 화면(ui.sub_pages).

단계 상태는 `SizingSession.steps()`가 정한다. 화면은 그리기만 한다. 세션은 앱에 하나다(`SizingSession.shared`) —
창을 새로 열어도 다시 계산하지 않는다. 오래 걸리는 계산(프로젝트 열기 · [계산])은 스레드에서 돌려 연결을 막지 않는다.
"""

from __future__ import annotations

from nicegui import run, ui

from app import step_configure, step_data, step_datasheet, step_results, step_settings, step_valves
from sizing.service import SizingSession

TITLE = "NOAH MA·MS + 삼보 기어박스 사이징"
PAGES = {
    "data": ("/", step_data.page),
    "settings": ("/settings", step_settings.page),
    "valves": ("/valves", step_valves.page),
    "results": ("/results", step_results.page),
    "configure": ("/configure", step_configure.page),
    "datasheet": ("/datasheet", step_datasheet.page),
}


def root() -> None:
    session = SizingSession.shared()
    ui.query("body").style("background-color: #f4f6f7")

    def new_project() -> None:
        with ui.dialog() as dialog, ui.card():
            name = ui.input("프로젝트 이름 (예: 고객 · 견적번호)").classes("w-80")

            def create() -> None:
                session.new_project(name.value or "")
                session.save()
                dialog.close()
                ui.navigate.to("/")
                step_list.refresh()

            ui.button("만들기", on_click=create)
        dialog.open()

    async def open_project(path: str | None) -> None:
        if path:
            try:
                await run.io_bound(session.open_project, path)
            except Exception as err:  # noqa: BLE001 — 깨진 · 다른 형식 파일: 지금 프로젝트는 그대로 두고 알린다
                ui.notify(f"열지 못했다: {err}", type="negative", multi_line=True)
                return
            step_list.refresh()
            ui.navigate.to("/")

    for notice in session.notices:  # 예: 시작할 때 열지 못해 건너뛴 프로젝트 파일
        ui.notify(notice, type="warning", multi_line=True)
    session.notices = []

    @ui.refreshable
    def step_list() -> None:
        for step in session.steps():
            mark = "✓" if step.done else ("○" if step.enabled else "🔒")
            path = PAGES[step.key][0]
            link = ui.link(f"{mark}  {step.index}  {step.title}", path)
            link.classes("block py-1 no-underline text-body1" + ("" if step.enabled else " text-grey-5 pointer-events-none"))

    def guarded(key: str):
        builder = PAGES[key][1]

        def page() -> None:
            state = next(s for s in session.steps() if s.key == key)
            ui.label(f"{state.index} · {state.title}").classes("text-h5 q-mb-md")
            if not state.enabled:
                ui.label("앞 단계를 마쳐야 열린다.").classes("text-grey-7")
                return
            builder(session, step_list.refresh)

        return page

    with ui.header().classes("items-center bg-teal-8"):
        ui.label(TITLE).classes("text-h6")
        ui.space()
        ui.label().bind_text_from(session, "project", backward=lambda p: p.name).classes("text-subtitle1")
        recent = {r["path"]: r["name"] for r in session.recent()}
        if recent:
            ui.select(recent, label="최근 프로젝트", on_change=lambda e: open_project(e.value)).props("dense dark").classes("w-48")
        ui.button("새 프로젝트", icon="add", on_click=new_project).props("flat color=white")
    with ui.left_drawer(value=True).classes("bg-grey-1"):
        ui.label("단계").classes("text-subtitle2 text-grey-8")
        step_list()
    ui.sub_pages({path: guarded(key) for key, (path, _) in PAGES.items()})
