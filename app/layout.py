"""화면 틀 — SST처럼 앱바(가운데 "Sizing & Selection") + 경로 표시줄 + 페이지 셋(Home · Batch · Data Admin).

세션은 앱에 하나다(`SizingSession.shared`) — 창을 새로 열어도 다시 계산하지 않는다. 화면은 sizing.service만 부르고,
계산 · 바꾸기를 하지 않는다. 원본 상태는 앱바 오른쪽 Data 칩이 알린다(누르면 Data Admin).
"""

from __future__ import annotations

from nicegui import ui

from app import admin, batch, home
from sizing.service import SizingSession

TITLE = "Sizing & Selection"
BRAND = "NOAH MA·MS + Sambo"
CSS = """
.app-title { font-size: 1.2rem; font-weight: 500; letter-spacing: .02em; }
.result-cell { background-color: rgba(243, 242, 241, 0.6); }
.override-cell { font-weight: 700; color: #0b5563; }
.crumb a { text-decoration: none; }
.panel-title { font-size: .95rem; font-weight: 600; color: #263238; }
"""


def root() -> None:
    session = SizingSession.shared()
    ui.add_css(CSS)
    ui.query("body").style("background-color: #f5f6f7")

    @ui.refreshable
    def data_chip() -> None:
        state = session.data_state
        chip = ui.button(f"Data {state}", on_click=lambda: ui.navigate.to("/admin"))
        chip.props(f"flat dense no-caps text-color={'white' if state == '✓' else 'amber-3'}")
        chip.tooltip({"✓": "Master data read, no errors", "⚠": "Master files changed since they were read — Reload in Data Admin",
                      "✗": "Master data has errors — see Data Admin"}[state])

    with ui.header().classes("items-center bg-teal-9 q-px-md q-py-xs"):
        ui.label(BRAND).classes("text-caption text-teal-2")
        ui.space()
        ui.label(TITLE).classes("app-title")
        ui.space()
        data_chip()

    for notice in session.notices:  # 예: 시작할 때 열지 못해 건너뛴 프로젝트 파일
        ui.notify(notice, type="warning", multi_line=True)
    session.notices = []

    ui.sub_pages({
        "/": lambda: home.page(session),
        "/batch": lambda: batch.page(session),
        "/admin": lambda: admin.page(session, data_chip.refresh),
    }).classes("w-full")
