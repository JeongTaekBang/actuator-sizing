"""화면 틀 — SST처럼 앱바(가운데 "Sizing & Selection") + 경로 표시줄 + 페이지 셋(Home · Batch · Data Admin).
Batch 화면은 줄 격자 + 고른 줄의 탭이다(app/batch.py · app/line_panel.py).

세션은 앱에 하나다(`SizingSession.shared`) — 창을 새로 열어도 다시 계산하지 않는다. 화면은 sizing.service만 부르고,
계산 · 바꾸기를 하지 않는다. 원본 상태는 앱바 오른쪽 Data 칩이 알린다(누르면 Data Admin).
버튼 · 칸 처리기가 잡지 못한 오류는 여기 한 곳(`report`)에서 화면에 알린다 — 자세한 것은 콘솔 기록에 남는다.
"""

from __future__ import annotations

from nicegui import ui

from app import admin, batch, home
from app.parts import tell_notices
from sizing.service import SizingSession

TITLE = "Sizing & Selection"
BRAND = "NOAH MA·MS + Sambo"
CSS = """
.app-title { font-size: 1.2rem; font-weight: 500; letter-spacing: .02em; }
.result-cell { background-color: rgba(243, 242, 241, 0.6); }
.override-cell { font-weight: 700; color: #0b5563; }
.computed-cell { color: #9e9e9e; }
.current-line .ag-cell { background-color: #e0f2f1; }
.warning-cell { text-align: center; }
.ag-cell.warning-found, .current-line .ag-cell.warning-found { background-color: #ffecb3; }
.ag-tooltip { white-space: pre-line; max-width: 560px; }
.grid-area:focus { outline: none; }
.grid-area.grid-expanded { position: fixed; inset: 0; z-index: 3000; background-color: #f5f6f7; padding: 4px 16px 12px; }
.grid-area.grid-expanded > .grid-box { flex: 1 1 0; min-height: 0; height: auto !important; }
.grid-area.grid-expanded > .grid-handle { display: none; }
.grid-box > .batch-grid { height: 100%; }
.grid-handle { width: 100%; height: 10px; margin: -12px 0 -10px; cursor: row-resize; touch-action: none;
               display: flex; align-items: center; justify-content: center; }
.grid-handle::after { content: ""; width: 48px; height: 3px; border-radius: 2px; background-color: #b0bec5; }
.grid-handle:hover::after, .grid-handle:active::after { background-color: #00695c; }
.crumb a { text-decoration: none; }
.panel-title { font-size: .95rem; font-weight: 600; color: #263238; }
.band { background-color: #fff; border: 1px solid #e0e0e0; border-radius: 4px; }
.band-blocked { border-color: #ef9a9a; background-color: #ffebee; }
.notes-toast { white-space: pre-line; }
.inherited-field .q-field__native, .inherited-field .q-field__input, .inherited-field .q-chip,
.inherited-field .q-checkbox__label { color: #9e9e9e; }
.inherited-field .q-field__focusable-action { display: none; }
.override-field .q-field__native, .override-field .q-field__input, .override-field .q-chip,
.override-field .q-checkbox__label { font-weight: 700; color: #0b5563; }
"""


def report(err: Exception) -> None:
    """처리기(버튼 · 칸 · 올리기)가 잡지 못한 오류를 화면에 알린다 — 눌렀는데 아무 일도 없는 것처럼 보이지 않게."""
    ui.notify(f"처리하지 못했다 ({type(err).__name__}): {err}", type="negative", multi_line=True)


def root() -> None:
    session = SizingSession.shared()
    ui.add_css(CSS)
    ui.on_exception(report)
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

    tell_notices(session)  # 예: 시작할 때 열지 못해 건너뛴 프로젝트 파일

    ui.sub_pages({
        "/": lambda: home.page(session),
        "/batch": lambda: batch.page(session, data_chip.refresh),
        "/admin": lambda: admin.page(session, data_chip.refresh),
    }).classes("w-full")
