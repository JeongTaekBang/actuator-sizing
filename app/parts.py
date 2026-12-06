"""화면 조각 — 경로 표시줄 · 값 표 · 개수 칩 · 금액 · 대화창 · 알림 묶기. 페이지마다 같은 모양으로 그린다(SST 경로 "Home / Batch")."""

from __future__ import annotations

from typing import Any

from nicegui import ui

from sizing.service import SizingSession

LINKS = {"Home": "/", "Batch": "/batch", "Data Admin": "/admin"}
TONES = {"positive": ("green-1", "green-9"), "warning": ("amber-2", "brown-9"), "negative": ("red-1", "red-9"),
         "grey": ("grey-3", "grey-8"), None: ("teal-1", "teal-10")}  # 색조 → (바탕, 글자)


def crumbs(*items: str) -> None:
    """경로 표시줄 — 마지막 칸은 지금 페이지(링크 아님)."""
    with ui.row().classes("items-center q-gutter-x-xs text-grey-8 crumb"):
        for i, name in enumerate(items):
            if i:
                ui.label("/").classes("text-grey-5")
            if i < len(items) - 1:
                ui.link(name, LINKS[name]).classes("text-grey-8")
            else:
                ui.label(name).classes("text-weight-medium")


def table(columns: tuple[tuple[str, str], ...], rows: list[dict[str, Any]], row_key: str | None = None) -> ui.table:
    """읽기만 하는 작은 표 (판정 · 계산 근거 · 원가 줄). 열쇠를 주지 않으면 줄 번호로 줄을 가린다(같은 이름이 겹쳐도 된다)."""
    cols = [{"name": k, "label": label, "field": k, "align": "left"} for k, label in columns]
    if row_key is None:
        rows, row_key = [{**r, "_i": i} for i, r in enumerate(rows)], "_i"
    return ui.table(columns=cols, rows=rows, row_key=row_key).props("dense flat wrap-cells").classes("w-full")


def chip(text: str, tone: str | None = None) -> ui.badge:
    """작은 칩 — 개수 · 상태. tone은 서비스가 준 색조(positive · warning · negative · grey)."""
    background, color = TONES.get(tone, TONES[None])
    return ui.badge(text, color=background, text_color=color).classes("q-px-sm q-py-xs text-body2")


def reopened(dialog: ui.dialog) -> ui.dialog:
    """페이지에 하나 둔 대화창을 비워 돌려준다 — 여는 쪽이 `with reopened(popup) as dialog:` 안에서 내용을 새로 채우고 open()한다.
    열 때마다 대화창을 새로 만들면 닫힌 대화창과 그 칸들의 값 묶기(bind)가 페이지에 쌓인다."""
    dialog.clear()
    return dialog


def notify_all(notes: list[str], shown: int = 5) -> None:
    """알림 여러 줄을 하나로 묶어 띄운다 — 줄마다 하나씩 띄우면 화면을 덮는다. 많으면 앞의 몇 줄과 남은 개수."""
    if notes:
        more = [f"… and {len(notes) - shown} more"] if len(notes) > shown else []
        ui.notify("\n".join(notes[:shown] + more), type="warning", multi_line=True, classes="notes-toast")


def tell_notices(session: SizingSession) -> None:
    """세션이 쌓아 둔 알림(열지 못한 배치 파일 · 새 결과에 없는 고른 대안 · 핸들 · 다시 계산하지 못했다)을 한 번 보이고 비운다."""
    notify_all(session.notices)
    session.notices = []


def krw(value: Any) -> str:
    return f"{value:,.0f}" if isinstance(value, (int, float)) else "unknown"
