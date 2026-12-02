"""값의 세 상태 — 빈 칸(미확인) · N/A(해당 없음) · 실제 값 (CLAUDE.md 데이터 규칙).

빈 칸은 `None`, 해당 없음은 `NA`, 0은 0이다. 셋을 섞지 않는다.
"""

from __future__ import annotations

from typing import Any


class _NotApplicable:
    """원본 엑셀의 `N/A` — 해당 없음(불가). 빈 칸(미확인)과 다르다."""

    _instance: _NotApplicable | None = None

    def __new__(cls) -> _NotApplicable:
        if cls._instance is None:
            cls._instance = super().__new__(cls)
        return cls._instance

    def __repr__(self) -> str:
        return "N/A"

    def __str__(self) -> str:
        return "N/A"

    def __bool__(self) -> bool:
        return False


NA = _NotApplicable()


def known(value: Any) -> bool:
    """값이 확인되었는가 (빈 칸도 N/A도 아닌가)."""
    return value is not None and value is not NA


def text_of(value: Any) -> str:
    """키 · 이름에 넣는 글자: 500.0 → '500', 24.5 → '24.5'."""
    return str(int(value)) if isinstance(value, float) and value.is_integer() else str(value)


def row_key(*values: Any) -> str:
    """원본 행 키의 글자 꼴 — 키 값을 |로 잇는다 (예: 'MA04|F30'). Overrides.row_key가 이 꼴이다.
    원본 점검(sizing/master/checks.py)과 엔진(catalog.py)이 같은 함수를 쓴다."""
    return "|".join(text_of(v) for v in values)
