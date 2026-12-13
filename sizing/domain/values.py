"""값의 세 상태 — 빈 칸(미확인) · N/A(해당 없음) · 실제 값 (CLAUDE.md 데이터 규칙).

빈 칸은 `None`, 해당 없음은 `NA`, 0은 0이다. 셋을 섞지 않는다.
값과 한도를 비교하는 법(`at_least` · `at_most`)도 여기 한 곳에 둔다 — 규칙과 평가 전 거르기가 같은 잣대를 쓴다.
"""

from __future__ import annotations

import math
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


CLOSE = 1e-9  # 이만큼(10억분의 1)까지는 같은 값이다 — 계산 끝자리 오차는 이보다 한참 작고, 뜻이 있는 차이는 한참 크다


def same(a: float, b: float) -> bool:
    """두 값이 같은가 — 계산 끝자리(170 × 1.1 = 187.00000000000003)는 가리지 않는다."""
    return math.isclose(a, b, rel_tol=CLOSE)


def at_least(value: float, limit: float) -> bool:
    """value ≥ limit. 요구와 한도를 비교할 때는 `>=` 대신 이것을 쓴다 — 딱 맞는 값이 끝자리 오차로 떨어지지 않게."""
    return value >= limit or same(value, limit)


def at_most(value: float, limit: float) -> bool:
    """value ≤ limit (at_least와 짝)."""
    return value <= limit or same(value, limit)


def text_of(value: Any) -> str:
    """키 · 이름에 넣는 글자: 500.0 → '500', 24.5 → '24.5'."""
    return str(int(value)) if isinstance(value, float) and value.is_integer() else str(value)

