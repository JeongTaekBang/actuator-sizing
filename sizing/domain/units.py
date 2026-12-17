"""단위 환산 — 이 파일 한 곳에만 둔다 (CLAUDE.md: kgf 환산 9.8).

안쪽 계산 단위는 N·m · kN · mm · kg · N · 초다. 입력 엑셀 · 화면에서 받은 값은 Batch 단위(SST Batch 표의 단위 칸:
Length · Mass · Force · Rim pull · Torque)에서 이 단위로 바꾸고(`from_unit`), 보이거나 내보낼 때 다시 그 단위로 바꾼다(`to_unit`).
판정 사유 · 계산 근거의 숫자는 `Quantity`가 Batch 단위로 적는다.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from functools import lru_cache
from typing import Any

KGF_N = 9.8  # NOAH 양식과 같다 (kgf·m → N·m, kgf → N)
LBF_N = 4.4482216152605
LBFFT_NM = 1.3558179483314
INCH_MM = 25.4
NOMINAL_INCH_MM = 25.0  # 밸브 호칭 크기: 1" = DN 25 (ISG p.60 "1” (25 mm)" · "12” (300 mm)") — 치수가 아니라 이름이라 25.4가 아니다
LB_KG = 0.45359237

TORQUE_UNITS = {"Nm": 1.0, "N.m": 1.0, "kgf.m": KGF_N, "kgm": KGF_N, "lbf.ft": LBFFT_NM, "ft.lb": LBFFT_NM}
FORCE_UNITS = {"kN": 1.0, "N": 0.001, "kgf": KGF_N / 1000, "lbf": LBF_N / 1000}
RIM_PULL_UNITS = {"N": 1.0, "kgf": KGF_N, "lbf": LBF_N}
LENGTH_UNITS = {"mm": 1.0, "in": INCH_MM}
MASS_UNITS = {"kg": 1.0, "lb": LB_KG}

# 종류(Units 필드 이름) → (단위 → 안쪽 단위 몇인가), 오류에 적는 이름
KINDS = {"torque": (TORQUE_UNITS, "토크"), "force": (FORCE_UNITS, "힘"), "length": (LENGTH_UNITS, "길이"),
         "mass": (MASS_UNITS, "무게"), "rim_pull": (RIM_PULL_UNITS, "림풀")}
CHOICES = {"length": ("mm", "in"), "mass": ("kg", "lb"), "force": ("kN", "kgf", "lbf"), "rim_pull": ("N", "kgf", "lbf"),
           "torque": ("Nm", "kgf.m", "lbf.ft")}  # 고를 거리(입력 양식 · Batch settings) — 읽을 때는 위 표의 다른 이름도 받는다
NAMES = {"nm": "N·m", "n.m": "N·m", "kgf.m": "kgf·m", "kgm": "kgf·m", "lbf.ft": "lbf·ft", "ft.lb": "lbf·ft"}  # 화면 · 사유 글에 적는 이름


def _key(unit: str | None) -> str:
    return (unit or "").strip().replace(" ", "").replace("·", ".").lower()


@lru_cache(maxsize=None)
def factor(kind: str, unit: str | None) -> float:
    """그 단위 1이 안쪽 단위로 몇인가 (kgf.m → 9.8 N·m). 모르는 단위는 ValueError."""
    table, what = KINDS[kind]
    for name, value in table.items():
        if name.lower() == _key(unit):
            return value
    raise ValueError(f"알 수 없는 {what} 단위: {unit!r} (사용할 수 있는 단위: {', '.join(table)})")


def from_unit(kind: str, value: float, unit: str | None) -> float:
    """Batch 단위 값 → 안쪽 단위 값."""
    f = factor(kind, unit)
    return value if f == 1.0 else value * f


def to_unit(kind: str, value: float, unit: str | None) -> float:
    """안쪽 단위 값 → Batch 단위 값."""
    f = factor(kind, unit)
    return value if f == 1.0 else value / f


def unit_name(unit: str | None) -> str:
    """화면 · 사유 글에 적는 단위 이름: Nm → N·m, kgf.m → kgf·m. 그 밖은 그대로."""
    return NAMES.get(_key(unit), (unit or "").strip())


def _plain(x: Any) -> str:
    """2.0 → '2', 24.5 → '24.5' (catalog.fmt와 같다)."""
    return str(int(x)) if isinstance(x, float) and x.is_integer() else str(x)


@dataclass(frozen=True)
class Quantity:
    """한 종류의 값(토크 · 힘 · 길이 …)을 Batch 단위로 적는다 — 판정 사유 · 계산 근거의 숫자.

    안쪽 단위와 같은 단위면 글이 한 글자도 달라지지 않는다. 단위가 크면(kgf·m은 N·m의 9.8배) 소수 자리를 그만큼 늘리고,
    작으면(kgf는 kN의 1/102) 줄인다 — 값의 유효 자리가 단위를 바꿔도 비슷하게.
    """

    kind: str
    unit: str

    @property
    def name(self) -> str:
        return unit_name(self.unit)

    def places(self, digits: int) -> int:
        """안쪽 단위에서 소수 digits 자리로 적는 값을 이 단위로 적을 때의 소수 자리. 단위가 10배 커질 때마다 한 자리 늘고
        (kgf·m · lbf·ft +1, in +2) 작아질 때마다 준다(kgf · lbf −2, N −3). 0 아래로는 내려가지 않는다."""
        f = factor(self.kind, self.unit)
        return digits if f == 1.0 else max(0, digits + math.ceil(math.log10(f)))

    def of(self, value: float) -> float:
        return to_unit(self.kind, value, self.unit)

    def fixed(self, value: float, digits: int) -> str:
        """소수 자리를 맞춰 적는다 (안쪽 단위에서 digits 자리)."""
        return f"{self.of(value):.{self.places(digits)}f}"

    def plain(self, value: float, places: int | None = None) -> str:
        """있는 그대로 적는다 — places가 있으면 그 자리로 반올림. 없으면 길어도 셋째 자리까지만 적는다
        (다른 단위로 넣은 값은 안쪽 단위에서 976.7660000000001처럼 float 꼬리가 붙는다 — catalog.shown과 같다)."""
        if factor(self.kind, self.unit) == 1.0:
            return _plain(round(value, 3 if places is None else places))
        return _plain(round(self.of(value), min(3, self.places(3)) if places is None else self.places(places)))
