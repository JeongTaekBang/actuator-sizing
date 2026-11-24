"""단위 — 토크와 추력의 값 객체. 엔진은 N·m와 kN만 다루고, 다른 단위는 여기서만 바꾼다.

kgf → N 환산은 9.8을 쓴다. NOAH 견적서 양식-2(NOAH 25-2633)의 선정표가 N·m를 9.8로 나눠 kg·m로
적었기 때문이다(예: MA02 1.5 kW 19 rpm 540 N·m → 55.10 kg·m). 표준 중력가속도 9.80665와의 차이는
0.07%이고, 견적서 숫자를 NOAH 양식과 같게 맞추려고 9.8을 고른다.
"""
from __future__ import annotations

from dataclasses import dataclass

KGF_N = 9.8          # 1 kgf = 9.8 N (NOAH 양식 관행)
LBFFT_NM = 1.3558179483314004  # 1 lbf·ft = 1.3558 N·m


@dataclass(frozen=True, order=True)
class Torque:
    nm: float

    @classmethod
    def from_kgm(cls, kgm: float) -> "Torque":
        return cls(kgm * KGF_N)

    @classmethod
    def from_lbfft(cls, lbfft: float) -> "Torque":
        return cls(lbfft * LBFFT_NM)

    @property
    def kgm(self) -> float:
        return self.nm / KGF_N

    def __mul__(self, k: float) -> "Torque":
        return Torque(self.nm * k)

    __rmul__ = __mul__

    def __truediv__(self, k: float) -> "Torque":
        return Torque(self.nm / k)

    def __str__(self) -> str:
        return f"{self.nm:,.1f} N·m ({self.kgm:,.2f} kg·m)"


@dataclass(frozen=True, order=True)
class Thrust:
    kn: float

    @classmethod
    def from_kgf(cls, kgf: float) -> "Thrust":
        return cls(kgf * KGF_N / 1000.0)

    @property
    def kgf(self) -> float:
        return self.kn * 1000.0 / KGF_N

    def __mul__(self, k: float) -> "Thrust":
        return Thrust(self.kn * k)

    __rmul__ = __mul__

    def __str__(self) -> str:
        return f"{self.kn:,.1f} kN ({self.kgf:,.0f} kgf)"
