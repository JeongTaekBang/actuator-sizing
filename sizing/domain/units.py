"""단위 환산 — 이 파일 한 곳에만 둔다 (CLAUDE.md: kgf 환산 9.8).

안쪽 계산 단위는 N·m · kN · mm · kg · N · 초다. SST Batch 표의 단위 칸(Length · Mass · Force · Rim pull · Torque)은
읽을 때 이 단위로 바꾸고, 내보낼 때 다시 그 단위로 바꾼다.
"""

from __future__ import annotations

KGF_N = 9.8  # NOAH 양식과 같다 (kgf·m → N·m, kgf → N)
LBF_N = 4.4482216152605
LBFFT_NM = 1.3558179483314
INCH_MM = 25.4
LB_KG = 0.45359237

TORQUE_UNITS = {"Nm": 1.0, "kgf.m": KGF_N, "kgm": KGF_N, "lbf.ft": LBFFT_NM, "ft.lb": LBFFT_NM}
FORCE_UNITS = {"kN": 1.0, "N": 0.001, "kgf": KGF_N / 1000, "lbf": LBF_N / 1000}
RIM_PULL_UNITS = {"N": 1.0, "kgf": KGF_N, "lbf": LBF_N}
LENGTH_UNITS = {"mm": 1.0, "in": INCH_MM}
MASS_UNITS = {"kg": 1.0, "lb": LB_KG}


def _factor(table: dict[str, float], unit: str | None, what: str) -> float:
    key = (unit or "").strip().replace(" ", "").replace("·", ".")
    for name, factor in table.items():
        if name.lower() == key.lower():
            return factor
    raise ValueError(f"{what} 단위를 모른다: {unit!r} (쓸 수 있는 단위: {', '.join(table)})")


def torque_to_nm(value: float, unit: str) -> float:
    return value * _factor(TORQUE_UNITS, unit, "토크")


def nm_to(value: float, unit: str) -> float:
    return value / _factor(TORQUE_UNITS, unit, "토크")


def force_to_kn(value: float, unit: str) -> float:
    return value * _factor(FORCE_UNITS, unit, "힘")


def kn_to(value: float, unit: str) -> float:
    return value / _factor(FORCE_UNITS, unit, "힘")


def rim_pull_to_n(value: float, unit: str) -> float:
    return value * _factor(RIM_PULL_UNITS, unit, "림풀")


def length_to_mm(value: float, unit: str) -> float:
    return value * _factor(LENGTH_UNITS, unit, "길이")


def mm_to(value: float, unit: str) -> float:
    return value / _factor(LENGTH_UNITS, unit, "길이")


def mass_to_kg(value: float, unit: str) -> float:
    return value * _factor(MASS_UNITS, unit, "무게")


def kg_to(value: float, unit: str) -> float:
    return value / _factor(MASS_UNITS, unit, "무게")
