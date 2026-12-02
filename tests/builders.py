"""시험 원본 빌더 — v3 상속 꼴의 작은 원본 행 (계열 → 크기 → 모델 · 토크표, 기어 계열 → 웜 · 베벨).

값은 시험이 정한다. 빌더가 채우는 기본값은 "380 V 3상 60 Hz 표준, 핸들 없음, 옵션 전압 없음"뿐이다.
"""

from __future__ import annotations

from sizing.domain.values import NA


def actuator_range(name: str = "MA", **values) -> dict:
    """계열 행 — 크기 · 모델이 물려받는 사양."""
    return {"range": name, "maker": "NOAH", "name_external": f"Noah {name}", "turn_type": "Multi-turn", "default_selected": "Y",
            "phases": ("3",), "frequencies": ("60",), "volts_std": ("380",), "volts_option": NA, "hw_standard": "side",
            "modulating_torque_pct": 50.0, "default_control": "ON-OFF", "source": "R", **values}


def size(name: str, range_: str = "MA", **values) -> dict:
    """크기 행 — 계열을 물려받는다. 핸들은 기본으로 없다(N/A)."""
    return {"size": name, "range": range_, "hw_side_ratio": NA, "hw_top_ratio": NA, "source": "S", **values}


def model(size_: str, flange: str, **values) -> dict:
    """모델 행 (크기 + 출력 플랜지) — 베이스 값만 든다."""
    return {"size": size_, "flange": flange, "source": "B", **values}


def speed(size_: str, kw: float, rpm: float, torque: float, hz: str = "60") -> dict:
    return {"size": size_, "phase": "3", "motor_kw": kw, "frequency_hz": hz, "rpm": rpm, "max_torque_nm": torque,
            "rated_torque_nm": None, "source": "T"}


def gearbox_range(series: str, gear_type: str, **values) -> dict:
    return {"series": series, "maker": "삼보", "gear_type": gear_type, "source": "G", **values}


def gearbox(name: str, series: str, **values) -> dict:
    """웜 · 베벨 한 종 — 어느 시트에 넣는지가 종류를 정한다."""
    return {"gearbox": name, "series": series, "source": "G", **values}


def sizing(models: list[dict], speeds: list[dict], ranges: list[dict] | None = None, sizes: list[dict] | None = None,
           **sheets: list[dict]) -> dict[str, list[dict]]:
    """사이징 원본 표. 계열 · 크기를 주지 않으면 모델 행의 크기에서 끌어낸다(계열 MA)."""
    if sizes is None:
        sizes = [size(s) for s in dict.fromkeys(m["size"] for m in models)]
    return {"ActuatorRanges": ranges if ranges is not None else [actuator_range()], "ActuatorSizes": sizes,
            "Actuators": models, "ActuatorSpeeds": speeds, **sheets}
