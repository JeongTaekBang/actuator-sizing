"""일반성 — "하나를 알면 열을 안다". 엔진은 제품 이름을 모른다: 가상의 제조사 · 계열(Xact XA)과 기어(Gearco 웜 · 베벨) ·
옵션을 원본 행으로만 만들면, 코드를 고치지 않고 직결 · 베벨 · 웜 · Product options · 데이터시트 · Overrides까지 돈다.

값이 모두 찬 원본이면 판정은 ⚠가 아니라 ✅다(예제 원본의 ⚠는 빈 칸 때문이다).
"""

from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from sizing.domain.values import NA
from sizing.master.schema import CONFIGURATION, PRICES, SIZING
from sizing.service import SizingSession
from tests.conftest import batch_bytes
from tools.make_master_templates import build

XA = {"range": "XA", "maker": "Xact", "name_external": "Xact XA", "turn_type": "Multi-turn", "default_selected": "Y",
      "phases": ("3",), "frequencies": ("50",), "volts_std": ("400",), "volts_option": NA, "duty_rating": "S2-15", "ip": "IP67",
      "ambient_min_c": -25, "ambient_max_c": 60, "exp": "N", "max_starts_per_hour": 60, "max_turns": NA,
      "modulating_torque_pct": 40, "stall_factor": 1.6, "hw_standard": "side", "default_control": "OPEN-CLOSE", "source": "가상 카탈로그"}


def tables(overrides: list[dict] = ()) -> dict:
    return {
        SIZING: {
            "ActuatorRanges": [XA],
            "ActuatorSizes": [{"size": "XA10", "range": "XA", "weight_kg": 20, "hw_side_ratio": 10, "hw_side_diameter_mm": 200,
                               "hw_top_ratio": NA, "hw_top_diameter_mm": NA, "source": "가상"},
                              {"size": "XA20", "range": "XA", "weight_kg": 35, "hw_side_ratio": 20, "hw_side_diameter_mm": 300,
                               "hw_top_ratio": NA, "hw_top_diameter_mm": NA, "source": "가상"}],
            "Actuators": [{"size": "XA10", "flange": "F10", "thrust_max_kn": 50, "thrust_stem_max_mm": 30, "thrust_stem_min_mm": 8,
                           "thrust_max_torque_nm": 300, "key_bore_max_mm": 28, "key_bore_min_mm": 10, "key_max_torque_nm": 300,
                           "source": "가상"},
                          {"size": "XA20", "flange": "F14", "thrust_max_kn": 100, "thrust_stem_max_mm": 45, "thrust_stem_min_mm": 10,
                           "thrust_max_torque_nm": 700, "key_bore_max_mm": 40, "key_bore_min_mm": 12, "key_max_torque_nm": 700,
                           "source": "가상"}],
            "ActuatorSpeeds": [{"size": s, "phase": "3", "motor_kw": kw, "frequency_hz": "50", "rpm": rpm, "max_torque_nm": t,
                                "rated_torque_nm": t / 2, "source": "가상"}
                               for s, kw, rpm, t in (("XA10", 1.0, 30, 250), ("XA10", 1.0, 60, 200),
                                                     ("XA20", 2.0, 30, 600), ("XA20", 2.0, 60, 500))],
            "GearboxRanges": [{"series": "XW", "maker": "Gearco", "gear_type": "worm", "ip": "IP67", "exp": "Y", "source": "가상"},
                              {"series": "XB", "maker": "Gearco", "gear_type": "bevel", "ip": "IP67", "exp": "N", "source": "가상"}],
            "WormGearboxes": [{"gearbox": "XW-1", "series": "XW", "ratio": 40, "mech_advantage": 12, "max_input_torque_nm": 100,
                               "max_output_torque_nm": 1200, "turns_to_close": 10, "max_input_rpm": 200, "input_flange": "F10",
                               "input_shaft_mm": 20, "output_flanges": ("F12",), "bore_max_mm": 40, "weight_kg": 15, "source": "가상"}],
            "BevelGearboxes": [{"gearbox": "XB-1", "series": "XB", "ratio": 3, "mech_advantage": 2.8, "max_input_torque_nm": 300,
                                "max_output_torque_nm": 840, "max_thrust_kn": 150, "max_input_rpm": 200, "input_flange": "F10",
                                "input_shaft_mm": 20, "output_flanges": ("F16",), "bore_max_mm": 45, "stem_max_mm": 50,
                                "weight_kg": 25, "source": "가상"}],
            "Flanges": [{"standard": "ISO5210", "flange": f, "max_torque_nm": t, "max_thrust_kn": k, "source": "가상"}
                        for f, t, k in (("F10", 100, 40), ("F12", 250, 70), ("F14", 400, 100), ("F16", 700, 150))],
            "Overrides": list(overrides),
        },
        CONFIGURATION: {
            "Options": [{"option": "MOD", "group": "control", "name": "Modulating unit", "available_for": ("XA",), "not_for": NA,
                         "item_name_token": "MODULATING", "modulating_rating": "Y", "source": "가상"},
                        {"option": "XP", "group": "enclosure", "name": "Flameproof", "available_for": ("XA20",), "not_for": NA,
                         "modulating_rating": "N", "source": "가상"}],
            "OptionRules": [{"rule": "R1", "when": "duty=Modulating", "option": "MOD", "source": "가상"}],
        },
        PRICES: {
            "ActuatorPrices": [{"size": "XA10", "motor_kw": 1.0, "price_krw": 1000, "source": "가상"},
                               {"size": "XA20", "motor_kw": 2.0, "price_krw": 2000, "source": "가상"}],
            "OptionPrices": [{"option": "MOD", "applies_to": "*", "price_krw": 100, "source": "가상"},
                             {"option": "XP", "applies_to": "XA", "price_krw": 50, "source": "가상"}],
            "GearboxPrices": [{"gearbox": "XW-1", "cost_krw": 300, "markup": 1.5, "source": "가상"},
                              {"gearbox": "XB-1", "cost_krw": 400, "markup": 1.5, "source": "가상"}],
            "Customers": [{"customer": "*", "multiplier": 2.0, "source": "가상"}],
        },
    }


def session(tmp_path: Path, settings: dict, line: dict, overrides: list[dict] = (), requires_gearbox: str | None = None) -> SizingSession:
    folder = tmp_path / "master"
    for book, data in tables(overrides).items():
        build(book, folder / book.filename, data)
    s = SizingSession(master_dir=folder)
    assert not [e for lw in s.loaded.values() for e in lw.errors]
    s.accept_master()
    s.apply_settings(s.settings.with_(voltage_v=400.0, phase="3", frequency_hz="50", safety={}, **settings))
    assert s.import_batch(batch_bytes([{"A": 1, "B": "X-1", "C": 1, **line}]), "x.xlsx") == []
    if requires_gearbox:
        s.set_input("1", "requires_gearbox", requires_gearbox)
    assert s.match()
    return s


DIRECT = {"I": 200, "O": 20, "Q": 40, "S": 0}   # 200 N·m, 20 turns, 40 s ±50 % → 20–60 s, 추력 없음 → Key 베이스


def test_new_range_sizes_directly_with_no_code_change(tmp_path: Path) -> None:
    s = session(tmp_path, {}, DIRECT)
    best = s.chosen("1")
    assert (best.label, best.rank, best.rank_price) == ("XA10 1kW 30rpm", "=1", 1000)   # 30 · 60 rpm 같은 가격, 40 s에 가까운 30 rpm
    assert best.status.name == "OK"                                                      # 값이 다 찬 원본이면 ✅
    assert best.values["CbRatedTorque"] == 250 and best.values["StrokeTimeResult"] == pytest.approx(40)
    row = s.match_rows("1")[0]
    assert row["range"] == "Xact XA"                                                     # 계열 이름은 원본에서
    item = s.final("1")
    assert item.name == "XA10/1kW/30RPM/OPEN-CLOSE" and item.cost.total == 1000          # 기본 제어 표기도 원본에서
    assert s.proposal("1")["proposal"] == 2000                                           # × 고객 배수 2.0
    ws = load_workbook(BytesIO(s.datasheet()))["Table"]
    assert ws["W7"].value == "XA10 1kW 30rpm"


def test_new_option_token_and_modulating_rating_come_from_data(tmp_path: Path) -> None:
    s = session(tmp_path, {}, DIRECT)
    s.set_options("1", {"MOD", "XP"})
    item = s.final("1")
    assert item.name == "XA10/1kW/30RPM/MODULATING/XP"
    assert [(line.item, line.price_krw) for line in item.cost.lines] == [("XA10 1kW", 1000), ("MOD", 100), ("XP", 50)]   # XP: 계열 가격
    assert "XP: XA10에서 쓸 수 없다" not in item.problems and "XP: XA10 가능 여부 미확인 (Xact)" in item.problems
    assert any(p.startswith("MOD: 모듈레이팅 정격(최대 토크의 40%)으로 선정한다 — 100 < 200 N·m") for p in item.problems)


def test_range_values_are_inherited_and_overrides_change_one_size(tmp_path: Path) -> None:
    """starts/h는 계열 값(60)이다. XA10 한 크기만 Overrides로 120이면, 100회/h 요구에 XA10만 남는다."""
    plain = session(tmp_path / "a", {"min_starts_per_hour": 100}, DIRECT)
    assert plain.results["1"].matches == []
    starts = [c for e in plain.results["1"].rejected for c in e.checks if c.name == "Starts"]
    assert starts and all(c.status.name == "FAIL" and c.message == "60 < 100회/h" and c.source.startswith("계열 XA")
                          for c in starts)
    override = {"sheet": "ActuatorSizes", "row_key": "XA10", "column": "max_starts_per_hour", "value": 120, "source": "Xact 회신"}
    s = session(tmp_path / "b", {"min_starts_per_hour": 100}, DIRECT, [override])
    best = s.chosen("1")
    assert best.label.startswith("XA10") and best.status.name == "OK"
    assert next(c for c in best.checks if c.name == "Starts").source == "크기 XA10 (Overrides) — Xact 회신"


def test_new_bevel_series_with_mating_known(tmp_path: Path) -> None:
    """500 N·m, 10 turns, 60 s: XA10 30 rpm × XB-1 = min(250, 입력 300) × MA 2.8 = 700 N·m, 10 × 3 ÷ 30 × 60 = 60 s.
    XA20(F14)은 XB-1 입력(F10)에 붙지 않아 평가 전에 거른다. 짝 값이 다 차 있어 Adaption 경고가 없다."""
    s = session(tmp_path, {}, {"I": 500, "O": 10, "Q": 60, "S": 0}, requires_gearbox="Yes")
    best = s.chosen("1")
    assert (best.label, best.rank_price) == ("XA10 1kW 30rpm / XB-1", 1000 + 400 * 1.5)
    assert best.values["CbRatedTorque"] == pytest.approx(700) and best.values["StrokeTimeResult"] == pytest.approx(60)
    assert best.status.name == "OK" and not [c for c in best.checks if c.name == "Adaption"]
    assert s.results["1"].screened.get("붙일 수 없는 조합", 0) >= 1
    assert s.match_rows("1")[0]["range"] == "Xact XA / XB"


def test_new_worm_series_for_part_turn(tmp_path: Path) -> None:
    """1,000 N·m, 20 s ±50 %: XA10 30 rpm × XW-1 = min(250, 입력 100) × MA 12 = 1,200 N·m, Turns to close 10 ÷ 30 × 60 = 20 s.
    액추에이터(250) > 기어 최대 입력(100)이라 토크 스위치 설정 ⚠ — 이것은 빈 칸이 아니라 계산이 낸 경고다."""
    s = session(tmp_path, {"turn_type": "Part"}, {"I": 1000, "Q": 20, "S": 0})
    best = s.chosen("1")
    assert (best.label, best.rank_price) == ("XA10 1kW 30rpm / XW-1", 1000 + 300 * 1.5)
    assert best.values["CbRatedTorque"] == pytest.approx(1200) and best.values["StrokeTimeResult"] == pytest.approx(20)
    gear = [c for c in best.checks if c.name == "Gearbox"]
    assert [c.status.name for c in gear] == ["CHECK"] and "토크 스위치" in gear[0].message
    assert s.final("1").name == "XA10/1kW/30RPM/OPEN-CLOSE/XW-1"


def test_engine_messages_name_the_data_not_noah_or_sambo(tmp_path: Path) -> None:
    """빈 칸 경고는 그 물건의 제조사를 부른다 — 엔진에 박힌 이름(NOAH · 삼보 · MA)이 나오지 않는다."""
    blank_input = tables()[SIZING]["BevelGearboxes"][0] | {"max_input_torque_nm": None}
    folder = tmp_path / "master"
    data = tables()
    data[SIZING]["BevelGearboxes"] = [blank_input]
    for book, d in data.items():
        build(book, folder / book.filename, d)
    s = SizingSession(master_dir=folder)
    s.accept_master()
    s.apply_settings(s.settings.with_(voltage_v=400.0, phase="3", frequency_hz="50", safety={}))
    s.import_batch(batch_bytes([{"A": 1, "B": "X-1", "C": 1, "G": 2000, "I": 500, "O": 10, "Q": 60, "S": 0}]), "x.xlsx")   # G = MAST
    s.set_input("1", "requires_gearbox", "Yes")
    s.match()
    messages = [c.message for e in s.results["1"].matches + s.results["1"].rejected for c in e.checks]
    assert any("최대 입력 토크 미확인 (Gearco)" in m for m in messages)
    assert any("stall" in m for m in messages)                                            # MAST 2000 N·m 줄 → 계열 stall 1.6배
    assert not [m for m in messages if "NOAH" in m or "삼보" in m or "MA " in m]
