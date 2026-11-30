"""단위 — kgf 환산은 9.8 (NOAH 견적서 양식-2 관행, sizing/domain/quantity.py docstring)."""
import pytest

from sizing.domain.quantity import KGF_N, LBFFT_NM, Thrust, Torque


def test_kgf_constant_is_noah_form_value():
    assert KGF_N == 9.8


def test_form2_z_column_540nm_is_55_10_kgm():
    # 양식-2 Z열: MA02 1.5 kW 19 rpm 540 N·m를 55.10 kg·m로 적었다 (= 540 ÷ 9.8)
    assert round(Torque(540).kgm, 2) == 55.10


def test_torque_round_trip():
    assert Torque.from_kgm(23.9).nm == pytest.approx(23.9 * 9.8)
    assert Torque.from_kgm(23.9).kgm == pytest.approx(23.9)


def test_thrust_kgf_kn():
    # 양식-2 O열 Thrust (kgf) → kN = kgf × 9.8 ÷ 1000
    assert Thrust.from_kgf(6742).kn == pytest.approx(6742 * 9.8 / 1000)
    assert Thrust(670).kgf == pytest.approx(670 * 1000 / 9.8)


def test_lbfft():
    assert LBFFT_NM == pytest.approx(1.3558179483314004)
    assert Torque.from_lbfft(100).nm == pytest.approx(100 * LBFFT_NM)


def test_arithmetic_and_order():
    t = Torque(100)
    assert (t * 1.5).nm == pytest.approx(150)
    assert (1.5 * t).nm == pytest.approx(150)
    assert (t / 0.9).nm == pytest.approx(100 / 0.9)
    assert Torque(10) < Torque(11)
    assert (Thrust(10) * 1.5).kn == pytest.approx(15)
