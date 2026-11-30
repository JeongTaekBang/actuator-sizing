"""시험 도우미 — 태그와 점검 문맥을 짧게 만든다. 값은 원래 단위(N·m, kg·m, kgf, mm)로 받는다."""
from __future__ import annotations

import csv
from pathlib import Path

from sizing.domain.checks import CheckContext
from sizing.domain.drive import DirectDrive
from sizing.domain.project import (POLICY_UNSPECIFIED, Decision, ExReq, Motion, OpTimeReq, PowerSupply, Requirement,
                                   Stem, Valve, ValveTag, parse_control)
from sizing.domain.quantity import Thrust, Torque

ROOT = Path(__file__).resolve().parents[1]
FIX = ROOT / "tests" / "fixtures"


def read_rows(path: Path) -> list[dict]:
    with Path(path).open(encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def find(catalog, label: str, hz: int = 60):
    """표의 한 행을 라벨로 찾는다: 'NA028', 'SA005L PCU', 'MA02 1.5kW 19rpm' (MA는 hz도 맞춘다)."""
    hits = [a for a in catalog.part_turn if a.label == label]
    hits += [a for a in catalog.multi_turn if a.label == label and a.hz == hz]
    assert len(hits) == 1, f"'{label}' ({hz} Hz): {len(hits)}행"
    return hits[0]


def pt_tag(torque_nm, *, valve="BALL", flange=None, stem_type=None, stem_mm=None, angle=90.0, op_time=None,
           mode="ON-OFF", power=None, ip=None, ex=None, fail="NONE", control=None, mast_nm=None,
           ambient=(None, None), selected=None, tag="T-1") -> ValveTag:
    v = Valve(valve, Motion.PART_TURN, "", "", flange, Stem(stem_type, stem_mm), angle_deg=angle)
    req = Requirement(Torque(torque_nm) if torque_nm is not None else None, None, OpTimeReq.parse(op_time), mode,
                      PowerSupply.parse(power), ip, ExReq.parse(ex), ambient[0], ambient[1], parse_control(control),
                      fail, Torque(mast_nm) if mast_nm else None)
    return ValveTag(2, "Part-turn", tag, 1, v, req, Decision(selected))


def mt_tag(torque_kgm, *, valve="GATE", thrust_kgf=None, lift_mm=None, pitch_mm=None, starts=1, turns=None,
           stem_mm=None, rising=True, flange=None, op_time=None, mode="ON-OFF", power=None, ex=None, fail="NONE",
           control=None, mast_kgm=None, selected=None, tag="T-1") -> ValveTag:
    stem = Stem("THREAD", stem_mm, None, pitch_mm, starts, rising)
    v = Valve(valve, Motion.MULTI_TURN, "", "", flange, stem, lift_mm, turns)
    req = Requirement(Torque.from_kgm(torque_kgm) if torque_kgm is not None else None,
                      Thrust.from_kgf(thrust_kgf) if thrust_kgf else None, OpTimeReq.parse(op_time), mode,
                      PowerSupply.parse(power), None, ExReq.parse(ex), None, None, parse_control(control), fail,
                      Torque.from_kgm(mast_kgm) if mast_kgm else None)
    return ValveTag(2, "Multi-turn", tag, 1, v, req, Decision(selected))


def context(catalog, tag: ValveTag, actuator, policy=POLICY_UNSPECIFIED, hz: int = 60) -> CheckContext:
    return CheckContext(tag, DirectDrive(actuator), policy, hz, catalog, tag.req.power)
