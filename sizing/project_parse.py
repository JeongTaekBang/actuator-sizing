"""프로젝트 해석 — 일반 설정 값과 밸브 줄(내부 이름 → 칸 값)을 도메인 객체(Project, ValveTag)로 바꾼다.

파일을 모른다(엑셀 읽기는 repository.ValveWorkbook, 프로젝트 파일은 repository.ProjectStore). 해석하지 못한 값은
추정하지 않고 None으로 두며 `[오류] …`로 모은다.
- 시트(Part-turn·Multi-turn)가 분류한다. 밸브 Type 글자가 시트와 어긋나면 `[확인] …`만 남기고 그 시트대로 계산한다
  (2026-12-01 사용자 결정: 양식은 part-turn·multi-turn을 나눈다).
- `[확인]`은 결과를 막지 않는다(명령줄 종료 코드는 `[오류]`만 본다).
"""
from __future__ import annotations

import math
from dataclasses import dataclass, field, replace
from typing import Any, Mapping, Sequence

from . import workbook_schema as W
from .domain.project import (POLICY_NOAH_MOV, POLICY_UNSPECIFIED, Decision, ExReq, Motion, OpTimeReq, PowerSupply,
                             Project, Requirement, SizingPolicy, Stem, Valve, ValveTag, motion_for, parse_control,
                             parse_fail_action, parse_mode)
from .domain.quantity import Thrust, Torque


@dataclass(frozen=True)
class LineRecord:
    """밸브 한 줄: 종류(PT·MT), 행 번호(가져온 엑셀의 행 = 줄 열쇠), 내부 이름 → 칸 값."""
    kind: str
    row: int
    values: Mapping[str, Any]

    @property
    def line_id(self) -> str:
        return f"{self.kind.lower()}-{self.row}"

    @property
    def sheet(self) -> str:
        return W.SHEET_OF_KIND[self.kind]


@dataclass
class LoadedProject:
    project: Project
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    common_power: PowerSupply | None = None
    tag_power: dict[tuple[str, int], PowerSupply | None] = field(default_factory=dict)

    def power_for(self, tag: ValveTag) -> PowerSupply | None:
        return self.tag_power.get((tag.sheet, tag.line)) or self.common_power

    def issues_for(self, sheet: str, row: int) -> list[str]:
        key = f"{sheet} {row}행"
        return [e for e in self.errors + self.warnings if key in e]


def default_settings() -> dict:
    return dict(W.SETTINGS_DEFAULT)


# ---------------------------------------------------------------- 칸 글자
def txt(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return " ".join(str(v).split())


def num(v, what, errs, where) -> float | None:
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return None
    if isinstance(v, bool):
        errs.append(f"[오류] {where}: {what} '{v}'를 숫자로 읽을 수 없다")
        return None
    try:
        f = float(str(v).replace(",", ""))
    except ValueError:
        errs.append(f"[오류] {where}: {what} '{v}'를 숫자로 읽을 수 없다")
        return None
    if math.isnan(f) or math.isinf(f):
        errs.append(f"[오류] {where}: {what} '{v}'를 숫자로 읽을 수 없다")
        return None
    return f


def _parse(fn, v, errs, where):
    try:
        return fn(v)
    except ValueError as e:
        errs.append(f"[오류] {where}: {e}")
        return None


# Rising/Rotating 칸. 양식-2는 두 칸을 한 칸에 'Y / N'(rising Y, rotating N)으로 적는다. 'N / Y'는 rotating stem이다.
_RISING = {"Y": True, "N": False, "RISING": True, "ROTATING": False, "Y/N": True, "N/Y": False}


def _rising(v, errs, where) -> bool | None:
    s = txt(v).upper().replace(" ", "")
    if s == "":
        return None
    if s not in _RISING:
        errs.append(f"[오류] {where}: Rising/Rotating '{txt(v)}'를 해석할 수 없다 (Y / N = rising, N / Y = rotating)")
        return None
    return _RISING[s]


def parse_families(v, known: Mapping[str, str], default: Sequence[str]) -> tuple[frozenset[str], list[str]]:
    """'NA, SA' 또는 ['NA', 'SA'] → {'NA', 'SA'}. 빈 값은 기본. 모르는 낱말은 오류(빠진다)."""
    if v is None or (isinstance(v, str) and not v.strip()) or (isinstance(v, (list, tuple)) and not v):
        return frozenset(default), []
    words = v if isinstance(v, (list, tuple)) else str(v).replace(";", ",").split(",")
    out, errs = set(), []
    for w in (txt(x).upper() for x in words):
        if not w:
            continue
        if w in known:
            out.add(w)
        else:
            errs.append(f"[오류] 일반 설정 Part-turn 계열: '{w}'를 모른다 ({', '.join(known)} 가운데에서 고른다)")
    return frozenset(out) if out else frozenset(default), errs


# ---------------------------------------------------------------- 일반 설정
@dataclass(frozen=True)
class ParsedSettings:
    hz: int
    power: PowerSupply | None
    ex: ExReq
    ip: str | None
    ambient: tuple[float | None, float | None]
    policy_part: SizingPolicy
    policy_multi: SizingPolicy
    pt_families: frozenset[str]
    header: Mapping[str, str]


def _policy_part(v: Mapping, tol: float, errs) -> SizingPolicy:
    """Part-turn 상수는 프리셋 없이 칸으로 정한다. 하나라도 적으면 '직접 입력', 모두 비면 '미지정'(SF를 더하지 않는다)."""
    where = "일반 설정"
    sf = num(v.get("pt_sf"), "Part-turn SF", errs, where)
    margin = num(v.get("pt_margin"), "Part-turn 토크 마진", errs, where)
    step = num(v.get("pt_step"), "Part-turn 설정 토크 단위", errs, where)
    tm = num(v.get("pt_time_margin"), "Part-turn 작동시간 여유", errs, where)
    if all(x is None for x in (sf, margin, step, tm)):
        return SizingPolicy(op_time_tol=tol)
    return SizingPolicy(name="직접 입력", sf=sf, torque_margin=(margin or 0) / 100,
                        setting_step=(step / 100 if step else None), op_time_tol=tol, op_time_margin=(tm or 0) / 100)


def _policy_multi(v: Mapping, tol: float, errs) -> SizingPolicy:
    preset = txt(v.get("mt_preset")) or "미지정"
    where = "일반 설정"
    if preset == "미지정":
        return SizingPolicy(op_time_tol=tol)
    if preset == "NOAH MOV 관행":
        return replace(POLICY_NOAH_MOV, op_time_tol=tol)
    if preset == "직접 입력":
        sf = num(v.get("mt_sf"), "Multi-turn SF", errs, where)
        margin = (num(v.get("mt_margin"), "Multi-turn 토크 마진", errs, where) or 0) / 100
        step = num(v.get("mt_step"), "Multi-turn 설정 토크 단위", errs, where)
        tm = (num(v.get("mt_time_margin"), "Multi-turn 작동시간 여유", errs, where) or 0) / 100
        return SizingPolicy(name="직접 입력", sf=sf, torque_margin=margin,
                            setting_step=(step / 100 if step else None), op_time_tol=tol, op_time_margin=tm)
    errs.append(f"[오류] 일반 설정: Multi-turn 사이징 상수 '{preset}'를 모른다 ({' / '.join(W.PRESETS_MT)})")
    return POLICY_UNSPECIFIED


def _with_tolerance(pol: SizingPolicy, v: Mapping, prefix: str, errs) -> SizingPolicy:
    """부족 허용오차는 상수와 따로 온다(2026-11-30 결정, 기본 0 = 엄격, 0~5%)."""
    what = ("Multi-turn" if prefix == "mt" else "Part-turn") + " 부족 허용오차"
    short = num(v.get(f"{prefix}_shortfall_tol"), what, errs, "일반 설정")
    if not short:
        return pol
    if not 0 < short <= W.SHORTFALL_TOL_MAX_PCT:
        errs.append(f"[오류] 일반 설정: {what} {short:g}%는 0~{W.SHORTFALL_TOL_MAX_PCT:g}% 밖이다")
        return pol
    return replace(pol, shortfall_tol=short / 100)


def parse_settings(values: Mapping) -> tuple[ParsedSettings, list[str], list[str]]:
    """일반 설정 값 → ParsedSettings, 오류, 확인. 빈 값은 기본값(60 Hz, 미지정, 계열 NA·SA)."""
    v = {**W.SETTINGS_DEFAULT, **{k: x for k, x in values.items() if x not in (None, "")}}
    errs: list[str] = []
    warns: list[str] = []
    hz_n = num(v.get("hz"), "주파수", errs, "일반 설정") or 60
    hz = int(hz_n)
    if hz not in (50, 60):
        errs.append(f"[오류] 일반 설정: 주파수 {hz_n:g} Hz — 50 또는 60")
        hz = 60
    power = _parse(PowerSupply.parse, v.get("power"), errs, "일반 설정 전원")
    if power and power.hz and power.hz != hz:
        warns.append(f"[확인] 일반 설정: 전원 {power}의 주파수가 주파수 칸 {hz} Hz와 다르다 — 전원 쪽을 쓴다")
    ex = _parse(ExReq.parse, v.get("ex"), errs, "일반 설정 방폭") or ExReq()
    ip = txt(v.get("ip")) or None
    amb = (num(v.get("ambient_min"), "최저 주위온도", errs, "일반 설정"),
           num(v.get("ambient_max"), "최고 주위온도", errs, "일반 설정"))
    tol = (num(v.get("time_tol"), "작동시간 허용범위", errs, "일반 설정") or 20) / 100
    pol_pt = _with_tolerance(_policy_part(v, tol, errs), v, "pt", errs)
    pol_mt = _with_tolerance(_policy_multi(v, tol, errs), v, "mt", errs)
    fams, ferr = parse_families(v.get("pt_families"), W.PT_FAMILIES, W.DEFAULT_PT_FAMILIES)
    errs += ferr
    header = {k: txt(v.get(k)) for k in W.SETTINGS_GROUPS["header"]}
    return ParsedSettings(hz, power, ex, ip, amb, pol_pt, pol_mt, fams, header), errs, warns


# ---------------------------------------------------------------- 밸브 줄
def parse_line(rec: LineRecord, st: ParsedSettings, decision: Mapping | None, errs: list[str], warns: list[str],
               tag_power: dict) -> ValveTag:
    get = rec.values.get
    sheet, r = rec.sheet, rec.row
    where = f"{sheet} {r}행"
    tagno = txt(get("tag")) or where
    vtype = txt(get("type"))
    motion = Motion.PART_TURN if rec.kind == "PT" else Motion.MULTI_TURN
    guess = motion_for(vtype)
    if guess is not None and guess is not motion:
        warns.append(f"[확인] {where}: {vtype}는 보통 {guess.value} 밸브다 — {sheet} 시트대로 계산했다")
    mode = _parse(parse_mode, get("mode"), errs, where) or "ON-OFF"
    op = _parse(OpTimeReq.parse, get("op_time"), errs, where) or OpTimeReq("none")
    pw = _parse(PowerSupply.parse, get("power"), errs, where)
    if pw and pw.hz and pw.hz != st.hz and (st.power is None or st.power.hz != pw.hz):
        warns.append(f"[확인] {where}: 전원 {pw}의 주파수가 일반 설정 {st.hz} Hz와 다르다 — 줄의 전원을 쓴다")
    tag_power[(sheet, r)] = pw
    ex = _parse(ExReq.parse, get("ex"), errs, where) if txt(get("ex")) else st.ex
    ip = txt(get("ip")) or st.ip
    qty = int(num(get("qty"), "Q'ty", errs, where) or 1)
    d = decision or {}
    dec = Decision(txt(d.get("selected")) or None, num(d.get("final_price"), "Final Unit Price", errs, where))
    controls = parse_control(get("control"))
    amb = st.ambient
    if rec.kind == "MT":
        tq = num(get("torque_kgm"), "Torque", errs, where)
        thr = num(get("thrust_kgf"), "Thrust", errs, where)
        stem = Stem(drive="THREAD", size_mm=num(get("stem_dia"), "Stem Dia", errs, where),
                    threads=txt(get("threads")) or None, pitch_mm=num(get("pitch"), "PITCH", errs, where),
                    starts=int(num(get("start"), "Start", errs, where) or 1), rising=_rising(get("rising"), errs, where))
        valve = Valve(vtype, motion, txt(get("size")), txt(get("class")), txt(get("flange")) or None, stem,
                      num(get("lift"), "Lift", errs, where), num(get("turns"), "Turns", errs, where))
        mast = num(get("mast_kgm"), "MAST", errs, where)
        req = Requirement(Torque.from_kgm(tq) if tq is not None else None, Thrust.from_kgf(thr) if thr else None, op,
                          mode, pw, ip, ex, amb[0], amb[1], controls, "NONE", Torque.from_kgm(mast) if mast else None)
    else:
        tq_nm = num(get("torque_nm"), "Torque (N.m)", errs, where)
        tq_kgm = num(get("torque_kgm"), "Torque (kg.m)", errs, where)
        if tq_nm is not None and tq_kgm is not None:
            errs.append(f"[오류] {where}: Torque를 N.m와 kg.m 둘 다 적었다. 하나만 적는다")
        torque = Torque(tq_nm) if tq_nm is not None else (Torque.from_kgm(tq_kgm) if tq_kgm is not None else None)
        stem = Stem(drive=txt(get("stem_type")).upper() or None, size_mm=num(get("stem_mm"), "Stem Size", errs, where))
        angle = num(get("angle"), "Angle", errs, where) or 90.0
        valve = Valve(vtype, motion, txt(get("size")), txt(get("class")), txt(get("flange")) or None, stem,
                      angle_deg=angle)
        fail = _parse(parse_fail_action, get("fail"), errs, where) or "NONE"
        mast = num(get("mast_nm"), "MAST", errs, where)
        req = Requirement(torque, None, op, mode, pw, ip, ex, amb[0], amb[1], controls, fail,
                          Torque(mast) if mast else None)
    if req.torque is None:
        errs.append(f"[오류] {where}: 요구 토크가 없다")
    return ValveTag(r, sheet, tagno, qty, valve, req, dec, txt(get("remark")))


def load_project(settings: Mapping, records: Sequence[LineRecord],
                 decisions: Mapping[str, Mapping] | None = None) -> LoadedProject:
    """일반 설정 + 밸브 줄 + 줄마다 결정 → LoadedProject. 태그 순서: Multi-turn 줄, Part-turn 줄(각각 행 순서)."""
    st, errs, warns = parse_settings(settings)
    loaded = LoadedProject(Project(), errs, warns, st.power)
    decisions = decisions or {}
    tags = []
    for kind in ("MT", "PT"):
        for rec in sorted((x for x in records if x.kind == kind), key=lambda x: x.row):
            tags.append(parse_line(rec, st, decisions.get(rec.line_id), errs, warns, loaded.tag_power))
    h = st.header
    loaded.project = Project(customer=h["customer"], attn=h["attn"], subject=h["subject"], quote_ref=h["quote_ref"],
                             date=h["date"], hz=st.hz, policy_multi=st.policy_multi, policy_part=st.policy_part,
                             tags=tuple(tags), pt_families=st.pt_families)
    return loaded
