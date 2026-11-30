"""저장소 어댑터 — 파일(CSV·엑셀)을 도메인 객체로 바꾸는 일만 한다.

- CatalogRepository: data/catalog/*.csv + data/pricing/ico_<연도>.csv → Catalog
  CSV는 모두 문자열로 읽고(`NA` 계열 코드와 `N/A`가 빈 값이 되지 않게), _schema.csv로 형을 바꾼다.
  빈 칸 = None(미확인), 'N/A' = NA(해당 없음).
- ProjectWorkbook: 프로젝트 워크북의 입력 시트 → Project. 해석하지 못한 칸은 추정하지 않고 오류로 모은다.
"""
from __future__ import annotations

import csv
import io
import json
from dataclasses import dataclass, field, replace
from pathlib import Path

from .domain.actuator import (NA, Catalog, Conflict, EnclosureSpec, MABase, MultiTurnActuator, NAActuator,
                              PartTurnActuator, PowerOption, PriceBook, PriceEntry, SAActuator, known)
from .domain.project import (POLICY_NOAH_MOV, POLICY_UNSPECIFIED, Decision, ExReq, OpTimeReq, PowerSupply, Project,
                             Requirement, SizingPolicy, Stem, Valve, ValveTag, motion_for, parse_control,
                             parse_fail_action, parse_mode)
from .domain.quantity import Thrust, Torque
from . import workbook_schema as W

ROOT = Path(__file__).resolve().parents[1]
CATALOG_DIR = ROOT / "data" / "catalog"
PRICING_DIR = ROOT / "data" / "pricing"


class CatalogError(Exception):
    pass


def read_csv(path: Path) -> list[dict[str, str]]:
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as e:
        raise CatalogError(f"[오류] {path.name}: UTF-8이 아니다. 엑셀에서 'CSV UTF-8'로 저장했는지 확인 ({e})")
    rows = list(csv.DictReader(io.StringIO(text, newline="")))
    return [{k: (v if v is not None else "").strip() for k, v in r.items()} for r in rows]


@dataclass(frozen=True)
class SchemaCol:
    table: str
    column: str
    description: str
    dtype: str
    unit: str
    allowed: tuple[str, ...]
    use: str
    provider: str


class Schema:
    def __init__(self, rows: list[dict[str, str]]):
        self.cols: dict[str, dict[str, SchemaCol]] = {}
        for r in rows:
            c = SchemaCol(r["table"], r["column"], r["description"], r["dtype"], r["unit"],
                          tuple(x for x in r["allowed"].split("|") if x), r["use"], r["provider"])
            self.cols.setdefault(c.table, {})[c.column] = c

    def provider(self, table: str, column: str) -> str:
        c = self.cols.get(table, {}).get(column)
        return c.provider if c and c.provider != "—" else ""

    def convert(self, table: str, rows: list[dict[str, str]]) -> list[dict]:
        spec = self.cols.get(table)
        if spec is None:
            raise CatalogError(f"[오류] _schema.csv에 표 '{table}'이 없다")
        errors, out = [], []
        if rows:
            header = list(rows[0].keys())
            if set(header) != set(spec):
                errors.append(f"{table}: 열이 스키마와 다르다. 빠짐 {sorted(set(spec) - set(header))}, "
                              f"남음 {sorted(set(header) - set(spec))}")
        for i, r in enumerate(rows, start=2):
            t = {}
            for col, c in spec.items():
                v = r.get(col, "")
                try:
                    t[col] = self._value(v, c)
                except ValueError as e:
                    errors.append(f"{table} {i}행 {col}: {e}")
            out.append(t)
        if errors:
            raise CatalogError("[오류] 모델 정보 테이블 형식\n  " + "\n  ".join(errors))
        return out

    @staticmethod
    def _value(v: str, c: SchemaCol):
        if v == "":
            return None
        if v.upper() == "N/A":
            return v if c.use == "meta" else NA
        if c.dtype == "float":
            return float(v)
        if c.dtype == "int":
            return int(float(v))
        if c.dtype == "list":
            parts = tuple(x.strip() for x in v.split("|") if x.strip())
            return parts
        if c.dtype == "enum":
            if c.allowed and v not in c.allowed:
                raise ValueError(f"'{v}'는 허용값 {c.allowed}에 없다")
            return v
        return v


class CatalogRepository:
    TABLES = ("actuator_na", "actuator_sa", "actuator_ma", "actuator_ma_base", "electrical", "options",
              "enclosure", "flanges", "aliases", "conflicts")

    def __init__(self, catalog_dir: Path = CATALOG_DIR, pricing_dir: Path = PRICING_DIR, price_year: int = 2026):
        self.catalog_dir = Path(catalog_dir)
        self.pricing_dir = Path(pricing_dir)
        self.price_year = price_year
        self.schema = Schema(read_csv(self.catalog_dir / "_schema.csv"))
        self._raw: dict[str, list[dict[str, str]]] | None = None

    def raw_tables(self) -> dict[str, list[dict[str, str]]]:
        """문자열 그대로의 행 (독립 검증기와 빈 칸 보고서가 쓴다)."""
        if self._raw is None:
            self._raw = {t: read_csv(self.catalog_dir / f"{t}.csv") for t in self.TABLES}
        return self._raw

    def typed(self, table: str) -> list[dict]:
        return self.schema.convert(table, self.raw_tables()[table])

    # ------------------------------------------------------------------
    def load(self) -> Catalog:
        conflicts = self._conflicts()
        conf_cols: dict[tuple[str, str], set[str]] = {}
        for c in conflicts:
            if c.status != "open":
                continue
            for k in c.keys:
                conf_cols.setdefault((c.table, k), set()).update(c.columns)

        def conflicted(table, *keys) -> frozenset[str]:
            s = set(conf_cols.get((table, "*"), set()))
            for k in keys:
                s |= conf_cols.get((table, k), set())
            return frozenset(s)

        enc_by_code: dict[str, EnclosureSpec] = {}
        for r in self.typed("enclosure"):
            spec = EnclosureSpec(
                r["group"], _s(r["ip_std"]), r["ip_options"] or (), _s(r["ex_std"]), _s(r["ex_option"]),
                _s(r["ex_option_code"]), _n(r["ambient_min_c"]), _n(r["ambient_max_c"]),
                tuple(float(x) for x in (r["low_temp_options"] or ())), _n(r["modulating_torque_factor"]),
                r["source"], conflicted("enclosure", r["group"]))
            for code in r["codes"] or ():
                enc_by_code[code] = spec

        powers: dict[tuple[str, str], list[PowerOption]] = {}
        for r in self.typed("electrical"):
            powers.setdefault((r["code"], r["type"] or ""), []).append(PowerOption(
                r["voltage_v"], r["phase"], _s(r["available"]), _n(r["rated_current_a"]), r["source"]))

        options: dict[str, dict[str, str]] = {}
        for r in self.typed("options"):
            options.setdefault(r["code"], {})[r["option"]] = r["available"]

        def prov(table):
            return {col: self.schema.provider(table, col) for col in self.schema.cols.get(table, {})}

        part: list[PartTurnActuator] = []
        for r in self.typed("actuator_na"):
            flanges = tuple(x for x in (_s(r["flange_std"]),) + tuple(r["flange_alt"] or ()) if x)
            part.append(NAActuator(
                table="actuator_na", key=r["code"], code=r["code"], family="NA", weight_kg=_n(r["weight_kg"]),
                enclosure=enc_by_code.get(r["code"]), powers=tuple(powers.get((r["code"], ""), [])),
                options=options.get(r["code"], {}),
                sources={"torque": r["perf_source"], "mount": r["mount_source"] or ""},
                conflicted=conflicted("actuator_na", r["code"]), note=r["note"] or "", providers=prov("actuator_na"),
                torque_nm=r["torque_nm"], op_time_50hz_s=r["op_time_50hz_s"], op_time_60hz_s=r["op_time_60hz_s"],
                s4_pct=r["s4_pct"], flanges=flanges, stem_key_max_mm=r["stem_key_max_mm"],
                stem_square_max_mm=r["stem_square_max_mm"]))
        for r in self.typed("actuator_sa"):
            part.append(SAActuator(
                table="actuator_sa", key=f"{r['code']} {r['type']}", code=r["code"], family="SA",
                weight_kg=_n(r["weight_kg"]), enclosure=enc_by_code.get(r["code"]),
                powers=tuple(powers.get((r["code"], r["type"]), [])), options=options.get(r["code"], {}),
                sources={"torque": r["perf_source"], "mount": r["mount_source"] or ""},
                conflicted=conflicted("actuator_sa", f"{r['code']} {r['type']}", r["code"]), note=r["note"] or "",
                providers=prov("actuator_sa"), variant=r["type"], torque_nm=r["torque_nm"],
                op_time_50hz_s=r["op_time_50hz_s"], op_time_60hz_s=r["op_time_60hz_s"],
                flanges=tuple(r["flanges"] or ()), stem_key_max_mm=r["stem_key_max_mm"],
                stem_square_max_mm=r["stem_square_std_mm"],
                square_inserts_mm=tuple(float(x) for x in (r["stem_square_inserts_mm"] or ()))))

        bases: dict[str, list[MABase]] = {}
        for r in self.typed("actuator_ma_base"):
            bases.setdefault(r["model"], []).append(MABase(
                r["flange"], r["stem_key_max_mm"], r["stem_screw_max_mm"], r["base_max_torque_nm"],
                r["max_thrust_kn"], r["source"]))
        multi = []
        for r in self.typed("actuator_ma"):
            key = f"{r['model']} {r['motor_kw']:g}kW {r['hz']}Hz {r['rpm']:g}rpm"
            multi.append(MultiTurnActuator(
                table="actuator_ma", key=key, code=r["model"], family="MA", weight_kg=None,
                enclosure=enc_by_code.get(r["model"]), powers=tuple(powers.get((r["model"], ""), [])),
                options={}, sources={"torque": r["torque_source"],
                                     "mount": "; ".join(sorted({b.source for b in bases.get(r["model"], [])}))},
                conflicted=conflicted("actuator_ma", key, r["model"]), note=r["note"] or "",
                providers=prov("actuator_ma"), model=r["model"], motor_kw=r["motor_kw"], phase=r["phase"],
                hz=r["hz"], rpm=r["rpm"], max_torque_nm=r["max_torque_nm"], rated_torque_nm=r["rated_torque_nm"],
                bases=tuple(bases.get(r["model"], []))))

        providers = {(t, col): self.schema.provider(t, col) for t in self.schema.cols for col in self.schema.cols[t]}
        return Catalog(tuple(part), tuple(multi), tuple(conflicts), self.price_book(), providers)

    def _conflicts(self) -> list[Conflict]:
        out = []
        for r in self.typed("conflicts"):
            out.append(Conflict(r["table"], tuple(r["key"].split("|")), tuple(r["column"].split("|")),
                                r["value_a"] or "", r["source_a"] or "", r["value_b"] or "", r["source_b"] or "",
                                r["decide_by"] or "", r["status"] or "open", r["note"] or ""))
        return out

    def price_book(self) -> PriceBook | None:
        p = self.pricing_dir / f"ico_{self.price_year}.csv"
        if not p.exists():
            return None
        meta = json.loads((self.pricing_dir / f"ico_{self.price_year}.meta.json").read_text(encoding="utf-8"))
        entries = {}
        for r in read_csv(p):
            price = float(r["price_krw"]) if r["price_krw"] else None
            entries[(r["model"], r["option"])] = PriceEntry(price, r["status"])
        return PriceBook(meta["name"], meta["currency"], meta["valid_to"], meta["source_sha256"], entries)


def _s(v):
    return v if isinstance(v, str) and v else None


def _n(v):
    return v if known(v) else None


# ======================================================================
class InputError(Exception):
    pass


@dataclass
class LoadedProject:
    project: Project
    errors: list[str] = field(default_factory=list)
    common_power: PowerSupply | None = None
    tag_power: dict[tuple[str, int], PowerSupply | None] = field(default_factory=dict)

    def power_for(self, tag: ValveTag) -> PowerSupply | None:
        return self.tag_power.get((tag.sheet, tag.line)) or self.common_power


def _num(v, what, errs, where) -> float | None:
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return None
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        errs.append(f"[오류] {where}: {what} '{v}'를 숫자로 읽을 수 없다")
        return None


def _txt(v) -> str:
    return "" if v is None else " ".join(str(v).split())


# Rising/Rotating 칸. 양식-2는 두 칸을 한 칸에 'Y / N'(rising Y, rotating N)으로 적는다. 'N / Y'는 rotating stem이다.
_RISING = {"Y": True, "N": False, "RISING": True, "ROTATING": False, "Y/N": True, "N/Y": False}


def _rising(v, errs, where) -> bool | None:
    s = _txt(v).upper().replace(" ", "")
    if s == "":
        return None
    if s not in _RISING:
        errs.append(f"[오류] {where}: Rising/Rotating '{_txt(v)}'를 해석할 수 없다 (Y / N = rising, N / Y = rotating)")
        return None
    return _RISING[s]


class ProjectWorkbook:
    """프로젝트 워크북 읽기. 입력 시트(Project, Multi-turn, Part-turn)와 결정 열만 읽는다."""

    def __init__(self, path: Path):
        self.path = Path(path)

    def load(self) -> LoadedProject:
        import openpyxl
        wb = openpyxl.load_workbook(self.path, data_only=True)
        errs: list[str] = []
        kv = self._project_kv(wb, errs)
        hz = int(_num(kv.get("hz"), "주파수", errs, "Project") or 60)
        common_power = self._parse(PowerSupply.parse, kv.get("power"), errs, "Project 공통 전원")
        common_ex = self._parse(ExReq.parse, kv.get("ex"), errs, "Project 공통 방폭") or ExReq()
        common_ip = _txt(kv.get("ip")) or None
        amb = (_num(kv.get("ambient_min"), "최저 주위온도", errs, "Project"),
               _num(kv.get("ambient_max"), "최고 주위온도", errs, "Project"))
        tol = (_num(kv.get("time_tol"), "작동시간 허용범위", errs, "Project") or 20) / 100
        mt_pol = self._policy(kv, "mt", tol, errs)
        pt_pol = self._policy(kv, "pt", tol, errs)
        loaded = LoadedProject(Project(), errs, common_power)
        tags: list[ValveTag] = []
        if W.SHEET_MT in wb.sheetnames:
            tags += self._rows(wb[W.SHEET_MT], W.MT_COLUMNS, "MT", common_ex, common_ip, amb, loaded, errs)
        if W.SHEET_PT in wb.sheetnames:
            tags += self._rows(wb[W.SHEET_PT], W.PT_COLUMNS, "PT", common_ex, common_ip, amb, loaded, errs)
        loaded.project = Project(customer=_txt(kv.get("customer")), attn=_txt(kv.get("attn")),
                                 subject=_txt(kv.get("subject")), quote_ref=_txt(kv.get("quote_ref")),
                                 date=_txt(kv.get("date")), hz=hz, policy_multi=mt_pol, policy_part=pt_pol,
                                 tags=tuple(tags))
        return loaded

    # ------------------------------------------------------------------
    @staticmethod
    def _parse(fn, v, errs, where):
        try:
            return fn(v)
        except ValueError as e:
            errs.append(f"[오류] {where}: {e}")
            return None

    @staticmethod
    def _project_kv(wb, errs) -> dict:
        if W.SHEET_PROJECT not in wb.sheetnames:
            errs.append(f"[오류] '{W.SHEET_PROJECT}' 시트가 없다")
            return {}
        names = {label: key for label, key, _d, _h in W.PROJECT_FIELDS}
        kv = {}
        for row in wb[W.SHEET_PROJECT].iter_rows(min_row=1, values_only=True):
            if row and row[0] in names:
                kv[names[row[0]]] = row[1] if len(row) > 1 else None
        return kv

    @staticmethod
    def _policy(kv, prefix, tol, errs) -> SizingPolicy:
        """프리셋으로 정한 상수에 부족 허용오차를 얹는다. 허용오차는 프리셋과 상관없이 Project 칸에서만 온다."""
        pol = ProjectWorkbook._preset(kv, prefix, tol, errs)
        what = ("Multi-turn" if prefix == "mt" else "Part-turn") + " 부족 허용오차"
        short = _num(kv.get(f"{prefix}_shortfall_tol"), what, errs, "Project")
        if not short:
            return pol
        if not 0 < short <= W.SHORTFALL_TOL_MAX_PCT:
            errs.append(f"[오류] Project: {what} {short:g}%는 0~{W.SHORTFALL_TOL_MAX_PCT:g}% 밖이다")
            return pol
        return replace(pol, shortfall_tol=short / 100)

    @staticmethod
    def _preset(kv, prefix, tol, errs) -> SizingPolicy:
        preset = _txt(kv.get(f"{prefix}_preset")) or "미지정"
        if preset == "미지정":
            return SizingPolicy(op_time_tol=tol)
        if preset == "NOAH MOV 관행" and prefix == "mt":
            return replace(POLICY_NOAH_MOV, op_time_tol=tol)
        if preset == "직접 입력":
            sf = _num(kv.get(f"{prefix}_sf"), "SF", errs, "Project")
            margin = (_num(kv.get(f"{prefix}_margin"), "토크 마진", errs, "Project") or 0) / 100
            step = _num(kv.get(f"{prefix}_step"), "설정 토크 단위", errs, "Project")
            tm = (_num(kv.get(f"{prefix}_time_margin"), "작동시간 여유", errs, "Project") or 0) / 100
            return SizingPolicy(name="직접 입력", sf=sf, torque_margin=margin,
                                setting_step=(step / 100 if step else None), op_time_tol=tol, op_time_margin=tm)
        errs.append(f"[오류] Project: 사이징 상수 '{preset}'를 모른다")
        return POLICY_UNSPECIFIED

    def _rows(self, ws, columns, kind, common_ex, common_ip, amb, loaded, errs) -> list[ValveTag]:
        header = [(_txt(c.value)) for c in ws[1]]
        want = [h for h, _ in columns]
        missing = [h for h in want if h not in header]
        if missing:
            errs.append(f"[오류] '{ws.title}' 시트 머리글에 없는 열: {missing}")
            return []
        idx = {key: header.index(h) for h, key in columns}
        tags = []
        for r in range(2, ws.max_row + 1):
            vals = [c.value for c in ws[r]]
            get = lambda k: vals[idx[k]] if idx[k] < len(vals) else None
            if all(get(k) in (None, "") for _, k in columns):
                continue
            where = f"{ws.title} {r}행"
            # 오류가 있어도 태그는 남기고, 결과에 오류를 함께 적는다
            tag = self._tag(kind, get, r, ws.title, common_ex, common_ip, amb, errs, where, loaded)
            if tag is not None:
                tags.append(tag)
        return tags

    def _tag(self, kind, get, r, sheet, common_ex, common_ip, amb, errs, where, loaded) -> ValveTag | None:
        tagno = _txt(get("tag")) or f"{sheet} {r}행"
        vtype = _txt(get("type"))
        motion = motion_for(vtype)
        if motion is None:
            errs.append(f"[오류] {where}: 밸브 Type '{vtype}'에서 part-turn·multi-turn을 정할 수 없다")
            return None
        expect = "MT" if motion.name == "MULTI_TURN" else "PT"
        if expect != kind:
            errs.append(f"[오류] {where}: {vtype}는 {motion.value} 밸브인데 '{sheet}' 시트에 있다")
        mode = self._parse(parse_mode, get("mode"), errs, where) or "ON-OFF"
        op = self._parse(OpTimeReq.parse, get("op_time"), errs, where) or OpTimeReq("none")
        pw = self._parse(PowerSupply.parse, get("power"), errs, where)
        loaded.tag_power[(sheet, r)] = pw
        ex_txt = get("ex")
        ex = self._parse(ExReq.parse, ex_txt, errs, where) if _txt(ex_txt) else common_ex
        qty = int(_num(get("qty"), "Q'ty", errs, where) or 1)
        decision = Decision(_txt(get("selected")) or None, _num(get("final_price"), "Final Unit Price", errs, where))
        if kind == "MT":
            tq = _num(get("torque_kgm"), "Torque", errs, where)
            thr = _num(get("thrust_kgf"), "Thrust", errs, where)
            stem = Stem(drive="THREAD", size_mm=_num(get("stem_dia"), "Stem Dia", errs, where),
                        threads=_txt(get("threads")) or None, pitch_mm=_num(get("pitch"), "PITCH", errs, where),
                        starts=int(_num(get("start"), "Start", errs, where) or 1),
                        rising=_rising(get("rising"), errs, where))
            valve = Valve(vtype, motion, _txt(get("size")), _txt(get("class")), _txt(get("flange")) or None, stem,
                          _num(get("lift"), "Lift", errs, where), _num(get("turns"), "Turns", errs, where))
            mast = _num(get("mast_kgm"), "MAST", errs, where)
            req = Requirement(Torque.from_kgm(tq) if tq is not None else None,
                              Thrust.from_kgf(thr) if thr else None, op, mode, pw, common_ip, ex, amb[0], amb[1],
                              parse_control(get("control")), "NONE", Torque.from_kgm(mast) if mast else None)
        else:
            tq_nm = _num(get("torque_nm"), "Torque (N.m)", errs, where)
            tq_kgm = _num(get("torque_kgm"), "Torque (kg.m)", errs, where)
            if tq_nm is not None and tq_kgm is not None:
                errs.append(f"[오류] {where}: Torque를 N.m와 kg.m 둘 다 적었다. 하나만 적는다")
            torque = Torque(tq_nm) if tq_nm is not None else (Torque.from_kgm(tq_kgm) if tq_kgm is not None else None)
            st = _txt(get("stem_type")).upper() or None
            stem = Stem(drive=st, size_mm=_num(get("stem_mm"), "Stem Size", errs, where))
            angle = _num(get("angle"), "Angle", errs, where) or 90.0
            valve = Valve(vtype, motion, _txt(get("size")), _txt(get("class")), _txt(get("flange")) or None, stem,
                          angle_deg=angle)
            fail = self._parse(parse_fail_action, get("fail"), errs, where) or "NONE"
            mast = _num(get("mast_nm"), "MAST", errs, where)
            req = Requirement(torque, None, op, mode, pw, _txt(get("ip")) or common_ip, ex, amb[0], amb[1],
                              parse_control(get("control")), fail, Torque(mast) if mast else None)
        if req.torque is None:
            errs.append(f"[오류] {where}: 요구 토크가 없다")
        return ValveTag(r, sheet, tagno, qty, valve, req, decision, _txt(get("remark")))
