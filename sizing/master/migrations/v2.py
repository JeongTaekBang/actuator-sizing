"""원본 v1 → v2 옮기기 — 값을 하나도 잃지 않는다 (docs/DESIGN.md "원본 v2").

`translate(v1) → (v2, ledger)`
- v1 = {시트: [행]}: reader가 읽은 값(빈 칸 None · N/A는 NA · 목록은 튜플)이나 불러온 기록의 JSON 꼴("N/A" 글자 · 목록).
- v2 = {"sizing": {시트: [행]}, "configuration": {시트: [행]}}. 행은 v2 정의(sizing/master/schema.py)의 열을 모두 갖는다.
- 장부(Ledger)는 v1에서 값이 있는 칸마다 처분 하나를 적는다. 처분: 옮김 · 합침 · 계산으로 대체(같은지 확인) ·
  구조상 N/A(N/A인지 확인) · 규칙으로(데이터 규칙 행이 된다). 칸 하나라도 처분이 없거나 둘이면 멈춘다.
- 합칠 값이 서로 다르면(같은 모델의 베이스 출처, 같은 계열의 전원 격자 …) MigrationError로 멈춘다 — 버리지 않는다.

v1 → v2:
- Actuators(크기) + Couplings(베이스) + ManualHandwheels(핸들) + PowerSupplies(전원) + OptionAvailability의 EXP
  → Actuators(모델 = 크기 + 출력 플랜지) 한 행.
- Options + OptionAvailability → Options(available_for · not_for · condition).
- PowerSupplies.option(HV600) → OptionRules "supply=option". 코드에 있던 Modulating → PCU, Explosionproof → EXP도
  OptionRules 행이 된다(v1 칸이 아니어서 장부 밖, `added`에 적는다).
- ActuatorSpeeds.torque_source → source, Gearboxes.input_shaft → input_shaft_mm(숫자). Combinations는 비어 있어야 한다.
- Conflicts의 시트 · 열 · 행 키를 새 이름으로 다시 쓴다.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from typing import Any

from sizing.domain.values import NA
from sizing.master import schema as v2
from sizing.master.migrations import schema_v1 as v1s
from sizing.master.schema import NOT_APPLICABLE, Sheet

Row = dict[str, Any]
MOVED, MERGED, DERIVED, STRUCTURAL, RULE = "옮김", "합침", "계산으로 대체", "구조상 N/A", "규칙으로"


class MigrationError(ValueError):
    """v1 값을 v2에 잃지 않고 옮길 수 없다 — 원본을 먼저 고친다."""


def _blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def _na(v: Any) -> bool:
    return v is NA or (isinstance(v, str) and v.strip().upper() == NOT_APPLICABLE)


def _txt(v: Any) -> str:
    """키 · 목록에 쓰는 글자: 500.0 → '500'."""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _items(v: Any) -> list[str]:
    if _blank(v) or _na(v):
        return []
    if isinstance(v, (list, tuple)):
        return [str(x) for x in v]
    return [p.strip() for p in str(v).split("|") if p.strip()]


def _join(values: list[Any]) -> Any:
    """같아야 하는 출처 · 메모를 합친다: 값이 하나면 그 값, 여럿이면 '; '로 (순서 유지, 겹침 없이)."""
    seen: list[str] = []
    for v in values:
        if not _blank(v) and str(v) not in seen:
            seen.append(str(v))
    return None if not seen else seen[0] if len(seen) == 1 else "; ".join(seen)


def _row_key(sheet: Sheet, row: Row) -> str:
    return "|".join(_txt(row.get(k)) for k in sheet.key)


def _empty(sheet: Sheet) -> Row:
    return {k: None for k in sheet.keys}


@dataclass
class Ledger:
    """v1 칸마다 처분. entries: (시트, 행 키, 열, 처분, 간 곳)."""

    entries: list[tuple[str, str, str, str, str]] = field(default_factory=list)
    added: list[str] = field(default_factory=list)  # v1 칸이 아닌데 v2에 생긴 것 (예: 코드 규칙 → OptionRules)

    def put(self, sheet: Sheet, row: Row, column: str, disposition: str, target: str) -> None:
        v = row.get(column)
        if _blank(v):
            return
        self.entries.append((sheet.name, _row_key(sheet, row), column, disposition, target))

    def row(self, sheet: Sheet, row: Row, plan: dict[str, tuple[str, str]]) -> None:
        """한 행의 모든 칸 — plan에 없는 열이 값이 있으면 멈춘다."""
        for c in sheet.keys:
            if _blank(row.get(c)):
                continue
            if c not in plan:
                raise MigrationError(f"{sheet.name} {_row_key(sheet, row)} {c}: 옮길 곳이 정해지지 않았다")
            self.put(sheet, row, c, *plan[c])

    def counts(self) -> Counter:
        return Counter(e[3] for e in self.entries)

    def verify(self, v1: dict[str, list[Row]]) -> None:
        """v1에서 값이 있는 칸이 모두 한 번씩 처분됐는지 본다."""
        want = Counter((s.name, _row_key(s, r), c) for s in v1s.CONFIGURATION.sheets for r in v1.get(s.name, [])
                       for c in s.keys if not _blank(r.get(c)))
        got = Counter((e[0], e[1], e[2]) for e in self.entries)
        missing, twice = want - got, got - want
        if missing or twice:
            raise MigrationError(f"장부가 맞지 않는다 — 처분 없음 {sorted(missing)[:5]} · 두 번 {sorted(twice)[:5]}")


# ── 시트별 ────────────────────────────────────────────────────────

def _copy(led: Ledger, src: Sheet, dst: Sheet, rows: list[Row], renames: dict[str, str] | None = None) -> list[Row]:
    """열 이름만 바뀌는 시트를 그대로 옮긴다."""
    renames = renames or {}
    out = []
    for r in rows:
        new = _empty(dst)
        for c in src.keys:
            target = renames.get(c, c)
            if target not in dst.keys:
                if not _blank(r.get(c)):
                    raise MigrationError(f"{src.name} {c}: v2에 갈 열이 없다")
                continue
            new[target] = r.get(c)
            led.put(src, r, c, MOVED, f"{dst.name}.{target}")
        out.append(new)
    return out


def _gearboxes(led: Ledger, rows: list[Row]) -> list[Row]:
    out = []
    for r in rows:
        shaft = r.get("input_shaft")
        if not _blank(shaft) and not _na(shaft):
            try:
                float(str(shaft))
            except ValueError as err:
                raise MigrationError(f"Gearboxes {r['gearbox']} input_shaft {shaft!r}: 숫자(지름 mm)로 옮길 수 없다") from err
    renamed = _copy(led, v1s.GEARBOXES, v2.GEARBOXES, rows, {"input_shaft": "input_shaft_mm"})
    for new in renamed:
        shaft = new["input_shaft_mm"]
        if not _blank(shaft) and not _na(shaft):
            new["input_shaft_mm"] = float(str(shaft))
    return renamed


def _supply(led: Ledger, rows: list[Row]) -> tuple[dict[str, Row], dict[str, str]]:
    """PowerSupplies → 계열마다 전원 목록 (상 · 주파수 · 표준 전압 · 옵션 전압)과 옵션 전압의 옵션.

    목록으로 옮기려면 격자가 온전해야 한다: 모든 전압이 모든 상 · 주파수에 있고, 같은 전압은 가능 여부가 같다."""
    by_range: dict[str, list[Row]] = defaultdict(list)
    for r in rows:
        by_range[r["range"]].append(r)
    out: dict[str, Row] = {}
    options: dict[str, str] = {}
    sheet = v1s.POWER_SUPPLIES
    for rng, rs in by_range.items():
        phases = sorted({_txt(r["phase"]) for r in rs})
        freqs = sorted({_txt(r["frequency_hz"]) for r in rs})
        avail: dict[str, set] = defaultdict(set)
        for r in rs:
            avail[_txt(r["voltage_v"])].add(r["availability"])
        grid = {(_txt(r["voltage_v"]), _txt(r["phase"]), _txt(r["frequency_hz"])) for r in rs}
        full = {(v, p, f) for v in avail for p in phases for f in freqs}
        if grid != full or len(grid) != len(rs) or any(len(a) != 1 for a in avail.values()):
            raise MigrationError(f"PowerSupplies {rng}: 전압 × 상 × 주파수 격자가 온전하지 않다 — 목록으로 옮길 수 없다")
        kinds = {v: next(iter(a)) for v, a in avail.items()}
        if any(k not in ("표준", "옵션") for k in kinds.values()):
            raise MigrationError(f"PowerSupplies {rng}: 가능 여부 '표준' · '옵션'만 목록으로 옮긴다 (불가 N은 목록에 없으면 된다)")
        opt = {r.get("option") for r in rs if r["availability"] == "옵션" and not (_blank(r.get("option")) or _na(r.get("option")))}
        if len(opt) > 1:
            raise MigrationError(f"PowerSupplies {rng}: 옵션 전압의 옵션이 여럿이다 {opt}")
        by_num = (lambda v: float(v))
        out[rng] = {
            "phases": tuple(phases), "frequencies": tuple(freqs),
            "volts_std": tuple(sorted((v for v, k in kinds.items() if k == "표준"), key=by_num)),
            "volts_option": tuple(sorted((v for v, k in kinds.items() if k == "옵션"), key=by_num)),
            "supply_source": _join([r.get("source") for r in rs]),
            "note": _join([r.get("note") for r in rs]),
        }
        if opt:
            options[rng] = next(iter(opt))
        for r in rs:
            target = f"Actuators[{rng}*]"
            led.row(sheet, r, {
                "range": (MERGED, f"{target}.range"), "voltage_v": (MERGED, f"{target}.volts_std · volts_option"),
                "phase": (MERGED, f"{target}.phases"), "frequency_hz": (MERGED, f"{target}.frequencies"),
                "availability": (MERGED, f"{target}.volts_std · volts_option"),
                "option": (RULE, "OptionRules supply=option") if r["availability"] == "옵션" else (STRUCTURAL, "-"),
                "source": (MERGED, f"{target}.supply_source"), "note": (MERGED, f"{target}.note"),
            })
            if r["availability"] == "표준" and not (_blank(r.get("option")) or _na(r.get("option"))):
                raise MigrationError(f"PowerSupplies {_row_key(sheet, r)}: 표준 전원에 옵션이 적혀 있다")
    return out, options


def _actuators(led: Ledger, v1: dict[str, list[Row]], supply: dict[str, Row]) -> list[Row]:
    """크기 · 베이스 · 핸들 · 전원 · 방폭 → 모델(크기 + 출력 플랜지) 행."""
    sizes = {r["size"]: r for r in v1.get("Actuators", [])}
    bases: dict[tuple[str, str], dict[str, Row]] = defaultdict(dict)
    for c in v1.get("Couplings", []):
        if c["owner"] not in sizes:
            raise MigrationError(f"Couplings {c['coupling']}: 붙는 곳 {c['owner']}이 Actuators 크기가 아니다 — 모델로 옮길 수 없다")
        kind = c["coupling_type"]
        if kind in bases[(c["owner"], c["flange"])]:
            raise MigrationError(f"Couplings {c['coupling']}: 같은 모델에 {kind} 베이스가 둘이다")
        bases[(c["owner"], c["flange"])][kind] = c
    wheels: dict[str, dict[str, Row]] = defaultdict(dict)
    for h in v1.get("ManualHandwheels", []):
        if h["size"] not in sizes:
            raise MigrationError(f"ManualHandwheels {h['size']}: Actuators 크기가 아니다")
        wheels[h["size"]][h["hw_type"]] = h
    exp = {r["size"]: r for r in v1.get("OptionAvailability", []) if r["option"] == "EXP"}
    top_source = _join([h.get("source") for w in wheels.values() for t, h in w.items() if t == "top"])

    out: list[Row] = []
    for size, a in sizes.items():
        flanges = list(_items(a.get("flanges")))
        if sorted(flanges) != sorted(f for (s, f) in bases if s == size):
            raise MigrationError(f"Actuators {size}: 출력 플랜지 {flanges}와 베이스 플랜지가 다르다")
        targets = " · ".join(f"Actuators[{size}|{f}]" for f in flanges)
        notes = [a.get("note")]
        base_sources = [a.get("mount_source")]
        for f in flanges:
            for kind, c in bases[(size, f)].items():
                base_sources.append(c.get("source"))
        for kind in ("side", "top"):
            if kind in wheels.get(size, {}):
                notes.append(wheels[size][kind].get("note"))
        rng_supply = supply.get(a.get("range") or "", {})
        notes.append(rng_supply.get("note"))
        for f in flanges:
            t, k = bases[(size, f)].get("thrust"), bases[(size, f)].get("non-thrust")
            row = _empty(v2.ACTUATORS)
            row.update(size=size, flange=f, range=a.get("range"), duty_rating=a.get("duty_rating"), ip=a.get("enclosure_std"),
                       ambient_min_c=a.get("ambient_min_c"), ambient_max_c=a.get("ambient_max_c"), weight_kg=a.get("weight_kg"),
                       spec_source=a.get("spec_source"), base_source=_join(base_sources))
            if t:
                row.update(thrust_max_kn=t.get("max_thrust_kn"), thrust_stem_max_mm=t.get("max_dim_mm"),
                           thrust_stem_min_mm=t.get("min_dim_mm"), thrust_max_torque_nm=t.get("max_torque_nm"))
                notes.append(f"Thrust 베이스: {t['note']}" if t.get("note") else None)
            if k:
                row.update(key_bore_max_mm=k.get("max_dim_mm"), key_bore_min_mm=k.get("min_dim_mm"),
                           key_max_torque_nm=k.get("max_torque_nm"))
                notes.append(f"Key 베이스: {k['note']}" if k.get("note") else None)
            w = wheels.get(size, {})
            for kind in ("side", "top"):
                h = w.get(kind)
                if h:
                    row[f"hw_{kind}_ratio"], row[f"hw_{kind}_diameter_mm"] = h.get("ratio"), h.get("diameter_mm")
                    row[f"hw_{kind}_source"] = h.get("source")
                    if h.get("standard") == "Y":
                        row["hw_standard"] = kind
                else:  # v1은 있는 핸들만 행으로 적었다 — 행이 없으면 그 핸들이 없다(예: "MA01·02만 탑 핸들")
                    row[f"hw_{kind}_ratio"] = row[f"hw_{kind}_diameter_mm"] = NA
                    row[f"hw_{kind}_source"] = top_source if kind == "top" else None
            row.update({k2: v for k2, v in rng_supply.items() if k2 != "note"})
            e = exp.get(size)
            if e:
                row["exp"], row["exp_source"] = e.get("available"), e.get("source")
            row["note"] = _join(notes)
            out.append(row)
        if not flanges:
            raise MigrationError(f"Actuators {size}: 출력 플랜지가 없어 모델 행을 만들 수 없다")
        led.row(v1s.ACTUATORS, a, {
            "size": (MOVED, f"{targets}.size"), "range": (MOVED, f"{targets}.range"),
            "flanges": (DERIVED, f"{targets}.flange (모델 행)"), "mount_source": (MERGED, f"{targets}.base_source"),
            "duty_rating": (MOVED, f"{targets}.duty_rating"), "enclosure_std": (MOVED, f"{targets}.ip"),
            "ambient_min_c": (MOVED, f"{targets}.ambient_min_c"), "ambient_max_c": (MOVED, f"{targets}.ambient_max_c"),
            "weight_kg": (MOVED, f"{targets}.weight_kg"), "spec_source": (MOVED, f"{targets}.spec_source"),
            "note": (MERGED, f"{targets}.note"),
        })
    for (size, f), kinds in bases.items():
        target = f"Actuators[{size}|{f}]"
        for kind, c in kinds.items():
            prefix = "thrust" if kind == "thrust" else "key"
            name = f"{size} {f} {'THRUST' if kind == 'thrust' else 'NON-THRUST'}"
            if c["coupling"] != name:
                raise MigrationError(f"Couplings {c['coupling']}: 이름이 '{name}'이 아니다 — 이름을 계산으로 대신할 수 없다")
            screw = "Screw" if kind == "thrust" else "Key"
            if not _blank(c.get("key_or_thread")) and c.get("key_or_thread") != screw:
                raise MigrationError(f"Couplings {name}: 키 · 나사가 {screw}가 아니다")
            if kind != "thrust" and not (_blank(c.get("max_thrust_kn")) or _na(c.get("max_thrust_kn"))):
                raise MigrationError(f"Couplings {name}: non-thrust 베이스에 추력이 있다")
            dims = ("stem_max_mm", "stem_min_mm") if kind == "thrust" else ("bore_max_mm", "bore_min_mm")
            led.row(v1s.COUPLINGS, c, {
                "coupling": (DERIVED, f"{target} 이름 = 크기 + 플랜지 + 형식"), "owner": (MOVED, f"{target}.size"),
                "flange": (MOVED, f"{target}.flange"), "coupling_type": (DERIVED, f"{target}.{prefix}_* 열 묶음"),
                "max_dim_mm": (MOVED, f"{target}.{prefix}_{dims[0]}"), "min_dim_mm": (MOVED, f"{target}.{prefix}_{dims[1]}"),
                "key_or_thread": (DERIVED, f"{target} {prefix} 베이스 = {screw}"),
                "max_torque_nm": (MOVED, f"{target}.{prefix}_max_torque_nm"),
                "max_thrust_kn": (MOVED, f"{target}.thrust_max_kn") if kind == "thrust" else (STRUCTURAL, f"{target} key 베이스"),
                "source": (MERGED, f"{target}.base_source"), "note": (MERGED, f"{target}.note"),
            })
    for size, w in wheels.items():
        for kind, h in w.items():
            target = f"Actuators[{size}*]"
            led.row(v1s.MANUAL_HANDWHEELS, h, {
                "size": (MOVED, f"{target}.size"), "hw_type": (DERIVED, f"{target}.hw_{kind}_* 열 묶음"),
                "standard": (MERGED, f"{target}.hw_standard"), "ratio": (MOVED, f"{target}.hw_{kind}_ratio"),
                "diameter_mm": (MOVED, f"{target}.hw_{kind}_diameter_mm"), "source": (MOVED, f"{target}.hw_{kind}_source"),
                "note": (MERGED, f"{target}.note"),
            })
    return out


def _options(led: Ledger, v1: dict[str, list[Row]]) -> list[Row]:
    """Options + OptionAvailability → Options(available_for · not_for · condition). 계열의 모든 크기가 Y면 계열 이름으로."""
    sizes = {r["size"]: r.get("range") for r in v1.get("Actuators", [])}
    by_range: dict[str, set] = defaultdict(set)
    for s, rng in sizes.items():
        by_range[rng].add(s)
    avail: dict[str, list[Row]] = defaultdict(list)
    for r in v1.get("OptionAvailability", []):
        avail[r["option"]].append(r)
    out = []
    for o in v1.get("Options", []):
        code = o["option"]
        rows = avail.pop(code, [])
        if any(r.get("available") not in ("Y", "N") for r in rows):
            raise MigrationError(f"OptionAvailability {code}: 가능 여부가 비었거나 N/A다 — 크기별 미확인은 v2에서 목록 밖(미확인)이다")
        ys = {r["size"] for r in rows if r["available"] == "Y"}
        ns = sorted(r["size"] for r in rows if r["available"] == "N")
        available, covered = [], set()
        for rng, members in sorted(by_range.items()):
            if members and members <= ys:
                available.append(rng)
                covered |= members
        available += sorted(ys - covered)
        conds = {r.get("condition") for r in rows if not _blank(r.get("condition"))}
        if len(conds) > 1:
            raise MigrationError(f"OptionAvailability {code}: 크기마다 조건이 다르다 {conds}")
        new = _empty(v2.OPTIONS)
        new.update(option=code, group=o.get("group"), name_ko=o.get("name_ko"), description=o.get("description"),
                   # 크기별 행이 있는데 N이 없으면 '쓸 수 없는 크기'는 없다(N/A = 해당 없음). 행이 없으면 미확인(빈 칸)
                   available_for=tuple(available) or None, not_for=tuple(ns) or (NA if rows else None),
                   condition=next(iter(conds)) if conds else None,
                   source=_join([o.get("source")] + [r.get("source") for r in rows]),
                   note=_join([o.get("note")] + [r.get("note") for r in rows]))
        out.append(new)
        led.row(v1s.OPTIONS, o, {c: (MOVED, f"Options.{c}") for c in ("option", "group", "name_ko", "description", "source", "note")})
        for r in rows:
            extra = " · Actuators.exp" if code == "EXP" else ""
            led.row(v1s.OPTION_AVAILABILITY, r, {
                "size": (MERGED, f"Options[{code}].available_for{extra}"), "option": (MERGED, f"Options[{code}]"),
                "available": (MERGED, f"Options[{code}].available_for · not_for{extra}"),
                "condition": (MERGED, f"Options[{code}].condition"), "source": (MERGED, f"Options[{code}].source{extra}"),
                "note": (MERGED, f"Options[{code}].note"),
            })
    if avail:
        raise MigrationError(f"OptionAvailability: Options에 없는 옵션 {sorted(avail)}")
    return out


def _rules(led: Ledger, v1: dict[str, list[Row]], supply_options: dict[str, str]) -> list[Row]:
    """옵션을 붙이는 규칙 — PowerSupplies.option과, 코드(Requirement.required_option_codes)에 있던 규칙 둘."""
    options = {o["option"]: o for o in v1.get("Options", [])}
    out = []

    def add(rule: str, when: str, option: str, reason: str, src: Any) -> None:
        row = _empty(v2.OPTION_RULES)
        row.update(rule=rule, when=when, option=option, reason=reason, source=src)
        out.append(row)

    if "PCU" in options:
        add("R1", "duty=Modulating", "PCU", "모듈레이팅 듀티는 비례제어(PCU)로 돈다", options["PCU"].get("source"))
        led.added.append("OptionRules R1 duty=Modulating → PCU (코드 Requirement.required_option_codes에서)")
    if "EXP" in options:
        add("R2", "enclosure=Explosionproof", "EXP", "방폭 외함 요구", options["EXP"].get("source"))
        led.added.append("OptionRules R2 enclosure=Explosionproof → EXP (코드 Requirement.required_option_codes에서)")
    for n, opt in enumerate(sorted(set(supply_options.values())), start=3):
        src = _join([r.get("source") for r in v1.get("PowerSupplies", []) if r.get("option") == opt])
        add(f"R{n}", "supply=option", opt, "옵션 전압 (Actuators.volts_option)", src)
    return out


def _exclusions(led: Ledger, rows: list[Row]) -> list[Row]:
    out = []
    for r in rows:
        parts = []
        for col in ("when", "then_not"):
            text = str(r.get(col) or "")
            kind, _, value = text.partition("=")
            if kind.strip() != "option" or not value.strip():
                raise MigrationError(f"Exclusions {r['rule']}: '{text}' — v2는 옵션끼리 배제만 적는다 (option=X)")
            parts.append(value.strip())
        new = _empty(v2.EXCLUSIONS)
        new.update(rule=r["rule"], option=parts[0], excludes=parts[1], reason=r.get("reason"), source=r.get("source"),
                   note=r.get("note"))
        out.append(new)
        led.row(v1s.EXCLUSIONS, r, {"rule": (MOVED, "Exclusions.rule"), "when": (MOVED, "Exclusions.option"),
                                    "then_not": (MOVED, "Exclusions.excludes"), "reason": (MOVED, "Exclusions.reason"),
                                    "source": (MOVED, "Exclusions.source"), "note": (MOVED, "Exclusions.note")})
    return out


KEEP_SHEETS = {"ActuatorRanges", "ActuatorSpeeds", "Gearboxes", "Flanges", "Sources", "Conflicts"}


def _conflicts(led: Ledger, rows: list[Row]) -> list[Row]:
    """충돌이 가리키는 시트 · 열 · 행 키를 v2 이름으로. 옮길 곳이 없으면 멈춘다."""
    out = []
    for r in rows:
        new = _empty(v2.CONFLICTS)
        new.update({k: r.get(k) for k in v2.CONFLICTS.keys if k in r})
        sheet, column, rk = r["sheet"], r["column"], str(r["row_key"])
        if sheet in KEEP_SHEETS:
            if sheet == "ActuatorSpeeds" and column == "torque_source":
                new["column"] = "source"
            if sheet == "Gearboxes" and column == "input_shaft":
                new["column"] = "input_shaft_mm"
        elif sheet == "Actuators":
            if column not in v2.ACTUATORS.keys:
                column = {"enclosure_std": "ip", "mount_source": "base_source"}.get(column, column)
                if column not in v2.ACTUATORS.keys:
                    raise MigrationError(f"Conflicts Actuators {r['column']}: v2 열이 없다")
                new["column"] = column
            new["row_key"] = rk if rk == "*" else f"{rk}|*"
        elif sheet == "PowerSupplies" and column == "availability":
            rng = rk.split("|")[0]
            new.update(sheet="Actuators", row_key=f"{rng}*" if rng != "*" else "*", column="volts_option")
        else:
            raise MigrationError(f"Conflicts {sheet} {rk} {column}: v2로 옮길 규칙이 없다 — 손으로 정한다")
        out.append(new)
        led.row(v1s.CONFLICTS, r, {c: (MOVED, f"Conflicts.{c}") for c in v1s.CONFLICTS.keys})
    return out


def translate(v1: dict[str, list[Row]]) -> tuple[dict[str, dict[str, list[Row]]], Ledger]:
    """v1 표 → v2 표(sizing · configuration)와 장부. 값을 하나라도 잃으면 MigrationError."""
    if v1.get("Combinations"):
        raise MigrationError("Combinations에 행이 있다 — v2는 짝을 계산하고, 예외 표는 아직 없다 (손으로 정한다)")
    led = Ledger()
    supply, supply_options = _supply(led, v1.get("PowerSupplies", []))
    sizing = {
        "ActuatorRanges": _copy(led, v1s.ACTUATOR_RANGES, v2.ACTUATOR_RANGES, v1.get("ActuatorRanges", [])),
        "Actuators": _actuators(led, v1, supply),
        "ActuatorSpeeds": _copy(led, v1s.ACTUATOR_SPEEDS, v2.ACTUATOR_SPEEDS, v1.get("ActuatorSpeeds", []),
                                {"torque_source": "source"}),
        "Gearboxes": _gearboxes(led, v1.get("Gearboxes", [])),
        "Flanges": _copy(led, v1s.FLANGES, v2.FLANGES, v1.get("Flanges", [])),
        "Sources": _copy(led, v1s.SOURCES, v2.SOURCES, v1.get("Sources", [])),
        "Conflicts": _conflicts(led, v1.get("Conflicts", [])),
    }
    configuration = {
        "Options": _options(led, v1),
        "OptionRules": _rules(led, v1, supply_options),
        "Exclusions": _exclusions(led, v1.get("Exclusions", [])),
    }
    led.verify(v1)
    return {"sizing": sizing, "configuration": configuration}, led
