"""원본 v2 → 엔진이 받는 표 (binding).

엔진(sizing/domain)은 원본 파일 형식을 모른다(CLAUDE.md 층 ④). 이 모듈이 세 파일의 행을 엔진이 받는 꼴로 바꾼다.
지금(P2)은 엔진이 v1 시트 꼴(Couplings · ManualHandwheels · PowerSupplies · OptionAvailability …)을 받으므로
`engine_tables`가 v2 모델 행을 그 꼴로 다시 펼친다 — 엔진 결과가 v1과 한 칸도 다르지 않게(tools/engine_snapshot.py).
엔진을 객체(액추에이터 모델 · 기어박스)로 바꾸는 단계(P4)에서 이 펼침은 객체 만들기로 바뀐다.
"""

from __future__ import annotations

from typing import Any

from sizing.domain.values import NA, known

Row = dict[str, Any]
Tables = dict[str, list[Row]]


def _num(v: Any) -> Any:
    """목록 칸의 전압 '380' → 380.0 (엔진의 전원 비교는 숫자)."""
    return float(v)


def _actuators(models: list[Row]) -> list[Row]:
    """모델 행 → 크기 행 (출력 플랜지는 모델 행들의 플랜지 목록)."""
    out: dict[str, Row] = {}
    for m in models:
        a = out.get(m["size"])
        if a is None:
            out[m["size"]] = {"size": m["size"], "range": m["range"], "flanges": (m["flange"],), "mount_source": m["base_source"],
                              "duty_rating": m["duty_rating"], "enclosure_std": m["ip"], "ambient_min_c": m["ambient_min_c"],
                              "ambient_max_c": m["ambient_max_c"], "weight_kg": m["weight_kg"], "spec_source": m["spec_source"],
                              "note": m["note"]}
        else:
            a["flanges"] = a["flanges"] + (m["flange"],)
    return list(out.values())


def _couplings(models: list[Row]) -> list[Row]:
    out = []
    for m in models:
        size, flange = m["size"], m["flange"]
        out.append({"coupling": f"{size} {flange} THRUST", "owner": size, "flange": flange, "coupling_type": "thrust",
                    "max_dim_mm": m["thrust_stem_max_mm"], "min_dim_mm": m["thrust_stem_min_mm"], "key_or_thread": "Screw",
                    "max_torque_nm": m["thrust_max_torque_nm"], "max_thrust_kn": m["thrust_max_kn"], "source": m["base_source"],
                    "note": None})
        out.append({"coupling": f"{size} {flange} NON-THRUST", "owner": size, "flange": flange, "coupling_type": "non-thrust",
                    "max_dim_mm": m["key_bore_max_mm"], "min_dim_mm": m["key_bore_min_mm"], "key_or_thread": "Key",
                    "max_torque_nm": m["key_max_torque_nm"], "max_thrust_kn": NA, "source": m["base_source"], "note": None})
    return out


def _handwheels(models: list[Row]) -> list[Row]:
    out, seen = [], set()
    for m in models:
        if m["size"] in seen:
            continue
        seen.add(m["size"])
        for kind in ("side", "top"):
            ratio = m[f"hw_{kind}_ratio"]
            if ratio is NA:
                continue  # 그 핸들이 없다
            out.append({"size": m["size"], "hw_type": kind, "standard": "Y" if m["hw_standard"] == kind else "N",
                        "ratio": ratio, "diameter_mm": m[f"hw_{kind}_diameter_mm"], "source": m[f"hw_{kind}_source"],
                        "note": None})
    return out


def _supplies(models: list[Row], rules: list[Row]) -> list[Row]:
    """계열마다 전원 행: 표준 전압 · 옵션 전압 × 상 × 주파수 (옵션 전압의 옵션은 OptionRules supply=option)."""
    option = next((r["option"] for r in rules if r["when"] == "supply=option"), None)
    out, seen = [], set()
    for m in models:
        rng = m["range"]
        if rng in seen:
            continue
        seen.add(rng)
        for kind, volts in (("표준", m["volts_std"]), ("옵션", m["volts_option"])):
            for v in (volts if known(volts) else ()):
                for f in (m["frequencies"] if known(m["frequencies"]) else ()):
                    for p in (m["phases"] if known(m["phases"]) else ()):
                        out.append({"range": rng, "voltage_v": _num(v), "phase": p, "frequency_hz": f, "availability": kind,
                                    "option": NA if kind == "표준" else option, "source": m["supply_source"], "note": None})
    return out


def _availability(options: list[Row], models: list[Row]) -> list[Row]:
    """옵션의 쓸 수 있는 계열 · 크기 → 크기 × 옵션 행 (목록에 없으면 행이 없다 = 미확인)."""
    sizes: dict[str, str] = {}
    for m in models:
        sizes.setdefault(m["size"], m["range"])
    out = []
    for o in options:
        allowed = set(o["available_for"] if known(o["available_for"]) else ())
        refused = set(o["not_for"] if known(o["not_for"]) else ())
        for size, rng in sizes.items():
            if size in refused:
                available = "N"
            elif size in allowed or rng in allowed:
                available = "Y"
            else:
                continue
            out.append({"size": size, "option": o["option"], "available": available, "condition": o["condition"],
                        "source": o["source"], "note": None})
    return out


def engine_tables(sizing: Tables, configuration: Tables) -> Tables:
    """v2 행 → 엔진(Catalog)이 받는 {시트: 행} (지금은 v1 시트 꼴)."""
    models = sizing.get("Actuators", [])
    rules = configuration.get("OptionRules", [])
    return {
        "ActuatorRanges": sizing.get("ActuatorRanges", []),
        "Actuators": _actuators(models),
        "ActuatorSpeeds": [{**{k: v for k, v in r.items() if k != "source"}, "torque_source": r["source"]}
                           for r in sizing.get("ActuatorSpeeds", [])],
        "Gearboxes": sizing.get("Gearboxes", []),
        "ManualHandwheels": _handwheels(models),
        "Options": [{k: o[k] for k in ("option", "group", "name_ko", "description", "source", "note")}
                    for o in configuration.get("Options", [])],
        "OptionAvailability": _availability(configuration.get("Options", []), models),
        "Combinations": [],
        "Exclusions": [{"rule": r["rule"], "when": f"option={r['option']}", "then_not": f"option={r['excludes']}",
                        "reason": r["reason"], "source": r["source"], "note": r["note"]}
                       for r in configuration.get("Exclusions", [])],
        "Flanges": sizing.get("Flanges", []),
        "Couplings": _couplings(models),
        "PowerSupplies": _supplies(models, rules),
        "Sources": sizing.get("Sources", []),
        "Conflicts": sizing.get("Conflicts", []),
    }
