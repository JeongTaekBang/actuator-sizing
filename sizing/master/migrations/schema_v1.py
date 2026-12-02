"""원본 v1 정의를 얼린 것 — configuration.xlsx 한 파일에 시트 14개 (2026-12-02까지).

v2(사이징 · 구성 · 가격 세 파일)로 옮기는 도구(migrations/v2.py)와, 옛 불러온 기록(스냅숏)을 새 구조로 바꿔 비교하는
registry가 읽는다. 고치지 않는다 — 원본 정의는 sizing/master/schema.py 한 곳이다.
"""

from __future__ import annotations

from sizing.master.schema import (  # noqa: F401
    COUPLING_TYPES, FLANGE_STANDARDS, FREQS, GEAR_TYPES, HANDWHEEL_TYPES, NOAH_TECH, OPTION_GROUPS, PHASES, SAMBO,
    SOURCE_KINDS, SUPPLY_AVAILABILITY, YN, CONFLICT_STATUS, Sheet, Workbook, enum, key, listed, note, num, source, text,
)

# ── configuration.xlsx ────────────────────────────────────────────

ACTUATOR_RANGES = Sheet(
    "ActuatorRanges", "Actuator", "액추에이터 계열 (SST ActuatorRange)",
    ("range",),
    (
        key("range", "계열 (MA·MS)"),
        text("name_external", "SST식 계열 이름 (예: Noah MA)", "display"),
        enum("turn_type", "회전 형식", ("Multi-turn", "Part-turn", "Linear")),
        text("description", "설명", "display"),
        source(),
        note(),
    ),
)

ACTUATORS = Sheet(
    "Actuators", "Actuator", "액추에이터 크기 (SST ActuatorSize)",
    ("size",),
    (
        key("size", "크기 (예: MA01)"),
        text("range", "계열 (ActuatorRanges.range)"),
        listed("flanges", "출력 플랜지 (ISO 5210, Flanges.flange)"),
        source("mount_source", "플랜지"),
        text("duty_rating", "듀티 정격 (예: S2-30분)"),
        text("enclosure_std", "표준 외함 (예: IP68)"),
        num("ambient_min_c", "주위온도 최저", "°C"),
        num("ambient_max_c", "주위온도 최고", "°C"),
        num("weight_kg", "무게", "kg", "check"),
        source("spec_source", "듀티·외함·온도·무게"),
        note(),
    ),
)

ACTUATOR_SPEEDS = Sheet(
    "ActuatorSpeeds", "Actuator", "모터·속도별 토크 — 사이징의 중심 표",
    ("size", "phase", "motor_kw", "frequency_hz", "rpm"),
    (
        key("size", "크기 (Actuators.size)"),
        key("phase", "상", "enum", PHASES),
        key("motor_kw", "모터 출력", "number", unit="kW"),
        key("frequency_hz", "주파수", "enum", FREQS, unit="Hz"),
        key("rpm", "출력 회전수", "number", unit="rpm"),
        num("max_torque_nm", "최대 토크", "N·m", "calc"),
        num("rated_torque_nm", "정격 토크", "N·m"),
        source("torque_source", "토크"),
        note(),
    ),
)

GEARBOXES = Sheet(
    "Gearboxes", "Gearbox", "기어박스 (SST GearboxRange·GearboxSize)",
    ("gearbox",),
    (
        key("gearbox", "기어박스 (삼보 품명, 예: SBWG-35-1SM)"),
        text("maker", "제조사", "display", SAMBO),
        text("series", "계열 (SB-V·SBWG)", "check", SAMBO),
        enum("gear_type", "형식 (bevel = 다회전, worm = 1/4회전)", GEAR_TYPES, "calc", SAMBO),
        num("ratio", "기어비", ":1", "calc", SAMBO),
        num("mech_advantage", "기계적 이득 (MA)", "", "calc", SAMBO),
        num("max_input_torque_nm", "최대 입력 토크", "N·m", "calc", SAMBO),
        num("max_output_torque_nm", "최대 출력 토크", "N·m", "calc", SAMBO),
        num("max_thrust_kn", "최대 추력 (웜은 N/A)", "kN", "check", SAMBO),
        num("turns_to_close", "닫힘까지 입력 회전 (90°, 베벨은 N/A)", "turns", "calc", SAMBO),
        source("perf_source", "성능"),
        text("input_flange", "입력 플랜지 (ISO 5210)", "check", SAMBO),
        text("input_shaft", "입력축 (지름 × 키)", "check", SAMBO),
        listed("output_flanges", "출력 플랜지", "check", SAMBO),
        num("bore_max_mm", "키 보어 최대 (웜 보어 · 베벨 KEY)", "mm", "check", SAMBO),
        num("stem_max_mm", "나사 스템 최대 (베벨 TW, rising stem — 웜은 N/A)", "mm", "check", SAMBO),
        num("weight_kg", "무게", "kg", "check", SAMBO),
        text("ip", "외함 등급", "check", SAMBO),
        source("mount_source", "플랜지·축·보어·무게·외함"),
        note(),
    ),
)

MANUAL_HANDWHEELS = Sheet(
    "ManualHandwheels", "Manual handwheel", "수동 핸들 (SST Manual handwheel)",
    ("size", "hw_type"),
    (
        key("size", "크기 (Actuators.size)"),
        key("hw_type", "형식", "enum", HANDWHEEL_TYPES),
        enum("standard", "표준이면 Y, 옵션이면 N", YN, "display"),
        num("ratio", "핸들 비", ":1"),
        num("diameter_mm", "핸들 지름", "mm"),
        source(),
        note(),
    ),
)

OPTIONS = Sheet(
    "Options", "Options", "옵션 (SST ConfigurationOption)",
    ("option",),
    (
        key("option", "옵션 코드 (예: EXP, PCU, INCHING)"),
        enum("group", "묶음", OPTION_GROUPS),
        text("name_ko", "이름", "display"),
        text("description", "설명", "display"),
        source(),
        note(),
    ),
)

OPTION_AVAILABILITY = Sheet(
    "OptionAvailability", "Options", "크기별 옵션 가능 여부",
    ("size", "option"),
    (
        key("size", "크기 (Actuators.size)"),
        key("option", "옵션 (Options.option)"),
        enum("available", "가능 Y / 불가 N", YN),
        text("condition", "조건 (예: 삼상만 — 비면 조건 없음)", "display"),
        source(),
        note(),
    ),
)

COMBINATIONS = Sheet(
    "Combinations", "Combinations", "붙일 수 있는 액추에이터 × 기어박스 (조합 값은 엔진이 계산)",
    ("actuator_size", "gearbox"),
    (
        key("actuator_size", "액추에이터 크기 (Actuators.size)"),
        key("gearbox", "기어박스 (Gearboxes.gearbox)"),
        enum("allowed", "붙일 수 있으면 Y", YN, "calc", SAMBO),
        text("adaption", "어댑터·플레이트가 필요하면 적는다", "check", SAMBO),
        source(),
        note(),
    ),
)

EXCLUSIONS = Sheet(
    "Exclusions", "Exclusions", "함께 쓸 수 없는 것 (옵션·조합·전원)",
    ("rule",),
    (
        key("rule", "규칙 번호"),
        text("when", "조건 (예: option=EXP)"),
        text("then_not", "불가 (예: option=SCP)"),
        text("reason", "이유", "display"),
        source(),
        note(),
    ),
)

FLANGES = Sheet(
    "Flanges", "참조", "플랜지 한도 (ISO 5210·5211)",
    ("standard", "flange"),
    (
        key("standard", "규격", "enum", FLANGE_STANDARDS),
        key("flange", "플랜지 (예: F10)"),
        num("max_torque_nm", "최대 토크", "N·m"),
        num("max_thrust_kn", "최대 추력 (ISO 5211은 N/A)", "kN"),
        num("pcd_mm", "P.C.D", "mm", "display"),
        text("bolts", "볼트 (예: 4-M10)", "display"),
        source(),
        note(),
    ),
)

COUPLINGS = Sheet(
    "Couplings", "참조", "커플링·베이스 (SST Coupling)",
    ("coupling",),
    (
        key("coupling", "커플링 이름 (예: MA01 F10 THRUST)"),
        text("owner", "붙는 곳 (Actuators.size 또는 Gearboxes.gearbox)"),
        text("flange", "플랜지 (Flanges.flange)"),
        enum("coupling_type", "형식 (thrust = rising stem, non-thrust = bore & key)", COUPLING_TYPES),
        num("max_dim_mm", "최대 치수 (스템·보어)", "mm"),
        num("min_dim_mm", "최소 치수", "mm"),
        text("key_or_thread", "키·나사", "display"),
        num("max_torque_nm", "최대 토크", "N·m"),
        num("max_thrust_kn", "최대 추력 (non-thrust는 N/A)", "kN"),
        source(),
        note(),
    ),
)

POWER_SUPPLIES = Sheet(
    "PowerSupplies", "참조", "전원 (SST PowerSupply, 이름 예: 380-3-60)",
    ("range", "voltage_v", "phase", "frequency_hz"),
    (
        key("range", "계열 (ActuatorRanges.range)"),
        key("voltage_v", "전압", "number", unit="V"),
        key("phase", "상", "enum", PHASES),
        key("frequency_hz", "주파수", "enum", FREQS, unit="Hz"),
        enum("availability", "표준·옵션·불가", SUPPLY_AVAILABILITY),
        text("option", "필요 옵션 (Options.option) — 옵션 전원이면 적는다, 표준이면 N/A", "calc"),
        source(),
        note(),
    ),
)

SOURCES = Sheet(
    "Sources", "메타", "원문서 목록",
    ("source_id",),
    (
        key("source_id", "출처 id (예: GECK-A)"),
        text("title", "문서 이름", "meta"),
        enum("kind", "종류", SOURCE_KINDS, "meta"),
        text("path", "경로 또는 주소", "meta"),
        text("date", "문서 날짜", "meta"),
        note(),
    ),
)

CONFLICTS = Sheet(
    "Conflicts", "메타", "출처끼리 다른 값",
    ("sheet", "row_key", "column"),
    (
        key("sheet", "시트"),
        key("row_key", "행 키 (키 값을 |로 잇는다)"),
        key("column", "열"),
        text("value_a", "값 A", "meta"),
        text("source_a", "출처 A", "meta"),
        text("value_b", "값 B", "meta"),
        text("source_b", "출처 B", "meta"),
        enum("status", "상태", CONFLICT_STATUS, "meta"),
        text("decided", "정한 값과 이유 (누가·언제)", "meta"),
        note(),
    ),
)

CONFIGURATION = Workbook(
    "configuration", "configuration.xlsx", "구성 모델 (SST Data Admin 카드)",
    (ACTUATOR_RANGES, ACTUATORS, ACTUATOR_SPEEDS, GEARBOXES, MANUAL_HANDWHEELS, OPTIONS, OPTION_AVAILABILITY,
     COMBINATIONS, EXCLUSIONS, FLANGES, COUPLINGS, POWER_SUPPLIES, SOURCES, CONFLICTS),
)
