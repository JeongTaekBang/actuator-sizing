"""밸브 입력 양식과 일반 설정의 칸 정의 — 가져오기·화면·빈 양식·결과 워크북이 이 한 곳을 쓴다.

엑셀은 밸브 데이터를 들여오는 데만 쓴다(2026-12-01 사용자 결정). 일반 설정·고른 해법·단가는 앱 프로젝트 파일(JSON)에
있고, 엑셀에는 다시 쓰지 않는다. 화면 흐름은 AX(RQM) 전동 사이징 툴을 따른다(볼트 Inside Sales Guide (Electric)
Appendix 4, 가이드 p.97–104): General(일반 설정) → Excel 가져오기 → Valve input / Actuator details → 결과·대안.

- 빈 양식(templates/valve_input.xlsx)에는 필수 정보 열(`*_TEMPLATE`)만 둔다. 나머지 열은 머리글이 있으면 읽는다
  (옛 워크북·fixture). 줄마다 다른 구성(전원·방폭·IP·제어 옵션)은 화면의 '구성' 열에 적는다(AX Actuator details).
- **시트가 part-turn·multi-turn을 가른다.** 밸브 Type 글자는 설명이다(시트와 어긋나면 확인 메시지만 낸다).
"""
from __future__ import annotations

SHEET_PT = "Part-turn"
SHEET_MT = "Multi-turn"
VALVE_SHEETS = (SHEET_PT, SHEET_MT)
SHEET_LEGACY_PROJECT = "Project"     # 옛 워크북의 설정 시트 — 가져올 때 일반 설정의 처음 값으로만 읽는다
RESULT_SHEETS = ("선정", "검증", "대안", "빈 칸", "가격")   # 결과 워크북(내보내기, 새 파일)
KIND_OF_SHEET = {SHEET_PT: "PT", SHEET_MT: "MT"}
SHEET_OF_KIND = {"PT": SHEET_PT, "MT": SHEET_MT}

# (머리글, 내부 이름) — 순서가 화면 편집기의 열 순서다. 프로젝트 파일에는 내부 이름으로 적는다.
PT_COLUMNS = [
    ("Tag No", "tag"), ("Q'ty", "qty"), ("Type", "type"), ("Size (DN)", "size"), ("Torque (N.m)", "torque_nm"),
    ("Required Operating time (sec)", "op_time"), ("MODE", "mode"), ("Fail Action", "fail"),
    ("Valve Flange (ISO 5211)", "flange"), ("Stem Type", "stem_type"), ("Stem Size (mm)", "stem_mm"),
    ("Remark", "remark"),
    # 구성 — 일반 설정과 다를 때만 적는다
    ("전원 (공통과 다를 때)", "power"), ("방폭 (공통과 다를 때)", "ex"), ("IP", "ip"), ("제어 옵션", "control"),
    # 선택 열 — 머리글이 있으면 읽는다
    ("Ser. No.", "ser"), ("Class", "class"), ("Torque (kg.m)", "torque_kgm"), ("Angle (°)", "angle"),
    ("MAST (N.m)", "mast_nm"),
]
MT_COLUMNS = [
    ("Tag No", "tag"), ("Q'ty", "qty"), ("Type", "type"), ("Size (DN)", "size"), ("Torque (kg.m)", "torque_kgm"),
    ("Thrust (kgf)", "thrust_kgf"), ("Lift (mm)", "lift"), ("Stem Dia (mm)", "stem_dia"), ("PITCH (mm)", "pitch"),
    ("Start", "start"), ("Rising/Rotating", "rising"), ("Required Operating time (sec)", "op_time"), ("MODE", "mode"),
    ("Valve Flange (ISO 5210)", "flange"), ("Remark", "remark"),
    ("전원 (공통과 다를 때)", "power"), ("방폭 (공통과 다를 때)", "ex"), ("IP", "ip"), ("제어 옵션", "control"),
    ("Ser. No.", "ser"), ("Class", "class"), ("Pattern", "pattern"), ("Diff. Press. (kg/cm2g)", "dp"),
    ("Temp (℃)", "temp"), ("Threads/Hand", "threads"), ("Turns (직접 입력)", "turns"), ("MAST (kg.m)", "mast_kgm"),
]
COLUMNS = {"PT": PT_COLUMNS, "MT": MT_COLUMNS}
# 빈 양식의 열 (필수 정보). 양식-2(NOAH 25-2633)·RQM 가져오기 양식의 밸브 열에서 사이징에 쓰는 것만 골랐다.
TEMPLATE = {
    "PT": ("tag", "qty", "type", "size", "torque_nm", "op_time", "mode", "fail", "flange", "stem_type", "stem_mm",
           "remark"),
    "MT": ("tag", "qty", "type", "size", "torque_kgm", "thrust_kgf", "lift", "stem_dia", "pitch", "start", "rising",
           "op_time", "mode", "flange", "remark"),
}
CONFIG_KEYS = ("power", "ex", "ip", "control")          # 화면 편집기에 늘 보이는 구성 열
TORQUE_KEYS = {"PT": ("torque_nm", "torque_kgm"), "MT": ("torque_kgm",)}   # 머리글이 하나는 있어야 한다
# 옛 워크북의 결정 열 — 가져올 때 고른 해법·최종 단가의 처음 값으로 읽는다
DECISION_COLUMNS = [("[결정] Selected Model", "selected"), ("[결정] Final Unit Price (KRW)", "final_price")]

# 편집기 글자 → 칸 값: 숫자 열은 숫자로 읽히면 숫자로 쓴다. '< 15'처럼 글자일 수 있는 열은 따로 둔다.
NUMERIC_KEYS = frozenset({"qty", "torque_nm", "torque_kgm", "thrust_kgf", "lift", "stem_dia", "pitch", "start",
                          "stem_mm", "angle", "mast_nm", "mast_kgm", "turns", "dp", "temp", "ser"})
NUMBER_OR_TEXT_KEYS = frozenset({"op_time", "size"})

MODE_CHOICES = ["ON-OFF", "INCHING", "MODULATING"]
STEM_TYPES = ["SQUARE", "KEY", "STAR"]
FAIL_CHOICES = ["", "LAST", "F/C", "F/O"]

# ---------------------------------------------------------------- 일반 설정 (AX General 탭)
# 제품 계열 (AX 'Actuator selection'): 고른 계열만 후보가 된다. 기본 NA·SA = 지금까지의 결과 그대로
PT_FAMILIES = {"NA": "NA 직결", "SA": "SA 직결", "MA+WORM": "MA + 웜기어 (삼보 SBWG)"}
DEFAULT_PT_FAMILIES = ("NA", "SA")
PRESETS_MT = ["미지정", "NOAH MOV 관행", "직접 입력"]

# 부족 허용오차: 기본 0(엄격). 사용자가 건마다 켠다(2026-11-30 결정). NOAH는 1% 안쪽 부족을 받아 준 적이 있다
# (볼트 Flomatic 견적: NA028 실제 SF 1.29·NA350 1.298을 SF 1.3으로).
SHORTFALL_TOL_MAX_PCT = 5.0
SHORTFALL_HELP = ("기본 0(엄격). 출력이 기준보다 이 비율 안으로 모자라거나 추력이 이만큼 넘쳐도 ⚠ 확인필요로 받는다. "
                  f"0~{SHORTFALL_TOL_MAX_PCT:g}%. NOAH가 받아 준 예: 1% 안쪽")

# (키, 라벨, 종류, 기본값, 설명). 종류: text | number | families | preset
SETTINGS_FIELDS = [
    ("customer", "고객", "text", None, "견적서 TO"),
    ("attn", "ATTN", "text", None, ""),
    ("subject", "제목 (SUBJECT)", "text", None, ""),
    ("quote_ref", "견적번호 (REF NO.)", "text", None, ""),
    ("date", "날짜", "text", None, "YYYY-MM-DD"),
    ("power", "전원", "text", None, "예: 440V 3상 60Hz / 220V 1상 / 24VDC. 줄마다 다르면 밸브 입력의 구성 열"),
    ("hz", "주파수 (Hz)", "number", 60, "50 또는 60. 국내는 60"),
    ("ip", "IP", "text", None, "예: IP67, IP68"),
    ("ex", "방폭", "text", None, "비우면 비방폭. 예: Ex d IIB T4 (가스), Zone 21 (분진)"),
    ("ambient_min", "최저 주위온도 (°C)", "number", None, ""),
    ("ambient_max", "최고 주위온도 (°C)", "number", None, ""),
    ("time_tol", "작동시간 허용범위 (± %)", "number", 20, "요구 작동시간을 숫자 하나로 적었을 때 (전동 가이드 p.60)"),
    ("pt_families", "Part-turn 계열", "families", ", ".join(DEFAULT_PT_FAMILIES), "고른 계열만 후보가 된다"),
    ("pt_sf", "Part-turn SF", "number", None, "비우면 SF를 더하지 않는다(전동 가이드 p.55)"),
    ("pt_margin", "Part-turn 토크 마진 (%)", "number", None, "예: 10 (= ÷0.9)"),
    ("pt_step", "Part-turn 설정 토크 단위 (%)", "number", None, "MA+웜기어의 토크 스위치 눈금. 예: 5"),
    ("pt_time_margin", "Part-turn 작동시간 여유 (%)", "number", None, "'< N' 요구를 N × (1 − 여유)로 본다"),
    ("pt_shortfall_tol", "Part-turn 부족 허용오차 (%)", "number", 0, SHORTFALL_HELP),
    ("mt_preset", "Multi-turn 사이징 상수", "preset", "미지정", "미지정 / NOAH MOV 관행 / 직접 입력"),
    ("mt_sf", "Multi-turn SF", "number", None, "직접 입력일 때. 비우면 SF를 더하지 않는다"),
    ("mt_margin", "Multi-turn 토크 마진 (%)", "number", None, "직접 입력일 때. 예: 10 (= ÷0.9)"),
    ("mt_step", "Multi-turn 설정 토크 단위 (%)", "number", None, "직접 입력일 때. 예: 5"),
    ("mt_time_margin", "Multi-turn 작동시간 여유 (%)", "number", None, "직접 입력일 때. '< N' 요구를 N × (1 − 여유)로 본다"),
    ("mt_shortfall_tol", "Multi-turn 부족 허용오차 (%)", "number", 0, SHORTFALL_HELP),
]
SETTINGS_KEYS = tuple(k for k, *_ in SETTINGS_FIELDS)
SETTINGS_KIND = {k: kind for k, _l, kind, _d, _h in SETTINGS_FIELDS}
SETTINGS_LABEL = {k: label for k, label, *_ in SETTINGS_FIELDS}
SETTINGS_DEFAULT = {k: d for k, _l, _k, d, _h in SETTINGS_FIELDS}
SETTINGS_GROUPS = {
    "header": ("customer", "attn", "subject", "quote_ref", "date"),
    "defaults": ("power", "hz", "ip", "ex", "ambient_min", "ambient_max"),
    "pt": ("pt_families", "pt_sf", "pt_margin", "pt_step", "pt_time_margin", "pt_shortfall_tol"),
    "mt": ("mt_preset", "mt_sf", "mt_margin", "mt_step", "mt_time_margin", "mt_shortfall_tol"),
    "advanced": ("time_tol",),
}
# 옛 워크북 Project 시트의 라벨 → 설정 키 (가져올 때만 쓴다)
LEGACY_PROJECT_LABELS = {
    "고객": "customer", "ATTN": "attn", "제목 (SUBJECT)": "subject", "견적번호 (REF NO.)": "quote_ref", "날짜": "date",
    "주파수 (Hz)": "hz", "공통 전원": "power", "공통 방폭": "ex", "공통 IP": "ip",
    "최저 주위온도 (°C)": "ambient_min", "최고 주위온도 (°C)": "ambient_max",
    "Multi-turn 사이징 상수": "mt_preset", "Multi-turn SF": "mt_sf", "Multi-turn 토크 마진 (%)": "mt_margin",
    "Multi-turn 설정 토크 단위 (%)": "mt_step", "Multi-turn 작동시간 여유 (%)": "mt_time_margin",
    "Multi-turn 부족 허용오차 (%)": "mt_shortfall_tol", "Part-turn 사이징 상수": "pt_preset",
    "Part-turn SF": "pt_sf", "Part-turn 토크 마진 (%)": "pt_margin", "Part-turn 부족 허용오차 (%)": "pt_shortfall_tol",
    "작동시간 허용범위 (± %)": "time_tol",
}
