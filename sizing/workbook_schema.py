"""프로젝트 워크북의 시트·열 정의 — 입력 양식, 저장소, 결과 시트가 이 한 곳을 쓴다.

Multi-turn 시트의 앞 18열은 견적서 양식-2(NOAH 25-2633) Quotation 시트 11~12행의 입력 열과
이름·순서·단위가 같다(Thrust kgf, Torque kg·m). 양식-2에 없는 열은 그 뒤에 덧붙였다.
'[결정]' 열은 사용자가 결과를 보고 채운다. 도구가 다시 읽는 사용자 결정은 이 열뿐이다.
"""
from __future__ import annotations

SHEET_PROJECT = "Project"
SHEET_MT = "Multi-turn"
SHEET_PT = "Part-turn"
INPUT_SHEETS = (SHEET_PROJECT, SHEET_MT, SHEET_PT)        # 도구가 읽는 시트
RESULT_SHEETS = ("선정", "검증", "대안", "빈 칸", "가격")   # 도구가 매번 새로 쓴다

# (머리글, 내부 이름)
MT_COLUMNS = [
    ("Ser. No.", "ser"), ("Tag No", "tag"), ("Pattern", "pattern"), ("Type", "type"), ("Class", "class"),
    ("Size (DN)", "size"), ("Lift (mm)", "lift"), ("Diff. Press. (kg/cm2g)", "dp"), ("Temp (℃)", "temp"),
    ("Stem Dia (mm)", "stem_dia"), ("Threads/Hand", "threads"), ("PITCH (mm)", "pitch"), ("Start", "start"),
    ("Rising/Rotating", "rising"), ("Thrust (kgf)", "thrust_kgf"), ("Torque (kg.m)", "torque_kgm"),
    ("Required Operating time (sec)", "op_time"), ("MODE", "mode"),
    # --- 양식-2에 없는 열
    ("Q'ty", "qty"), ("Turns (직접 입력)", "turns"), ("Valve Flange (ISO 5210)", "flange"),
    ("전원 (공통과 다를 때)", "power"), ("방폭 (공통과 다를 때)", "ex"), ("제어 옵션", "control"),
    ("MAST (kg.m)", "mast_kgm"), ("Remark", "remark"),
    ("[결정] Selected Model", "selected"), ("[결정] Final Unit Price (KRW)", "final_price"),
]
MT_FORM2_COUNT = 18   # 앞 18열이 양식-2와 같다

PT_COLUMNS = [
    ("Ser. No.", "ser"), ("Tag No", "tag"), ("Type", "type"), ("Class", "class"), ("Size (DN)", "size"),
    ("Torque (N.m)", "torque_nm"), ("Torque (kg.m)", "torque_kgm"), ("Required Operating time (sec)", "op_time"),
    ("MODE", "mode"), ("Valve Flange (ISO 5211)", "flange"), ("Stem Type", "stem_type"),
    ("Stem Size (mm)", "stem_mm"), ("Angle (°)", "angle"), ("Fail Action", "fail"), ("Q'ty", "qty"),
    ("전원 (공통과 다를 때)", "power"), ("방폭 (공통과 다를 때)", "ex"), ("IP", "ip"), ("제어 옵션", "control"),
    ("MAST (N.m)", "mast_nm"), ("Remark", "remark"),
    ("[결정] Selected Model", "selected"), ("[결정] Final Unit Price (KRW)", "final_price"),
]

# 부족 허용오차: 기본 0(엄격). 사용자가 건마다 켠다(2026-11-30 결정). NOAH는 1% 안쪽 부족을 받아 준 적이 있다
# (볼트 Flomatic 견적: NA028 실제 SF 1.29·NA350 1.298을 SF 1.3으로).
SHORTFALL_TOL_MAX_PCT = 5.0
SHORTFALL_HELP = ("기본 0(엄격). 출력이 기준보다 이 비율 안으로 모자라거나 추력이 이만큼 넘쳐도 ⚠ 확인필요로 받는다. "
                  f"0~{SHORTFALL_TOL_MAX_PCT:g}%. NOAH가 받아 준 예: 1% 안쪽")

# Project 시트: (항목, 내부 이름, 기본값, 설명)
PROJECT_FIELDS = [
    ("고객", "customer", "", "견적서 TO"),
    ("ATTN", "attn", "", ""),
    ("제목 (SUBJECT)", "subject", "", ""),
    ("견적번호 (REF NO.)", "quote_ref", "", ""),
    ("날짜", "date", "", "YYYY-MM-DD"),
    ("주파수 (Hz)", "hz", 60, "50 또는 60. 국내는 60"),
    ("공통 전원", "power", "", "예: 380V 3상 60Hz / 220V 1상 / 24VDC"),
    ("공통 방폭", "ex", "", "비우면 비방폭. 예: Ex d IIB T4 (가스), Zone 21 (분진)"),
    ("공통 IP", "ip", "", "예: IP67, IP68"),
    ("최저 주위온도 (°C)", "ambient_min", "", ""),
    ("최고 주위온도 (°C)", "ambient_max", "", ""),
    ("Multi-turn 사이징 상수", "mt_preset", "미지정", "미지정 / NOAH MOV 관행 / 직접 입력"),
    ("Multi-turn SF", "mt_sf", "", "직접 입력일 때. 비우면 SF를 더하지 않는다"),
    ("Multi-turn 토크 마진 (%)", "mt_margin", "", "직접 입력일 때. 예: 10 (= ÷0.9)"),
    ("Multi-turn 설정 토크 단위 (%)", "mt_step", "", "직접 입력일 때. 예: 5"),
    ("Multi-turn 작동시간 여유 (%)", "mt_time_margin", "", "직접 입력일 때. '< N' 요구를 N × (1 − 여유)로 본다"),
    ("Multi-turn 부족 허용오차 (%)", "mt_shortfall_tol", 0, SHORTFALL_HELP),
    ("Part-turn 사이징 상수", "pt_preset", "미지정", "미지정 / 직접 입력 (part-turn은 NOAH 관행 미확인)"),
    ("Part-turn SF", "pt_sf", "", "직접 입력일 때"),
    ("Part-turn 토크 마진 (%)", "pt_margin", "", "직접 입력일 때"),
    ("Part-turn 부족 허용오차 (%)", "pt_shortfall_tol", 0, SHORTFALL_HELP),
    ("작동시간 허용범위 (± %)", "time_tol", 20, "요구 작동시간을 숫자 하나로 적었을 때 (전동 가이드 p.60)"),
]

# 화면이 되쓰는 칸 (sizing/service.py)
DECISION_KEYS = ("selected", "final_price")   # 결정 열: 화면은 결과·가격 탭에서만 바꾼다(입력 편집기에 넣지 않는다)
# 숫자 칸: 편집기의 글자가 숫자로 읽히면 숫자로 쓴다. 그 밖의 칸은 글자 그대로 쓴다(원래 숫자였던 칸은 숫자로).
NUMERIC_KEYS = frozenset({"lift", "dp", "temp", "stem_dia", "pitch", "start", "thrust_kgf", "torque_kgm", "qty",
                          "turns", "mast_kgm", "torque_nm", "stem_mm", "angle", "mast_nm", "final_price"})
NUMBER_OR_TEXT_KEYS = frozenset({"op_time"})   # '< 15'는 글자, '30'은 숫자
# 사이징 상수: 화면 사이드바가 Project 시트에 다시 쓰는 칸 (원본은 Project 시트다, docs/DESIGN.md)
CONSTANT_KEYS = ("mt_preset", "mt_sf", "mt_margin", "mt_step", "mt_time_margin", "mt_shortfall_tol",
                 "pt_preset", "pt_sf", "pt_margin", "pt_shortfall_tol", "time_tol")

MODE_CHOICES = ["ON-OFF", "INCHING", "MODULATING"]
STEM_TYPES = ["SQUARE", "KEY", "STAR"]
FAIL_CHOICES = ["", "LAST", "F/C", "F/O"]
PRESETS_MT = ["미지정", "NOAH MOV 관행", "직접 입력"]
PRESETS_PT = ["미지정", "직접 입력"]
