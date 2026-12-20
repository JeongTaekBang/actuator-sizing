"""멀티턴 사이징 한 페이지 — Input → Sizing(master + Calculation 식 + Check) → Result (미팅 전에 읽는 자료).

    python -X utf8 tools/make_sizing_page.py            # docs/MULTITURN_SIZING.html

전하는 말은 하나다: master만 잘 갖춰져 있으면, 밸브 한 줄을 넣는 것으로 계산식이 사이징을 한다.
페이지는 탭 둘(직결 · Gearbox)이고, 탭마다 상자 셋이다 — 위에 Input(입력 양식의 칸 + Batch settings), 가운데 Sizing(master의 표 + 계산식 한 줄씩 + 판정 한 줄씩),
아래에 Result.

- 숫자: 탭마다 예시 한 줄(`templates/example_batch.xlsx`의 직결 줄 · 베벨기어 줄 — 지어낸 값)을 원본 폴더로 사이징해 받는다(`collect`). 손으로 옮기지 않는다.
- 식: `FORMULAS` — 엔진이 계산 근거에 붙이는 이름마다 한 줄 · `CHECKS` — 경고 이름마다 한 줄(비교하는 것 + 뜻). 엔진이 이 표에 없는 이름을 내거나,
  적은 입력 이름 · `시트.열`이 정의에 없으면 멈춘다 — 규칙에 계산 · 경고가 생기면 여기에 한 줄을 더한다.
- 판정의 줄: 비교하는 식 → 그 값을 낸 수식(`Check.uses` — 식, 엔진이 숫자를 넣은 식과 결과, 그 수식의 뜻) → 엔진이 그 판정에 낸 줄(결과 + 사유 글 — 하나도 빼지 않는다)
  → 판정의 뜻. 뜻은 사람이 쓴다(규칙 본문을 읽고).
- 틀: `tools/sizing_page.html` — 상자 셋은 `<!--panel-->` 사이에 한 벌만 있고, 탭마다 채운다.

싣지 않는 것: 후보 수 · 순위 표 · 가격 금액 · 근거 문서의 이름 · 쪽수 · 실주문 값. 원본 · 규칙 · 틀을 고치면 다시 만든다.
"""

from __future__ import annotations

import argparse
import html
import json
import re
import sys
from datetime import date
from pathlib import Path
from typing import Any, NamedTuple

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing import batch  # noqa: E402
from sizing.domain.evaluation import WARNING_NAMES  # noqa: E402
from sizing.domain.status import Status, worst  # noqa: E402
from sizing.domain.values import NA  # noqa: E402
from sizing.master.schema import WORKBOOKS  # noqa: E402
from sizing.service import SizingSession  # noqa: E402

PAGE = ROOT / "docs" / "MULTITURN_SIZING.html"
TEMPLATE = Path(__file__).with_name("sizing_page.html")
EXAMPLE = ROOT / "templates" / "example_batch.xlsx"
TABS = (("direct", "직결", "EXAMPLE-1"), ("geared", "Gearbox", "EXAMPLE-3"))  # 탭 = (이름, 단추의 글, 예시 파일의 줄 — 지어낸 값)
SHEETS = {s.name: s for s in WORKBOOKS[0].sheets}  # sizing.xlsx
WINDOW = "허용 작동시간"  # 계산 근거에는 없는 줄이다 — 요구(Requirement)가 낸 구간을 같은 꼴로 싣는다
RESULT_KEYS = ("Rated torque", "% of Seating (torque)", "Stroke time", "Resultant thrust")  # Result 탭의 Output performance에서 싣는 값


class Formula(NamedTuple):
    """계산식 한 줄. label = 엔진이 계산 근거에 붙이는 이름(TraceLine.label).
    식에서 Input의 값은 [in:입력 칸] · [set:Batch settings], master의 값은 [ms:시트.열|이름]으로 적는다. 나머지는 계산한 값의 이름이다."""

    label: str
    formula: str
    when: str = ""  # 어느 줄 · 조합에만 나오는가 (늘 나오면 "") — 예시에 그 줄이 없을 때 값 자리에 적는다
    why: str = ""   # 그 수식의 뜻 — 판정 줄에 수식과 함께 싣는다(판정이 쓰는 수식에는 꼭 적는다)


SAFETY = "(1 + [set:Safety factor Seating] %) ÷ (1 + [set:Safety factor Included] %)"
MOTOR, MA = "[ms:ActuatorSpeeds.max_torque_nm|모터 최대 토크]", "[ms:Gearboxes.mech_advantage|MA]"
STEM = "Stroke length · Stem pitch · Stem starts를 적은 줄에만"
FORMULAS: tuple[Formula, ...] = (  # 읽는 차례 — 입력만으로 정해지는 값이 먼저, 조합마다 다른 값이 뒤
    Formula("요구 토크", f"[in:Valve required torque] × {SAFETY}",
            why="밸브가 요구한 토크에 안전율(Seating %)을 얹은 값입니다. 밸브 토크에 이미 들어 있는 안전율(Included %)은 나눠서 뺍니다 — 두 번 얹지 않으려는 것입니다."),
    Formula("요구 추력", f"[in:Valve required thrust] × {SAFETY}", "추력을 적은 줄에만",
            why="밸브가 요구한 추력에 요구 토크와 같은 식으로 안전율을 얹은 값입니다."),
    Formula("모듈레이팅 요구 추력", "[in:Modulating thrust] × (1 + [set:Safety factor Modulating] %) ÷ (1 + [set:Safety factor Included] %)",
            "Duty가 Modulating인 줄에만", why="모듈레이팅으로 움직일 때 필요한 추력에 안전율(Modulating %)을 얹은 값입니다."),
    Formula("스템 리드", "[in:Stem pitch] × [in:Stem starts]", STEM,
            why="한 바퀴 돌릴 때 스템이 나아가는 거리입니다 — 나사산 간격(Stem pitch) × 줄 수(Stem starts)."),
    Formula("Turns", "[in:Stroke length] ÷ 스템 리드", STEM,
            why="끝에서 끝까지(Stroke length) 가려면 몇 바퀴를 돌려야 하는가입니다. Turns를 직접 적은 줄은 적은 값을 그대로 씁니다."),
    Formula("기본 Stroke time", "[in:Size] (인치 — DN · A · mm는 ÷ 25) × 5 s",
            "Stroke time을 비우고 Size를 단위와 함께 적은 줄에만 (Globe · Choke 제외)",
            why="Stroke time을 적지 않은 줄의 요구 시간입니다 — 밸브 크기 1인치(25 mm)당 5초(12인치 = 60초). "
                "Globe · Choke 밸브와 Size를 숫자만 적은 줄에는 내지 않습니다."),
    Formula(WINDOW, "[in:Stroke time] × (1 − [set:Time −] %)  …  [in:Stroke time] × (1 + [set:Time +] %)",
            "Stroke time을 적었거나 기본 Stroke time이 있는 줄에만",
            why="요구한 Stroke time을 한 점이 아니라 범위로 받아들입니다 — 아래로 Time − %, 위로 Time + %까지. "
                "Stroke time을 비운 줄은 기본 Stroke time으로 같은 범위를 냅니다."),
    Formula("액추에이터 토크", MOTOR,
            why="그 모델 · 속도의 모터가 낼 수 있는 가장 큰 토크입니다 — 토크 테이블에 적힌 값 그대로입니다. 직결에서는 이 값이 정격입니다."),
    Formula("밸브 쪽 정격 (CbRatedTorque)",
            f"min( min( 액추에이터 토크, [ms:Gearboxes.max_input_torque_nm|기어 최대 입력] ) × {MA}, [ms:Gearboxes.max_output_torque_nm|기어 최대 출력] )",
            "기어 조합에만",
            why="액추에이터 토크를 기어가 MA배로 키워 밸브 쪽에 내는 토크입니다(MA = 기어가 토크를 키우는 배수). "
                "기어가 받을 수 있는 입력과 낼 수 있는 출력까지만 씁니다(그 한도로 제한합니다). 기어 조합에서는 이 값이 정격입니다."),
    Formula("모듈레이팅 정격", "액추에이터 토크 × [ms:ActuatorRanges.modulating_torque_pct|모듈레이팅 비율] %", "Duty가 Modulating인 줄에만",
            why="모듈레이팅으로 쓸 때 낼 수 있는 토크입니다. 계속 움직이는 듀티라 액추에이터 토크의 일부(계열의 모듈레이팅 비율)만 씁니다."),
    Formula("기어 입력 토크", f"요구 토크 ÷ {MA}", "기어 조합에만",
            why="요구 토크를 밸브에 내려면 기어의 입력축에 넣어야 하는 토크입니다. 기어가 토크를 MA배로 키우므로 요구 토크를 MA로 나눕니다."),
    Formula("토크 스위치 설정 (필요)", f"요구 토크 ÷ {MA} ÷ {MOTOR}"),
    Formula("토크 스위치 설정 (상한)", f"정격 ÷ {MA} ÷ {MOTOR}"),
    Formula("Resultant thrust", "[in:Valve required thrust] × 정격 ÷ [in:Valve required torque]", "추력을 적은 줄에만",
            why="토크 스위치를 정격까지 올려 썼을 때 스템에 걸리는 추력입니다. 추력은 토크에 비례하므로, 밸브가 요구한 추력에 (정격 ÷ 밸브가 요구한 토크)를 곱합니다."),
    Formula("출력 플랜지",
            "[ms:Gearboxes.output_flanges|기어 출력 플랜지] 가운데  정격 ≤ [ms:Flanges.max_torque_nm|플랜지 최대 토크]  ·  "
            "Resultant thrust ≤ [ms:Flanges.max_thrust_kn|플랜지 최대 추력]인 가장 작은 것",
            "기어가 내는 출력 플랜지가 둘 이상일 때만",
            why="기어박스는 크기마다 낼 수 있는 출력 플랜지가 둘 이상이라, 조합의 플랜지를 하나로 정합니다. 플랜지마다 규격의 한도와 조합의 출력을 비교해 "
                "한도 안인 것 가운데 가장 작은 것을 기본으로 씁니다 — 한도 안인 것이 없으면 요구 값이 한도 안인 가장 작은 것, 그것도 없으면 가장 큰 것입니다. "
                "값은 플랜지마다 비교한 것을 차례대로 적은 것이고, 다른 플랜지는 Product options의 Flange에서 고릅니다. 줄에 Flange를 적었으면 그 플랜지입니다."),
    Formula("작동시간", "Turns × [ms:Gearboxes.ratio|기어비] ÷ [ms:ActuatorSpeeds.rpm|rpm] × 60",
            why="끝에서 끝까지 가는 데 걸리는 시간(초)입니다. 액추에이터가 돌아야 하는 바퀴 수(Turns, 기어 조합은 × 기어비)를 1분에 도는 바퀴 수(rpm)로 나누고, "
                "60을 곱해 초로 바꿉니다."),
    Formula("Linear speed", "[in:Stroke length] ÷ 작동시간", "Stroke length를 적은 줄에만",
            why="스템이 움직이는 속도입니다 — 움직이는 거리(Stroke length)를 걸리는 시간(작동시간)으로 나눕니다."),
    Formula("Thrust compensation base",
            "Linear speed × 60  ↔  [ms:ActuatorRanges.tcb_gate_mm_min|gate 추천 속도] 또는 [ms:ActuatorRanges.tcb_globe_mm_min|globe 추천 속도]",
            "직결 thrust 베이스 · Stroke length를 적은 줄에만",
            why="스템 속도를 mm/min으로 바꿔(× 60) 완충 베이스의 추천 속도와 나란히 놓습니다. 밸브가 gate면 gate 추천 속도, globe면 globe 추천 속도입니다."),
    Formula("Stall (MAST 비교)", f"{MOTOR} × {MA} × [ms:ActuatorRanges.stall_factor|stall 배수]", "MAST를 적은 줄에만",
            why="오작동으로 멈춰 설 때까지 밀 때(stall) 낼 수 있는 토크입니다. 모터 최대 토크(기어 조합은 × MA)에 stall 배수를 곱합니다 — "
                "배수가 master에 빈 칸이면 1.5–2배의 범위로 봅니다."),
)


class Check(NamedTuple):
    """판정 한 줄. label = 경고 이름, formula = 비교하는 것(이름 적는 법은 Formula와 같다 · 차례는 엔진의 사유 글과 같게),
    why = 뜻 — 무엇을 보는 판정이고 걸리면 어떻게 되는가(규칙 본문 `sizing/domain/rules.py`대로), when = 어느 때에만 줄이 나오는가,
    uses = 비교하는 값을 낸 수식(FORMULAS의 이름) — 판정 줄에 그 식 · 숫자를 넣은 식 · 수식의 뜻을 같이 싣는다(계산 없이 비교하는 판정은 비운다)."""

    label: str
    formula: str
    why: str
    when: str = ""
    uses: tuple[str, ...] = ()


LIMIT = "[ms:Actuators.thrust_max_kn|베이스 추력 한도] 또는 [ms:Gearboxes.max_thrust_kn|기어 추력 한도]"
GEAR_IN = "[ms:Gearboxes.max_input_torque_nm|기어 최대 입력]"
CHECKS: tuple[Check, ...] = (  # 판정 — 경고 이름마다 한 줄
    Check("Low torque", "정격 ≥ 요구 토크  ·  Duty가 Modulating이면 모듈레이팅 정격 ≥ 모듈레이팅 요구",
          "밸브가 요구하는 토크를 이 조합이 낼 수 있는가를 봅니다. 정격이 모자라면 Fail(탈락)입니다. "
          "모터 최대 토크가 master에 빈 칸이면 Not evaluable입니다.",
          uses=("요구 토크", "액추에이터 토크", "밸브 쪽 정격 (CbRatedTorque)", "모듈레이팅 정격")),
    Check("Low thrust", f"{LIMIT} ≥ 요구 추력",
          "스템을 밀고 당기는 힘(추력)을 thrust 베이스 — 기어 조합은 기어 — 가 받아낼 수 있는가를 봅니다. "
          "한도보다 크거나 추력을 받지 못하는 베이스이면 Fail, 한도가 master에 빈 칸이면 Not evaluable입니다. "
          "Coupling type이 thrust인데 추력을 적지 않은 줄은 비교하지 않고 Check로 알립니다 — 사유에 한도를 적습니다.",
          "추력을 적었거나 Coupling type이 thrust인 줄에만", uses=("요구 추력", "모듈레이팅 요구 추력")),
    Check("Resultant thrust", f"Resultant thrust ≤ {LIMIT}",
          "토크 스위치를 정격까지 올려 쓰면 스템에 걸리는 추력(Resultant thrust)이 한도를 넘는가를 봅니다. "
          "넘으면 Check입니다 — 탈락은 아니고, 설정 토크를 낮춰 씁니다.",
          "한도를 넘을 때만", uses=("Resultant thrust",)),
    Check("Stroke time", f"작동시간 ∈ {WINDOW}",
          "이 속도(rpm)로 끝에서 끝까지 가는 시간이 요구한 Stroke time의 허용 범위 안인가를 봅니다. "
          "벗어나면 Fail(Match torque only면 Check)입니다. Stroke time을 적지 않은 줄은 기본 Stroke time(밸브 크기 1인치당 5초)과 비교하고, "
          "그 값도 없으면 Input missing입니다.",
          uses=("스템 리드", "Turns", "기본 Stroke time", "작동시간", WINDOW)),
    Check("Limited turns", "Turns × [ms:Gearboxes.ratio|기어비] ≤ [ms:ActuatorRanges.max_turns|최대 회전수]",
          "끝에서 끝까지 액추에이터가 도는 회전수(기어 조합은 기어 입력 회전수)가 계열의 최대 회전수 안인가를 봅니다. 넘으면 Check입니다(탈락은 아닙니다).",
          "최대 회전수를 넘을 때만"),
    Check("Coupling type", "[in:Coupling type] = thrust 또는 non-thrust",
          "Coupling type에 적은 이름을 아는가를 봅니다. 모르는 이름이면 추력 요구가 있는지로 thrust · non-thrust를 정하고 Check를 남깁니다.",
          "모르는 이름을 적었을 때만"),
    Check("Coupling dimension",
          "[ms:Actuators.thrust_stem_min_mm|베이스 스템 최소] ≤ [in:Coupling dimension] ≤ [ms:Actuators.thrust_stem_max_mm|베이스 스템 최대]  ·  "
          "기어 조합은 ≤ [ms:Gearboxes.stem_max_mm|기어 스템 최대]  ·  non-thrust는 보어 한도",
          "밸브 스템(축)의 굵기가 베이스 — 기어 조합은 기어 — 의 구멍에 맞는가를 봅니다. "
          "알려진 한도를 벗어나면 Fail(Match torque only면 Check)입니다. 한도를 벗어나지 않아도 마스터 데이터에 한도가 비어 있으면 Check입니다. "
          "Coupling이 thrust인데 Coupling dimension을 적지 않은 줄은 비교하지 않고 Check로 알립니다 — 사유에 스템 최대를 적습니다.",
          "Coupling dimension을 적었거나 Coupling이 thrust인 줄에만"),
    Check("Adaption",
          "[ms:Actuators.flange|모델 플랜지] ∈ [ms:Gearboxes.input_flanges|기어 입력 플랜지]  ·  "
          "[ms:Actuators.key_bore_min_mm|Key 베이스 보어 최소] ≤ [ms:Gearboxes.input_shaft_max_mm|기어 입력축 최대] ≤ "
          "[ms:Actuators.key_bore_max_mm|최대]  ·  "
          "[in:Flange] = [ms:Actuators.flange|모델 플랜지] 또는 [ms:Gearboxes.output_flanges|기어 출력 플랜지]",
          "서로 붙는가를 봅니다 — 액추에이터와 기어(기어가 받는 입력 플랜지 · 입력축 최대 지름), 조합과 밸브(줄에 적은 Flange). "
          "맞지 않으면 Fail이고(밸브 쪽 플랜지는 Adaption allowed면 어댑터로 붙이는 Check), master에 비교할 값이 빈 칸이면 Check입니다. "
          "기어 입력축 최대가 보어 최대보다 굵으면 더 가는 축이 되는지 확인하라는 Check입니다.",
          "기어 조합 또는 Flange를 적은 줄에만"),
    Check("Flange rating",
          "정격 ≤ [ms:Flanges.max_torque_nm|플랜지 최대 토크]  ·  요구 추력과 Resultant thrust ≤ [ms:Flanges.max_thrust_kn|플랜지 최대 추력]",
          "플랜지 이름마다 규격이 정한 토크 · 추력 한도를 조합의 출력(정격 · Resultant thrust)이 넘는가를 봅니다. "
          "밸브 토크가 0이라 Resultant thrust를 계산할 수 없어도 요구 추력이 한도를 넘으면 알립니다. "
          "사용하는 출력 플랜지를 확인합니다. 밸브와 출력 플랜지가 다르면 양쪽 한도를 한 줄에 표시합니다. "
          "넘어도 탈락이 아니라 Check입니다 — 설정 토크를 낮추거나 밸브메이커에 확인합니다. "
          "한도가 없으면 Check입니다. 기어 출력 플랜지 이름이 비어도 Check입니다. 줄에 Flange를 적었으면 Adaption에서 알립니다.",
          "줄에 Flange를 적었거나 기어 출력 플랜지가 N/A가 아닐 때만", uses=("액추에이터 토크", "밸브 쪽 정격 (CbRatedTorque)", "요구 추력", "Resultant thrust", "출력 플랜지")),
    Check("Gearbox", f"기어 입력 토크 ≤ {GEAR_IN}  ·  액추에이터 토크 ≤ {GEAR_IN}",
          "기어가 받을 수 있는 입력 토크 안에서 요구 토크를 낼 수 있는가를 봅니다. 필요한 입력(요구 토크 ÷ MA)이 기어 최대 입력보다 크면 Fail입니다. "
          "액추에이터 토크가 기어 최대 입력보다 크면 Check — 토크 스위치를 최대 입력 이하로 설정합니다.",
          "기어 조합에서 넘거나 기어 최대 입력이 빈 칸일 때만", uses=("기어 입력 토크", "액추에이터 토크")),
    Check("Gearbox RPM", "[ms:ActuatorSpeeds.rpm|rpm] ≤ [ms:Gearboxes.max_input_rpm|기어 최대 입력 회전수]",
          "액추에이터의 회전 속도가 기어가 받을 수 있는 입력 회전수 안인가를 봅니다. 넘으면 Check입니다(탈락은 아닙니다).",
          "기어 조합에서 넘을 때만"),
    Check("Power supply",
          "[set:Voltage] - [set:Phase] - [set:Frequency] ∈ [ms:ActuatorRanges.volts_std|표준 전압] · [ms:ActuatorRanges.volts_option|옵션 전압]",
          "줄의 전원(전압 - 상 - 주파수)으로 이 계열이 나오는가를 봅니다. 전원 사양에 없으면 Fail, 옵션 전압이면 OK(옵션이 붙습니다), 가능 여부를 모르면 Check입니다.",
          "Voltage를 적은 줄에만"),
    Check("Enclosure", "[set:Enclosure type] = Explosionproof → [ms:ActuatorRanges.exp|액추에이터 방폭] · [ms:GearboxRanges.exp|기어 방폭]",
          "방폭을 요구한 줄에서 액추에이터와 기어가 방폭으로 나오는가를 봅니다. 나오지 않으면 Fail, master에 빈 칸이면 Check입니다.",
          "Explosionproof인 줄에만"),
    Check("Starts", "[ms:ActuatorRanges.max_starts_per_hour|최대 starts/h] ≥ [set:Starts / hour]",
          "시간당 기동 횟수 요구를 이 계열이 감당하는가를 봅니다. 모자라면 Fail, 계열의 최대 starts/h가 master에 빈 칸이면 Check입니다.",
          "Starts / hour를 적은 줄에만"),
    Check("MAST", "Stall 토크 ≤ [in:MAST torque]  ·  stall 추력 ≤ [in:MAST thrust]",
          "오작동으로 액추에이터가 멈춰 설 때까지 밀 때(stall) 내는 가장 큰 토크 · 추력을 밸브 스템이 견디는가를 봅니다. "
          "MAST를 넘으면 Check입니다 — 탈락은 아니고, 토크 스위치 설정과 밸브메이커 확인이 남습니다.",
          "MAST를 적은 줄에만", uses=("Stall (MAST 비교)",)),
    Check("Rim pull", "핸드휠 림풀 ≤ Max rim pull",
          "핸드휠을 손으로 돌리는 힘(림풀)이 Max rim pull 안인가를 보는 판정입니다. master에 핸드휠 림풀 값이 없어 비교하지 못하고, Max rim pull을 정한 줄에 Check만 남깁니다.",
          "Max rim pull을 정했을 때만"),
    Check("Thrust compensation base",
          "Linear speed × 60 < [ms:ActuatorRanges.tcb_gate_mm_min|gate 추천 속도] 또는 [ms:ActuatorRanges.tcb_globe_mm_min|globe 추천 속도]",
          "스템이 움직이는 속도가 완충 베이스(Thrust compensation base)의 추천 속도 이상인가를 봅니다. "
          "이상이면 Check — 완충 베이스 적용을 확인합니다. 미만이면 줄이 나오지 않습니다.",
          "직결 thrust 줄에서 추천 속도 이상일 때만", uses=("Linear speed", "Thrust compensation base")),
)

SAFETY_NAMES = tuple(f"Safety factor {name}" for name in batch.SAFETY_HEAD[2:])  # Seating · Modulating · Included
TOKEN = re.compile(r"\[(in|set|ms):([^\]|]+)(?:\|([^\]]+))?\]")


def check_words() -> None:
    """식 · 판정에 적은 이름이 정의에 있는가, 판정이 경고 이름마다 하나이고 뜻이 있는가 — 아니면 멈춘다(틀린 이름을 실은 페이지를 만들지 않는다)."""
    inputs = {c.label for c in batch.NAMED_COLUMNS}
    settings = {c.label for c, _ in batch.SETTINGS_ROWS} | set(SAFETY_NAMES)
    wrong = []
    for f in (*FORMULAS, *CHECKS):
        for kind, name, _ in TOKEN.findall(f.formula):
            sheet, _, column = name.partition(".")
            if ((kind == "in" and name not in inputs) or (kind == "set" and name not in settings)
                    or (kind == "ms" and (sheet not in SHEETS or column not in SHEETS[sheet].keys))):
                wrong.append(f"{f.label}: {kind}:{name}")
    if len({f.label for f in FORMULAS}) != len(FORMULAS):
        wrong.append("같은 이름의 식이 둘이다")
    if sorted(c.label for c in CHECKS) != sorted(WARNING_NAMES):
        wrong.append(f"판정(CHECKS)과 경고 이름이 다르다: {sorted({c.label for c in CHECKS} ^ set(WARNING_NAMES))}")
    wrong += [f"{c.label}: 뜻(why)이 비었다" for c in CHECKS if not c.why.strip()]
    by_label = {f.label: f for f in FORMULAS}
    for c in CHECKS:  # 판정이 쓰는 수식은 식의 표에 있고 뜻이 적혀 있어야 한다
        wrong += [f"{c.label}: 수식 {name}이 식의 표에 없다" for name in c.uses if name not in by_label]
        wrong += [f"{name}: 수식의 뜻(why)이 비었다" for name in c.uses if name in by_label and not by_label[name].why.strip()]
    if wrong:
        raise SystemExit(f"tools/make_sizing_page.py의 식 · 판정(FORMULAS · CHECKS)에 정의에 없는 이름이 있다: {wrong}")


def show(value: Any, unit: str = "") -> str:
    """값 → 글자(+ 단위). 빈 칸은 ""이고(페이지에서 '빈 칸'으로 보인다) 0으로 바꾸지 않는다. N/A는 그대로."""
    if value is NA:
        return str(NA)
    if value is None or value == "" or (isinstance(value, (list, tuple, set, frozenset)) and not value):
        return ""
    if isinstance(value, bool):
        text = "Yes" if value else "No"
    elif isinstance(value, (int, float)):
        text = f"{value:,.0f}" if float(value).is_integer() else f"{value:,.6f}".rstrip("0").rstrip(".")
    elif isinstance(value, (list, tuple, set, frozenset)):
        text = ", ".join(show(v) for v in value)
    else:
        text = str(value)
    return f"{text} {unit}" if unit else text


def collect(master: Path, stamp: str) -> dict[str, Any]:
    """탭마다 예시 한 줄을 그 원본 폴더로 사이징해, 페이지에 실을 것을 글자의 묶음으로 모은다. 프로젝트 파일을 쓰지 않는다."""
    check_words()
    session = SizingSession(master_dir=master, persist=False)
    session.import_batch(EXAMPLE.read_bytes(), EXAMPLE.name)
    blocked = session.match_blocked()
    if blocked:
        raise SystemExit(f"예시를 사이징하지 못했다: {blocked}")
    session.match()
    lines = {row["valve_tag"]: row["line_id"] for row in session.batch_rows()}
    return {"stamp": stamp, "tabs": [tab(session, key, lines[tag], tag) for key, _, tag in TABS]}


def by_name(trace: list[dict[str, str]], key: str) -> dict[str, str]:
    """계산 근거를 이름 → 값으로. 같은 이름의 줄이 여럿이면(출력 플랜지 — 기어가 내는 플랜지마다 한 줄) 낸 차례대로 " / "로 잇는다 — 하나도 빼지 않는다."""
    out: dict[str, str] = {}
    for line in trace:
        out[line["label"]] = f'{out[line["label"]]} / {line[key]}' if line["label"] in out else line[key]
    return out


def tab(session: SizingSession, key: str, line_id: str, tag: str) -> dict[str, Any]:
    """탭 하나에 실을 것 — 그 예시 줄의 입력 · 계산 근거 · 판정 줄 · 결과."""
    form = {f["field"]: f for group in session.input_form(line_id) for f in group["fields"]}
    typed, req, detail, s = session.line_inputs(line_id), session.requirement(line_id), session.line_detail(line_id), session.settings
    if not detail["trace"]:
        raise SystemExit(f"예시 {tag}에 맞는 조합이 나오지 않았다: {detail['matching_result']}")
    if (" / " in detail["matching_result"]) != (key == "geared"):  # 탭의 이름이 약속한 것과 다른 결과를 싣지 않는다
        raise SystemExit(f"예시 {tag}의 결과({detail['matching_result']})가 {key} 탭에 맞지 않는다")
    units = {kind: s.units.label(kind) for kind in ("torque", "force", "length")}
    line_keys = {c.key for c in batch.LINE_COLUMNS}  # 줄에 적으면 Batch settings를 덮는 칸 — 줄에 적은 것만 보인다

    def cell(key: str) -> Any:
        if key in line_keys:
            return typed.get(key)
        return None if form[key]["computed"] else form[key]["value"]  # 계산한 값(Turns)은 입력이 아니다 — 빈 칸으로 보인다

    inputs = [[c.label, show(cell(c.key), units.get(c.unit, c.unit))] for c in batch.TEMPLATE_COLUMNS]
    inputs += [[c.label, show(typed[c.key], units.get(c.unit, c.unit))] for c in batch.NAMED_COLUMNS  # 16칸 밖에 그 줄이 더 적은 열
               if c.key in line_keys and c.key not in batch.TEMPLATE_KEYS and show(typed.get(c.key))]
    def setting(key: str) -> Any:
        """Batch settings의 값 — 비운 액추에이터 계열 목록만 원본의 기본 계열로 보인다. 끈 설정(No) · 0은 그대로 보인다."""
        return session.catalog.default_ranges() if key == "actuator_ranges" and not getattr(s, key) else getattr(s, key)

    settings = [[c.label, show(setting(c.key), c.unit)] for c, _ in batch.SETTINGS_ROWS]
    safety = (req.seating_safety_factor_pct, req.modulating_safety_factor_pct, req.included_safety_factor_pct)
    settings += [[name, show(value, "%")] for name, value in zip(SAFETY_NAMES, safety, strict=True)]
    values, exprs = by_name(detail["trace"], "result"), by_name(detail["trace"], "expr")  # exprs = 엔진이 숫자를 넣어 적은 식
    if req.stroke_time_window:
        values[WINDOW] = "{:.1f}–{:.1f} s".format(*req.stroke_time_window)
        t, lo, hi = show(req.line.required_stroke_time_s), show(req.settings.stroke_time_tolerance_min_pct), show(req.settings.stroke_time_tolerance_max_pct)
        exprs[WINDOW] = f"{t} × (1 − {lo}%) … {t} × (1 + {hi}%)"
    checks: dict[str, list[list[str]]] = {}  # 경고 이름 → 이 조합에 엔진이 낸 줄 [결과, 사유 글] — 낸 차례대로, 하나도 빼지 않는다
    for k in detail["checks"]:
        checks.setdefault(k["name"], []).append([k["status"], k["message"]])
    shown = {row["label"]: row["value"] for panel in detail["performance"] if panel["title"] == "Output performance" for row in panel["rows"]}
    named = {key: show(form[key]["value"]) for key in ("valve_type", "valve_size", "valve_class")}
    valve = " ".join(part for part in (named["valve_type"], named["valve_size"], f'Class {named["valve_class"]}' if named["valve_class"] else "") if part)
    return {"key": key, "example": f"{valve} ({tag}, 지어낸 값)", "inputs": inputs, "settings": settings, "values": values, "exprs": exprs, "checks": checks,
            "result": detail["matching_result"], "status": detail["status"],
            "performance": [[key, "" if shown[key] == "—" else shown[key]] for key in RESULT_KEYS]}


def esc(value: Any) -> str:
    return html.escape(str(value), quote=True)


def pairs(rows: list[list[str]]) -> str:
    """이름과 값의 줄. 값이 빈 칸이면 '빈 칸'이라고 적는다."""
    return "".join(f'<span class="kv{"" if value else " none"}"><i>{esc(name)}</i><b>{esc(value) if value else "빈 칸"}</b></span>'
                   for name, value in rows)


def formula_html(text: str) -> str:
    """식의 글 → HTML. Input에서 오는 이름과 master에서 오는 이름에 색을 입힌다."""
    out, at = [], 0
    for m in TOKEN.finditer(text):
        kind, name, label = m.groups()
        out.append(f'{esc(text[at:m.start()])}<span class="{"m" if kind == "ms" else "i"}">{esc(label or name)}</span>')
        at = m.end()
    return "".join(out) + esc(text[at:])


def formula_row(f: Formula, values: dict[str, str]) -> str:
    """계산식 한 줄 — 이름, 식, 오른쪽에 예시의 값. 이 예시에 없는 줄은 값 자리에 어느 때 나오는지를 적는다."""
    on = f.label in values
    value = values[f.label] if on else f"— {f.when}" if f.when else "—"
    return (f'<li class="{"on" if on else "off"}"><b>{esc(f.label)}</b><span class="f">= {formula_html(f.formula)}</span>'
            f'<span class="v">{esc(value)}</span></li>')


def used_row(f: Formula, values: dict[str, str], exprs: dict[str, str]) -> str:
    """판정이 쓰는 수식 하나 — 이름 = 식, 그 아래에 엔진이 숫자를 넣은 식 → 결과, 그 수식의 뜻. 이 예시에 없는 수식은 숫자 자리에 어느 때 나오는지를 적는다."""
    on = f.label in values
    number = f"= {exprs[f.label]} → {values[f.label]}" if on else f"— {f.when}" if f.when else "—"
    return (f'<p class="{"on" if on else "off"}"><b>{esc(f.label)}</b> <span class="f">= {formula_html(f.formula)}</span>'
            f'<span class="n">{esc(number)}</span><small>{esc(f.why)}</small></p>')


def check_row(c: Check, lines: list[list[str]], values: dict[str, str], exprs: dict[str, str]) -> str:
    """판정 한 줄 — 이름, 비교하는 식, 오른쪽에 결과(줄이 여럿이면 가장 무거운 것). 그 아래에 차례로: 수식(비교하는 값을 낸 식 · 숫자 · 수식의 뜻),
    결과(엔진이 낸 줄 모두 — 결과 + 값이 든 사유 글), 뜻(판정의 뜻). 이 예시에서 줄이 나오지 않은 판정은 결과 자리에 어느 때 나오는지를 적는다."""
    by_text = {status.text: status for status in Status}
    by_label = {f.label: f for f in FORMULAS}
    value = worst([by_text[status] for status, _ in lines]).text if lines else f"— {c.when}" if c.when else "—"
    how = "".join(used_row(by_label[name], values, exprs) for name in c.uses)
    got = "".join(f'<span class="got"><i>{esc(status)}</i>{esc(message)}</span>' for status, message in lines)
    return (f'<li class="{"on" if lines else "off"}"><b>{esc(c.label)}</b><span class="f">{formula_html(c.formula)}</span>'
            f'<span class="v">{esc(value)}</span>'
            + (f'<i class="k">수식</i><div class="how">{how}</div>' if how else "")
            + (f'<i class="k">결과</i><div class="gots">{got}</div>' if got else "")
            + f'<i class="k">뜻</i><span class="why">{esc(c.why)}</span></li>')


def fill(text: str, marks: dict[str, str]) -> str:
    """틀의 {{자리}}에 값을 넣는다. 자리가 없으면 멈춘다."""
    for mark, value in marks.items():
        if mark not in text:
            raise SystemExit(f"{TEMPLATE.name}에 {mark} 자리가 없다")
        text = text.replace(mark, value)
    return text


def build(content: dict[str, Any]) -> str:
    """모은 내용 → 페이지. 틀의 상자 셋(<!--panel--> 사이)을 탭마다 채운다. 엔진이 낸 계산 근거 · 경고의 이름이 식 · 판정의 표에 없으면 멈춘다."""
    check_words()
    tabs = content.get("tabs") or []
    if [t["key"] for t in tabs] != [key for key, _, _ in TABS]:
        raise SystemExit(f"내용의 탭이 {[key for key, _, _ in TABS]}가 아니다 — 페이지를 다시 만든다")
    missing = sorted({name for t in tabs for name in t["values"]} - {f.label for f in FORMULAS}) \
        + sorted({name for t in tabs for name in t["checks"]} - {c.label for c in CHECKS})
    if missing:
        raise SystemExit(f"엔진이 낸 이름이 tools/make_sizing_page.py의 식 · 판정(FORMULAS · CHECKS)에 없다: {missing}")
    if any(set(t.get("exprs", {})) != set(t["values"]) for t in tabs):
        raise SystemExit("내용에 숫자를 넣은 식(exprs)이 계산 줄마다 있지 않다 — 페이지를 다시 만든다")
    parts = re.split(r"<!--/?panel-->", TEMPLATE.read_text(encoding="utf-8"))
    if len(parts) != 3:
        raise SystemExit(f"{TEMPLATE.name}에 <!--panel--> … <!--/panel-->이 한 벌 있어야 한다")
    head, panel, tail = parts
    for key, label, _ in TABS:
        if f'id="tab-{key}"' not in head or f'<label for="tab-{key}">{esc(label)}</label>' not in head:
            raise SystemExit(f"{TEMPLATE.name}에 {label} 탭의 단추(tab-{key})가 없다")
    panels = "".join(fill(panel, {
        "{{key}}": esc(t["key"]), "{{example}}": esc(t["example"]), "{{inputs}}": pairs(t["inputs"]), "{{settings}}": pairs(t["settings"]),
        "{{formulas}}": "".join(formula_row(f, t["values"]) for f in FORMULAS),
        "{{checks}}": "".join(check_row(c, t["checks"].get(c.label, []), t["values"], t["exprs"]) for c in CHECKS),
        "{{result}}": esc(t["result"]), "{{status}}": esc(t["status"]), "{{performance}}": pairs(t["performance"])}) for t in tabs)
    page = fill(head + panels + tail, {"{{stamp}}": esc(content["stamp"])})
    return fill(page, {"{{state}}": json.dumps(content, ensure_ascii=False).replace("</", "<\\/")})


def state_of(page: str) -> dict[str, Any]:
    """만들어진 페이지에 담긴 내용 — 같은 내용으로 다시 만들어 비교할 때 쓴다."""
    return json.loads(re.search(r'<script type="application/json" id="page-state">(.*?)</script>', page, re.S).group(1))


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build docs/MULTITURN_SIZING.html — multi-turn sizing on one page: input, sizing, result.")
    parser.add_argument("--master", type=Path, default=ROOT / "master", help="master data folder (default: master/)")
    parser.add_argument("--out", type=Path, default=PAGE, help="page to write (default: docs/MULTITURN_SIZING.html)")
    args = parser.parse_args(argv)
    page = build(collect(args.master, f"{date.today():%Y-%m-%d}"))
    args.out.write_text(page, encoding="utf-8", newline="\n")
    print(f"{args.out}  ({len(page.encode('utf-8')) / 1e3:.0f} kB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
