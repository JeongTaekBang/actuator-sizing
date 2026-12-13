---
type: learning-note
tags:
  - 사이징
  - 배움
  - 확인필요
created: 2026-12-07
updated: 2026-12-13
source:
  - "Inside Sales Guide PUB000-120-00 (ISG) p.11, 15–16, 56–57, 60, 69–72, 79–80, 84, 86, 97–98, 102 — 볼트 3_Resources/제품/Inside Sales Guide (Electric Powered Actuators).md"
  - "원본 master/sizing.xlsx — ActuatorRanges · Actuators · ActuatorSpeeds · Gearboxes (2026-12-07 읽음)"
  - "엔진 실행 결과 (2026-12-07 · 12-08, 고정본 tests/fixtures/master_backdata · X1은 원본 master/)"
  - "입력 양식 templates/valve_input.xlsx · example_batch.xlsx · 견적서 양식 templates/quotation.xlsx (2026-12-07 · 12-08 읽음)"
  - "볼트 3_Resources/제품/Noah MA.md · Noah MS.md · IQ3.md · 기어박스.md"
  - "원본 정의 sizing/master/schema.py · 원본 안내 docs/MASTER_GUIDE.md · 엔진 실행 (2026-12-09, 원본 master/) — 갈래 M"
  - "NOAH MA 카탈로그 국문(2026-01) · 영문(2026-05)의 Base 표 · 엔진 실행 (2026-12-13, 원본 master/, 명령줄 run) — T4 · T9"
---

# 배움 노트 — 사이징을 이해하려고 묻고 답한 것

> [!abstract] 이 문서
> 사이징 시트 · SST · 우리 도구를 보다가 생긴 물음과 답을 모은다. 갈래(밸브 · 액추에이터 · 토크 설정 · 기어박스 · Batch settings · 입력 양식 · 우리 도구 · 원본)로 나누고,
> 물음마다 **짧은 답 → 풀이 → 근거** 차례로 적는다.
> 규칙을 정하는 문서가 아니다. 정한 것은 [DESIGN.md](DESIGN.md), SST에서 확인한 것은 [sst.md](sst.md), 숲을 보는 지도는 [MAP.md](MAP.md)에 있다.

## 쓰는 법
- 새 물음은 맞는 갈래 아래에 `### 번호. 물음`으로 더한다. 번호는 갈래 글자 + 차례(V1, A1 …)이고, 한번 붙인 번호는 바꾸지 않는다.
- 답은 짧은 답 → 풀이 → 근거 차례다. 근거를 찾지 못한 것은 "확인필요"라고 적고 맨 아래 [아직 모르는 것](#아직-모르는-것-확인필요)에도 올린다.
- 읽어 낸 것(문서에 적혀 있지 않고 숫자에서 짐작한 것)은 "(해석)"이라고 붙인다.
- 숫자는 코드로 계산한 것만 적는다. 실견적의 줄은 따라가 보는 예로만 쓴다 — 규칙 · 원본 값의 근거가 아니다.
- "한눈에" 표에 한 줄을 더하고, 머리의 `updated`와 맨 아래 "바뀐 기록"을 고친다.
- 갈래 하나가 길어지면 `docs/learn/` 폴더의 노트 여러 개로 나눈다(이 문서는 차례로 남긴다).
- 쪽수는 PDF 쪽 번호다(볼트 노트의 `#page=` 와 같다).

## 한눈에
| 번호 | 물음 | 짧은 답 |
|---|---|---|
| [V1](#v1-butterfly가-part-turn이라는-것은-사이징에서-무슨-뜻인가) | Butterfly가 part-turn이라는 뜻 | 스템이 90° 돌기만 한다. 추력은 없고 토크만 본다 |
| [V2](#v2-class-150--dn600은-계산에-들어가나) | Class 150# · DN600은 계산에 들어가나 | 들어가지 않는다. 요구 토크의 전제다 |
| [V3](#v3-torque와-torque-x1은-무엇이-다른가) | Torque와 Torque X1 | 요구 토크와, 거기에 안전율을 곱한 값 |
| [V4](#v4-required-operating-time-10120초는-어떻게-쓰이나) | Required operating time 10~120초 | 액추에이터 속도(rpm)의 범위를 정한다 |
| [V5](#v5-mode의-onoff--inching--modulating은-무엇이-다른가) | ON/OFF · INCHING · MODULATING | 끝에서 끝으로만 / 중간에 조금씩 / 계속 맞춘다 |
| [V6](#v6-멀티턴-시트의-lift--pitch--start--tpi는-turns와-무슨-사이인가) | Lift · Pitch · Start · TPI와 Turns | Turns = Lift ÷ 리드, 리드 = Pitch × Start. Turns를 비우고 Stroke length · Stem pitch · Stem starts를 적으면 도구가 계산한다 |
| [V7](#v7-인치당-5초는-무엇인가) | 인치당 5초 | 작동시간이 사양에 없을 때의 기본값. 밸브 크기 1인치마다 5초 |
| [V8](#v8-duty가-modulating이면-사이징-로직이-달라지나--iq는-s4-계열이-따로-있던데) | Duty가 Modulating이면 사이징 로직이 달라지나 | 흐름은 같다. 판정에서 모듈레이팅 정격(MA는 최대 토크의 50 %) ≥ 모듈레이팅 요구를 하나 더 본다. Rotork는 계열(IQM)을 따로 두고, MA는 같은 계열을 낮춰 본다 |
| [A1](#a1-motor-powerkw는-무슨-뜻인가) | Motor Power(kW) | 모터의 정격 출력. 토크 × 속도의 크기다 |
| [A2](#a2-iq3는-크기-이름뿐인데-ma는-왜-kw를-따로-적나) | IQ3는 이름뿐인데 MA는 왜 kW를 적나 | MA01은 몸체 이름이라 그 안의 모터를 따로 적는다 |
| [A3](#a3-액추에이터-torque-180은-어디서-오나) | 액추에이터 Torque 180 | 토크표의 한 칸(크기 · kW · Hz · rpm) |
| [A4](#a4-계산식의-138은-끼워-넣은-숫자인가) | 계산식의 138은 끼워 넣은 숫자인가 | 아니다. 원본 `Actuators`의 Key 베이스 최대 토크다. 뜻은 확인필요 |
| [A5](#a5-완충형-베이스는-무엇이고-시트의-완충형-베이스-시간-확인--적용-유무는-어떻게-나온-값인가) | 완충형 베이스와 시트의 시간 확인 · 적용 유무 | 스프링을 더한 Thrust 베이스 옵션(TCB). 시트의 시간은 Lift ÷ 10 — 10은 600 mm/min = 10 mm/s. FALSE(600 mm/min 이상)가 적용이다. 도구는 그때 Check를 낸다 |
| [S1](#s1-output-setting-torque는-무엇이고-어떻게-나온-숫자인가) | Output setting torque | 토크 스위치가 끊는 값. 선정이 아니라 설정이다 |
| [S2](#s2-왜-설정을-낮추나) | 왜 낮추나 | 100 %면 기어 최대 출력을 넘는다 |
| [S3](#s3-sst--inside-sales-guide에는-왜-이-칸이-없나) | SST · ISG에는 왜 없나 | 정격(스위치 100 %)으로 사이징하고 설정은 시운전 몫이다 |
| [S4](#s4-final-output-torque가-요구-토크보다-작다) | Final output이 요구보다 작다 | 65.8 %를 65 %로 내려 적은 결과다. 까닭은 모른다 |
| [S5](#s5-요구-토크를-채우는-설정-를-계산할-수-있나) | 요구 토크를 채우는 설정 %를 계산할 수 있나 | 요구 ÷ MA ÷ 모터 최대 토크. 1순위(0.4 kW)는 78.9 %. 2026-12-07부터 결과에 보인다 |
| [S6](#s6-설정-상한-92-는-무슨-뜻이고-모터-최대-150은-어느-값인가) | 설정 상한 92 %의 뜻 · 모터 최대 150의 출처 | 92 % = 138 ÷ 150. 150은 토크표(`ActuatorSpeeds`)의 최대 토크 칸이다 |
| [S7](#s7-resultant-thrust는-무슨-뜻인가) | Resultant thrust의 뜻 | 정격 토크까지 낼 때 스템에 걸리는 추력 = 요구 추력 × (정격 토크 ÷ 요구 토크). 추력 한도와 견준다 |
| [G1](#g1-part-turn은-025바퀴인데-turns-to-close는-왜-329인가) | 0.25바퀴인데 Turns to close는 32.9 | 0.25는 밸브, 32.9는 액추에이터가 도는 바퀴다 |
| [G2](#g2-기어비와-mechanical-advantage는-왜-따로-있나) | 기어비와 MA | 회전은 기어비만큼, 토크는 MA만큼 는다 |
| [G3](#g3-max-input--max-output-torque는-무엇을-막나) | Max input · Max output | 기어가 견디는 한도. 입력 × MA ≈ 출력 |
| [G4](#g4-final-operating-time은-어떻게-나오나) | Final operating time | Turns to close ÷ rpm × 60 |
| [G5](#g5-turns-to-close는-왜-기어-표에-있나) | Turns to close는 왜 기어 표에 있나 | 기어비 ÷ 4와 겹쳐서 2026-12-07에 열을 없앴다. 엔진이 계산한다 |
| [G6](#g6-adaption-경고의-입력-플랜지--축-미확인은-어디와-어디-사이인가) | Adaption 경고 "입력 플랜지·축 미확인" | 액추에이터와 기어박스 사이다. 원본의 그 칸이 비어 있다. 사유에 견준 값과 빈 값의 이름이 적힌다 |
| [B1](#b1-batch-settings의-adaption-allowed는-무엇인가) | Batch settings의 Adaption allowed | 플랜지가 달라도 어댑터로 붙이는 조합을 결과에 남긴다. 기본 꺼짐 |
| [X1](#x1-입력-양식-s열의-torque는-무엇이고-i열-valve-required-torque와-무슨-사이인가) | 입력 양식 S열의 Torque와 I열 | S열은 그 줄의 안전율(%)이다. 사이징 토크 = I열 × (1 + S %). 새 양식에서는 `Safety factor torque` 열을 더해 적는다 |
| [X2](#x2-입력-양식에-왜-output-열까지-들어-있나) | 입력 양식에 왜 Output 열이 있나 | SST Batch Table 그대로였기 때문이다. 2026-12-07부터 입력 양식에는 없다 — SST 표는 데이터시트로만 낸다 |
| [X3](#x3-입력-양식에-밸브-값만-적게-할-수-없나--데이터시트에는-sst-값이-다-나가나) | 밸브 값만 적게 할 수 없나 · 데이터시트에는 SST 값이 다 나가나 | 된다 — 입력 양식은 밸브 값 16칸짜리 시트 `Valves`다. 데이터시트는 그대로 SST 표 A–BC 전부다 |
| [X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나) | 양식에 MAST 칸이 없다 · 적으면 어떻게 쓰이나 | 2026-12-08부터 `MAST torque` · `MAST thrust` 두 칸이 있다. 적은 줄은 stall(정격의 1.5–2배)을 MAST와 견줘 Warnings에 `MAST` 줄을 낸다 — 떨어뜨리지 않는다 |
| [T1](#t1-우리-기어-표에-이-값들이-있나) | 우리 기어 표에 이 값들이 있나 | 네 값은 `Gearboxes` 시트에 있고, Turns to close는 엔진이 계산한다 |
| [T2](#t2-엔진은-이-줄에-무엇을-내나) | 엔진은 이 줄에 무엇을 내나 | 같은 조합이 Matched 안, 1순위는 한 단계 작은 모터 |
| [T3](#t3-데이터시트의-sst-표로-견적서의-detail-시트를-대체할-수-있나) | 데이터시트로 견적서 Detail을 대체할 수 있나 | 그대로는 안 된다 — Detail은 가격표이기도 하다. SST 열은 `{{line.열 키}}`로 Detail에 실을 수 있다 |
| [T4](#t4-입력-양식에-lift--pitch--tpi-칸이-없다--멀티턴-사이징에-맞지-않는-것-아닌가) | Lift · Pitch · TPI 칸이 없다 — 멀티턴에 맞지 않나 | 맞는다. Lift는 Stroke length 칸이고, 2026-12-07부터 Stem pitch · Stem starts 칸으로 Turns가 계산된다. 막히던 원본의 MA04–06 행은 2026-12-13에 들어갔다 |
| [T5](#t5-결과-카드에-완충형-베이스-정보가-왜-안-보였나) | 결과 카드에 완충형 베이스 정보가 왜 안 보였나 | 스템이 추천 속도보다 느린 줄이라서다. 2026-12-08부터 견준 값이 Coupling 카드와 Calculation에 늘 나온다 |
| [T6](#t6-경고를-보려면-줄마다-눌러야-하나--전체-줄을-경고-이름별로-보는-화면) | 경고를 보려면 줄마다 눌러야 하나 | 2026-12-08부터 격자의 열 보기 `Warnings`가 전체 줄 × 경고 이름을 한 표로 보인다(RQM Warnings 탭의 꼴). 노란 칸에 마우스를 올리면 사유 글이 뜬다 |
| [T7](#t7-줄이-많으면-격자가-너무-작다--크게-보고-엑셀로-받는-법) | 줄이 많으면 격자가 너무 작다 | 2026-12-08부터 [Expand]가 격자를 창 전체로 펼치고(지어낸 60줄 · 창 1600 × 900에서 11줄 → 24줄) [Export]가 지금 보는 표를 엑셀로 낸다(경고 사유는 둘째 시트) |
| [T8](#t8-low-torque-판정의-식은-무슨-뜻인가) | Low torque 판정의 식은 무슨 뜻인가 | 정격 ≥ 요구 토크는 통과 조건이고, Low torque는 못 채웠을 때의 경고 이름이다(토크가 모자란다). 정격 = 토크 스위치 100 %에서 밸브 쪽에 내는 토크 |
| [T9](#t9-멀티턴인데-coupling-dimension스템-지름-없이-추력만-주고-사이징을-요구하면-대응할-수-있나) | 멀티턴인데 스템 지름 없이 추력만 주고 사이징을 요구하면 | 사이징은 된다(토크 · 추력 · 작동시간). 스템이 베이스에 들어가는지는 보지 않고 Check도 내지 않는다 — 스템이 굵으면 붙지 않는 작은 크기가 1순위일 수 있다. 데이터시트의 Coupling max dimension을 견적 조건으로 적는다 |
| [M1](#m1-한-칸에-값이-여럿이면-세로줄로-적나--듀티-정격-s2--s4-ip67--ip68) | 한 칸에 값이 여럿이면 세로줄(`\|`)로 적나 — 듀티 정격 · IP | 아니다. 세로줄로 나누는 열은 일곱뿐이다. 듀티 정격 · 외함 등급은 글 칸이라 글로 같이 적고, 지금 판정에 쓰이지 않는다 |
| [M2](#m2-표준-핸들-열이-있는데-다른-핸들이-옵션이면-어디에-적나) | 표준 핸들 열이 있는데 다른 핸들이 옵션이면 | 표준은 계열 행에 하나만. 옵션인 핸들은 크기 행의 핸들 비가 `N/A`가 아니면 Product options에서 고른다. 골라도 Item name · 원가는 그대로다 |
| [M3](#m3-기본-제어-표기가-on-off뿐인데-modulating은-어디에-적나) | 기본 제어 표기가 ON-OFF뿐인데 MODULATING은 | 계열 행에 적지 않는다. 옵션 PCU의 표기(`Options.item_name_token`)에 있고, Duty가 Modulating인 줄에 PCU가 붙으면서 바뀐다 |
| [M4](#m4-비어-있으면-blank-cells에만-센다는-열은-엔진이-보지-않는-열인가) | 비어 있으면 Blank cells에만 센다는 열은 엔진이 보지 않는 열인가 | 그렇다. 열 개는 판정 · 계산 · 결과물 어디에서도 읽지 않아 채워도 결과가 같다. 빈 칸 692개 가운데 353개가 그 열이다. `Options.not_for`만 읽는 열이고, 빈 칸을 `N/A`처럼 본다 |
| [M5](#m5-원본의-값-하나하나는-사이징에-어떻게-들어가나) | 원본의 값 하나하나는 사이징에 어떻게 들어가나 | 다섯 갈래다: 계산에 꼭 필요한 값(비면 Not evaluable) · 한도와 견주는 값(비면 Check) · 붙는 조합을 가리는 값 · 넘으면 알리기만 하는 값(비면 견주지 않는다) · 결과에 적기만 하는 값. 열마다의 풀이는 원본 안내 4절에 있다 |
| [M6](#m6-flanges-시트는-iso-규격으로-채울-수-있나) | Flanges 시트는 ISO 규격으로 채울 수 있나 | 그렇다. ISO 5210의 표(F05–F60 열둘 — 토크 · 추력 · 볼트 원 · 볼트)로 채웠다. F20만 두 규격의 표에 없는 이름이라 삼보에 묻는다. 그때는 엔진이 이 값들을 읽지 않아 결과가 그대로였다 — 한도는 같은 날 Flange rating이 읽기 시작했다(M8) |
| [M7](#m7-기어박스와-밸브를-붙일-때-pcd를-본다던데-도구는-그것을-보나) | 기어박스와 밸브를 붙일 때 P.C.D를 본다던데, 도구는 그것을 보나 | 본다 — mm가 아니라 플랜지 이름으로. 이름(F10 · F14 …)이 곧 볼트 원과 볼트의 약속이다. 줄에 Flange를 적어야 견주고, 적지 않으면 보지 않는다. 기어는 출력 플랜지가 여럿이라 밸브 쪽을 알아야 하나를 고른다 |
| [M8](#m8-플랜지-이름만-견준다는데-볼트-원의-mm와-플랜지의-토크와-추력-한도도-봐야-하지-않나) | 플랜지 이름만 견준다는데, 볼트 원의 mm와 플랜지의 토크와 추력 한도도 봐야 하지 않나 | 한도는 봐야 한다 — 판정 Flange rating을 더했다. 밸브 쪽 플랜지의 규격 한도를 조합의 정격 토크 · Resultant thrust와 견주고, 넘으면 Check다(떨어뜨리지 않는다). mm는 따로 견주지 않는다 — 이름이 볼트 원을 정한다 |

## 따라가 본 줄 — DN600 버터플라이 + MA01 + SBWG-35-1SM
실견적 한 건의 첫 줄이다([tests/test_quote_lines.py](../tests/test_quote_lines.py)). 아래 물음은 모두 이 한 줄의 칸을 읽다가 나왔다.

| 묶음 | 시트의 칸 | 값 | 어디서 오나 |
|---|---|---|---|
| 밸브 | Type · Class · Size | BUTTERFLY · 150# · DN600 | 밸브 사양 |
| 밸브 | Torque | 4,808 N·m | 밸브메이커가 준 요구 토크 |
| 밸브 | Torque X1 | 4,808 N·m | 요구 토크 × 안전율 1 |
| 밸브 | Required operating time | 10~120 s | 고객 요구 |
| 밸브 | MODE | ON/OFF | 고객 요구 |
| 액추에이터 | Model · Motor power · RPM | MA01 · 0.75 kW · 19 | 고른 모델 |
| 액추에이터 | Torque | 180.0 N·m | 토크표의 최대 토크 |
| 액추에이터 | Output setting torque (%) | 65 % | 4,808 ÷ 40.6 = 118.4 → 180의 65.8 % |
| 액추에이터 | Output setting torque | 117.0 N·m | 180 × 65 % |
| 기어박스 | Type · Model | WORM · SBWG-35-1SM | 고른 기어 |
| 기어박스 | Ratio | 132:1 | 원본 값은 131.7 (시트는 반올림) |
| 기어박스 | Mechanical advantage | 40.6 | 기어 표 |
| 기어박스 | Turns to close | 32.9 | 131.7 ÷ 4 |
| 기어박스 | Final operating time | 103.9 s | 32.9 ÷ 19 × 60 |
| 기어박스 | Max input torque | 150 N·m | 원본 값은 150.4 |
| 기어박스 | Max output torque | 6,100 N·m | 기어 표 |
| 기어박스 | Final output torque | 4,750 N·m | 117.0 × 40.6 |

한 줄로: 4,808 N·m짜리 90° 밸브를, 180 N·m을 내는 다회전 액추에이터에 웜기어를 붙여 돌린다.
기어가 토크를 40.6배로 키우는 대신 액추에이터는 32.9바퀴를 돈다.

---

## V. 밸브 요구값

### V1. Butterfly가 part-turn이라는 것은 사이징에서 무슨 뜻인가
> **짧은 답** — 스템이 90° 돌기만 한다. 추력은 없고 토크만 본다.

- 버터플라이 · 볼 · 플러그는 90° 도는 밸브다. 직접 물리려면 part-turn 액추에이터를, multi-turn 액추에이터로 돌리려면 기어박스를 끼운다(ISG 밸브 표의 "PT/MT+GB").
- NOAH MA는 multi-turn이라, 우리 도구에서 part-turn 밸브는 늘 MA + 웜기어(SBWG) 조합이 된다. 조합의 Coupling type은 non-thrust다.
- 근거: ISG p.11 · 엔진 결과(`CouplingType = non-thrust`)

### V2. Class 150# · DN600은 계산에 들어가나
> **짧은 답** — 들어가지 않는다. 밸브메이커가 요구 토크를 낼 때 쓴 전제이고, 우리 쪽에서는 데이터시트에 그대로 싣는 칸이다.

- Class는 압력 등급, DN600은 구경(600 mm, 24")이다. 둘이 밸브의 크기와 받는 압력을 정하고, 그 결과가 요구 토크 4,808 N·m이다.
- 요구 토크가 class 압력 기준인지 운전 압력 기준인지에 따라 값이 달라진다. 토크가 스템 한도(MAST)에 걸리면 밸브메이커가 운전 압력 기준으로 다시 낼 수 있다.
- 엔진은 두 칸을 `ValveLine.valve_size` · `valve_class`로 읽어 싣기만 한다.
- 근거: ISG p.56 · [sizing/domain/requirement.py](../sizing/domain/requirement.py)

### V3. Torque와 Torque X1은 무엇이 다른가
> **짧은 답** — Torque는 밸브메이커가 준 요구 토크, X1은 거기에 안전율을 곱한 값이다. 이 줄은 ×1이라 둘이 같다.

- SST 이름으로는 seating torque × seating safety factor다.
- 결과의 % of Seating = 조합의 정격 토크 ÷ 밸브 요구 × 100이다.
- 입력 양식에서는 I열(요구 토크)과 S열(안전율 %)이다 → [X1](#x1-입력-양식-s열의-torque는-무엇이고-i열-valve-required-torque와-무슨-사이인가).
- 근거: [sst.md](sst.md) · 프로젝트 `CLAUDE.md`의 "SST에 맞춘다"

### V4. Required operating time 10~120초는 어떻게 쓰이나
> **짧은 답** — 90°를 여닫는 시간이 이 구간 안이면 된다. 구간이 액추에이터 속도(rpm)의 범위를 정한다.

- 식: 작동시간 = 입력 회전 ÷ rpm × 60. 뒤집으면 rpm = 입력 회전 ÷ 시간 × 60이다.
- 이 줄(입력 32.9바퀴): 120초에 맞추려면 16.45 rpm 이상, 10초에 맞추려면 197.4 rpm 이하다. 19 rpm이면 103.9초다.
- 엔진에는 Stroke time 120 s, 아래쪽 허용 91.7 %((120 − 10) ÷ 120)로 넣는다. 웜 조합은 최소 5초다.
- 같은 가격이면 요구 시간에 가장 가까운 속도가 먼저 온다.
- 근거: ISG p.80 · [DESIGN.md](DESIGN.md)(2026-12-02 결정, 웜 최소 5초) · [tests/test_examples.py](../tests/test_examples.py)

### V5. MODE의 ON/OFF · INCHING · MODULATING은 무엇이 다른가
> **짧은 답** — ON/OFF는 끝에서 끝으로만 움직인다(Isolating). INCHING은 중간에 조금씩 세운다(Regulating). MODULATING은 위치를 계속 맞춘다.

| 듀티 | 움직임 | ISG가 드는 정격 | MA 계열 (원본) |
|---|---|---|---|
| Isolating (on-off) | 전개 ↔ 전폐. 중간에 머무르지 않는다 | S2/S3 – 15분 – 60 starts/h (EN 15714-2 Class A) | S2-15분 |
| Inching (regulating) | 같은 밸브를 중간 위치에 조금씩 움직여 세운다 | 위와 같은 급 (Class B) | 확인필요 |
| Modulating | 제어 신호를 따라 계속 위치를 맞춘다 | S4 – 25 % – 1,200 starts/h | S4-35 %, 최대 토크의 50 % |

- 사이징에서 달라지는 것은 둘이다: 쓸 수 있는 토크(MA는 modulating이면 토크표의 절반 — 이 줄 조합이면 2,801 N·m)와 시간당 기동 횟수.
- 이 견적은 MODE로 토크를 가르지 않는다. 그래서 시험에서는 모든 줄을 Isolating으로 넣는다.
- 근거: ISG p.15–16 · 원본 `ActuatorRanges`(duty_rating · modulating_torque_pct) · [tests/test_quote_lines.py](../tests/test_quote_lines.py)

### V6. 멀티턴 시트의 Lift · Pitch · Start · TPI는 Turns와 무슨 사이인가
> **짧은 답** — 모두 Turns(끝에서 끝까지 스템 너트가 도는 바퀴 수)를 내는 재료다. Turns = Lift ÷ 리드, 리드 = Pitch × Start. 사이징에 들어가는 것은 Turns 하나다. Turns를 비우고 Stroke length(Lift) · Stem pitch · Stem starts를 적으면 도구가 이 식으로 계산한다.

| 칸 | 뜻 |
|---|---|
| Lift | 스템이 끝에서 끝까지 오르내리는 거리(mm). SST의 Stroke length다 |
| Pitch | 나사산과 옆 나사산 사이의 거리(mm) |
| Start | 나사 줄 수. 2면 나사가 두 줄 나란히 감겨 있다 |
| 리드 (lead) | 한 바퀴 돌 때 스템이 움직이는 거리 = Pitch × Start. 1줄 나사는 리드 = Pitch |
| TPI | 인치 나사(ACME)에서 1인치를 움직이는 데 드는 바퀴 수. 리드 = 1 ÷ TPI 인치 |
| Threads / Hand | TR = 사다리꼴(미터) 나사, LH = 왼나사(시계 방향으로 돌리면 닫힌다) |

- ISG: 게이트 밸브의 Turns는 늘 리드로 계산한다. 2줄 나사에 Pitch만 적혀 있으면 두 배로 해서 리드를 낸다.
- 인치 나사는 Turns = 행정(인치) × TPI다. ISG의 예: 20인치 × 4 TPI = 80바퀴.
- 시트의 두 줄(따라가 보는 예):

| 줄 | Lift | Pitch × Start = 리드 | Turns | rpm | 작동시간 = Turns ÷ rpm × 60 |
|---|---|---|---|---|---|
| GATE 600# DN550 | 487 mm | 10 × 2 = 20 mm | 24.35 (시트 24.4) | 34 | 43.0 s |
| GATE 150# DN450 | 405 mm | 7 × 1 = 7 mm | 57.86 (시트 57.9) | 72.5 | 47.9 s |

- 리드가 크면 Turns가 줄어 같은 rpm에서 빨리 닫힌다. 대신 같은 추력을 내는 데 토크가 더 든다(토크 ↔ 추력의 바꿈은 밸브 메이커가 준 Thrust · Torque 두 값에 이미 들어 있다 — 우리는 바꾸지 않는다).
- **우리 입력 양식** (2026-12-07부터): `Stroke length`(= Lift) · `Stem pitch` · `Stem starts` · `Turns` 칸. Turns를 적으면 그 값을 쓰고, 비우면 Stroke length ÷ (Stem pitch × Stem starts)로 계산한다. 화면의 Turns 칸에는 계산값이 흐리게 보이고, Calculation에 스템 리드 · Turns 줄이 나오고, 데이터시트 O열에는 사이징에 쓴 Turns가 나온다.
- Stem starts를 비우면 1로 보지 않는다(빈 칸 = 미확인). 한 줄 나사면 1을 적는다. 비어 있으면 그 줄은 "Turns가 없다 — Stem starts 값이 없어 Stroke length ÷ (Stem pitch × Stem starts)로 계산할 수 없다"로 [Match]가 막힌다.
- TPI 칸은 없다. Stem pitch에 25.4 ÷ TPI mm(길이 단위가 inch면 1 ÷ TPI)를 적는다 — TPI가 인치당 나사산 수이면 Stem starts는 줄 수 그대로, 인치당 바퀴 수(ISG의 쓰임)이면 Stem starts는 1이다 → [T4](#t4-입력-양식에-lift--pitch--tpi-칸이-없다--멀티턴-사이징에-맞지-않는-것-아닌가).
- 근거: ISG p.70–71 · 코드 계산(2026-12-07) · [sizing/domain/requirement.py](../sizing/domain/requirement.py)의 `ValveLine.turns` · [sizing/batch.py](../sizing/batch.py)의 `STEM_COLUMNS`

### V7. 인치당 5초는 무엇인가
> **짧은 답** — 작동시간이 사양에 없을 때 쓰는 업계 기본값이다. 밸브 크기 1인치(25 mm)마다 5초, 곧 1분에 12인치다. 시트는 DN ÷ 25 × 5로 적었다.

| 줄 | DN ÷ 25 × 5 | 요구 | 고른 조합 |
|---|---|---|---|
| GATE 600# DN550 | 110 s | ≤ 60 s | 43.0 s |
| GATE 150# DN450 | 90 s | ≤ 60 s | 47.9 s |

- ISG: 작동시간이 주어지지 않으면 이 값으로 넣고, 그렇게 했다고 견적에 적는다.
- 이 두 줄은 요구(≤ 60 s)가 있어서 이 값은 참고다. 요구가 기본값보다 훨씬 빠르다는 것을 보여 준다.
- 우리 도구는 Stroke time이 빈 줄에 이 값을 넣어 주지 않는다. 쓰려면 계산해서 Q열에 적는다.
- 근거: ISG p.60 · p.71 · p.72 · [V4](#v4-required-operating-time-10120초는-어떻게-쓰이나)

### V8. Duty가 Modulating이면 사이징 로직이 달라지나 — IQ는 S4 계열이 따로 있던데
> **짧은 답** — 흐름(입력 → 계산 → 판정 → 순위)은 같다. 달라지는 것은 판정에서 정격을 하나 더 본다는 것이다: 모듈레이팅 정격(MA는 최대 토크의 50 %) ≥ 모듈레이팅 요구. Rotork는 모듈레이팅용 계열을 따로 두고 SST가 Duty로 계열을 거르지만, NOAH MA는 계열이 하나라 같은 액추에이터를 낮춘 정격으로 본다.

- **Rotork(SST)** — Duty는 필수 입력이고 고를 수 있는 계열을 거른다. 계열 이름에 IQ와 IQM, IQT와 IQTM이 따로 있다 — M이 붙은 것이 모듈레이팅용이다(해석: 계열 이름과 SST의 액추에이터 값 `ModulatingDuty`에서). 모듈레이팅 듀티의 정격은 S4 – 25 % – 1,200 starts/h다([V5](#v5-mode의-onoff--inching--modulating은-무엇이-다른가)). 결과에는 Rated modulating torque와 % of Modulating이 따로 나온다.
- **NOAH MA(우리 원본)** — 계열 행이 하나다. 듀티 정격의 글은 "S2-15분 (ON-OFF), S4-35% 최대토크 대비 50% (MODULATING)"이고([M1](#m1-한-칸에-값이-여럿이면-세로줄로-적나--듀티-정격-s2--s4-ip67--ip68)), 판정이 읽는 숫자는 `modulating_torque_pct` = 50이다. 계열을 바꾸지 않고 같은 토크표를 절반으로 본다.
  모듈레이팅용 모델이 따로 있는 것이 아니다 — 같은 액추에이터에 옵션 PCU(비례제어: 4–20 mA 입력에 비례해 위치 제어)를 붙인 것이고, 그 옵션의 조건이 "최대 토크의 50% 미만으로 선정"이다(원본 `Options`의 PCU 행). MS 계열은 원본에 아직 없다(확인필요).
- **Duty가 Modulating인 줄에서 엔진이 달리 하는 것**

| 무엇 | Isolating | Modulating |
|---|---|---|
| 안전율 | Turn type × Duty 표의 Isolating 행 | 같은 표의 Modulating 행 (Seating % · Modulating % · Included %) |
| Low torque | 요구 토크 ≤ 정격 | 그대로 + **모듈레이팅 요구 ≤ 모듈레이팅 정격**. 모듈레이팅 정격 = 액추에이터 토크 × 계열 비율(기어 조합은 기어로 올린 값). 모듈레이팅 요구 = Modulating torque × (1 + Modulating %) ÷ (1 + Included %)이고, 줄에 Modulating torque가 없으면 시팅 요구다. 비율이 빈 칸이면 Check |
| Low thrust | 요구 추력 ≤ 추력 한도 | 그대로 + Modulating thrust를 적은 줄은 모듈레이팅 요구 추력 ≤ 추력 한도 — 넘으면 Fail, 넘지 않아도 Check(원본에 모듈레이팅 추력 정격이 없다) |
| 옵션 | 없다 | PCU가 붙고 Item name의 제어 자리가 MODULATING이 된다([M3](#m3-기본-제어-표기가-on-off뿐인데-modulating은-어디에-적나)) |

- **같은 것** — 작동시간 · 치수 · 플랜지 · 전원 · MAST · 순위. Starts도 Duty와 상관없다: 줄에 Starts / hour를 적었을 때만 `max_starts_per_hour`와 견준다. 듀티 정격의 글(S2 · S4)은 판정이 읽지 않는다.
- **돌려 본 것** — 한 페이지 자료([MULTITURN_SIZING.html](MULTITURN_SIZING.html))의 예시 줄(`EXAMPLE-1` — Valve required torque 250 N·m · thrust 60 kN)에서 Duty만 바꿨다(원본 `master/`, 2026-12-10):

| 줄의 Duty | 고른 조합 | Rated torque | % of Seating | 모듈레이팅 정격 | % of Modulating | 붙은 옵션 |
|---|---|---|---|---|---|---|
| Isolating | MA02 0.75kW 34rpm | 254 N·m | 102 % | 보지 않는다 | — | 없다 |
| Modulating | MA02 1.5kW 34rpm | 510 N·m | 204 % | 510 × 50 % = 255.0 N·m | 102 % | PCU |

  같은 크기에서 kW가 한 단계 올랐다 — 절반으로 본 정격이 요구 250 N·m를 채워야 하기 때문이다. 속도(34 rpm) · 작동시간(70.6 s)은 같다.
- **한계** — `modulating_torque_pct` · `max_starts_per_hour`는 계열에 값 하나다. Rotork처럼 모듈레이팅용 토크표를 따로 두지 않으므로, 크기 · 속도마다 비율이 다르거나 ON-OFF와 모듈레이팅의 starts/h가 다르면 지금 열로는 담지 못한다(확인필요).
- 근거: [sst.md](sst.md)(사용 안내서 5쪽 · 7쪽 · 계열 이름 · 결과 열) · ISG p.15–16 · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `ModulatingTorque` · `ModulatingThrust` · `Starts` · [sizing/domain/requirement.py](../sizing/domain/requirement.py)의 `safety` · [sizing/domain/configuration.py](../sizing/domain/configuration.py)의 `duty=Modulating` · 원본 `master/sizing.xlsx`의 MA 행 · 엔진 실행(2026-12-10, 원본 `master/`)

볼트에서 더 읽기: [[전동 액추에이터]] · [[Inside Sales Guide (Electric Powered Actuators)]]

---

## A. 액추에이터

### A1. Motor Power(kW)는 무슨 뜻인가
> **짧은 답** — 모터의 정격 출력이다. 힘이 아니라 "토크 × 속도"의 크기라서, 같은 kW에서는 빠르게 돌릴수록 낼 수 있는 토크가 줄어든다.

MA01 · 3상 · 60 Hz의 최대 토크(N·m) — 원본 `ActuatorSpeeds`:

| kW \ rpm | 19 | 24.5 | 34 | 43 | 56 | 72.5 | 100 | 127 | 146 |
|---|---|---|---|---|---|---|---|---|---|
| 0.2 | 75 | 75 | 60 | 50 | 50 | | | | |
| 0.4 | 150 | 150 | 125 | 101 | 101 | 78 | 58 | | |
| 0.75 | 180 | 180 | 180 | 180 | 180 | 144 | 107 | 88 | 76 |

- kW가 클수록 같은 속도에서 토크가 크고, 더 빠른 속도까지 고를 수 있다.
- 0.75 kW가 56 rpm까지 180에서 평평한 것은 모터가 아니라 그 크기(MA01)의 기계 한도로 읽힌다(해석).
- 검산: 180 N·m × 19 rpm은 출력 358 W다. 모터 750 W와의 차이는 액추에이터 안 감속의 손실과 여유로 읽힌다(해석).
- 밸브 축에서 실제로 쓰는 일률은 4,750 N·m × 90° ÷ 103.9초 = 72 W다. 느리게 돌리니 큰 토크가 나오는 것이다.
- kW가 바꾸는 것: 낼 수 있는 토크와 속도, 가격, 전기 쪽(전류 · 차단기 · 케이블). MA 카탈로그에는 전류가 없다.
- 근거: 원본 `ActuatorSpeeds` · 볼트 `Noah MA.md`

### A2. IQ3는 크기 이름뿐인데 MA는 왜 kW를 따로 적나
> **짧은 답** — 이름을 붙이는 단위가 다르다. IQ는 몸체 안의 단계마다 이름이 있고, NOAH 국내 이름 MA01은 몸체 이름이라 그 안의 모터를 따로 적어야 한다.

| | 몸체 (플랜지) | 그 안의 단계 | 모델을 정하는 것 |
|---|---|---|---|
| IQ3 | IQ size 1 (F10) | IQ10 · IQ12 · IQ18 — 34 · 81 · 108 N·m | 크기 이름 + rpm |
| NOAH MA (국내 이름) | MA01 (F10) | 0.2 · 0.4 · 0.75 kW — 75 · 150 · 180 N·m | 크기 + kW + rpm |
| NOAH MA (해외 번호) | | MA001 · MA002 … (크기 순, 그 안에서 kW 순) | 번호 + rpm |

- 그러니 "MA01 0.75 kW"가 IQ의 "IQ18"과 같은 자리의 이름이다. 해외 번호 MA001–006이 국내 MA01 · MA02에 해당한다.
- IQ도 토크가 속도마다 다르다 — 크기 이름 뒤에 rpm이 붙어야 모델이 정해지는 것은 같다.
- 우리 원본도 이 모양이다: 크기(`ActuatorSizes`) 아래에 `ActuatorSpeeds`(상 · kW · Hz · rpm → 최대 토크)가 달린다. 조합 이름은 "MA01 0.75kW 19rpm"이다.
- 근거: 볼트 `IQ3.md`(크기별 몸체 · 플랜지 표) · `Noah MA.md`(모델 구분) · 원본 `Actuators` · `ActuatorSpeeds`

### A3. 액추에이터 Torque 180은 어디서 오나
> **짧은 답** — 토크표의 한 칸이다: MA01 · 3상 · 0.75 kW · 60 Hz · 19 rpm의 최대 토크 180 N·m.

- 시트는 180을 그대로 쓴다.
- 엔진은 이 조합에서 min(모터 최대 180, Key 베이스 최대 토크 138) = 138 N·m을 쓴다. 138이 무엇의 한도인지는 열린 질문이다.
- 그래서 같은 조합의 "낼 수 있는 토크"가 시트 식으로는 6,100 N·m(기어 한도), 엔진으로는 5,603 N·m이다 → [T2](#t2-엔진은-이-줄에-무엇을-내나).
- 근거: 원본 `ActuatorSpeeds` · `Actuators`(key_max_torque_nm) · [DESIGN.md](DESIGN.md) 열린 질문 1

### A4. 계산식의 138은 끼워 넣은 숫자인가
> **짧은 답** — 아니다. 원본 `Actuators` 시트의 MA01 행, `key_max_torque_nm`(Key 베이스 최대 토크) 칸의 값이다. 카탈로그 Base 표의 F10 "최대 토크"다.

- 계산 표의 첫 줄이 출처를 적는다: "모터 최대 150, MA01 F10 NON-THRUST 최대 138 중 작은 값 → 138 N·m".
- 기어 조합은 액추에이터의 Key(non-thrust) 베이스로 기어 입력축을 돌린다. 그래서 그 베이스의 최대 토크가 액추에이터 토크의 위쪽 한도가 된다.
- 이 줄(MA01 0.4 kW 19 rpm / SBWG-35-1SM)의 차례:

| 차례 | 식 | 값 |
|---|---|---|
| 액추에이터 토크 | min(모터 최대 150, 베이스 138) | 138 N·m |
| 기어에 넣을 수 있는 토크 | min(138, 기어 최대 입력 150.4) | 138 N·m |
| 밸브 쪽 정격 | min(138 × MA 40.6, 기어 최대 출력 6,100) | 5,602.8 N·m |

- 크기마다 값이 다르다: MA01(F10) 138 · MA02(F14) 415 · MA03(F16) 833. 원본의 칸을 고치면 계산이 따라 바뀐다.
- **뜻은 확인필요다.** 카탈로그 Base 표의 최대 토크가 같은 크기의 모터 토크보다 작은 곳이 있다(F10 138 < 150 · 180). 어느 쪽이 출력 한도인지 정해지지 않았다. 엔진은 깎은 값으로 계산하되, 판정이 그 값에 달리면 Fail 대신 Check를 낸다.
- 근거: 원본 `Actuators` · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `ActuatorTorque` · `GearData` · 볼트 `Noah MA.md`(Base 표 · 확인 필요) · [DESIGN.md](DESIGN.md) 열린 질문 1

### A5. 완충형 베이스는 무엇이고 시트의 완충형 베이스 시간 확인 · 적용 유무는 어떻게 나온 값인가
> **짧은 답** — 완충 베이스(TCB, Thrust Compensation Base)는 MA · MS의 옵션이다. Thrust 베이스에 스프링을 더해, 스템이 빠르게 움직일 때의 축 방향 충격과 스템 하중을 받아 낸다. 시트의 숫자는 Lift ÷ 10이다. 10은 게이트 밸브의 추천 기준 속도 600 mm/min을 초로 바꾼 10 mm/s라서, 그 속도로 Lift를 다 움직이는 데 걸리는 시간(초)이 된다. 적용 유무 FALSE(작동시간이 그보다 짧다 = 600 mm/min 이상)가 완충 베이스를 단다는 쪽이고, 우리 도구는 그때 `Thrust compensation base` Check를 낸다.

- 카탈로그의 추천 조건은 동작 속도 globe 300 mm/min · gate 600 mm/min이다. 그 속도 이상인지 이하인지는 카탈로그에 표시가 없다. "고속 작동 때"의 하중을 받는 옵션이라는 글대로 "이상"으로 읽는다(원문서로는 확인필요).
- 시트의 세 칸을 다시 계산하면 이렇다:

| 줄 | Lift | 완충형 베이스 시간 확인 = Lift ÷ 10 | 고른 조합의 작동시간 | 스템 속도 = Lift ÷ 작동시간 | 적용 유무 |
|---|---|---|---|---|---|
| GATE 600# DN550 | 487 mm | 48.7 s | 43.0 s | 11.33 mm/s (680 mm/min) | FALSE |
| GATE 150# DN450 | 405 mm | 40.5 s | 47.9 s | 8.46 mm/s (508 mm/min) | TRUE |

- **시트의 식** (사용자가 시트에서 확인, 2026-12-07): 완충형 베이스 시간 확인 = Lift ÷ 10, 적용 유무 = Operating time(sec) > 완충형 베이스 시간 확인.
- **10이 들어간 까닭**: 600 mm/min ÷ 60 = 10 mm/s다. Lift(mm) ÷ 10(mm/s)은 단위가 초가 되어 작동시간과 바로 견줄 수 있다. 카탈로그의 gate 기준 속도를 초 단위로 바꿔 넣은 상수로 읽힌다(해석 — 시트에 그 설명은 없다). 같은 식이면 globe(300 mm/min = 5 mm/s)는 Lift ÷ 5가 된다.
- 그래서 적용 유무는 "스템 속도(Lift ÷ 작동시간)가 10 mm/s보다 느린가"와 같은 판별이다. 8.46 mm/s → TRUE, 11.33 mm/s → FALSE.
- **FALSE가 "완충 베이스를 단다"이다** (사용자가 그렇게 읽었다, 2026-12-07). 칸 이름(적용 유무)만 보면 TRUE가 적용처럼 보이지만, 식은 "600 mm/min보다 느린가"를 묻는다. TRUE = 느려서 완충 베이스 없이 된다, FALSE = 600 mm/min 이상이라 단다. 카탈로그의 "고속 작동 때"라는 글과 맞는 쪽이 이것이다. 시트를 만든 쪽의 설명은 보지 못했고 카탈로그도 이상 · 이하를 적지 않아, 도구는 이것을 판정(충족 · 탈락)이 아니라 Check로만 낸다.
- 옆 칸 "인치당 5초"는 다른 것이다 → [V7](#v7-인치당-5초는-무엇인가).
- **우리 도구** (2026-12-07부터):
  - Stroke length가 있는 Multi-turn 줄은 스템 속도를 낸다 — Linear speed = Stroke length ÷ 작동시간. SST 표에 원래 있던 AR열(mm/sec)이고, Output performance 카드 · Calculation · 데이터시트에 나온다.
  - 직결 Thrust 베이스 조합의 스템 속도가 계열의 추천 속도 이상이면 Warnings에 `Thrust compensation base` Check 한 줄이 나온다. 추천 속도는 원본 `ActuatorRanges`의 `tcb_gate_mm_min`(600) · `tcb_globe_mm_min`(300)이다. 조합을 떨어뜨리지 않고 순위도 바꾸지 않는다. 느리면 판정 줄이 없다 — 견준 값은 Coupling 카드의 `Thrust compensation base` 칸과 Calculation에 늘 나온다([T5](#t5-결과-카드에-완충형-베이스-정보가-왜-안-보였나)).
  - 밸브 종류는 Type(D열) 글에서 읽는다(gate · globe, 대소문자 무시). 둘 다 아니면 낮은 쪽(300)과 견주고 그렇게 했다고 적는다. 기어 조합은 보지 않는다(추력을 기어박스가 받는다).
  - 옵션 · 가격으로는 넣지 않는다 — 원본 `Options`에 TCB 행이 없다(PCU · EXP · HV600 셋). Check를 보고 사람이 정한다.
  - Check는 화면의 Warnings 탭과 명령줄 출력에 나온다. 데이터시트의 SST 표에는 규칙 경고를 싣는 칸이 없어 Linear speed 값만 나온다.
- **엔진에 돌려 본 것** — 시트의 두 스템과 속도를 그대로 두고 요구 토크 · 추력은 지어낸 값으로 넣었다. 시트의 TRUE · FALSE와 같은 쪽이 나온다:

| 스템 (Type Gate) | 직결 조합의 속도 | Turns | 작동시간 | Linear speed | Warnings |
|---|---|---|---|---|---|
| Lift 405 · Pitch 7 × Starts 1 | 72.5 rpm | 57.857 | 47.9 s | 8.46 mm/sec (508 mm/min) | 없다 |
| Lift 487 · Pitch 10 × Starts 2 | 34 rpm | 24.35 | 43.0 s | 11.33 mm/sec (680 mm/min) | 스템 속도 680 mm/min ≥ Gate 추천 600 mm/min — 완충 베이스(TCB) 적용을 확인한다 |

- 근거: 볼트 `Noah MA.md`(옵션 표) · `Noah MS.md`(카탈로그 p.4 · p.9) · 원본 `Options` · `ActuatorRanges`(2026-12-07 읽음) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `ThrustCompensationBase` · `StrokeTime` · 엔진 실행(2026-12-07, 원본 `master/`)

볼트에서 더 읽기: [[Noah MA]] · [[Noah MS]] · [[IQ3]]

---

## S. 토크 설정

### S1. Output setting torque는 무엇이고 어떻게 나온 숫자인가
> **짧은 답** — 액추에이터의 토크 스위치가 끊는 값이다. 밸브에 필요한 만큼만 내도록 낮춰 잡은 설정값이고, 선정 결과가 아니다.

| 차례 | 값 | 식 |
|---|---|---|
| 기어 입력에 필요한 토크 (시트에 없다) | 118.4 N·m | 4,808 ÷ MA 40.6 |
| Setting % | 65 % | 118.4 ÷ 180 = 65.8 % → 65 % |
| Setting torque | 117.0 N·m | 180 × 65 % |
| Final output torque | 4,750 N·m | 117.0 × 40.6 |

- 근거: 시트의 칸을 원본 값으로 다시 계산했다

### S2. 왜 설정을 낮추나
> **짧은 답** — 고른 액추에이터가 필요한 것보다 세기 때문이다. 100 %로 두면 기어가 받는 토크가 한도를 넘는다.

- 100 %면 180 × 40.6 = 7,308 N·m이라 기어 최대 출력 6,100을 넘는다. 기어를 지키려면 150.4 ÷ 180 = 83.6 % 이하여야 한다.
- 밸브 쪽에서도 스템이 견디는 토크(MAST)를 넘지 않아야 한다.
- 견주어 보면: 0.4 kW(150 N·m)를 골랐다면 150 × 40.6 = 6,090이라 100 %여도 기어 한도 안이고, 설정은 78.9 %가 된다.
- 근거: 원본 `Gearboxes` · ISG p.56

### S3. SST · Inside Sales Guide에는 왜 이 칸이 없나
> **짧은 답** — 두 곳은 "정격 토크 = 토크 스위치 100 %"로 사이징한다. 설정값은 시운전에서 정하는 것이라 결과에 칸이 없다.

- ISG: 카탈로그 정격 토크는 토크 스위치를 100 %로 둔 값이다. IQ3의 설정 범위는 정격의 40–100 %다.
- SST 결과에는 Rated torque · % of Seating · Rated stall torque가 있고 설정 칸은 없다.
- 이 양식이 설정을 적는 것은, 큰 모터를 고르고 설정으로 낮추는 방식이라 설정값까지 있어야 선정이 맞기 때문으로 읽힌다(해석). 같은 견적의 다른 줄도 설정이 50–80 %다.
- 우리 도구는 2026-12-07부터 설정값을 계산해 보인다([S5](#s5-요구-토크를-채우는-설정-를-계산할-수-있나)). 조합을 고르는 데는 쓰지 않는 표시 값이다. 견적서 상세의 Output setting torque 칸은 양식에 이름을 적으면 찍힌다. 액추에이터 최대가 기어 최대 입력보다 크면 Gearbox 경고("토크 스위치를 최대 입력 이하로 설정")를 낸다.
- 공장이 이 값으로 설정해서 출고하는지는 확인하지 못했다(확인필요).
- 근거: ISG p.56 · p.79 · [sst.md](sst.md) · [DESIGN.md](DESIGN.md) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `GearboxInput` · `TorqueSetting` · [tests/test_quote_lines.py](../tests/test_quote_lines.py)

### S4. Final output torque가 요구 토크보다 작다
> **짧은 답** — 4,750 < 4,808이다(98.8 %). 필요한 65.8 %를 65 %로 내려 적은 결과다. 왜 내리는지는 모른다(확인필요).

| Setting % | 입력 N·m | 출력 N·m | 요구 대비 |
|---|---|---|---|
| 65 | 117.0 | 4,750 | 98.8 % |
| 66 | 118.8 | 4,823 | 100.3 % |
| 70 | 126.0 | 5,116 | 106.4 % |
| 83 | 149.4 | 6,066 | 126.2 % |
| 100 | 180.0 | 7,308 | 152.0 % (기어 최대 출력 6,100을 넘는다) |

- 근거: 원본 값으로 계산

### S5. 요구 토크를 채우는 설정 %를 계산할 수 있나
> **짧은 답** — 할 수 있다. 필요 설정 = 요구 토크 ÷ MA ÷ 모터 최대 토크다. 이 줄의 1순위(0.4 kW)는 78.9 %다. 넘으면 안 되는 위쪽 한도도 같이 나온다. 2026-12-07부터 결과에 두 값이 보인다.

- **아래쪽(필요 설정)**: 기어 입력에 필요한 토크 = 요구 토크(안전율을 넣은 값) ÷ MA = 4,808 ÷ 40.6 = 118.4 N·m. 이 숫자는 지금도 계산 표의 "기어 입력 토크" 줄에 있다. 모터 최대 토크로 나누면 %다.
- **위쪽(설정 상한)**: 조합이 낼 수 있는 한도 — 베이스 최대 토크 · 기어 최대 입력 · 기어 최대 출력 ÷ MA 가운데 작은 값. 밸브 쪽 정격 ÷ MA와 같다.

| 조합 (모두 SBWG-35-1SM · 19 rpm) | 모터 최대 N·m | 필요 설정 | 설정 상한 |
|---|---|---|---|
| MA01 0.4 kW | 150 | 78.9 % | 92.0 % |
| MA01 0.75 kW | 180 | 65.8 % | 76.7 % |
| MA02 0.75 kW | 390 | 30.4 % | 38.5 % |
| MA02 1.5 kW · 2.2 kW | 540 | 21.9 % | 27.8 % |
| MA03 2.2 kW | 980 | 12.1 % | 15.3 % |
| MA03 3.7 kW · 5.5 kW | 1,175 | 10.1 % | 12.8 % |

- 0.75 kW의 65.8 %는 [S1](#s1-output-setting-torque는-무엇이고-어떻게-나온-숫자인가)의 값과 같다.
- **큰 액추에이터일수록 필요 설정이 낮다**(10–30 %). IQ3의 설정 범위는 40–100 %인데 MA의 범위는 모른다(확인필요). 그래서 이 숫자로 조합을 떨어뜨릴 수는 없다.
- **전제**: 스위치 100 % = 토크표의 최대 토크다(ISG의 "정격 = 스위치 100 %"). MA의 설정 눈금이 그렇게 매겨지는지는 확인필요다.
- MA01 두 줄의 설정 상한은 베이스 최대 토크 138에서 온다. 그 값의 뜻은 확인필요다([A4](#a4-계산식의-138은-끼워-넣은-숫자인가)).
- **정한 것 (2026-12-07)**: 결과에 보인다. 판정 · 순위는 바꾸지 않는 표시 값이다. 이 줄의 1순위에서 나오는 모습:

| 보이는 곳 | 필요 설정 | 설정 상한 |
|---|---|---|
| Result 탭 Output performance 카드 | `Torque switch setting (min)` 118.4 N·m · 78.9 % | `Torque switch setting (max)` 138 N·m · 92 % |
| Calculation | 토크 스위치 설정 (필요): 4808.0 ÷ MA 40.6 ÷ 모터 최대 150 → 118.4 N·m (78.9%) | 토크 스위치 설정 (상한): 정격 5603 ÷ MA 40.6 ÷ 모터 최대 150 → 138.0 N·m (92.0%) |
| 견적서 `Detail` (양식에 적는 이름) | `{{line.setting_torque}}` · `{{line.setting_torque_pct}}` | `{{line.setting_torque_max}}` · `{{line.setting_torque_max_pct}}` |

- 견적서 양식의 OUTPUT SETTING TORQUE 두 칸은 `Detail!Z15`(%) · `AA15`(토크)다. 엑셀에서 그 칸에 `{{line.setting_torque_pct}}` · `{{line.setting_torque}}`를 적어 저장하면 다음 견적서부터 찍힌다. 적기 전에는 지금처럼 빈 칸이다.
- 직결은 ÷ MA가 없다: 필요 = 요구 토크, 상한 = 액추에이터 토크. 요구 토크가 없는 줄은 상한만 나온다.
- 올림 · 내림은 하지 않는다(78.9 %를 79나 80으로 바꾸지 않는다). 데이터시트(SST 표)에는 그 열이 없어 싣지 않는다.
- 근거: 엔진 실행(2026-12-07, 원본 `master/`) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `GearboxInput` · `TorqueSetting` · [sizing/service/views.py](../sizing/service/views.py)의 `performance` · [sizing/output/content.py](../sizing/output/content.py)의 `_quotation_line` · ISG p.56 · p.79

### S6. 설정 상한 92 %는 무슨 뜻이고 모터 최대 150은 어느 값인가
> **짧은 답** — 92 % = 138 ÷ 150이다. 이 조합에서 토크 스위치를 올려도 되는 위쪽 끝을 눈금(%)으로 적은 것이다. 150은 원본 `ActuatorSpeeds` 시트의 MA01 · 3상 · 0.4 kW · 60 Hz · 19 rpm 행, `max_torque_nm`(최대 토크) 칸이다.

- **138 N·m**은 이 조합에서 액추에이터가 내도 되는 가장 큰 토크다. 세 한도 가운데 가장 작은 값이다.

| 한도 | 액추에이터 쪽 값 | 원본 칸 |
|---|---|---|
| Key 베이스 최대 토크 | 138 N·m | `Actuators` MA01 `key_max_torque_nm` |
| 기어 최대 입력 | 150.4 N·m | `Gearboxes` SBWG-35-1SM `max_input_torque_nm` |
| 기어 최대 출력 ÷ MA | 6,100 ÷ 40.6 = 150.2 N·m | `max_output_torque_nm` · `mech_advantage` |

- **92 %** = 138 ÷ 150 × 100. 눈금 100 %를 모터 최대 토크(150)로 놓고, 138이 그 눈금의 어디인지를 적은 것이다.
- **읽는 법**: 스위치를 78.9 %보다 낮게 맞추면 밸브 요구 토크(4,808 N·m)를 못 채우고, 92 %보다 높게 맞추면 베이스 한도 138을 넘는다. 맞출 수 있는 띠가 78.9–92 %다.
- **150 = "모터 최대"**: 토크표(`ActuatorSpeeds`)에서 크기 · 상 · kW · Hz · rpm으로 찾은 행의 `max_torque_nm`이다. 계산 표에 "모터 최대 150"으로 나오는 값이 모두 이 칸이다. 같은 자리의 0.2 kW는 75, 0.75 kW는 180이다([A1](#a1-motor-powerkw는-무슨-뜻인가)의 표).
- **모터가 바뀌면 %만 바뀐다.** 138은 그대로인데 나누는 값이 달라진다: 0.75 kW(모터 최대 180)는 138 ÷ 180 = 76.7 %.
- **92가 두 번 나온다 — 서로 다른 값이다.** 같은 행의 `rated_torque_nm`(정격 토크) 칸이 92 N·m이다. 설정 상한 92 %(= 138 ÷ 150)와 숫자만 같다. 설정 %의 기준은 `max_torque_nm`이고, `rated_torque_nm`은 이 계산에 쓰지 않는다.
- 두 전제는 확인필요다: MA 설정 눈금의 100 %가 토크표의 최대 토크인가([S5](#s5-요구-토크를-채우는-설정-를-계산할-수-있나)), 138이 무엇의 한도인가([A4](#a4-계산식의-138은-끼워-넣은-숫자인가)).
- 근거: 원본 `ActuatorSpeeds` · `Actuators` · `Gearboxes`(2026-12-07 읽음) · 엔진 실행(2026-12-07, 원본 `master/`) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `TorqueSetting` · `ActuatorTorque`

### S7. Resultant thrust는 무슨 뜻인가
> **짧은 답** — 고른 액추에이터가 정격 토크까지 낼 때 스템에 걸리는 추력이다. Resultant thrust = 밸브 요구 추력 × (정격 토크 ÷ 밸브 요구 토크). 밸브가 달라고 한 추력이 아니라 액추에이터가 실제로 낼 수 있는 추력이라서, 이 값을 베이스(기어 조합이면 기어)의 추력 한도와 견준다.

> [!tip] 쉽게 말하면 — 힘이 셋이다
> 1. **필요한 힘** — 밸브를 닫는 데 드는 추력(요구 추력). 밸브메이커가 준다.
> 2. **실제로 걸릴 수 있는 힘** — 액추에이터가 제 힘(정격 토크)을 다 쓸 때 스템을 미는 추력. 이것이 Resultant thrust다.
> 3. **견디는 힘** — 그 추력을 받아 내는 베이스(또는 기어)의 한도(Rated thrust).
>
> 액추에이터는 늘 필요한 것보다 세게 고른다. 밸브가 끝에 닿거나 중간에 걸리면 액추에이터는 토크 스위치가 끊을 때까지 계속 돌리고, 스템은 그만큼 더 세게 민다.
> 그래서 "필요한 힘"만 보면 안 되고, "다 쓸 때 걸리는 힘"을 베이스가 견디는지도 본다 — 그것이 Resultant thrust 판정이다.
> 화면의 줄로는: 토크 18.7 kgf·m에 추력 4,354 kgf인 스템이라 토크 1 kgf·m마다 233 kgf를 민다. 액추에이터는 42.86 kgf·m까지 내므로 42.86 × 233 = 9,980 kgf까지 밀 수 있고, 베이스는 12,755 kgf까지 견딘다.

- **왜 토크에서 추력이 나오나.** 나사 스템은 토크를 추력으로 바꾸고, 그 비는 스템(지름 · 리드)이 정한다 — ISG는 stem factor라고 부른다. 밸브메이커가 "토크 x로 추력 y"라고 했는데 액추에이터가 1.5x를 내면 추력도 1.5y가 된다. 사이징한 액추에이터는 늘 요구보다 큰 토크를 내므로(안전율을 넣으면 더 크다) 추력도 요구보다 커진다.
- **돌려 본 줄** — 화면에서 본 게이트 줄([T4](#t4-입력-양식에-lift--pitch--tpi-칸이-없다--멀티턴-사이징에-맞지-않는-것-아닌가)의 GATE 150# DN450: 요구 18.7 kgf·m · 4,354.4 kgf · 안전율 50 %), MA02 2.2kW 72.5rpm 직결, 원본 `master/`, 2026-12-08:

| 값 | 식 | 결과 |
|---|---|---|
| 이 스템의 추력 ÷ 토크 | 4,354.4 ÷ 18.7 | 232.9 kgf / kgf·m |
| 요구 추력 (안전율을 넣은 값) | 4,354.4 × (1 + 50 %) | 6,532 kgf |
| Resultant thrust | 4,354.4 × 42.86 ÷ 18.7 | 9,980 kgf |
| Rated thrust (Thrust 베이스의 추력 한도) | 원본 값 | 12,755 kgf |

- **추력 판정은 둘이다.** Low thrust는 "추력 한도 ≥ 요구 추력"이다(12,755 ≥ 6,532 — 밸브에 필요한 만큼을 버티는가). Resultant thrust는 "정격 토크를 다 쓸 때의 추력 ≤ 추력 한도"다(9,980 ≤ 12,755 — 액추에이터가 낼 수 있는 만큼을 버티는가). 이 줄은 둘 다 맞아서 Warnings에 Resultant thrust 줄이 없다.
- **넘으면** Warnings에 `Resultant thrust` Check가 나온다. 같은 줄의 추력만 6,000 kgf로 키워 돌리니 Resultant가 13,751 kgf가 되어 "토크 스위치를 정격까지 쓰면 추력 13751 kgf > 베이스 12755.1 kgf — 설정 토크를 낮춘다"가 나왔다. 우리 도구는 이 조합을 떨어뜨리지 않는다 — 토크 스위치를 낮추면 추력도 같이 낮아지기 때문이다.
- **토크 스위치 설정과의 사이** ([S5](#s5-요구-토크를-채우는-설정-를-계산할-수-있나)): 설정을 필요 값(28.05 kgf·m · 65.5 %)에 맞추면 추력은 요구 추력 6,532 kgf이고, 100 %(42.86 kgf·m)까지 올리면 9,980 kgf다. Resultant thrust는 그 띠의 위쪽 끝이다. 이 스템에서 추력이 베이스 한도 12,755 kgf에 닿는 토크는 54.8 kgf·m라서, 이 조합의 정격으로는 닿지 않는다.
- **42.86 ÷ 18.7 = 2.29를 실제 안전율로 보면 된다** (사용자의 읽기, 2026-12-08). 요구 추력 = 밸브 추력 × 요청한 안전율(1.5) = 6,532 kgf이고, Resultant thrust = 밸브 추력 × 실제 안전율(2.29) = 9,980 kgf다. 화면의 % of Seating (torque) 229 %가 그 실제 안전율이다. ISG도 같은 말을 쓴다 — 정격 203 ÷ 요구 160을 "safety factor 1.27"이라고 부른다(p.84). 여유가 큰 조합일수록 Resultant thrust도 크다.
- **밸브 쪽에서 보면** 스템 · 볼트가 견뎌야 하는 추력이기도 하다(ISG는 볼트가 끊어지고 스템이 휜 사고를 예로 든다). 밸브가 견디는 한도(MAST)를 받았으면 MAST 칸에 적는다 — 그 판정은 stall 토크로 따로 본다([X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나)).
- **추력이 없는 줄에는 값이 없다.** 추력을 적지 않은 줄과 웜기어 조합(Part-turn)은 —다. 그래서 나사 스템 밸브는 토크와 추력을 같이 넣는다(ISG: 토크만으로 사이징하지 않는다).
- **ISG · SST의 예**: 160 N·m · 60 kN 밸브에 정격 203 N·m → 203 ÷ 160 = 1.268, 60 × 1.268 = 76.1 kN ≤ 베이스 100 kN(ISG p.84). SST 화면에서도 100 N·m · 10 kN 밸브에 정격 108 N·m 조합의 resultant가 10.8 kN이었다([sst.md](sst.md)).
- **확인하지 못한 것**: Resultant thrust가 한도를 넘는 조합을 SST가 결과에서 빼는지 경고만 하는지. ISG p.69는 도구가 그런 액추에이터를 돌려주지 않는다고 적고, RQM의 Warnings 표(p.102)에는 Resultant thrust 칸이 있다. 우리 도구는 Check로 남긴다.
- 근거: ISG p.69(Resultant thrust의 뜻 · stem factor) · p.84(예) · p.102(RQM Warnings) · [sst.md](sst.md)(식 확인) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `Thrust` · 엔진 실행(2026-12-08, 원본 `master/`)

---

## G. 기어박스

### G1. Part-turn은 0.25바퀴인데 Turns to close는 왜 32.9인가
> **짧은 답** — 0.25는 밸브(기어 출력축)가 도는 바퀴이고, 32.9는 그 90°를 만들려고 액추에이터(기어 입력축)가 도는 바퀴다.

- 식: 입력 회전 = 기어비 ÷ 4. 131.7 ÷ 4 = 32.9. (시트의 "132:1"은 반올림이다.)
- multi-turn 액추에이터는 90°를 모른다. 몇 바퀴 돌았는지를 세고 32.9바퀴에서 선다.
- SST(RQM)도 part-turn 줄의 밸브 Turns를 0.25로 채운다. 두 숫자는 같은 움직임을 기어의 앞뒤에서 본 것이다.
- 근거: ISG p.80 · p.86 · [rqm.md](rqm.md)

### G2. 기어비와 Mechanical Advantage는 왜 따로 있나
> **짧은 답** — 회전은 기어비만큼 늘고, 토크는 MA만큼만 는다. 둘의 차이가 효율이다.

- MA = 기어비 × 효율. 이 기어는 40.6 ÷ 131.7 = 0.31, 효율이 약 31 %다.
- 쓰임이 갈린다: **시간**은 기어비로(입력 회전), **토크**는 MA로(밸브 토크 ÷ MA = 입력 토크) 계산한다.
- 웜기어는 효율이 낮은 대신 밸브 쪽에서 미는 힘이 입력축을 거꾸로 돌리지 못한다(self-locking).
- 근거: ISG p.80 · 볼트 `기어박스.md`

### G3. Max input · Max output torque는 무엇을 막나
> **짧은 답** — 기어가 견디는 한도다. 출력 한도를 MA로 나눈 것이 입력 한도라서, 둘은 같은 한도를 앞뒤에서 본 값이다.

- 6,100 ÷ 40.6 = 150.2이고 원본의 최대 입력은 150.4다. 원본 52행 모두 입력 × MA가 출력과 1.1 % 안에서 맞는다.
- 엔진의 조합 정격 토크 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력).
- 액추에이터가 최대 입력보다 세면 못 쓰는 것이 아니라, 토크 스위치를 낮춰서 쓴다 → [S2](#s2-왜-설정을-낮추나).
- 근거: 원본 `Gearboxes` · [MAP.md](MAP.md)(조합 식 표) · ISG p.80–81

### G4. Final operating time은 어떻게 나오나
> **짧은 답** — Turns to close ÷ rpm × 60. 32.9 ÷ 19 × 60 = 103.9초다.

- 엔진의 식도 같다. 다만 Turns to close를 표에서 읽지 않고 기어비 × 회전각 ÷ 360(90°면 기어비 ÷ 4)으로 계산한다. 웜 조합은 최소 5초다.
- 그래서 이 줄은 끝자리가 다르다: 시트는 32.9바퀴로 103.9초, 엔진은 131.7 ÷ 4 = 32.925바퀴로 104.0초다.
- 근거: ISG p.80 · [sizing/domain/catalog.py](../sizing/domain/catalog.py)의 `WormGearbox`

### G5. Turns to close는 왜 기어 표에 있나
> **짧은 답** — 기어박스의 성질이라 기어 표에 있었다. 그런데 기어비 ÷ 4와 겹치는 값이라 2026-12-07에 열을 없앴고, 지금은 엔진이 계산한다.

- 밸브는 "90°"만 말한다. 그 90°에 입력축이 몇 바퀴 도는지는 기어가 정한다. 그래서 기어 쪽 값이다.
- 베벨 기어에는 이 값이 없다. 베벨의 입력 회전은 밸브 회전수 × 기어비라서 밸브마다 다르다.
- 세어 보니 원본의 웜 29행 모두 Turns to close = 기어비 ÷ 4였다(27행은 완전히 같고, 기어비 131.7인 2행만 32.9 ↔ 32.925). ISG도 이 값을 표에서 찾지 않고 기어비 ÷ 4로 계산한다.
- "값은 한 번 둔다 · 계산은 코드로 한다"는 우리 규칙에 맞춰 `turns_to_close` 열을 뺐다. 사람이 채울 칸이 하나 줄었고, 두 값이 어긋나는지 보던 점검도 없어졌다.
- 바꾸기 전후를 견줬다: 그 두 기어를 쓰는 조합의 작동시간만 0.076 % 늘고(103.9 → 104.0초), 순위 · 차례 · 판정은 그대로였다.
- 견적서 상세의 "Turns to close" 칸은 그대로 있고 계산한 값이 찍힌다.
- 근거: [DESIGN.md](DESIGN.md)(2026-12-07 결정) · [sizing/domain/catalog.py](../sizing/domain/catalog.py)의 `WormGearbox` · ISG p.80 · p.86

### G6. Adaption 경고의 입력 플랜지 · 축 미확인은 어디와 어디 사이인가
> **짧은 답** — 액추에이터와 기어박스 사이다. 밸브 쪽이 아니다. 원본에 기어의 입력 플랜지 · 입력축 값이 비어 있어 "맞는지 모른다"는 뜻이다. 2026-12-07부터 사유에 견준 값과 빈 값의 이름이 적힌다.

- 기어 조합은 붙는 곳이 둘이다: 액추에이터 → 기어 입력(이 경고), 기어 출력 → 밸브.
- **보는 것**: 기어의 `input_flange`가 액추에이터 플랜지(MA01은 F10)와 같은가, 기어의 `input_shaft_mm`가 액추에이터 Key 베이스 보어의 최소–최대(MA01은 최대 30, 최소 빈 칸) 안인가.

| 원본 값 | 판정 | 사유에 적히는 글 |
|---|---|---|
| 플랜지가 같고 축이 보어 안이다 | OK | SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 25 mm, MA01 F10 NON-THRUST 허용 20–30 mm |
| 플랜지가 다르다 | Fail | SBWG-01-1SM 입력 플랜지 F14 ≠ MA01 F10 · 입력축 25 mm, MA01 F10 NON-THRUST 허용 20–30 mm — 붙일 수 없다 |
| 축이 보어보다 크다 | Fail | SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 32 mm > MA01 F10 NON-THRUST 최대 30 mm — 붙일 수 없다 |
| 축이 보어보다 작다 | Fail | SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 18 mm < MA01 F10 NON-THRUST 최소 20 mm — 붙일 수 없다 |
| 한 값만 빈 칸이다 (보어 최소) | Check | SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 25 mm ≤ MA01 F10 NON-THRUST 최대 30 mm — 원본에 없는 값: 베이스 보어 최소 |
| 지금 원본 (이 줄) | Check | SBWG-35-1SM 입력 플랜지 미확인(MA01 쪽은 F10) · 입력축 미확인(MA01 F10 NON-THRUST 최대 30 mm) — 원본에 없는 값: 기어 입력 플랜지 · 입력축, 베이스 보어 최소 |

- 위 표의 앞 다섯 줄은 시험용으로 지은 값(SBWG-01-1SM 입력 F10 · 축 25 mm, MA01 보어 20–30 mm)으로 낸 글이다. 원본의 값이 아니다. 마지막 줄만 원본으로 돌린 결과다.
- **글 읽는 법**: "기어 이름 + 플랜지 쪽 · 축 쪽 (— 맺음말)"이다. 플랜지 쪽은 `=`(같다) · `≠`(다르다), 축 쪽은 "허용 최소–최대"(안이다) · `>` 최대 · `<` 최소로 적는다. 치수는 그 줄의 Batch 단위다(in이면 in으로).
- **Fail은 화면에 거의 나오지 않는다.** 붙일 수 없는 조합은 평가하기 전에 걸러져서 Matched · Rejected에 들지 않고 걸러진 수로만 센다. 값을 채운 뒤 조합이 줄면 이 거르기 때문이다.
- **지금 원본**: 기어 52개 모두 `input_flange` · `input_shaft_mm`가 빈 칸이고, `Actuators` 세 행의 `key_bore_min_mm`도 빈 칸이다(`key_bore_max_mm`는 있다 — MA01은 30). 그래서 기어 조합에는 모두 이 Check가 붙는다. 그 칸들을 채우면 OK 줄에 값이 보이거나, 붙지 않는 조합이 걸러진다.
  (2026-12-13) 삼보 카탈로그 p.20(M · O · V 선정표)은 입력 플랜지를 F10–F40 가운데 액추에이터에 맞춰 고르는 목록으로, 입력축을 최대 지름으로 적는다 — 기어마다 하나인 이 두 열에 그대로 옮기면 더 가는 축으로 붙일 수 있는 조합까지 걸러져서 넣지 않았다(DESIGN 열린 질문 2). 이 Check는 그대로 남는다.
- **밸브 쪽은 다른 판정이다.** Flange 요구가 있을 때의 출력 플랜지([B1](#b1-batch-settings의-adaption-allowed는-무엇인가) — 경고 이름이 같은 "Adaption"이다)와, Coupling dimension을 기어 보어 최대와 견주는 판정이다. SBWG-35-1SM은 `output_flanges` · `bore_max_mm`도 빈 칸이라 Coupling 카드의 Max dim이 —로 보였다 — 2026-12-13에 삼보 카탈로그로 채웠다(F25 · F20 · F16, 보어 80 mm).
- 근거: [sizing/domain/rules.py](../sizing/domain/rules.py)의 `Pairing` · [sizing/domain/catalog.py](../sizing/domain/catalog.py)의 `ActuatorModel.mates` · [tests/test_domain.py](../tests/test_domain.py)의 `test_adaption_reason_carries_the_compared_values` · 원본 `Gearboxes` · `Actuators`(2026-12-07 읽음)

볼트에서 더 읽기: [[기어박스]]

---

## B. Batch settings

### B1. Batch settings의 Adaption allowed는 무엇인가
> **짧은 답** — 밸브 쪽 플랜지가 요구와 다른 조합도 "어댑터를 끼우면 된다"고 보고 결과에 남기는 스위치다. 기본은 꺼짐이다.

- **전제**: Flange(Output flange) 요구가 있어야 뜻이 있다. Flange가 빈 칸(SST의 "All")이면 플랜지를 보지 않으므로 이 스위치는 아무 일도 하지 않는다.
- **SST · RQM**: 체크하면 직접 붙는 결과에 더해, 권장 adaption 부품으로 출력 플랜지를 맞추는 결과도 보인다. 요구 속성 이름은 `a_allow_adaption`이고, Warnings 탭에 Adaption 열이 있다.
- **견주는 플랜지**는 밸브에 붙는 쪽이다. 직결이면 액추에이터 모델의 플랜지, 기어 조합이면 기어박스의 출력 플랜지다.

| Flange 요구 | 조합의 플랜지 | 꺼짐 (기본) | 켜짐 |
|---|---|---|---|
| 없음 | — | 보지 않는다 | 보지 않는다 |
| F14 | F14 | OK | OK |
| F14 | F16 (다르다) | Fail — Matched에서 빠진다 | Check — "F14 ≠ F16 — 어댑터가 필요하다" |
| F14 | 빈 칸 (미확인) | Check — 출력 플랜지 미확인 | Check — 같다 |

- **돌려 본 예**: 예제 E1(직결)에 Flange F10을 요구하면 MA02(F14) · MA03(F16)이 모두 떨어져 Matched가 0이다. 스위치를 켜면 7개가 Check로 돌아온다. 예제 E2(웜)에 F14를 요구하면 0 → 39다.
- **SST와 다른 점**: 우리 도구에는 어댑터 부품 표가 없다. 어떤 어댑터인지 고르거나 값을 더하지 않고 "어댑터가 필요하다"는 Check만 낸다. 어댑터의 사양과 가격은 사람이 챙긴다.
- **Match torque only와의 차이**: Match torque only는 플랜지뿐 아니라 작동시간 · 커플링 치수까지 보지 않고 경고만 낸다. Adaption allowed는 플랜지만 푼다.
- **헷갈리기 쉬운 것**: 결과의 "Adaption" 경고는 하나가 더 있다 — 액추에이터와 기어박스 사이(입력 플랜지 · 축)가 맞는지 미확인이라는 경고다. 이것은 이 스위치와 상관없다([T2](#t2-엔진은-이-줄에-무엇을-내나)의 판정이 Check인 까닭이 이것이다).
- **켜는 곳**: Batch settings 창의 스위치(배치 공통), 입력 양식의 `Settings` 시트(배치 공통) 또는 `Valves` 시트에 더한 `Adaption allowed` 열(줄마다 — Flange는 `Flange` 열), 화면의 Input 탭.
- 근거: ISG p.98 · p.102 · [rqm.md](rqm.md) · [sst.md](sst.md) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `OutputFlange` · [DESIGN.md](DESIGN.md) · 엔진 실행(2026-12-07)

---

## X. 입력 양식 (엑셀)
입력 양식은 [templates/valve_input.xlsx](../templates/valve_input.xlsx)이고, 지어낸 세 줄(직결 · 웜 · 베벨)을 채워 둔 것이 [templates/example_batch.xlsx](../templates/example_batch.xlsx)다.
2026-12-07에 양식이 SST Batch 표 꼴에서 밸브 값만 적는 시트 `Valves`로 바뀌었고([X3](#x3-입력-양식에-밸브-값만-적게-할-수-없나--데이터시트에는-sst-값이-다-나가나)), 2026-12-08에 MAST 두 칸이 더해져 16칸이다([X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나)). X1 · X2는 바뀌기 전의 양식을 보고 물은 것이다.

### X1. 입력 양식 S열의 Torque는 무엇이고 I열 Valve required torque와 무슨 사이인가
> **짧은 답** — S열은 토크 값이 아니라 그 줄의 안전율(%)이다. 사이징에 쓰는 토크 = I열 × (1 + S열 %)다.

> [!note] 지금 양식에서는 ([X3](#x3-입력-양식에-밸브-값만-적게-할-수-없나--데이터시트에는-sst-값이-다-나가나))
> 아래의 열 글자(S · I …)와 5 · 6행 머리는 SST Batch 표의 자리다 — 지금은 데이터시트와 SST 표 꼴의 입력 파일에서 본다.
> 새 입력 양식(시트 `Valves`)에는 이 칸이 없다. 줄마다 다른 안전율은 `Safety factor torque [%]` 열을 더해 적는다 — 이름에 Safety factor가 들어 있어 토크 값과 헷갈리지 않는다.
> 식 · 빈 칸과 0 · 적는 법 · 돌려 본 예는 그대로다.

- **머리는 두 줄로 읽는다.** 5행 묶음 "Requested Safety Factors"(S–V) 아래의 6행 "Torque"라서 "요구 안전율 — 토크"다. I열은 5행 묶음 "Valve Requirements" 아래의 "Valve required torque [Nm]"다.

| 열 | 6행 머리 | 무엇에 붙나 |
|---|---|---|
| S | Torque | I열 Valve required torque |
| T | Modulating Torque | J열 Modulating torque |
| U | Thrust | K열 Valve required thrust |
| V | Modulating Thrust | L열 Modulating thrust |

- **식**: 사이징 값 = 입력 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %). Included %(밸브 값에 이미 들어 있는 안전율)는 줄마다 적는 칸이 없고 `Settings` 시트의 안전율 표에만 있다.
- **빈 칸과 0은 다르다.** 빈 칸이면 그 줄은 `Settings` 시트 안전율 표(Turn type × Duty 줄)의 Seating %를 물려받고, 표도 비어 있으면 0 %다. 0을 적으면 표에 값이 있어도 그 줄은 0 %다.
- **적는 법**: 25 = 25 %다. 엑셀 % 서식 칸(25 %를 0.25로 저장한 칸)과 글자 "25%"도 25 %로 읽는다. 배수처럼 1.25를 적으면 1.25 %로 읽힌다(800 → 810).
- **돌려 본 예** — 양식 예제의 둘째 줄(버터플라이 800 N·m · 30 s · Part), 원본 `master/`, 2026-12-07:

| S열 | Settings 안전율 표 | 사이징 토크 | Matched | 1순위 | 정격 | % of Seating |
|---|---|---|---|---|---|---|
| 빈 칸 | 빈 칸 | 800.0 | 870 | MA01 0.2kW 19rpm / SBWG-00M | 1,057.5 | 132.2 |
| 25 | 빈 칸 | 1,000.0 | 861 | 같다 | 1,057.5 | 132.2 |
| 50 | 빈 칸 | 1,200.0 | 819 | MA01 0.2kW 43rpm / SBWG-00-1SM | 1,200.0 | 150.0 |
| 빈 칸 | Seating 25 | 1,000.0 | 861 | S = 25와 같다 | 1,057.5 | 132.2 |
| 50 | Seating 25 | 1,200.0 | 819 | S = 50과 같다 (줄이 이긴다) | 1,200.0 | 150.0 |
| 25 | Included 10 | 909.1 | 866 | MA01 0.2kW 19rpm / SBWG-00M | 1,057.5 | 132.2 |

- **S는 통과 선을 올린다.** % of Seating = 정격 ÷ I열(안전율을 넣기 전 값) × 100이라, S를 올려도 같은 조합이면 이 숫자는 그대로다. 달라지는 것은 Matched에 남는 조합이다 — S = 25면 % of Seating이 125 이상인 조합만 남는다(Included가 0일 때).
- **실견적 양식의 "Torque X1"과 같은 것이다**([V3](#v3-torque와-torque-x1은-무엇이-다른가)). ×1 = S열 0, ×1.5 = S열 50이다.
- **조심**: S열에 토크 값을 적으면 그대로 %로 읽는다. 1000을 적으면 1,000 %가 되어 800 × 11 = 8,800 N·m로 사이징하고, 알림은 없다. 음수와 글자는 칸 주소와 함께 [Match]를 막는다("7행 S열 Torque: 0 이상이어야 한다" — 새 양식에서는 "3행 O열 Safety factor torque: 0 이상이어야 한다"처럼 그 열의 자리와 이름으로 나온다).
- **데이터시트의 S열**에는 그 줄에 적은 값만 나간다. 빈 칸으로 두고 `Settings` 표에서 물려받은 줄은 데이터시트에서도 빈 칸이다.
- 근거: ISG p.97–98(RQM General의 Safety factors 표: Seating % · Modulating % · Included %) · [sst.md](sst.md)(사용 안내서 7번의 식, Batch 939) · [sizing/batch.py](../sizing/batch.py)의 `INPUT_COLUMNS` · `_percent` · [sizing/domain/requirement.py](../sizing/domain/requirement.py)의 `with_safety_factor` · 엔진 실행(2026-12-07)

### X2. 입력 양식에 왜 Output 열까지 들어 있나
> **짧은 답** — 양식이 SST Batch Table 그대로였기 때문이다. SST는 입력(A–V)과 결과(W–BC)를 한 표에 둔다. 우리 도구는 입력 쪽만 읽으므로 Output 칸은 비워 두면 됐다.

> [!note] 2026-12-07부터 입력 양식에는 Output 열이 없다 ([X3](#x3-입력-양식에-밸브-값만-적게-할-수-없나--데이터시트에는-sst-값이-다-나가나))
> 이 물음이 양식을 바꾼 까닭이 됐다. 지금 입력 양식은 밸브 값 16칸짜리 시트 `Valves`이고, SST 표는 데이터시트로만 나온다.
> 아래는 SST 표 꼴의 파일(SST에서 내보낸 엑셀 · 옛 양식으로 채워 둔 파일)을 가져올 때의 이야기로 남긴다 — 그 파일들은 여전히 읽힌다.

- **SST의 표가 그렇게 생겼다.** Batch 격자의 한 줄 = 입력 열 + 결과 열이고, 엑셀로 내보내면 시트 `Table` 하나에 Input A–V와 Output W–BC가 같이 나온다. [Match] 전의 줄은 Output이 빈 채로 나온다 — 그 모양이 곧 입력 파일이다.
- **열 자리를 SST와 똑같이 둔 까닭은 둘이다.** SST에서 내보낸 엑셀을 고치지 않고 읽을 수 있고(값은 열 자리로 읽는다), 우리가 내는 데이터시트가 같은 표의 Output 칸을 채운 것이다.

| 자리 | 무엇 | 가져올 때 |
|---|---|---|
| D2 · D3 · I2 · I3 · N2 · N3 | 머리말(Quote Number · Revision · Customer · Description · Assignee · Created) | 읽는다 |
| S2 · U2 · W2 · S3 · U3 | 단위 칸(Length · Force · Torque · Mass · RimPull) | 읽는다 — 토크 · 힘 · 길이 칸이 비면 [Match]를 막는다 |
| A–V | Input: 밸브 값과 Requested Safety Factors | 읽는다 |
| W–BC | Output: 결과 | 읽지 않는다 — 값이 적혀 있어도 무시한다 |
| BH–BW | Line settings: 그 줄만 다른 설정 (우리가 더한 열) | 읽는다 — 빈 칸은 `Settings` 시트를 따른다 |
| BX–BY | Valve stem: Stem pitch · Stem starts (우리가 더한 열) | 읽는다 — Turns(O열)가 빈 줄의 Turns를 계산한다([V6](#v6-멀티턴-시트의-lift--pitch--start--tpi는-turns와-무슨-사이인가)) |
| 시트 `Settings` | 배치 공통 설정과 안전율 표 (우리가 더한 시트) | 읽는다 — 빈 칸은 지금의 Batch settings를 따른다 |

- 옛 양식에서는 X–BF를 접어(숨긴 묶음) 줄 설정 열이 밸브 값 옆에 보이게 했다. 그 양식은 2026-12-07에 없앴다.
- **돌려 본 것**: 입력 파일의 W · AL · AT 칸에 아무 값을 적어도 결과와 알림이 같았다.
- **결과는 입력 파일에 되쓰지 않는다.** 입력 엑셀은 읽기만 하고, 결과는 새 파일인 데이터시트(같은 표 A–BC + 시트 `Item & price`)로 나간다.
- **데이터시트는 입력 양식을 대신하지 못한다.** 데이터시트에는 줄 설정 열 · 스템 열과 `Settings` 시트가 없다(SST 양식 A–BC뿐 — Turns는 사이징에 쓴 값이 O열에 적혀 나가 그대로 읽힌다). 다시 가져오면 밸브 값은 읽히지만 Turn type 같은 줄 설정이 Batch settings 기본값으로 돌아간다 — Part로 사이징한 줄이 Multi로 읽혔다. 다시 돌릴 때는 입력 양식 파일을 쓴다.
- 근거: [sst.md](sst.md)(Batch Table 양식 · Match 전의 줄은 출력이 없다) · [DESIGN.md](DESIGN.md) · [sizing/batch.py](../sizing/batch.py)의 `read_batch` · `_table_layout` · 엔진 실행(2026-12-07)

### X3. 입력 양식에 밸브 값만 적게 할 수 없나 — 데이터시트에는 SST 값이 다 나가나
> **짧은 답** — 된다. 2026-12-07부터 입력 양식은 밸브 값만 있는 시트 `Valves` 하나다(+ `Settings` 시트). 처음에는 14칸이었고 2026-12-08에 MAST 두 칸을 더해 16칸이다([X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나)). 데이터시트는 그대로 SST Batch 표 A–BC 전부다 — 밸브 값(A–V)을 되적은 것과 결과(W–BC). 입력 양식이 바뀌어도 데이터시트는 달라지지 않는다.

- **왜 바꿨나.** 옛 양식은 SST Batch 표 꼴이라 열면 41칸이 보였다(A–V 22칸 + W + 줄 설정 16칸 + 스템 2칸). 실제로 적는 칸은 열 남짓이었다([X2](#x2-입력-양식에-왜-output-열까지-들어-있나)).
- **양식의 16칸** — 시트 `Valves`, 1행 도움말 · 2행 머리 · 3행부터 줄:

| 칸 | 적는 것 |
|---|---|
| Valve tag · Quantity · Type · Size · Class | 밸브 이름 · 수량 · 종류 · 크기 · 등급. Type · Size · Class는 적어 두기만 한다([V2](#v2-class-150--dn600은-계산에-들어가나)) |
| Turn type | Multi · Part · Linear. 빈 칸 = `Settings` 시트 값 |
| Valve required torque · Valve required thrust | 요구 토크 · 추력. 단위는 머리 칸에서 고른다 |
| MAST torque · MAST thrust | 밸브 스템이 견디는 토크 · 추력(밸브메이커 값). 비우면 견주지 않는다([X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나)) |
| Coupling dimension | 스템 지름 |
| Stroke length | Lift |
| Stem pitch · Stem starts | 나사 피치(Stroke length와 같은 길이 단위) · 줄 수(한 줄 나사 = 1) |
| Turns | 비우면 Stroke length ÷ (Stem pitch × Stem starts)로 계산한다([V6](#v6-멀티턴-시트의-lift--pitch--start--tpi는-turns와-무슨-사이인가)) |
| Stroke time | 요구 작동시간(초) |

- **열은 자리가 아니라 머리 이름으로 읽는다.** 순서를 바꿔도, 안 쓰는 열을 지워도 된다. `Valve required torque` 열만 꼭 있어야 한다.
- **단위는 머리 글의 `[ ]` 안이다.** 머리 칸을 누르면 목록이 나온다(`Valve required torque [Nm]` · `[kgf.m]` · `[lbf.ft]`). 값을 적은 같은 종류의 열(길이: Coupling dimension · Stroke length · Stem pitch, 토크: 요구 토크 · MAST torque, 힘: 요구 추력 · MAST thrust)은 단위가 같아야 한다 — 다르면 [Match]를 막는다. 값이 없는 열의 단위는 따지지 않는다.
- **더 필요한 열은 이름을 적어 더한다.** 그 줄만 다른 조건(`Voltage [V]` · `Duty` · `Requires gearbox` · `Flange` · `Time −` · `Time +` …)과 드문 밸브 값(`Line ID` · `Coupling type` · `Modulating torque` · `Safety factor torque` …)이다. 줄 설정 칸을 비우면 `Settings` 시트를 따른다. 적을 수 있는 이름은 `Settings` 시트의 설정 이름과 그 시트 위의 안내 글에 있다.
- **Line ID 열은 없다.** 줄 차례대로 1 · 2 · 3이 붙는다. 번호를 직접 정하려면 `Line ID` 열을 더한다.
- **견적 머리말(Quote Number · Customer …)과 배치 공통 조건 · 안전율 표는 `Settings` 시트에 적는다.** 비워 두면 기본값이다.
- **잘못 적으면 알린다** — 돌려 본 것(지어낸 줄, 2026-12-07 · 16칸 양식으로 12-08에 다시). 머리를 `Voltagee [V]`로 잘못 적으니 "Q2: 머리 'Voltagee [V]'는 아는 열 이름이 아니다 — 그 열의 값을 읽지 못한다"와 적을 수 있는 열 이름이 나왔고, 토크 칸에 글자를 적으니 "4행 G열 Valve required torque: 숫자로 읽을 수 없다"가 나왔다. 둘 다 [Match]를 막는다 — 값이 말없이 버려지거나 기본값이 되지 않는다.
- **데이터시트는 SST Batch 표 A–BC 전부다.** 입력에 적은 밸브 값은 A–V에 되적히고(적지 않은 칸은 빈 칸), W–BC에 결과가 찬다. 양식 예제 세 줄을 옛 양식과 새 양식(14칸 때)으로 돌려 견주니 Matched 수(156 · 870 · 127)와 순위 · 조합 · 판정 줄이 모두 같았다. 데이터시트에서 다른 칸은 넷뿐이다 — 새 예제는 첫 줄의 Turns를 비우고 Lift 240 · Pitch 6 · Starts 1을 적어서 P7(Stroke length 240)과 AR7(Linear speed 3.4)이 찼고, Coupling type을 적지 않아서 M7 · M9가 비었다.
- **돌려 본 줄** (지어낸 값, 원본 `master/`, 2026-12-07): 빈 양식에 게이트 한 줄(400 N·m · 90 kN · 스템 36 mm · Lift 300 · Pitch 6 · Starts 2 · 75 s)과 버터플라이 한 줄(Part · 600 N·m · 20 s)을 적어 돌렸다. 게이트는 Turns 25(= 300 ÷ 12)로 MA02 1.5kW 19rpm · 78.9 s · Linear speed 3.8 mm/sec, 버터플라이는 MA01 0.2kW 24.5rpm / SBWG-0M · 22.0 s가 나왔다.
- **SST 표 꼴의 엑셀도 여전히 읽는다** — SST에서 내보낸 파일과 옛 양식으로 채워 둔 파일이다. 양식 · 화면 · 안내 글에는 더 나오지 않는다. 이 읽기를 걷어낼지는 정하지 않았다([열어 둔 결정](#열어-둔-결정)).
- 근거: [sizing/batch.py](../sizing/batch.py)의 `TEMPLATE_COLUMNS` · `NAMED_COLUMNS` · `_valves_layout` · `read_batch` · [tests/test_batch.py](../tests/test_batch.py) · [DESIGN.md](DESIGN.md) 5절 · 엔진 실행(2026-12-07, 원본 `master/`)

### X4. 입력 양식에 MAST 값을 적을 칸이 없다 — 적으면 사이징에 어떻게 쓰이나
> **짧은 답** — 2026-12-08부터 양식에 `MAST torque` · `MAST thrust` 두 칸이 있다(요구 토크 · 추력 바로 뒤 — 밸브 값 16칸). 사이징 쪽 판정은 전부터 있었다: MAST를 적은 줄은 그 조합의 stall 토크(정격의 1.5–2배)를 MAST와 견줘 Warnings에 `MAST` 줄을 낸다. 조합을 떨어뜨리거나 순위를 바꾸지는 않는다 — 넘으면 밸브메이커와 확인할 일이다.

- **MAST가 무엇인가.** Maximum Allowable Stem Torque(추력이면 Thrust)다. 밸브 스템이 부러지거나 휘지 않고 견디는 토크 · 추력이고, 스템이 아니라 시트 · 마운팅 쪽이 더 약하면 그쪽이 견디는 값이다. 밸브메이커가 준다(ISG p.56).
- **왜 정격이 아니라 stall과 견주나.** 평소에는 토크 스위치가 설정 토크에서 모터를 끊는다. 스위치가 듣지 않는 고장이 나면 모터는 멈출 때까지 민다 — 그때의 토크가 stall이고, multi-turn은 정격의 140 % 이상이다. 그래서 ISG는 MAST와 견줄 값을 따로 정한다(p.56–57): intelligent(IQ · CKc)는 정격의 1.5배, non-intelligent는 2배, part-turn 액추에이터는 정격 그대로.
- **도구가 하는 것** ([sizing/domain/rules.py](../sizing/domain/rules.py)의 `Mast`):
  - stall = 모터 최대 토크(토크표 값) × 계열의 stall 배수. 기어 조합은 여기에 MA를 곱해 밸브 쪽 토크로 옮긴다.
  - MA는 그 배수가 원본에 없다(`ActuatorRanges.stall_factor` 빈 칸). 그래서 1.5–2배의 띠로 본다 — 2배로도 MAST 안이면 ✅, 아니면 ⚠ 확인필요다.
  - `MAST thrust`는 stall 토크가 낼 추력과 견준다 = 밸브 추력 × stall ÷ 밸브 토크([S7](#s7-resultant-thrust는-무슨-뜻인가)의 Resultant thrust와 같은 비례다).
  - 비워 둔 줄은 견주지 않는다 — `MAST` 줄도 stall 줄도 없다(빈 칸 = 미확인).
- **돌려 본 줄** (지어낸 값, 원본 `master/`, 2026-12-08): 게이트 20 kgf·m · 4,500 kgf · Lift 300 · Pitch 6 · 60 s를 MAST만 바꿔 네 줄로 돌렸다. 넷 다 MA02 0.75kW 43rpm(정격 20.51 kgf·m)이고, stall은 30.8–41.0 kgf·m(20.51 × 1.5–2), stall 추력은 6,922–9,230 kgf다.

| MAST 칸에 적은 값 | Warnings의 `MAST` 줄 |
|---|---|
| 비움 | 줄이 없다 |
| 120 kgf·m · 25,000 kgf | ✅ stall 최대 41.02 ≤ MAST 120 kgf·m · ✅ stall 최대 9230 ≤ MAST 25000 kgf |
| 35 kgf·m · 8,000 kgf (MAST가 띠 안) | ⚠ stall 30.77–41.02 kgf·m (1.5–2배, Noah MA 배수 미확인) — 2배이면 MAST 35 kgf·m를 넘는다 — 토크 스위치 설정과 밸브메이커 확인 (확인필요). 추력 줄도 같은 꼴이다(6922–9230 kgf, MAST 8000 kgf) |
| 25 kgf·m · 6,000 kgf (1.5배로도 넘는다) | ⚠ stall 30.77–41.02 kgf·m (1.5–2배, Noah MA 배수 미확인) > MAST 25 kgf·m — 토크 스위치 설정과 밸브메이커 확인 (확인필요). 추력 줄은 6922–9230 kgf > MAST 6000 kgf |

- **MAST는 고르는 데 끼지 않는다.** 네 줄의 Matching result와 대안 수(99)가 같다. 넘는 조합도 Matched에 남고, Alternatives에서 다른 조합을 골라 견줄 수 있다.
- **넘으면 무엇을 하나.** ISG의 답은 밸브메이커에 알리는 것이다(p.56) — 스템을 바꿔 MAST를 올리거나, 요구 토크에서 설계 안전율을 빼거나, class 압력이 아니라 운전 압력 기준으로 요구 토크를 다시 낸다([V2](#v2-class-150--dn600은-계산에-들어가나)). 안전율을 크게 걸수록 액추에이터가 커져 stall이 MAST에 가까워진다 — "요구 토크 × 안전율"과 MAST 사이가 사이징이 들어갈 자리다.
- **어디에 보이나.** Result 탭의 Warnings(✅ 줄도 보인다) · Calculation의 `Stall (MAST 비교)` 줄 · 명령줄(⚠ 줄만) · 데이터시트 G · H열(적은 값이 되적힌다). 데이터시트의 `Rated stall torque`(AK열)는 빈 칸이다 — MA의 배수를 몰라 한 값으로 적을 수 없다. 화면에서는 격자의 MAST 묶음(Torque · Thrust)과 Input 탭의 Torque & thrust 묶음에 같은 칸이 전부터 있었다.
- **단위.** MAST 칸에 값을 적으면 머리 단위를 요구 토크 · 추력과 같게 고른다. 다르면 "I2: 머리 'MAST torque [Nm]'의 단위가 G2(kgf.m)와 다르다 — Torque 단위는 한 가지로 적는다"로 [Match]를 막는다. 비워 둔 칸의 단위는 따지지 않는다(2026-12-08에 같이 고쳤다) — 요구 토크만 kgf.m로 바꾸고 MAST를 비워 둔 파일은 그대로 읽힌다.
- **확인하지 못한 것**: MA의 stall 배수(ISG의 1.5배 · 2배는 Rotork 제품의 이름으로 적혀 있다 — MA가 어느 쪽인지는 적혀 있지 않다) · SST가 MAST로 무엇을 하는지(입력 열과 `Rated stall torque` 결과 열이 있다는 것까지만 봤다).
- 근거: ISG p.56–57 · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `Mast` · [sizing/batch.py](../sizing/batch.py)의 `TEMPLATE_COLUMNS` · `_head_unit` · [tests/test_service.py](../tests/test_service.py) · [tests/test_batch.py](../tests/test_batch.py) · 엔진 실행(2026-12-08, 원본 `master/`)

---

## T. 우리 도구

### T1. 우리 기어 표에 이 값들이 있나
> **짧은 답** — 네 값은 `master/sizing.xlsx`의 `Gearboxes` 시트에 있다. Turns to close는 열이 없고 엔진이 기어비 ÷ 4로 계산한다.

| 시트의 칸 | 원본 열 | SBWG-35-1SM |
|---|---|---|
| Ratio | `ratio` | 131.7 |
| Mechanical advantage | `mech_advantage` | 40.6 |
| Max input torque | `max_input_torque_nm` | 150.4 |
| Max output torque | `max_output_torque_nm` | 6,100 |
| Turns to close | (열 없음 — `ratio` ÷ 4) | 32.925 |

- Type(WORM)은 기어 행이 아니라 계열(`GearboxRanges.gear_type`)이 정한다.
- Final operating time · Final output torque는 조합의 값이라 표에 두지 않고 엔진이 계산한다.
- Turns to close 열은 2026-12-07까지 있었다 → [G5](#g5-turns-to-close는-왜-기어-표에-있나).
- 근거: [sizing/master/schema.py](../sizing/master/schema.py)

### T2. 엔진은 이 줄에 무엇을 내나
> **짧은 답** — 견적의 조합이 Matched 안에 있고 작동시간도 0.1초 차이로 같다. 1순위는 같은 기어에 한 단계 작은 모터(0.4 kW)다.

| | 시트 | 엔진 |
|---|---|---|
| 조합 | MA01 0.75 kW 19 rpm / SBWG-35-1SM | 같은 조합이 Matched 안 (동순위 =4) |
| 1순위 | — | MA01 0.4kW 19rpm / SBWG-35-1SM (더 싸다) |
| 작동시간 | 103.9 s (32.9바퀴) | 104.0 s (131.7 ÷ 4 = 32.925바퀴) |
| 토크 | Final output 4,750 N·m — **설정한 값** | Rated torque 5,603 N·m — **낼 수 있는 최대**, % of Seating 116.5 |
| 액추에이터 토크 | 180 N·m | 138 N·m (Key 베이스 한도) |
| 판정 | — | Check — 기어 입력 플랜지 · 입력축이 원본에 없다(Adaption, [G6](#g6-adaption-경고의-입력-플랜지--축-미확인은-어디와-어디-사이인가)) |

- 엔진에서는 0.4 kW와 0.75 kW의 정격 토크가 같다. 둘 다 Key 베이스 한도 138에서 깎이기 때문이다(138 × 40.6 = 5,603). 그래서 더 싼 0.4 kW가 먼저 온다.
- 큰 모터를 고르는 것은 규칙이 아니라 관행이다. 엔진은 규칙대로 Matched를 내고, 사용자가 Alternatives에서 고른다.
- 근거: 엔진 실행(2026-12-07, 조건은 [tests/test_quote_lines.py](../tests/test_quote_lines.py)와 같다) · 프로젝트 `CLAUDE.md`(2026-12-06 결정)

### T3. 데이터시트의 SST 표로 견적서의 Detail 시트를 대체할 수 있나
> **짧은 답** — 그대로는 안 된다. Detail은 사이징 결과표이면서 견적서의 가격표다. 대신 Detail 양식에 SST 열 이름을 적으면 그 값이 실리므로, 필요한 열만 옮겨 오면 된다.

- 두 표는 같은 엔진 값에서 나온다. 양식 예제의 둘째 줄은 작동시간 31.579 s · 토크 1,057.5 N·m가 두 곳에 똑같이 찍힌다. 다른 것은 실리는 칸과 받는 사람이다.

| | 데이터시트 `Table` | 견적서 `Detail` |
|---|---|---|
| 양식 | SST Batch Table A–BC 그대로 | NOAH 견적 양식 "ACTUATOR SELECTION DATA SHEET" — 사람이 엑셀로 고친다 |
| 받는 사람 | 안쪽. 같은 파일의 `Item & price` 시트에 원가 · 고객 배수가 있다 | 고객. 원가 · 배수가 없다 |
| 가격 | 없다 (`Item & price` 시트에 따로) | Q'ty · Base Unit Price · Base Total Price. 1쪽의 수량 · 금액은 이 시트의 합계 칸을 가리키는 수식이다 |
| 액추에이터 · 기어 이름 | "Matching result" 한 칸 | 칸을 나눠 적는다 (Model · kW · RPM · 기어 Type · Model · Ratio) |
| 여기에만 있는 값 | MAST · Modulating 값 · Requested SF · Coupling type · Coupling max dimension · 무게 · 핸드휠 · Rated thrust · Resultant thrust · Output RPM · % of Seating · 전원 | Sizing Torque(안전율을 넣은 값) · MODE · Motor Power · 액추에이터만의 토크 · MA · Turns to close · 기어 Max input · Max output |
| 손으로 채우는 칸 | 없다 | Diff. Press. · Temp · TPI · PITCH · Start · Rising/Rotating · Output setting torque(양식에 이름을 적으면 찍힌다 — S5) · Wiring No. · Drawing No. · LOCATION · SPD |

- **그대로 바꾸면 빠지는 것**은 셋이다. 가격표(SST 표에는 가격 열이 없고, 1쪽 합계가 가리킬 곳이 없어진다), NOAH 견적에서 보여 주던 칸(kW · MA · Turns to close · 기어 한도 — [따라가 본 줄](#따라가-본-줄--dn600-버터플라이--ma01--sbwg-35-1sm)의 칸들), 손으로 채우는 칸의 자리.
- **할 수 있는 것**: Detail 양식의 줄 틀(15행)에 `{{line.열 키}}`를 적으면 SST 출력 열의 값이 그대로 실린다. 양식 사본으로 돌려 보니 `{{line.RatedTorqueSafetyFactorResult}}`(% of Seating) → 132.188, `{{line.Voltage}}` → 380, `{{line.CouplingMaxDimension}}` → 36, `{{line.SizingResultExternal}}` → "MA01 0.2kW 19rpm / SBWG-00M"이 나왔다. 열 키는 [sizing/batch.py](../sizing/batch.py)의 `OUTPUT_COLUMNS`에 있다. 양식은 엑셀에서 고쳐 저장하고, 코드는 고치지 않는다.
- 데이터시트 파일은 그대로 고객에게 보내는 파일이 아니다. `Item & price` 시트 맨 위에 "Internal — do not send to the customer"라고 적혀 있다.
- **정한 것 (2026-12-07)**: Detail은 그대로 둔다. 데이터시트는 견적서와 따로 나가는 파일이라 두 표를 하나로 합치지 않는다.
- 근거: [DESIGN.md](DESIGN.md) 8절 · [sizing/output/content.py](../sizing/output/content.py)의 `_quotation_line` · [templates/quotation.xlsx](../templates/quotation.xlsx) · 엔진 실행(2026-12-07, 양식 예제 · 원본 `master/`)

### T4. 입력 양식에 Lift · Pitch · TPI 칸이 없다 — 멀티턴 사이징에 맞지 않는 것 아닌가
> **짧은 답** — 맞지 않는 것이 아니다. SST 양식은 멀티턴을 Turns 한 칸으로 받고, Lift는 Stroke length에 적는다. 2026-12-07부터 우리 양식에는 Stem pitch · Stem starts 칸이 있어 Turns를 비우면 계산된다. 지금 실제로 막히는 곳은 양식이 아니라 원본이다 — MA04–06의 모델 행이 없다.

| 시트의 칸 | 입력 양식의 칸 | 엔진이 하는 일 |
|---|---|---|
| Type · Class · Size | `Type` · `Class` · `Size` | 적어 두기만 한다([V2](#v2-class-150--dn600은-계산에-들어가나)) |
| Lift | `Stroke length` | 데이터시트 P열에 그대로 나온다. Turns(비었을 때) · Linear speed · 완충 베이스 확인에 쓴다 |
| Diff. Press. · Temp | 없다 | 쓰지 않는다 |
| Stem Dia | `Coupling dimension` | 베이스의 스템 최대와 견준다 |
| Rising / Rotating | `Coupling type` 열을 더해 적는다(`Thrust Base - Threaded` …) — 없으면 추력이 있는 줄은 thrust다 | 추력을 받는 베이스인지 정한다 |
| Pitch · Start | `Stem pitch` · `Stem starts` | Turns가 비면 Stroke length ÷ (pitch × starts)([V6](#v6-멀티턴-시트의-lift--pitch--start--tpi는-turns와-무슨-사이인가)) |
| Threads(TR · LH) · TPI | 없다 | TPI는 Stem pitch로 바꿔 적는다([V6](#v6-멀티턴-시트의-lift--pitch--start--tpi는-turns와-무슨-사이인가)). 나사 종류 · 방향은 쓰지 않는다 |
| Thrust · Torque | `Valve required thrust` · `Valve required torque` | 추력 · 토크 요구 |
| X1.5 | `Safety factor thrust` · `Safety factor torque` 열을 더해 50 (또는 `Settings` 안전율 표) | 안전율 |
| Required operating time ≤ 60 | `Stroke time` 60 + Time − 100 % · Time + 0 % (`Settings` 또는 더한 열) | 0–60 s 구간 |
| MODE | Duty (`Settings` 또는 더한 열) | |
| Number of Turn | `Turns` (비우면 스템 칸으로 계산한다) | 작동시간 = Turns ÷ rpm × 60 |
| 완충형 베이스 | 칸은 없다 — 엔진이 스템 속도로 본다 | 직결 Thrust 베이스 줄이 추천 속도 이상이면 Check([A5](#a5-완충형-베이스는-무엇이고-시트의-완충형-베이스-시간-확인--적용-유무는-어떻게-나온-값인가)) |
| 인치당 5초 | 없다 | [V7](#v7-인치당-5초는-무엇인가) |

- SST가 Turns로 받는 것은 ISG의 방식 그대로다. ISG의 "사이징 도구에 꼭 넣을 값"에 Operating turns는 들어 있고 Pitch · 리드는 들어 있지 않다. 스템 지름과 Turns를 넣으라고 한다.
- 엑셀에서 저장한 파일이면 수식의 계산값을 읽는다. `Turns` 칸에 `=J3/(10*2)`처럼 Lift ÷ 리드를 수식으로 적어도 된다(Stem pitch · Stem starts 칸을 쓰면 수식이 필요 없다).
- **두 줄을 엔진에 돌린 결과** (원본 `master/`, 380 V 3상 60 Hz, 시간 구간 0–60 s):

| 줄 | 시트 | 엔진 |
|---|---|---|
| GATE 150# DN450 | MA02 2.2 kW 72.5 rpm · 47.9 s · 42.9 kgf·m · 설정 70 % | 같은 조합이 Matched 안(동순위 =2) · 47.9 s · 정격 42.9 kgf·m · 필요 설정 65.5 %. 1순위는 한 단계 작은 MA02 1.5 kW 72.5 rpm |
| GATE 600# DN550 | MA04 11 kW 34 rpm · 43.0 s · 400 kgf·m · 설정 90 % | MA04가 후보에 없다. MA03 + 베벨 기어 조합 18개가 Matched다(1순위 MA03 7.5kW 146rpm / SB-V35M · 55.0 s) |

- DN450 줄은 시트와 같다. 작동시간 · 정격 토크가 같고, 시트의 70 %는 필요 설정 65.5 %를 올려 적은 값으로 읽힌다(해석).
- DN550 줄이 다른 까닭은 원본이다. `Actuators` 시트에 MA04–06 행(출력 플랜지 · 베이스)이 없어 후보가 되지 않는다. 카탈로그의 국문 · 영문 Base 표가 MA04부터 서로 달라 확인이 먼저다(DESIGN 열린 질문 11). 추력 33,582 kgf(329.1 kN)는 MA03 Thrust 베이스 160 kN을 넘고 스템 72 mm도 최대 67 mm를 넘어서, MA03 직결은 떨어지고 베벨 조합만 남는다.
  (2026-12-13) 영문 카탈로그대로 MA04–06 행(MA04 F25 · F30, MA05 F35, MA06 F40)을 넣었다 — 이 줄의 추력 · 스템은 MA04 F30 Thrust 베이스(395 kN · 스템 최대 110 mm)가 받는 값이라, 이제 MA04 직결이 후보가 된다.
- **멀티턴에서 빈 곳**:
  1. (닫음 2026-12-13) 원본 — MA04–06 모델 행. 큰 추력의 줄은 이것이 없으면 NOAH 선정이 나오지 않았다. 영문 카탈로그의 Base 표대로 넣었다.
  2. (닫음 2026-12-07) 입력 — Stem pitch · Stem starts 칸이 생겨 Turns를 비우면 계산된다.
  3. (닫음 2026-12-07) 점검 — Linear speed를 내고, 완충 베이스(TCB)는 Check로 알린다. 옵션 · 가격으로 넣지는 않는다.
  4. 기본값 — 작동시간이 빈 줄에 "인치당 5초"를 넣어 주지 않는다.
- 직결 멀티턴 한 줄과 베벨 멀티턴 한 줄은 시험이 NOAH 선정과 맞춰 본다([tests/test_examples.py](../tests/test_examples.py)의 E1 · E3).
- 근거: 엔진 실행(2026-12-07, 원본 `master/`) · [sizing/batch.py](../sizing/batch.py)의 `INPUT_COLUMNS` · `STEM_COLUMNS` · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `StrokeTime` · ISG p.72 · [DESIGN.md](DESIGN.md) 열린 질문 11 · `python -m sizing check`

### T5. 결과 카드에 완충형 베이스 정보가 왜 안 보였나
> **짧은 답** — 그 줄의 스템 속도(508 mm/min)가 Gate 추천 속도 600 mm/min보다 느려서다. 도구는 추천 속도 이상일 때만 Warnings에 Check 한 줄을 냈고, 느리면 아무것도 내지 않았다. 2026-12-08부터는 견준 값이 Coupling 카드의 `Thrust compensation base` 칸과 Calculation에 늘 나온다.

- **느린 줄에 "OK"를 내지 않는 까닭.** 카탈로그는 추천 속도만 적고 이상 · 이하를 적지 않는다([A5](#a5-완충형-베이스는-무엇이고-시트의-완충형-베이스-시간-확인--적용-유무는-어떻게-나온-값인가)). "이상"으로 읽은 것이 확인필요라서, 미만이라고 "충족"으로 판정하지 않는다. 판정 줄(Warnings)은 지금도 이상일 때만 나온다.
- **그런데 아무것도 없으면 구별이 안 된다** — 느려서 조용한 것인지, 견주지 못해서 조용한 것인지. 그래서 견준 값을 판정 없이 보이게 했다. 같은 스템(Lift 405 · Pitch 7 × 1)을 MA02 2.2kW 72.5rpm으로 돌린 결과(원본 `master/`, 2026-12-08):

| 줄 | Coupling 카드의 `Thrust compensation base` | Warnings |
|---|---|---|
| 스템 속도가 추천 속도 미만 (Type Gate) | 508 < 600 mm/min | 줄이 없다 |
| 추천 속도 이상 (같은 스템, Type Globe) | ⚠ Check — 508 ≥ 300 mm/min | 스템 속도 508 mm/min ≥ Globe 추천 300 mm/min — 완충 베이스(TCB) 적용을 확인한다 |
| 견줄 값이 없다 (Stroke length 또는 원본의 추천 속도가 빈 칸) | — | 줄이 없다 |
| 기어 조합 · non-thrust 베이스 (추력을 액추에이터 베이스가 받지 않는다) | N/A | 줄이 없다 |

- Calculation에는 Linear speed 아래에 `Thrust compensation base | 스템 속도 508 mm/min · Gate 추천 600 mm/min | 508 < 600 mm/min` 한 줄이 나온다.
- **시트와 견주면** 같은 판별이다. 시트는 "완충형 베이스 시간 확인"(Lift ÷ 10 = 40.5 s)을 작동시간(47.9 s)과 견주고, 도구는 속도로 견준다 — 405 ÷ 47.9 = 8.46 mm/s = 508 mm/min < 600. 시트의 적용 유무 TRUE(느려서 달지 않는다)와 같은 쪽이다([A5](#a5-완충형-베이스는-무엇이고-시트의-완충형-베이스-시간-확인--적용-유무는-어떻게-나온-값인가)).
- **고른 조합에 따라 달라진다.** 스템 속도 = Stroke length ÷ 작동시간이라 rpm이 다른 대안을 고르면 값이 바뀐다. 같은 줄의 1순위 MA02 1.5kW 56rpm은 392 mm/min이다.
- 데이터시트(SST 표)에는 이 칸이 없다 — Linear speed(AR열)만 나간다.
- 근거: [sizing/domain/rules.py](../sizing/domain/rules.py)의 `ThrustCompensationBase` · [sizing/service/views.py](../sizing/service/views.py)의 `_tcb` · 엔진 실행(2026-12-08, 원본 `master/`)

### T6. 경고를 보려면 줄마다 눌러야 하나 — 전체 줄을 경고 이름별로 보는 화면
> **짧은 답** — 2026-12-08부터 누르지 않아도 된다. 격자 위의 열 보기에 `Warnings`가 생겼다(`Input · Result · Warnings · All`). 줄마다 한 행, 경고 이름마다 한 열인 표다 — RQM의 Warnings 탭과 같은 꼴이다. 판정은 그대로이고 보이는 방법만 더했다.

- **전에는** 경고가 두 곳에만 보였다 — 격자의 `Warnings` 열(개수 "⚠ 2")과, 줄을 눌렀을 때 Result 탭의 Warnings 표. 개수만으로는 무슨 경고인지 몰라 줄마다 눌러야 했다.
- **열**: 왼쪽 고정 열(Line ID · Status · Warnings · Alternatives · Valve tag · Matching result)은 다른 보기와 같다. 그 오른쪽에 `Input`(입력에서 빠진 것 — Turns가 없다 따위)과 경고 이름 17개가 선다. 이름은 Result 탭 Warnings 표의 이름 그대로다.
- **칸을 읽는 법**:

| 칸 | 뜻 |
|---|---|
| ✅ | 견줘서 맞다 |
| ⚠ (노란 칸) | 확인할 것이 있다 — 넘는다, 또는 견줄 값이 원본에 없다 |
| ❓ (노란 칸) | 입력이 빠져서 견주지 못했다 |
| 빈 칸 | 그 줄에서는 견주지 않았다 — MAST를 적지 않은 줄의 `MAST`, 추력이 없는 줄의 `Low thrust`, 직결 줄의 `Adaption` |

- **빈 칸은 "문제없다"가 아니다.** 견줄 일이 없었다는 뜻이다. MAST를 적은 줄만 `MAST` 칸에 ✅ · ⚠가 생긴다([X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나)).
- **마우스를 올리면 사유 글이 뜬다** — Result 탭 Warnings 표의 Reason 그대로다. 같은 이름의 판정이 둘이면(MAST 토크 · 추력) 칸에는 나쁜 쪽 아이콘이 서고 사유는 두 줄 다 나온다. 줄을 누르면 전처럼 아래 탭에 그 줄의 전부가 나온다.
- **열 머리를 누르면 그 경고가 있는 줄이 위로 모인다.** 다시 누르면 반대, 한 번 더 누르면 원래 차례다.
- **경고 이름별 줄 수**가 상태 칩 옆에 붙는다("Lines with  Low torque 6 · MAST 2") — 경고 열이 보이는 `Warnings` · `All` 보기에서만. 이 배치에 어떤 경고가 있는지 먼저 보고, 그 열을 눌러 줄을 모으면 된다.
- **보이는 것은 고른 조합의 판정이다.** Alternatives에서 다른 조합을 고르면 그 줄의 칸이 바뀐다. 맞는 조합이 없는 줄(No match) · 아직 Match하지 않은 줄은 경고 칸이 모두 비어 있다 — 떨어진 까닭은 전처럼 Alternatives 탭의 Rejected에 있다.
- **`Warnings` 열의 "⚠ n"과 노란 칸 수가 다를 수 있다.** n은 판정 줄의 수다. MAST 토크 · 추력이 둘 다 ⚠이면 n에는 2로 세고 표에서는 `MAST` 한 칸이다(아래 3 · 4번 줄: ⚠ 4, 노란 칸 셋).
- **돌려 본 줄** (지어낸 값, 원본 `master/`, 2026-12-08): 게이트 20 kgf·m · 4,500 kgf · 스템 30 mm · Lift 300 · Pitch 6 · 60 s를 바탕으로 일곱 줄. 값이 있는 열만 적었다 — `Power supply`는 일곱 줄 다 ✅이고 나머지 열은 일곱 줄 다 빈 칸이다.

| 줄 | 바꾼 것 | Matching result | Warnings | Input | Low torque | Low thrust | Stroke time | Coupling dimension | Adaption | MAST |
|---|---|---|---|---|---|---|---|---|---|---|
| 1 | MAST 비움 | MA02 0.75kW 43rpm | ⚠ 2 | | ⚠ | ✅ | ✅ | ⚠ | | |
| 2 | MAST 120 kgf·m · 25,000 kgf | MA02 0.75kW 43rpm | ⚠ 2 | | ⚠ | ✅ | ✅ | ⚠ | | ✅ |
| 3 | MAST 35 kgf·m · 8,000 kgf | MA02 0.75kW 43rpm | ⚠ 4 | | ⚠ | ✅ | ✅ | ⚠ | | ⚠ |
| 4 | MAST 25 kgf·m · 6,000 kgf | MA02 0.75kW 43rpm | ⚠ 4 | | ⚠ | ✅ | ✅ | ⚠ | | ⚠ |
| 5 | 버터플라이(Part) 80 kgf·m · 30 s | MA01 0.2kW 19rpm / SBWG-00M | ⚠ 1 | | ✅ | | ✅ | | ⚠ | |
| 6 | Lift 500 · Pitch 12 · 40 s | MA02 0.75kW 43rpm | ⚠ 2 | | ⚠ | ✅ | ✅ | ⚠ | | |
| 7 | Lift · Pitch · Starts 비움(Turns 없음) | MA02 0.75kW 19rpm | ⚠ 4 | ⚠ | ⚠ | ✅ | ❓ | ⚠ | | |

  칩은 "Lines with  Input 1 · Low torque 6 · Stroke time 1 · Coupling dimension 6 · Adaption 1 · MAST 2"였다.
- **표로 보니 보이는 것.** `Low torque`와 `Coupling dimension`이 MA02 직결 여섯 줄에서 통째로 노랗다. 사유가 여섯 줄 다 같다 — "MA02 F14 THRUST 최대 토크 미확인 — 모터 최대 토크로 봤다" · "최소 치수 미확인". 줄 여섯의 문제가 아니라 원본의 빈 칸 둘(베이스의 최대 토크 · 최소 치수)이다. 한 열이 통째로 노라면 밸브 값보다 원본을 먼저 본다. 줄마다 다른 것은 `MAST`(3 · 4번 줄)와 `Input` · `Stroke time`(7번 줄)이다.
- **RQM과 견주면.** RQM의 Warnings 탭은 줄마다 Limited turns · Low torque · Low thrust · Stroke time · Resultant thrust · Coupling dimension · Stroke length · Output speed · Rim pull · Adaption을 체크한다(ISG p.102). 우리 열은 도구가 내는 판정 이름 17개다. 여덟은 RQM과 이름이 같고, Stroke length · Output speed는 우리 판정 이름에 없다. 우리에만 있는 것은 Coupling type · Flange rating · Gearbox · Gearbox RPM · Power supply · Enclosure · Starts · MAST · Thrust compensation base다.
- **넣지 않은 것**: 경고별로 줄을 묶어 적는 목록 화면(열 하나를 눌러 정렬하면 같은 것을 본다) · 데이터시트와 견적서에 경고 싣기(SST 양식에 없는 칸이다).
- 근거: ISG p.102 · [rqm.md](rqm.md)의 Warnings 탭 · [sizing/domain/evaluation.py](../sizing/domain/evaluation.py)의 `WARNING_NAMES` · [sizing/service/views.py](../sizing/service/views.py)의 `WARNING_COLUMNS` · `line_warnings` · `warning_counts` · [app/batch.py](../app/batch.py) · [tests/test_service.py](../tests/test_service.py) · 엔진 실행과 데모 화면(2026-12-08, 원본 `master/`)

### T7. 줄이 많으면 격자가 너무 작다 — 크게 보고 엑셀로 받는 법
> **짧은 답** — 2026-12-08부터 격자 위 오른쪽에 단추 둘이 있다. **[Expand]**는 격자를 브라우저 창 전체로 펼치고, **[Export]**는 지금 보는 표를 엑셀로 내려받는다. 판정 · 순위 · 데이터시트 · 견적서는 그대로다 — 이미 있는 격자를 크게 보고 파일로 받는 방법만 더했다.

- **왜 작았나.** 격자 높이는 줄 수에 맞추되 420px에서 멈춘다 — 그 아래에 고른 줄의 탭(Input · Result …)이 보여야 해서다. 그래서 줄이 몇 개든 한 번에 열 줄 남짓만 보인다. 접힌 높이는 그대로 두었다.
- **[Expand]** — 상태 칩 줄과 격자가 창 전체를 덮는다. 앱바 · 도구 줄 · 아래 탭은 가려진다. 단추는 [Collapse]로 바뀌고, 누르거나 Esc를 누르면 원래 자리 · 원래 높이로 돌아온다.
  - 펼친 채로 다 된다: 열 보기 바꾸기 · [Columns] · 칸 고치기 · 줄 체크 · 경고 칸의 사유 글 · 머리 눌러 정렬 · [Export].
  - 펼치거나 접어도 스크롤 위치 · 체크한 줄 · 정렬이 그대로다(격자를 새로 만들지 않는다).
  - 칸을 고치는 중의 Esc는 전처럼 고치기 취소다. 한 번 더 누르면 접힌다.
  - 펼친 채로 줄을 누르면 "보고 있는 줄"이 바뀐다 — 접으면 아래 탭에 그 줄이 나와 있다.
  - [Match] · [Datasheet] · [Quotation]은 도구 줄에 있어 가려진다 — 접고 누른다.
  - 더 넓게 보려면 브라우저의 F11(전체 화면)을 같이 누른다.
- **얼마나 더 보이나** — 데모 화면에서 잰 값이다(지어낸 60줄, 창 1600 × 900, 2026-12-08). 창이 크면 그만큼 더 보인다.

| 열 보기 | 접힘 | 펼침 |
|---|---|---|
| Input | 11줄 | 24줄 |
| Warnings | 12줄 | 23줄 |

  Warnings 보기는 칩 줄이 두 줄이 되어(경고 이름별 줄 수가 붙는다) 펼쳤을 때 한 줄 덜 보였다.
- **[Export]** — 지금 보는 표 그대로다: 그 열 보기의 **보이는 열**([Columns]에서 숨긴 열은 빠지고, 왼쪽 고정 열은 늘 실린다) × **모든 줄**. 파일 이름은 `<배치>_<보기>.xlsx`다(예: `New_batch_warnings.xlsx`).

| 시트 | 내용 |
|---|---|
| 1 — 보기 이름(`Input` · `Result` · `Warnings` · `All`) | 묶음 머리 행(Gearbox · Rated · Weight … — 묶음이 없는 Warnings 보기에는 이 행이 없다) + 열 머리(단위 포함, 필터 단추) + 줄마다 한 행. 왼쪽 고정 열과 머리는 틀 고정 |
| 2 — `Warning reasons` (경고 열이 실린 `Warnings` · `All`에서만) | Line ID · Valve tag · Matching result · Warning · Status · Reason — (줄, 경고 이름)마다 한 행 |

  - 값은 화면의 칸 그대로다(Batch 단위, 화면과 같은 반올림). 경고 칸은 아이콘(✅ · ⚠ · ❓)이고 충족이 아닌 칸은 노란 바탕, 덮어쓴 칸은 굵게, 계산해 보인 Turns는 흐리게다.
  - 엑셀에는 툴팁이 없어서 사유 글은 둘째 시트에 있다 — Result 탭의 Reason 그대로이고 ✅ 줄도 실린다. `Status`를 ⚠ · ❓로 거르면 확인할 것만, `Warning`을 한 이름으로 거르면 그 경고를 견준 줄만 남는다. [T6](#t6-경고를-보려면-줄마다-눌러야-하나--전체-줄을-경고-이름별로-보는-화면)에서 넣지 않은 "경고별 목록"은 이 시트를 걸러서 본다.
  - 줄 차례는 Line ID 차례다. 화면에서 눌러 둔 정렬 · 체크는 실리지 않는다 — 정렬 · 거르기는 엑셀의 필터로 한다.
  - Match하지 않은 줄 · No match 줄도 실린다(Status 칸이 알리고 경고 칸은 비어 있다).
  - 격자에 없는 것은 파일에도 없다 — 원가 · 고객 배수는 실리지 않는다. Result · All 보기의 `Price (KRW)` 열은 화면처럼 실린다.
- **돌려 본 것** ([T6](#t6-경고를-보려면-줄마다-눌러야-하나--전체-줄을-경고-이름별로-보는-화면)의 일곱 줄, 숨긴 열 없이, 2026-12-08):

| 열 보기 | 시트 | 첫 시트의 크기 | `Warning reasons` |
|---|---|---|---|
| Input | `Input` | 43열 × 머리 2행 + 7줄 | 없다 |
| Result | `Result` | 33열 × 머리 2행 + 7줄 | 없다 |
| Warnings | `Warnings` · `Warning reasons` | 23열(고정 6 + `Input` + 경고 16) × 머리 1행 + 7줄 | 38줄 — ✅ 21 · ⚠ 16 · ❓ 1 |
| All | `All` · `Warning reasons` | 87열 × 머리 2행 + 7줄 | 38줄(같다) |

  사유 시트의 ⚠ 16 · ❓ 1은 T6 표의 노란 칸 수와 같다(칸마다 한 행이다 — MAST 토크 · 추력이 둘 다 ⚠인 줄도 `MAST` 한 행이고 사유 글에 둘 다 적힌다).
- **데이터시트와 다른 점.** [Datasheet]는 SST Batch 표 양식(A–BC 55열)이다. [Export]는 SST 양식이 아니라 우리 격자를 그대로 옮긴 표다 — 안에서 줄을 훑고 거르는 데 쓴다. 고객에게 가는 문서는 전처럼 데이터시트 · 견적서다.
- **넣지 않은 것**: 명령줄(`python -m sizing run`)의 격자 내보내기 · 체크한 줄만 내보내기 · 화면에서 눌러 둔 정렬 싣기 · 펼친 화면 안에 줄 탭 같이 보이기.
- 근거: [app/batch.py](../app/batch.py)의 `set_expanded` · `export` · [app/layout.py](../app/layout.py)의 `.grid-expanded` · [sizing/service/session_screen.py](../sizing/service/session_screen.py)의 `grid_export` · [sizing/output/grid_sheet.py](../sizing/output/grid_sheet.py) · [tests/test_service.py](../tests/test_service.py) · [tests/test_app.py](../tests/test_app.py) · 데모 화면에서 잰 값과 받은 파일을 엑셀로 연 것(2026-12-08, 원본 `master/`)

### T8. Low torque 판정의 식은 무슨 뜻인가
> **짧은 답** — 밸브가 요구하는 토크를 그 조합이 낼 수 있는가를 보는 판정이다. 식(정격 ≥ 요구 토크)은 **통과 조건**이고, 이름 Low torque는 그 조건을 못 채웠을 때의 경고 이름이다 — "토크가 모자란다".

- **요구 토크** = Valve required torque × (1 + Seating %) ÷ (1 + Included %). 밸브가 닫히며 자리에 앉을 때(시팅) 필요한 토크에 안전율을 넣은 값이다.
- **정격(Rated torque)** = 그 조합이 밸브 쪽에 낼 수 있는 가장 큰 토크 — 토크 스위치를 100 %로 둔 값이다. 직결은 액추에이터 토크(토크표의 모터 최대 토크와 베이스 최대 토크 가운데 작은 값), 기어 조합은 그것을 기어로 올린 값이다(기어 최대 입력 · 최대 출력으로 깎는다).
- **결과는 넷이다.**

| 경우 | 결과 | 사유 글의 꼴 |
|---|---|---|
| 정격 ≥ 요구 토크 | OK | `254 ≥ 250.0 N·m` |
| 베이스 최대 토크로 깎은 정격은 모자라지만 모터 최대 토크로는 된다 | Check — 베이스 '최대 토크'의 뜻이 확인필요라 떨어뜨리지 않는다 | `베이스 최대 토크로 깎으면 … < …, 모터 최대로는 …` |
| 모터 최대 토크로도 모자란다 | Fail — 그 조합은 떨어진다 | `… < … (몇 % 모자람)` |
| 줄에 Valve required torque가 없다 | Input missing | `Valve required torque가 없다` |

- **같은 이름으로 줄이 더 나오는 때가 둘 있다.**
  - 원본의 베이스 최대 토크가 빈 칸이면 정격을 모터 최대 토크로만 보고 Check 한 줄을 낸다(`… 최대 토크 미확인 — 모터 최대 토크로 봤다`).
  - Duty가 Modulating이면 모듈레이팅 요구 ≤ 모듈레이팅 정격을 한 줄 더 본다([V8](#v8-duty가-modulating이면-사이징-로직이-달라지나--iq는-s4-계열이-따로-있던데)).
- **% of Seating과의 사이** — % of Seating = 정격 ÷ Valve required torque × 100이다. 분모가 안전율을 넣기 전 밸브 값이라, 안전율이 0 %일 때 100 % 이상이면 이 판정을 통과한 것이다.
- **돌려 본 것** — 한 페이지 자료의 예시 줄(`EXAMPLE-1`, 원본 `master/`, 2026-12-10): 요구 토크 250.0 N·m, 고른 조합 MA02 0.75kW 34rpm의 정격 254 N·m → `254 ≥ 250.0 N·m` OK, % of Seating 102 %. 같은 이름의 Check가 한 줄 더 있다 — `MA02 F14 THRUST 최대 토크 미확인 — 모터 최대 토크로 봤다`. 그래서 페이지의 Low torque 줄은 ⚠ Check로 보인다(한 판정에 줄이 여럿이면 가장 무거운 것을 싣는다) — 그 줄 아래에 엔진이 낸 두 줄과 뜻이 같이 보인다.
- **이름** — RQM의 Warnings 탭 이름 그대로다([rqm.md](rqm.md)). 경고 이름은 모두 "무엇이 걸렸나"를 가리킨다(Low thrust · Limited turns …).
- 근거: [sizing/domain/rules.py](../sizing/domain/rules.py)의 `SeatingTorque` · `ModulatingTorque` · 액추에이터 토크를 내는 걸음 · [sst.md](sst.md)(사용 안내서 7쪽 — 안전율 식) · ISG p.54–55 · [rqm.md](rqm.md) · 엔진 실행(2026-12-10, 원본 `master/`)

### T9. 멀티턴인데 Coupling dimension(스템 지름) 없이 추력만 주고 사이징을 요구하면 대응할 수 있나
> **짧은 답** — 사이징은 된다. 토크 · 추력 · Resultant thrust · 작동시간은 그대로 보고, 커플링은 추력이 있으니 Thrust 베이스로 정해진다. 다만 스템이 베이스(기어면 기어 출력)에 들어가는지는 **보지 않고, Check도 내지 않는다** — Coupling dimension 판정 줄이 아예 없다. 그래서 스템이 굵으면 붙지 않는 작은 크기가 1순위로 나올 수 있다. 데이터시트의 `Coupling max dimension`(고른 베이스가 받는 스템 최대)을 견적 조건으로 적어 보내면 된다.

- **엔진이 하는 일**
  - Coupling type이 비면 추력이 있는 줄은 thrust(나사 스템을 받는 Thrust 베이스), 없는 줄은 non-thrust(Key 베이스)로 정한다.
  - Coupling dimension이 비면 판정 `Coupling dimension`(직결: Thrust 베이스 스템 최대 · 최소 또는 Key 베이스 보어, 기어: 베벨 TW · 보어)이 줄을 내지 않는다 — 견줄 값이 없으니 OK도 Check도 아니다. Warnings 보기에서는 빈 칸(견주지 않았다)이다.
  - Input missing에도 들지 않는다. 꼭 넣을 값은 Valve required torque와 Turns뿐이다.
  - SST는 Coupling type을 비우면 어떤 커플링이든 결과에 낸다([sst.md](sst.md) 화면 6번). Coupling dimension을 비웠을 때 SST가 무엇을 하는지는 확인하지 못했다(확인필요). ISG는 사이징 도구에 스템 지름과 Turns를 넣으라고 한다([T4](#t4-입력-양식에-lift--pitch--tpi-칸이-없다--멀티턴-사이징에-맞지-않는-것-아닌가)).
- **돌려 본 것** — 지어낸 게이트 밸브 세 쌍을 스템 지름이 있을 때와 없을 때로 (원본 `master/` 2026-12-13, 380 V 3상 60 Hz, 시간 −50 % · +50 %, 명령줄 `run`):

| 줄 | 요구 토크 · 추력 · Turns · 시간 | 스템 | Matching result | 데이터시트 Coupling max dimension |
|---|---|---|---|---|
| A1 | 500 N·m · 100 kN · 30 · 60 s | 40 mm | MA02 1.5kW 34rpm | 58 mm |
| A2 | 같다 | 없다 | MA02 1.5kW 34rpm | 58 mm |
| B1 | 120 N·m · 50 kN · 20 · 40 s | 45 mm | MA02 0.75kW 34rpm | 58 mm |
| B2 | 같다 | 없다 | MA01 0.4kW 34rpm | 40 mm |
| C1 | 2,500 N·m · 260 kN · 60 · 120 s | 120 mm | MA05 11kW 34rpm | 158 mm |
| C2 | 같다 | 없다 | MA04(F30) 7.5kW 34rpm | 110 mm |

  - 스템이 그 크기의 베이스에 들어가면(A) 결과가 같다. 들어가지 않으면(B · C) 스템을 적은 줄은 베이스가 받는 크기로 올라가고, 적지 않은 줄은 작은 크기가 그대로 1순위다 — B2의 MA01은 스템 40 mm까지만 받는다.
  - 여섯 줄 모두 ⚠ Check지만 스템 때문이 아니다. 원본의 빈 칸(Thrust 베이스 최대 토크 · 최소 치수)과 Flange rating 때문이다 — 원본이 차면 B2 · C2 같은 줄이 ✓로 나올 수 있다.
- **대응**
  1. 견적에 조건을 적는다 — 데이터시트의 `Coupling type`(Thrust Base - Threaded)과 `Coupling max dimension`으로 "스템 지름 40 mm 이하"처럼.
  2. 고객에게 스템 지름을 받으면 그 줄의 `Coupling dimension [mm]`에 적고 다시 Match한다. 크기가 바뀌면 그 견적이 바뀐다.
  3. (열림) 도구가 알리게 하기 — 추력이 있는 multi-turn 줄에 Coupling dimension이 비면 Check 한 줄("스템 지름이 없다 — 베이스가 받는 스템 최대 40 mm")을 낸다. 떨어뜨리지 않는다. 판단 규칙을 더하는 일이라 정한 뒤에 넣는다([열어 둔 결정](#열어-둔-결정)). 2026-12-13 사용자: 지금은 넣지 않는다 — 1번(견적 조건)으로 대응한다.
- 근거: [sizing/domain/rules.py](../sizing/domain/rules.py)의 `BaseDimension` · `StemDimension` · [sizing/domain/requirement.py](../sizing/domain/requirement.py)의 `coupling_type` · [sizing/domain/matching.py](../sizing/domain/matching.py)의 `input_issues` · [sst.md](sst.md) · 엔진 실행(2026-12-13, 원본 `master/`)

## M. 원본 (master 엑셀)
원본을 채우다가 생긴 물음이다. 열마다의 뜻 · 쓰이는 곳 · 비었을 때의 동작은 [MASTER_GUIDE.md](MASTER_GUIDE.md)에 있다.

### M1. 한 칸에 값이 여럿이면 세로줄로 적나 — 듀티 정격 S2 · S4, IP67 · IP68
> **짧은 답** — 아니다. 세로줄(`|`)로 나누는 열은 일곱뿐이고, 듀티 정격(`duty_rating`) · 외함 등급(`ip`)은 글 칸이다. 정격이나 등급이 둘이면 한 칸에 글로 같이 적는다. 두 칸은 지금 판정에 쓰이지 않는다.

- **세로줄이 뜻을 갖는 열** — 2행의 설명에 "('|'로 나눈다)"가 붙은 열이다. 프로그램이 값을 하나씩 꺼내 견준다(줄의 전압이 목록에 있는가 …).

| 시트 | 열 |
|---|---|
| `ActuatorRanges` | `phases` · `frequencies` · `volts_std` · `volts_option` |
| `Gearboxes` | `output_flanges` |
| `Options` | `available_for` · `not_for` |

- **그 밖의 열은 한 칸에 값 하나다.** 글 칸에 세로줄을 적어도 오류는 아니지만 나뉘지 않는다 — 적은 글 그대로 한 값이다. 고르는 칸(Y · N, top · side …)에 둘을 적으면 "허용값이 아니다" 오류다.
- **지금 MA 행**: `duty_rating` = `S2-15분 (ON-OFF), S4-35% 최대토크 대비 50% (MODULATING)`, `ip` = `IP68`. 정격 둘이 이미 한 칸에 글로 적혀 있다.
- **두 칸은 적어 두는 값이다.** 어느 판정 · 결과 · 데이터시트도 읽지 않는다. 비면 Data Admin의 Blank cells에만 센다.
- **판정이 읽는 숫자는 다른 열에 있다.**

| 알고 싶은 것 | 판정이 읽는 열 | 지금 MA |
|---|---|---|
| 모듈레이팅으로 쓸 때의 정격 토크 | `modulating_torque_pct` — 최대 토크 × 이 값 | 50 |
| 시간당 시동 횟수 | `max_starts_per_hour` | 빈 칸 — Starts / hour를 적은 줄이 Check |
| 방폭으로 나오는가 | `exp` | Y |

- **IP 등급은 견주지 않는다.** Enclosure 판정은 줄의 Enclosure type이 Explosionproof일 때 `exp`만 본다. IP67과 IP68 가운데 어느 것을 요구하는지 줄에 적는 칸도 없다.
- **한계** — `max_starts_per_hour`는 계열에 값 하나다. ON-OFF 정격과 모듈레이팅 정격의 starts/h가 다르면 지금 열로는 나눠 적지 못한다(확인필요).
- 근거: [sizing/master/schema.py](../sizing/master/schema.py)의 `listed` · `ACTUATOR_RANGES` · [sizing/master/reader.py](../sizing/master/reader.py)의 `convert` · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `Starts` · 원본 `master/sizing.xlsx`의 MA 행(2026-12-09 읽음)

### M2. 표준 핸들 열이 있는데 다른 핸들이 옵션이면 어디에 적나
> **짧은 답** — 표준은 계열 행의 `hw_standard`에 하나만 적는다. 옵션인 핸들을 적는 칸은 따로 없다 — 그 크기의 핸들 비(`ActuatorSizes.hw_side_ratio` · `hw_top_ratio`)가 `N/A`가 아니면 그 핸들이 "있는 것"이 되어 Product options의 `Actuator handwheel`에서 고를 수 있다. 골라도 Item name과 원가는 그대로다.

- **두 곳에 나눠 적는다.**

| 물음 | 적는 곳 | 적는 값 |
|---|---|---|
| 이 크기에 어느 핸들이 있나 | 크기 행 `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` | 숫자 = 있다 · 빈 칸 = 있는데 비를 모른다 · `N/A` = 없다 |
| 어느 것이 표준인가 | 계열 행 `ActuatorRanges.hw_standard` | `top` 또는 `side` 하나 |

- **지금 원본**: MA의 표준은 `side`다. MA01 · MA02는 탑 핸들 비가 1이라 둘 다 고를 수 있고, MA03–06은 탑 핸들이 `N/A`라 사이드뿐이다.
- **돌려 본 것** — 지어낸 게이트 한 줄(요구 토크 300 N·m · 추력 100 kN · 30 turns · 60초, 380 V 60 Hz), 고른 조합 MA02 1.5kW 34rpm (원본 `master/`, 2026-12-09):

| | `Actuator handwheel` 목록 | Item name | 원가 | 데이터시트 Handwheel type (AG열) |
|---|---|---|---|---|
| 고르지 않음 (표준) | Side (standard) · Top — Side가 골라져 있다 | MA02/1.5kW/34RPM/ON-OFF | (견주는 바탕) | 빈 칸 |
| Top을 고름 | Side (standard) · Top — Top이 골라져 있다 | 달라지지 않는다 | 달라지지 않는다 | top |

- **설명 칸이 아니다.** 고르는 칸(top · side)이고 비면 Blank cells에 센다. 다만 쓰이는 곳은 표시뿐이다 — 핸들 목록의 기본값과 결과의 Handwheel Type · Ratio. Warnings · 순위 · 가격은 읽지 않는다.
- **데이터시트**: Handwheel type(AG열)은 표준이 아닌 핸들을 고른 줄에만 찍힌다. Handwheel ratio(AH열)는 지금 채우지 않는다.
- **표준이 크기마다 다르면** — `hw_standard`는 계열에 값 하나다. 어떤 크기는 탑이 표준이고 어떤 크기는 사이드가 표준이라고 밝혀지면 그 열을 크기 표(`ActuatorSizes`)로 내린다. 프로그램을 고치는 일이다([DESIGN.md](DESIGN.md)의 "값은 그 값이 달린 대상의 표에").
- **옵션인 핸들에 값이 붙으면** — 원본에 핸들 가격을 적는 자리가 없다(확인필요). `Options`에 행(묶음 mechanical)과 `OptionPrices` 행을 더하면 값은 실리지만, 핸들 목록과 이어져 있지 않아 핸들과 옵션을 따로 골라야 한다.
- 근거: [sizing/domain/catalog.py](../sizing/domain/catalog.py)의 `ActuatorSize.handwheels` · [sizing/domain/configuration.py](../sizing/domain/configuration.py)의 `Configurator.final` · [sizing/service/session_screen.py](../sizing/service/session_screen.py)의 `product_options` · [sizing/output/content.py](../sizing/output/content.py)의 `output_values` · 엔진 실행(2026-12-09, 원본 `master/`)

### M3. 기본 제어 표기가 ON-OFF뿐인데 MODULATING은 어디에 적나
> **짧은 답** — 계열 행의 `default_control`에는 적지 않는다. MODULATING은 옵션 PCU의 표기(`Options.item_name_token`)에 이미 있다. 줄의 Duty가 Modulating이면 PCU가 저절로 붙고, Item name의 제어 자리가 ON-OFF에서 MODULATING으로 바뀐다.

- **`default_control`은 표기 칸이다(설명 성격).** 판정 · 가격에 쓰이지 않고 Item name의 제어 자리에만 쓰인다. 비어도 Blank cells에 세지 않고, 제어 자리가 빠질 뿐이다.
- **Item name** = 크기 / kW / RPM / 제어 표기 / 표기가 없는 옵션의 코드 / 기어. 제어 자리는 이렇게 정해진다.
  1. 붙은 옵션 가운데 표기(`item_name_token`)가 있는 것의 표기 — 여럿이면 모두 적는다.
  2. 그런 옵션이 하나도 없으면 계열의 `default_control`.
- **그래서 `ON-OFF|MODULATING`이라고 적으면 안 된다.** 글 칸이라 나뉘지 않고, 옵션이 없는 모든 줄의 Item name에 그 글자가 그대로 찍힌다.
- **돌려 본 것** — [M2](#m2-표준-핸들-열이-있는데-다른-핸들이-옵션이면-어디에-적나)의 줄에서 Duty만 바꿨다(원본 `master/`, 2026-12-09):

| 줄의 Duty | 붙은 옵션 | 고른 조합 | Item name |
|---|---|---|---|
| Isolating | 없다 | MA02 1.5kW 34rpm | MA02/1.5kW/34RPM/ON-OFF |
| Modulating | PCU (`added_when` = `duty=Modulating`) | MA03 2.2kW 34rpm | MA03/2.2kW/34RPM/MODULATING |

  크기까지 바뀐 것은 모듈레이팅 정격(최대 토크의 50 %)으로 다시 골랐기 때문이다. 원가에는 PCU 값이 더해진다.
- **PCU가 저절로 붙는 길은 둘이다** — 줄의 Duty가 Modulating이거나, 줄의 Control type에서 PCU를 고르거나. 그 밖에는 Product options에서 손으로 붙인다.
- **새 제어 방식이 생기면** `Options`에 행을 더하고 그 행의 `item_name_token`에 표기를 적는다. 계열 행은 고치지 않는다.
- **MS 계열을 더할 때** — MS 행의 `default_control`에 그 계열의 기본 표기를 적고, PCU를 MS에도 쓰면 PCU 행의 `available_for`를 `MA|MS`로 고친다.
- 근거: [sizing/domain/configuration.py](../sizing/domain/configuration.py)의 `Configurator.final` · `OptionCatalog.triggered` · [sizing/master/schema.py](../sizing/master/schema.py)의 `info` · 원본 `master/sizing.xlsx`의 `Options` PCU 행 · 엔진 실행(2026-12-09, 원본 `master/`)

### M4. 비어 있으면 Blank cells에만 센다는 열은 엔진이 보지 않는 열인가
> **짧은 답** — 그렇다. 안내의 "비어 있으면" 칸에 그 글이 붙은 열 열 개는 지금 프로그램이 판정 · 계산 · 결과물 어디에서도 읽지 않는다. 채워도 비워도 결과가 같고, 비어 있으면 Data Admin의 Blank cells(빈 칸 수)에 잡히는 것이 전부다. `Options.not_for` 하나만 다르다 — 읽는 열이고, 빈 칸을 "쓸 수 없는 크기가 없다"(`N/A`와 같은 결과)로 본다.

- **"쓰이지 않는다"와 "견주지 않는다"는 다르다.**

| 안내의 "비어 있으면" | 채우면 | 비면 |
|---|---|---|
| Check "…" · Not evaluable | 그 값으로 판정한다 | 그 판정이 OK가 되지 못하고 Warnings에 남는다 |
| 견주지 않습니다 | 그 값으로 판정한다 | 그 판정을 하지 않고 조용히 넘어간다. Blank cells에서만 보인다 |
| 결과는 달라지지 않습니다 (옛 글: Blank cells에만 셉니다) | 읽지 않는다 — 결과가 같다 | 결과가 같다. Blank cells에서만 보인다 |
| 세지 않습니다 | 설명 열이다 — 읽지 않는다 | Blank cells에도 넣지 않는다 |

- **읽지 않는 열 열 개** (원본 `master/`, 2026-12-10에 센 빈 칸):

| 시트 | 열 | 빈 칸 |
|---|---|---|
| `ActuatorRanges` | `turn_type` · `duty_rating` · `ip` · `ambient_min_c` · `ambient_max_c` | 0 |
| `ActuatorSizes` | `hw_side_diameter_mm` · `hw_top_diameter_mm` | 6 · 2 |
| `ActuatorSpeeds` | `rated_torque_nm` | 333 |
| `GearboxRanges` | `ip` | 1 |
| `Flanges` | `pcd_mm` | 11 |

- **빈 칸 692개 가운데 353개가 이 열이다.** (처음 센 것은 684 · 345이고 열은 열둘이었다. 같은 날 `Flanges.pcd_mm` 세 칸을 ISO 5210 표로 채웠고([M6](#m6-flanges-시트는-iso-규격으로-채울-수-있나)), Flange rating 판정이 생기면서 `Flanges`의 한도 두 열이 읽는 열이 됐으며 ISO 5211 행 열여섯이 들어와 `pcd_mm`의 빈 칸이 11 늘었다([M8](#m8-플랜지-이름만-견준다는데-볼트-원의-mm와-플랜지의-토크와-추력-한도도-봐야-하지-않나)).) 채워도 결과는 달라지지 않는다. 판정이 읽는 열의 빈 칸은 나머지 339개이고, 채울 차례는 안내 5절의 1–8번이다(이 열들은 9번 — 급하지 않다).
- **왜 자리가 있나** — 사양을 적어 두는 칸이다. 그 값을 읽는 판정이 생기면 그때부터 쓰인다. 지금은 이렇게 대신한다.

| 열 | 지금 그 일을 하는 것 |
|---|---|
| `ActuatorSpeeds.rated_torque_nm` | 사이징은 최대 토크(`max_torque_nm`)로 한다. 정격 칸은 점검이 "정격 ≤ 최대"만 본다 — 채운 행에서 정격이 더 크면 경고 |
| `ActuatorRanges.turn_type` | 후보는 줄의 Turn type과 기어 종류(웜 = Part-turn · 베벨 = Multi-turn)로 정한다. 계열 행의 값은 읽지 않는다 |
| `ip` · `duty_rating` | Enclosure는 `exp`만, 듀티는 `modulating_torque_pct` · `max_starts_per_hour`를 본다([M1](#m1-한-칸에-값이-여럿이면-세로줄로-적나--듀티-정격-s2--s4-ip67--ip68)) |
| `ambient_min_c` · `ambient_max_c` | 주위온도를 견주는 판정이 없다. 줄에 주위온도를 적는 칸도 없다 |
| `hw_side_diameter_mm` · `hw_top_diameter_mm` | Rim pull 판정은 Max rim pull을 적은 줄에서 늘 Check다 — 림풀을 견줄 열이 원본에 아직 없다. 핸들 지름은 그 판정이 읽지 않는다 |
| `Flanges.pcd_mm` | 볼트 원은 플랜지 이름으로 견준다([M7](#m7-기어박스와-밸브를-붙일-때-pcd를-본다던데-도구는-그것을-보나)) — 이 칸은 사람이 치수로 이름을 찾는 표다. 한도 두 열(`max_torque_nm` · `max_thrust_kn`)은 Flange rating이 읽는다([M8](#m8-플랜지-이름만-견준다는데-볼트-원의-mm와-플랜지의-토크와-추력-한도도-봐야-하지-않나)) |

- **`Options.not_for`는 읽는 열이다.** 크기를 적으면 그 크기에서 옵션을 "쓸 수 없다"로 판정한다. 빈 칸과 `N/A`는 결과가 같다 — 쓸 수 없는 크기가 없는 것으로 보고 `available_for`로 정한다. 다른 것은 뜻과 세는 것뿐이다: 빈 칸 = 아직 모른다(Blank cells에 센다) · `N/A` = 없다고 확인했다(세지 않는다). 지금 원본의 `not_for`에는 빈 칸이 없다.
- **안내의 글을 풀어 적었다(2026-12-10).** "Blank cells에만 셉니다"를 "결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다"로 바꾸고, 4절 머리에 그 뜻을 한 번 적었다.
- 근거: [sizing/domain/catalog.py](../sizing/domain/catalog.py)의 `listed` · `items` · [sizing/domain/configuration.py](../sizing/domain/configuration.py)의 `Option.availability` · [sizing/master/checks.py](../sizing/master/checks.py)의 `_values` · `blanks` · 열 이름으로 `sizing/` · `app/` 전체를 찾은 것(읽는 곳은 정의 · 객체의 칸 · 점검뿐) · [MASTER_GUIDE.md](MASTER_GUIDE.md) 3.5절 · 원본 `master/`를 센 것(2026-12-10)

---

### M5. 원본의 값 하나하나는 사이징에 어떻게 들어가나
> **짧은 답** — 값마다 읽는 판정이 정해져 있고, 하는 일은 다섯 갈래다. 열마다의 풀이(무엇인가 · 사이징에서 · 없으면 · 물을 것)는 [MASTER_GUIDE.md](MASTER_GUIDE.md) 4절의 표 아래에 있다 — 값을 달라고 할 때 "왜 필요한가"는 그 풀이의 '사이징에서'와 '없으면'을 전하면 된다.

- **값이 하는 일 다섯 갈래** — 비었을 때 화면에 남는 것이 갈래마다 다르다.

| 갈래 | 그 값이 하는 일 | 비면 | 열 (보기) |
|---|---|---|---|
| 계산에 꼭 필요한 값 | 정격 토크 · 작동시간 · 추력 한도를 낸다 | Not evaluable — 그 조합을 고를 수 없다 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.ratio` · `mech_advantage` · `max_output_torque_nm` · 추력이 있는 줄의 `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` |
| 한도와 견주는 값 | 요구 ≤ 한도를 본다 — 넘으면 Fail | Check "… 미확인" — 고를 수 있지만 사람이 따로 확인한다 | `ActuatorRanges.max_starts_per_hour` · `modulating_torque_pct` · 전원 네 열 · `exp` · `Actuators`의 스템 · 보어 · `Gearboxes.max_input_torque_nm` · `output_flanges` · `bore_max_mm` · `stem_max_mm` |
| 붙는 조합을 가리는 값 | 기어 입력이 액추에이터에 맞지 않는 조합을 후보에서 뺀다 | 모든 기어 조합이 Check — 걸러지지 않는다 | `Gearboxes.input_flange` · `input_shaft_mm` · `Actuators.flange` · `key_bore_max_mm` · `key_bore_min_mm` |
| 넘으면 알리기만 하는 값 | 넘으면 Check — 조합을 빼지 않는다 | 견주지 않는다 — 경고 없이 넘어간다 (`stall_factor`만 1.5–2배의 띠로 본다) | `ActuatorRanges.max_turns` · `tcb_gate_mm_min` · `tcb_globe_mm_min` · `stall_factor` · `Gearboxes.max_input_rpm` |
| 결과에 적기만 하는 값 | 데이터시트 · 품명 · 가격에 나온다 | 그 칸이 빈다 (가격이 비면 순위가 뒤로 밀린다) | `weight_kg` · 핸들 비 · `name_external` · `default_control` · 가격 시트 |

- **베이스 최대 토크(`Actuators.thrust_max_torque_nm` · `key_max_torque_nm`)는 따로다** — 액추에이터 토크를 깎는 값인데 뜻이 확인필요라, 비어도 Check이고 깎아서 모자라도(모터 최대 토크로는 되면) Fail이 아니라 Check다([A4](#a4-계산식의-138은-끼워-넣은-숫자인가)).
- **물은 세 열** — 풀이의 줄거리만 적는다.

| 열 | 무엇인가 | 사이징에서 | 없으면 |
|---|---|---|---|
| `max_starts_per_hour` | 모터를 한 시간에 기동해도 되는 횟수의 한도 (계열 값) | 줄에 Starts / hour를 적으면 요구 ≤ 이 값 — 작으면 Fail이고 그 계열이 모두 빠진다 | Starts / hour를 적은 줄이 Check "최대 starts/h 미확인" |
| `modulating_torque_pct` | 모듈레이팅 정격 = 액추에이터 토크 × 이 값 (%) | Duty가 Modulating인 줄은 모듈레이팅 요구 ≤ 모듈레이팅 정격도 본다 — 50이면 정격이 절반이라 더 큰 크기가 골라진다 | Modulating 줄이 Check "모듈레이팅 정격 비율 미확인". 기본값을 지어 넣지 않는다 |
| `thrust_stem_max_mm` · `thrust_stem_min_mm` | Thrust 베이스에 끼울 수 있는 스템 지름의 최대 · 최소 | 추력이 있는 직결 줄에 Coupling dimension을 적으면 최소 ≤ 스템 ≤ 최대 — 벗어나면 Fail | Check "최대 치수 미확인" · "최소 치수 미확인" |

- **풀이의 "물을 것"에는 뜻이 아직 확인되지 않은 값의 물음도 들어 있다** — 베이스 표의 "최대 토크"가 한도인가, stall 배수, 완충 베이스 추천 속도가 "이상"인가, starts/h가 ON-OFF와 모듈레이팅에서 다른가, 토크 스위치의 눈금이 토크표 최대 토크를 100 %로 하는가. 아래 "아직 모르는 것"과 같은 물음이다.
- **풀이가 없는 열** — 프로그램이 읽지 않는 열 열 개([M4](#m4-비어-있으면-blank-cells에만-센다는-열은-엔진이-보지-않는-열인가))과 설명 열. 채워도 결과가 같아 물을 까닭이 지금은 없다.
- **풀이는 판정 코드를 글로 옮긴 것이다(2026-12-10).** 결과 · 경고가 읽는 열 63개에 풀이 45개(짝인 열은 묶었다)를 달았고, 그림 페이지에서는 지도에서 열을 누르면 같이 나온다. 결과가 읽는 열을 더하고 풀이를 빠뜨리면 시험이 알린다.
- 근거: [sizing/domain/rules.py](../sizing/domain/rules.py)의 규칙마다(`Starts` · `ModulatingTorque` · `BaseDimension` · `Pairing` · `GearboxInput` · `Thrust` · `StrokeTime` · `Mast` …) · [sizing/domain/catalog.py](../sizing/domain/catalog.py)의 `SupplyRange.availability` · `ActuatorModel.mates` · [sizing/domain/combination.py](../sizing/domain/combination.py)의 `GearedDrive.rated_torque` · [sizing/domain/configuration.py](../sizing/domain/configuration.py) · [sizing/domain/pricing.py](../sizing/domain/pricing.py) · [sizing/domain/ranking.py](../sizing/domain/ranking.py) · [MASTER_GUIDE.md](MASTER_GUIDE.md) 4절

---

### M6. Flanges 시트는 ISO 규격으로 채울 수 있나
> **짧은 답** — 그렇다. 플랜지의 최대 토크 · 추력 · 볼트 원(P.C.D) · 볼트는 제조사 값이 아니라 규격(ISO 5210)의 값이다. 2026-12-10에 그 표로 채웠다 — 빈 칸 셋을 메우고 F40 · F48 · F60 행을 더해 열두 행이 됐다. 채우지 못하는 것은 F20 하나다 — ISO 5210에도 ISO 5211에도 없는 이름이다.

- **채운 것** (`master/sizing.xlsx`의 `Flanges`, 모두 `ISO5210`):

| 플랜지 | 최대 토크 (N·m) | 최대 추력 (kN) | 볼트 원 (mm) | 볼트 | 바뀐 것 |
|---|---:|---:|---:|---|---|
| F05 | 20 | 10 | 50 | 4-M6 | 볼트 원 · 볼트를 채웠다 |
| F07 | 40 | 20 | 70 | 4-M8 | 볼트 원 · 볼트를 채웠다 |
| F10 | 100 | 40 | 102 | 4-M10 | 그대로 |
| F12 | 250 | 70 | 125 | 4-M12 | 볼트 원 · 볼트를 채웠다 |
| F14 | 400 | 100 | 140 | 4-M16 | 그대로 |
| F16 | 700 | 150 | 165 | 4-M20 | 그대로 |
| F25 | 1,200 | 200 | 254 | 8-M16 | 그대로 |
| F30 | 2,500 | 325 | 298 | 8-M20 | 그대로 |
| F35 | 5,000 | 700 | 356 | 8-M30 | 그대로 |
| F40 | 10,000 | 1,100 | 406 | 8-M36 | 새 행 |
| F48 | 20,000 | 2,000 | 483 | 12-M36 | 새 행 |
| F60 | 40,000 | 4,000 | 603 | 20-M36 | 새 행 |

- **적혀 있던 값은 규격 표와 어긋나지 않았다** — 아홉 행의 토크 · 추력과 여섯 행의 볼트 원 · 볼트가 모두 같았다.
- **F20은 규격으로 채우지 못한다.** ISO 5210의 표는 열두 행(F05–F60), ISO 5211의 표는 열여섯 행(F03–F100)이고 어느 쪽에도 F20이 없다. 원본에서 F20을 쓰는 곳은 삼보 베벨기어 셋(SB-V2M · SB-V3M · SB-V2HM)의 출력 플랜지다 — 그 이름이 무엇인지(볼트 원 · 볼트 · 한도)는 삼보에 묻는다. 점검의 경고 "'F20'이 Flanges.flange에 없다"는 그대로 남는다.
- **ISO 5211(part-turn)의 행은 넣지 않았다.** 이 시트는 지금 이름의 기준표로만 쓴다 — 모델 · 기어 행에 적은 플랜지 이름이 여기에 있는지만 본다. 웜기어의 출력 플랜지는 ISO 5211의 이름이지만 F05 · F07 · F10 … 은 두 규격에 다 있는 이름이라 경고가 나지 않는다. 같은 이름이라도 한도는 규격마다 다르다(F10: ISO 5210은 100 N·m · 40 kN, ISO 5211은 500 N·m) — 한도를 읽는 판정이 생기면 그때 ISO 5211 행을 넣고 어느 규격의 행을 볼지 정한다. → 같은 날 Flange rating 판정을 더하면서 ISO 5211의 열여섯 행(F03–F100)을 넣었다([M8](#m8-플랜지-이름만-견준다는데-볼트-원의-mm와-플랜지의-토크와-추력-한도도-봐야-하지-않나)).
- **결과는 달라지지 않는다(이 물음을 적은 때의 말이다).** 그때는 `max_torque_nm` · `max_thrust_kn` · `pcd_mm` · `bolts`를 엔진이 읽지 않았다. 한도 두 열은 같은 날 Flange rating이 읽기 시작했고([M8](#m8-플랜지-이름만-견준다는데-볼트-원의-mm와-플랜지의-토크와-추력-한도도-봐야-하지-않나)), `pcd_mm` · `bolts`는 지금도 읽지 않는다([M4](#m4-비어-있으면-blank-cells에만-센다는-열은-엔진이-보지-않는-열인가)). 달라진 것은 Blank cells의 수(684 → 681)와, F40 · F48 · F60을 모델 · 기어 행에 적어도 "Flanges에 없다" 경고가 나지 않는다는 것이다.
- **규격으로 채울 수 있는 것은 이 시트뿐이다.** 나머지 빈 칸은 제품마다 다른 값이다(베이스 치수 · 기어의 입력 쪽 · 무게 · starts/h …) — 안내 5절의 "아는 곳"에 묻는다.
- 근거: 볼트 `3_Resources/표준인증/ISO 5210.md`(플랜지별 최대 토크 · 추력 표와 플랜지 치수 표 — 규격 Table 1 · 2와 대조한 것) · `ISO 5211.md`(플랜지별 최대 토크 표) · 원본 `Flanges` · `Gearboxes.output_flanges` · `python -m sizing check`(2026-12-10: Flanges 12행 · 빈 칸 681 · 경고 4)

---

### M7. 기어박스와 밸브를 붙일 때 P.C.D를 본다던데, 도구는 그것을 보나
> **짧은 답** — 본다. 다만 mm를 재서 보는 것이 아니라 **플랜지 이름**으로 본다. 플랜지 이름(F10 · F14 …)이 곧 볼트 원(P.C.D)과 볼트의 약속이라, 이름이 같으면 P.C.D도 같다. 줄에 Flange를 적으면 조합의 밸브 쪽 플랜지와 견주고, 적지 않으면 보지 않는다.

- **P.C.D가 무엇인가**: 볼트 구멍의 중심을 이은 원의 지름이다. 밸브 윗면의 구멍과 기어박스 밑면의 구멍이 같은 원 위에, 같은 수 · 같은 굵기로 있어야 볼트가 들어간다. 다르면 직접 붙지 않고, 사이에 어댑터 판을 끼워야 한다.
- **이름이 곧 P.C.D다**: 규격이 이름마다 볼트 원과 볼트를 정해 두었다. 그래서 "P.C.D를 본다"와 "플랜지가 같은지 본다"는 같은 말이다. 표 전체는 [M6](#m6-flanges-시트는-iso-규격으로-채울-수-있나)에 있다.

| 이름 | 볼트 원 (mm) | 볼트 |
|---|---:|---|
| F07 | 70 | 4-M8 |
| F10 | 102 | 4-M10 |
| F12 | 125 | 4-M12 |
| F14 | 140 | 4-M16 |
| F16 | 165 | 4-M20 |
| F25 | 254 | 8-M16 |

- **도구가 하는 일** (Warnings의 Adaption — [B1](#b1-batch-settings의-adaption-allowed는-무엇인가)): 줄의 Flange를 조합의 밸브 쪽 플랜지와 이름으로 견준다. 밸브 쪽 플랜지는 직결이면 액추에이터 모델의 플랜지(`Actuators.flange`), 기어 조합이면 기어의 출력 플랜지(`Gearboxes.output_flanges`)다.

| 줄의 Flange | 조합의 밸브 쪽 플랜지 | 판정 |
|---|---|---|
| 빈 칸 | — | 보지 않는다 |
| F14 | F16\|F14 (하나가 같다) | OK |
| F14 | F25\|F16 (같은 것이 없다) | Fail — Adaption allowed를 켜면 Check "어댑터가 필요하다" |
| F14 | 빈 칸 (원본에 없다) | Check "출력 플랜지 미확인" |

- **기어박스에서 이 말이 나오는 까닭**: 직결은 액추에이터 모델마다 플랜지가 하나로 정해져 있다(MA01은 F10). 기어박스는 같은 품명에 출력 플랜지가 여럿이다 — 지금 원본에 값이 있는 8종이 모두 둘이나 셋이다(SBWG-0M은 F10 · F07, SB-V4M은 F35 · F30 · F25). 그 가운데 밸브의 플랜지에 맞는 하나를 골라 주문해야 하므로, 기어 조합일 때는 밸브 쪽 플랜지(P.C.D)를 꼭 알아야 한다.
- **`Flanges.pcd_mm`을 엔진이 읽지 않는데 괜찮은가**: 괜찮다. 이름이 같으면 볼트 원이 같다는 규격의 약속에 기대기 때문이다. `pcd_mm` · `bolts`는 사람이 보는 표다 — 밸브 자료에 F 이름 없이 "P.C.D 140, 4-M16"처럼 치수만 적혀 오면 `Flanges` 시트에서 이름(F14)을 찾아 Flange에 적는다.
- **사람이 할 일**: 밸브 자료의 플랜지를 줄의 Flange에 적는다(입력 양식에는 `Flange` 열을 더해 적는다). 적지 않으면 도구는 플랜지를 보지 않는다 — 그때는 결과의 Flange name(조합이 내는 플랜지)을 밸브 자료와 사람이 견줘야 한다.
- **지금 원본에서 모자란 것**
  - (닫음 2026-12-13) 기어 52종 가운데 44종의 `output_flanges`가 빈 칸이었다 — 삼보 카탈로그 2020의 Technical Data로 채워 이제 52종 모두 있다. Flange를 적은 줄은 기어 조합도 맞는지 판정된다.
  - 베벨 셋과 웜 여섯(2026-12-13부터)의 F20은 규격의 표에 없는 이름이라 볼트 원을 모른다. 밸브 자료가 "F20"이라고 적혀 오면 이름으로 견줄 수 있지만, 치수로 적혀 오면 F20인지 알 길이 없다([M6](#m6-flanges-시트는-iso-규격으로-채울-수-있나)).
- **P.C.D가 맞아도 따로 봐야 하는 것**
  - 스템 · 축이 들어가는가 — 볼트가 맞아도 스템이 굵으면 붙지 않는다. 도구는 Coupling dimension을 기어의 `bore_max_mm` · `stem_max_mm`와 따로 견준다.
  - 그 플랜지가 토크 · 추력을 견디는가 — 규격은 플랜지마다 한도를 정한다(M6의 표). 도구가 Flange rating으로 견준다 — 이 물음을 적은 뒤에 더했다([M8](#m8-플랜지-이름만-견준다는데-볼트-원의-mm와-플랜지의-토크와-추력-한도도-봐야-하지-않나)).
  - 가격 — 기어박스는 고른 플랜지에 따라 값이 달라질 수 있다고 한다. 도구의 기어 가격(`GearboxPrices`)은 품명마다 하나다. 삼보 가격이 플랜지에 따라 다른지는 확인하지 못했다.
- **규격이 둘인 것**: multi-turn은 ISO 5210, part-turn(웜기어의 출력)은 ISO 5211이다. F07–F16은 두 규격에서 볼트 원과 볼트가 같다(그 밖의 크기는 ISO 5211 쪽을 대조하지 않았다). 한도는 규격마다 다르다.
- 근거: ISG p.14(볼트 원이 다르면 어댑터) · p.66 · p.88(기어 조합은 플랜지 선택지가 여럿이고 직접 고른다 · 플랜지에 따라 기어 가격이 달라진다) · p.98(Adaption allowed) · 볼트 `3_Resources/표준인증/ISO 5210.md` · `ISO 5211.md`(볼트 원 표) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `OutputFlange` · 원본 `Gearboxes.output_flanges`(2026-12-10: 52종 가운데 8종에 값)

### M8. 플랜지 이름만 견준다는데, 볼트 원의 mm와 플랜지의 토크와 추력 한도도 봐야 하지 않나
> **짧은 답** — 한도는 봐야 한다. 그래서 판정 `Flange rating`을 더했다(2026-12-10): 밸브 쪽 플랜지의 규격 한도를 조합의 정격 토크 · Resultant thrust와 견주고, 넘으면 Check다(조합을 떨어뜨리지 않는다). 볼트 원의 mm는 따로 견주지 않는다 — 플랜지 이름이 볼트 원과 볼트를 정하므로 이름을 견주는 것이 곧 mm를 견주는 것이다.

- **mm를 따로 받지 않는 까닭**: F14는 볼트 원 140 mm · 4-M16이다([M7](#m7-기어박스와-밸브를-붙일-때-pcd를-본다던데-도구는-그것을-보나)의 표). 줄에 mm 칸을 더 받아도 이름을 견준 것과 같은 답이 나오고 입력 칸만 는다. 치수만 적힌 밸브 자료는 지금처럼 `Flanges` 시트에서 이름을 찾아 Flange에 적는다.
- **한도는 왜 봐야 하나**: 규격은 플랜지 이름마다 넘길 수 있는 토크(와 추력)를 정한다. 사이징 도구는 조합의 출력 토크와 추력을 알려 줄 뿐 맞는 플랜지를 가리키지 않는다 — 그래서 사이징이 낸 출력 토크(나사 스템 게이트 밸브는 resultant thrust도)를 규격의 표와 견줘 확인하라고 한다(ISG p.66–67). 기어박스는 한 품명에 플랜지가 여럿이라 더 그렇다. 지금까지는 사람이 표를 찾아 손으로 했다.
- **무엇과 무엇을 견주나**

| 줄 | 보는 행 (`Flanges.standard`) | 견주는 것 |
|---|---|---|
| Multi-turn | ISO5210 | 정격 토크 ≤ 최대 토크. 추력이 있는 줄은 Resultant thrust(정격 토크를 다 쓸 때의 추력) ≤ 최대 추력 |
| Part-turn (웜기어 출력) | ISO5211 | 정격 토크 ≤ 최대 토크. 이 규격은 추력을 정하지 않는다 |

  같은 F10이라도 ISO 5210은 100 N·m · 40 kN, ISO 5211은 500 N·m다. 그래서 `Flanges`에 ISO 5211의 표(F03–F100 열여섯 행)를 넣었다.
- **어느 플랜지와**: 줄에 Flange를 적었으면 그 플랜지(밸브의 플랜지) 한 줄. 적지 않았으면 조합이 내는 플랜지마다 한 줄이다 — 직결은 하나, 기어는 둘이나 셋이라 어느 것으로 주문해야 규격 안인지 보인다.
- **결과는 OK 아니면 Check** (실제 원본에 지어낸 줄을 넣어 본 것)

| 경우 | 판정 | 사유 글 |
|---|---|---|
| 정격이 한도 안 | OK | `F10: 정격 75 ≤ 한도 100 N·m (ISO 5210)` — 직결 MA01 0.2kW 24.5rpm |
| 정격은 넘고 요구는 한도 안 | Check | `F10: 정격 138 > 한도 100 ≥ 요구 60.0 N·m (ISO 5210) — 설정 토크를 낮추거나 밸브메이커에 정격을 알린다` — 직결 MA01 0.75kW |
| 요구부터 한도를 넘는다 | Check | `F07: 요구 400.0 > 한도 250 N·m (ISO 5211) — 밸브 플랜지를 밸브메이커에 확인한다` — 웜 SBWG-0M의 F07 |
| 토크와 추력을 함께 | 한 줄에 | `F25: 정격 407 ≤ 한도 1200 N·m · Resultant thrust 81.3 ≤ 한도 200 kN (ISO 5210)` — 베벨 SB-V2HM의 F25 |
| 한도를 모른다 | 줄이 없다 | F20(규격의 표에 없는 이름). 출력 플랜지가 빈 칸이던 기어 44종은 2026-12-13에 채웠다 |

- **왜 Fail이 아닌가**: 제조사 정격이 제 플랜지의 규격 값보다 큰 일이 흔하다. 원본에서 세면 이렇다.

| | 플랜지 | 규격 한도 | 원본의 값 |
|---|---|---|---|
| MA01 | F10 | 100 N·m · 40 kN | 토크표 50–180 N·m (42칸 가운데 24칸이 넘는다) · Thrust 베이스 67 kN |
| MA02 | F14 | 400 N·m · 100 kN | 107–540 N·m (54칸 가운데 20칸) · 125 kN |
| MA03 | F16 | 700 N·m · 150 kN | 256–1,175 N·m (66칸 가운데 40칸) · 160 kN |
| SB-V1M (베벨) | F16 · F14 | 700 · 400 N·m | 최대 출력 980 N·m |
| SBWG-0M (웜) | F10 · F07 | 500 · 250 N·m (ISO 5211) | 최대 출력 780 N·m |

  넘는다고 떨어뜨리면 토크표의 절반(162칸 가운데 84칸)과 플랜지가 적힌 기어 8종이 모두 걸린다. 규격의 표는 플랜지를 고르는 길잡이이고(ISG p.88 · p.93), 넘었을 때 할 일은 조합을 버리는 것이 아니다.
- **넘었을 때 사람이 할 일**
  - 요구는 한도 안이고 정격만 넘는다 → 토크 스위치 설정을 낮춰 한도 안에서 쓰거나, 액추에이터의 정격 토크 · 추력을 밸브메이커에 알린다(ISG p.14).
  - 요구부터 넘는다 → 밸브가 그 플랜지로 그 토크 · 추력을 받는다는 뜻이다. 밸브의 플랜지가 맞는지 밸브메이커에 확인한다(플랜지가 어긋나는 것은 경보로 본다 — 액추에이터 쪽에 적은 안전율을 밸브메이커가 셈에 넣지 않았을 수 있다, ISG p.14).
- **순위 가격은 그대로다, 같은 가격 안의 차례는 바뀔 수 있다**: 순위 가격과 Matched에 드는 조합은 바뀌지 않는다. 같은 순위(=n) 안에서는 요구 시간에 가까운 속도가 먼저이고, 가까움이 같을 때 경고가 적은 쪽이 앞에 온다. 요구 시간을 적지 않은 줄은 가까움이 모두 같아서 이 판정이 맨 위의 속도를 바꾼다 — 토크가 큰 느린 속도는 Resultant thrust가 플랜지의 규격 추력을 넘어 Check가 붙고, 그 Check가 없는 속도가 앞에 온다. 시험용 실견적 186줄 가운데 요구 시간이 없는 12줄에서 맨 위가 바뀌었다(가격 · 순위 =1은 그대로). 이 차례는 그대로 두기로 했다(2026-12-10).
- **화면에서**: Warnings 보기에 `Flange rating` 열이 생겼다(Adaption 다음 — 이름이 16 → 17개). 사유 글은 줄을 눌렀을 때의 Result 탭 Warnings 표와 내보낸 엑셀의 Warning reasons 시트에 나온다.
- **하지 않은 것**
  - SST의 입력 칸 Flange rated torque — 무엇을 하는지 확인하지 못해 넣지 않았다.
  - 플랜지에 따른 기어 가격 — 기어 가격은 지금도 품명마다 하나다([M7](#m7-기어박스와-밸브를-붙일-때-pcd를-본다던데-도구는-그것을-보나)).
  - 제조사가 제 플랜지를 규격 값보다 높게 정격한 근거(볼트 등급 따위)는 모른다. 그래서 넘는 조합은 OK가 아니라 Check로 남는다.
- **원본에서 달라진 것**: `Flanges` 12 → 28행(ISO 5211 열여섯). ISO 5211 행의 볼트 원 · 볼트는 문서로 확인한 F07–F16만 적었다 — 빈 칸이 681 → 692로 늘었다(`pcd_mm` 11칸, 판정에는 쓰지 않는다).
- 근거: ISG p.14 · p.66–67 · p.88 · p.93 · 볼트 `3_Resources/표준인증/ISO 5210.md` · `ISO 5211.md`(플랜지별 최대 토크 · 추력 표) · [sizing/domain/rules.py](../sizing/domain/rules.py)의 `FlangeRating` · [tests/test_domain.py](../tests/test_domain.py)의 Flange rating 시험 넷 · 원본 `master/`로 돌린 결과(2026-12-10)

---

## 아직 모르는 것 (확인필요)
| 물음 | 지금 아는 것 | 나온 곳 |
|---|---|---|
| 공장이 Output setting torque로 설정해서 출고하는가 | 그렇게 들었다. 볼트의 Noah MA · 기어박스 노트에는 없다 | S3 |
| 양식이 설정 %를 내려 적는 까닭 (65.8 → 65) | 양식의 식을 보지 못했다 | S4 |
| MA 토크 스위치의 설정 범위 | IQ3는 40–100 %(ISG p.79). MA는 볼트 노트에 없다 | S3 · S5 |
| MA 설정 눈금의 100 %가 토크표의 최대 토크인가 | ISG는 정격 = 스위치 100 %(p.56). MA는 볼트 노트에 없다 | S5 |
| MA의 INCHING 정격 | 원본의 듀티 정격에는 ON-OFF · MODULATING만 있다 | V5 |
| 0.75 kW의 토크가 56 rpm까지 180에서 평평한 까닭 | 크기의 기계 한도로 읽었다(해석) | A1 |
| Key 베이스 최대 토크 138의 뜻 | DESIGN 열린 질문 1 | A3 · A4 |
| SST가 권하는 adaption 부품을 어떻게 고르고 값에 넣는가 | 가이드에는 "권장 adaption 부품"이라고만 있다. SST에서 확인하지 않았다 | B1 |
| 완충 베이스(TCB)의 추천 조건 — 300 · 600 mm/min 이상인가 이하인가 | 카탈로그는 화살표로만 적었다. "고속 작동 때"라는 글대로 이상으로 읽고, 도구는 Check만 낸다 | A5 |
| 시트의 "적용 유무"에서 완충 베이스를 다는 쪽이 FALSE인가 | 식은 Operating time > Lift ÷ 10이다(스템이 600 mm/min보다 느리면 TRUE). 사용자는 FALSE를 적용으로 읽었고 카탈로그 글과 맞는다. 시트를 만든 쪽의 설명은 보지 못했다 | A5 |
| Resultant thrust가 추력 한도를 넘는 조합을 SST가 빼는가, 경고만 하는가 | ISG p.69는 도구가 돌려주지 않는다고 적고, RQM Warnings 표(p.102)에는 칸이 있다. 우리 도구는 Check로 남긴다 | S7 |
| SST가 Batch 표의 Linear speed 열에 넣는 값 | 6월 파일에서는 빈 칸이었다. 도구는 Stroke length ÷ 작동시간을 넣는다 | A5 |
| MA의 stall 배수 — MAST와 견줄 때 정격의 몇 배로 보나 | ISG는 intelligent 1.5배 · non-intelligent 2배(p.56–57, Rotork 제품 이름으로 적혀 있다). 원본 `stall_factor`가 빈 칸이라 도구는 1.5–2배 띠로 본다 | X4 |
| SST가 MAST 값으로 무엇을 하는가 | 입력 열(MAST torque · thrust)과 결과 열 `Rated stall torque`가 있다는 것까지만 봤다 | X4 |
| MA04–06의 출력 플랜지 · 베이스 값 | 카탈로그 국문 · 영문 표가 다르다(DESIGN 열린 질문 11). 2026-12-13에 영문대로 넣었다 — 영문의 모델 번호(MA011–014 …)가 크기마다의 모터 수와 맞고, F30 · F35 · F40의 최대 토크가 MA04 · MA05 · MA06 토크표의 최대와 같다. 국문 표가 한 칸씩 밀린 것인지 NOAH 기술에 확인이 남았다 | T4 |
| MA의 최대 starts/h — ON-OFF 정격과 모듈레이팅 정격에서 다른가 | 원본 `max_starts_per_hour`는 계열에 값 하나이고 지금 빈 칸이다. 다르면 지금 열로는 나눠 적지 못한다 | M1 |
| 표준이 아닌 핸들을 고르면 값이 달라지나 | 원본에 핸들 가격을 적는 자리가 없다. 도구는 핸들을 바꿔도 원가를 바꾸지 않는다 | M2 |
| MA의 표준 핸들이 크기마다 같은가 | 원본은 계열에 `side` 하나로 적었다. MA01 · MA02에는 탑 핸들(비 1)도 있다 | M2 |
| SST의 입력 Flange rated torque가 무엇을 하는가 | 입력 칸이 있다는 것까지만 봤다. 도구는 규격의 표와 견주는 Flange rating을 따로 낸다 | M8 |
| 제조사 정격이 제 플랜지의 규격 한도보다 큰 까닭 | 모른다(볼트 등급 따위일 수 있다 — 짐작). 그래서 넘는 조합은 Check로 남는다 | M8 |
| SST가 Coupling dimension이 빈 줄을 어떻게 다루는가 | Coupling type을 비우면 어떤 커플링이든 결과에 낸다는 것까지 봤다. 우리 도구는 견주지 않고 판정 줄도 내지 않는다 | T9 |

## 열어 둔 결정
- (닫음 2026-12-07) 결과(Output performance 카드 · 계산 표 · 견적서 이름)에 토크 스위치 설정 — 필요 설정과 상한 — 을 보인다. 판정 · 순위는 바꾸지 않는 표시 값이다 → [S5](#s5-요구-토크를-채우는-설정-를-계산할-수-있나).
- (닫음 2026-12-07) 입력 양식에 Stem pitch · Stem starts 칸을 더했다. Turns가 빈 줄은 Stroke length ÷ (pitch × starts)로 계산한다 → [T4](#t4-입력-양식에-lift--pitch--tpi-칸이-없다--멀티턴-사이징에-맞지-않는-것-아닌가) · [V6](#v6-멀티턴-시트의-lift--pitch--start--tpi는-turns와-무슨-사이인가).
- (닫음 2026-12-07) 스템 속도(Linear speed)를 결과에 보이고, 완충 베이스(TCB)는 떨어뜨리지 않는 Check로 넣었다 — 추천 조건의 방향이 확인필요라 판정(충족 · 탈락)으로는 넣지 않았다 → [A5](#a5-완충형-베이스는-무엇이고-시트의-완충형-베이스-시간-확인--적용-유무는-어떻게-나온-값인가).
- (닫음 2026-12-08) 완충 베이스를 견준 값은 느린 줄에도 보인다 — Coupling 카드의 `Thrust compensation base` 칸과 Calculation 한 줄. 판정(Warnings)은 그대로 이상일 때만이다 → [T5](#t5-결과-카드에-완충형-베이스-정보가-왜-안-보였나).
- (열림 2026-12-07) 완충 베이스를 옵션 · 가격으로 넣을지 — 원본 `Options`에 TCB 행과 값이 있어야 한다 → [A5](#a5-완충형-베이스는-무엇이고-시트의-완충형-베이스-시간-확인--적용-유무는-어떻게-나온-값인가).
- (닫음 2026-12-07) 입력 양식을 밸브 값 14칸짜리 시트 `Valves`로 바꾸고 SST 꼴의 빈 양식을 없앴다. SST 꼴은 데이터시트로만 낸다 → [X3](#x3-입력-양식에-밸브-값만-적게-할-수-없나--데이터시트에는-sst-값이-다-나가나).
- (닫음 2026-12-08) 입력 양식에 MAST 두 칸을 더했다(16칸). MAST 판정은 그대로다 — stall과 견줘 Check로 알리고 떨어뜨리지 않는다. 값이 없는 열의 머리 단위는 따지지 않는다 → [X4](#x4-입력-양식에-mast-값을-적을-칸이-없다--적으면-사이징에-어떻게-쓰이나).
- (닫음 2026-12-08) 격자에 열 보기 `Warnings`를 더했다 — 전체 줄 × 경고 이름 표. 판정 · 순위 · 데이터시트는 그대로다. 경고별 목록 화면과 데이터시트 · 견적서에 경고 싣기는 넣지 않았다 → [T6](#t6-경고를-보려면-줄마다-눌러야-하나--전체-줄을-경고-이름별로-보는-화면).
- (닫음 2026-12-08) 격자를 창 전체로 펼치는 [Expand]와 지금 보는 표를 엑셀로 받는 [Export]를 더했다. 접힌 높이 · 판정 · 데이터시트 · 견적서는 그대로다. 명령줄의 격자 내보내기 · 체크한 줄만 내보내기는 넣지 않았다 → [T7](#t7-줄이-많으면-격자가-너무-작다--크게-보고-엑셀로-받는-법).
- (열림 2026-12-07) SST 표 꼴의 엑셀을 입력으로 읽는 기능은 남겨 두었다(이미 채운 파일 · SST에서 내보낸 파일). 걷어낼지는 정하지 않았다 → [X3](#x3-입력-양식에-밸브-값만-적게-할-수-없나--데이터시트에는-sst-값이-다-나가나).
- (닫음 2026-12-07) `turns_to_close` 열을 없애고 엔진이 기어비 ÷ 4로 계산한다 — [G5](#g5-turns-to-close는-왜-기어-표에-있나).
- (열림 2026-12-13) 추력이 있는 multi-turn 줄에 Coupling dimension이 비면 Check 한 줄로 알릴지 — 지금은 견주지 않고 말이 없다. 떨어뜨리지는 않는다. 사용자: 지금은 넣지 않는다(2026-12-13) → [T9](#t9-멀티턴인데-coupling-dimension스템-지름-없이-추력만-주고-사이징을-요구하면-대응할-수-있나).

## 바뀐 기록
- 2026-12-07 — 처음 씀. 물음 19개(V 5 · A 3 · S 4 · G 5 · T 2).
- 2026-12-07 — `turns_to_close` 열을 없앤 대로 G4 · G5 · T1 · T2를 고쳤다.
- 2026-12-07 — 갈래 B(Batch settings)를 더하고 B1(Adaption allowed)을 적었다. 물음 20개.
- 2026-12-07 — 갈래 X(입력 양식)를 더하고 X1(S열 Torque = 안전율 %) · X2(Output 열)를 적었다. 물음 22개.
- 2026-12-07 — T3(데이터시트로 견적서 Detail을 대체할 수 있나)을 적었다. 물음 23개.
- 2026-12-07 — T3에 정한 것(Detail은 그대로 둔다)을 적었다.
- 2026-12-07 — A4(138의 출처) · S5(설정 % 계산) · G6(Adaption 경고는 액추에이터와 기어 사이)을 적고, 설정 토크를 결과에 보일지를 열어 둔 결정에 올렸다. 물음 26개.
- 2026-12-07 — Adaption 사유에 견준 값을 싣게 한 대로 G6 · T2를 고쳤다.
- 2026-12-07 — 토크 스위치 설정을 결과에 보이게 한 대로 S3 · S5 · T3을 고치고, 열어 둔 결정을 닫았다.
- 2026-12-07 — S6(설정 상한 92 %의 뜻 · 모터 최대 150의 출처)을 적었다. 물음 27개.
- 2026-12-07 — 멀티턴 시트를 보고 V6(Lift · Pitch · TPI와 Turns) · V7(인치당 5초) · A5(완충형 베이스) · T4(멀티턴에 맞지 않나)를 적었다. 물음 31개.
- 2026-12-07 — A5에 시트의 식(Lift ÷ 10, Operating time > 그 값)과 10의 까닭(600 mm/min = 10 mm/s)을 적었다.
- 2026-12-07 — Stem pitch · Stem starts 칸, Linear speed, 완충 베이스(TCB) 확인을 넣은 대로 V6 · A5 · T4 · X2를 고치고, 열어 둔 결정 둘을 닫았다(FALSE = 적용).
- 2026-12-07 — 입력 양식을 밸브 값 14칸(시트 `Valves`)으로 바꾼 대로 X3을 적고 V6 · B1 · X1 · X2 · T4를 고쳤다. 물음 32개.
- 2026-12-08 — S7(Resultant thrust의 뜻) · T5(결과 카드의 완충 베이스 칸)를 적고 A5를 고쳤다. 물음 34개.
- 2026-12-08 — S7에 쉬운 풀이(힘 셋: 필요한 힘 · 걸릴 수 있는 힘 · 견디는 힘)와 실제 안전율(정격 ÷ 요구 토크)로 읽는 법을 더했다.
- 2026-12-08 — X4(입력 양식의 MAST 칸 · MAST가 사이징에 쓰이는 법)를 적고, 양식이 16칸이 된 대로 X3 · S7을 고쳤다. 물음 35개.
- 2026-12-08 — T6(전체 줄의 경고를 한 표로 보는 Warnings 보기)을 적었다. 물음 36개.
- 2026-12-08 — T7(줄이 많을 때 격자를 창 전체로 펼치고 엑셀로 받는 법)을 적었다. 물음 37개.
- 2026-12-09 — 갈래 M(원본)을 더하고 M1(세로줄로 나누는 열 · 듀티 정격 · IP) · M2(표준 핸들과 옵션인 핸들) · M3(기본 제어 표기와 MODULATING)을 적었다. 물음 40개.
- 2026-12-10 — M4(비어 있으면 Blank cells에만 센다는 열 — 엔진이 읽지 않는 열 열둘과 `Options.not_for`)를 적었다. 물음 41개.
- 2026-12-10 — M5(원본의 값 하나하나가 사이징에 들어가는 다섯 갈래 — 열마다의 풀이는 원본 안내 4절에 달았다)를 적었다. 물음 42개.
- 2026-12-10 — M6(Flanges 시트를 ISO 5210 표로 채웠다 — F20만 규격에 없는 이름)을 적었다. M4의 빈 칸 수를 681 · 342로 고쳤다. 물음 43개.
- 2026-12-10 — M7(기어박스와 밸브를 붙일 때의 P.C.D — 도구는 플랜지 이름으로 견준다)을 적었다. 물음 44개.
- 2026-12-10 — M8(플랜지의 규격 한도를 조합의 출력과 견주는 판정 Flange rating — 넘으면 Check, 볼트 원의 mm는 이름으로 견준다)을 적었다. M4(읽지 않는 열 열둘 → 열 개, 빈 칸 692 · 353) · M6 · M7의 "한도는 읽지 않는다"와 T의 경고 이름 수(17개)를 고쳤다. 물음 45개.
- 2026-12-10 — V8(Duty가 Modulating이면 달라지는 것 — 모듈레이팅 정격을 하나 더 본다 · Rotork는 계열이 따로, MA는 같은 계열을 50 %로)을 적었다. 물음 46개.
- 2026-12-10 — T8(Low torque 판정의 식 — 요구 토크 ≤ 정격은 통과 조건, 이름은 못 채웠을 때의 경고 이름 · 결과 넷)을 적었다. 물음 47개.
- 2026-12-10 — 한 페이지 자료가 탭 둘(직결 · Gearbox)이 되고 판정마다 값 · 뜻을 싣게 된 대로 T8의 식 차례(정격 ≥ 요구 토크)와 페이지 풀이를 고쳤다.
- 2026-12-13 — T9(멀티턴인데 스템 지름 없이 추력만 주는 사이징 요청 — 사이징은 되고, 스템이 베이스에 들어가는지는 보지 않는다 · 견적 조건으로 Coupling max dimension)를 적었다. MA04–06 모델 행을 넣은 대로 T4와 아직 모르는 것의 MA04–06 줄을 고쳤다. 물음 48개.
- 2026-12-13 — 기어 52종의 출력 플랜지 · 보어 · 스템을 삼보 카탈로그로 채운 대로 G6 · M7 · M8의 "빈 칸" 줄을 고쳤다.
- 2026-12-13 — T9의 열어 둔 결정(스템 지름이 빈 줄에 Check 한 줄)에 사용자 답을 적었다: 지금은 넣지 않는다.
