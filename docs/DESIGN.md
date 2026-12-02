# 처음부터 다시 — SST를 역설계한 NOAH MA·MS + 삼보 기어박스 사이징 앱 (NiceGUI)

> **다시 짓기 진행 중 (2026-12-02, 사용자 승인)** — 원본은 상속 구조 + 시험으로 검증한 예제 몇 줄로 시작하고 나머지는 사람이 채운다.
> 출처는 행마다 source 한 칸. 예제(실주문)는 시험으로만 쓴다. 화면은 SST 배치 격자(HAR 2026-12-01). 옛 상태는 태그 `v2.6`.
> **P4:** 화면 = SST 배치 한 화면(HAR 2026-12-01 구조, `docs/sst.md` "화면 구조"). 열 보기 여섯의 열 묶음은 HAR에 없어 우리가 정했다.
> 마법사 · 단계 관문은 없다 — [Match]는 원본을 불러오기 전 · Batch 파일 오류가 있을 때만 막힌다. 데이터시트 표는 A–BC(55열).
> **P3:** 입력도 상속이다 — 줄 = Batch settings + 덮어쓴 칸(`line_settings`, SST `a_*` 줄 속성). [Match] · [Reset]은 고른 줄에
> (없으면 모든 줄에) 하고, 줄을 고치면 그 줄의 결과만 지운다. 고른 대안이 새 결과에 없으면 1순위로 돌리고 알린다.
> Batch 파일의 단위 칸은 Batch settings 단위가 된다. 밸브 SF · 커플링(Batch 표 열)은 이미 같은 규칙(줄 값 ?? Batch settings)이다.
> **P2:** 엔진은 제품 이름 · 상수를 모르고 원본 값을 읽는다(모듈레이팅 비율 · stall · starts · 기어 방폭 · 계열 이름 · 기본 계열 ·
> Item name 표기). 동순위 근거는 ISG p.70(사용자 결정). 가상 제조사 원본으로 끝까지 도는 일반성 시험(tests/test_generality.py).
> **P1b까지 반영:** 옮겨 적기 도구 · 원문서 기록 · 구조 옮기기 · 확인 요청 초안 · 실주문 대량 인수 시험을 지웠다(P1a).
> 원본은 v3 상속 구조이고 예제 E1–E3에 필요한 행뿐이다. 새 엔진은 그 원본에서 E1–E3에 P0(옛 엔진 · 옛 전체 원본)과 같은
> 조합 · 판정 · 정격 · 작동시간 · 순위 가격을 낸다(옮긴 값 299칸은 v2.6과 한 칸도 다르지 않다). 아래 단계 기록은 옛 설명이다.
> P5에서 이 문서를 "지금 설계"로 다시 쓴다.

> 이 문서는 2026-12-01 사용자와 확정한 설계 원문이다(계획 승인본). 작업 규칙은 루트 CLAUDE.md에 있다. 구현이 설계와 달라지면 이 문서를 같이 고친다.

## Context
지금 저장소의 앱(2.5단계)을 접고 처음부터 다시 짠다. 사용자가 그린 흐름은 다음과 같다.

① 원본 데이터를 불러오고, 불러온 것은 자동으로 ✓ 표시
② AX2009 RQM 사이징 툴처럼 기본 설정
③ 밸브 데이터시트 올리기 → 계산
④ 깡통 모델(본품)
⑤ 구성 → 최종 모델(+가격)
⑥ 데이터시트

SST가 NOAH NA·SR에 하는 일을 **SST에 없는 MA·MS + 삼보 기어박스**에 대해 한다. 기초 데이터 구조부터 SST를 역설계한다.

**사용자가 정한 것 (2026-12-01)**
1. 대상은 **NOAH MA·MS 계열(multi-turn)과 삼보 기어박스**뿐이다. 다른 NOAH 제품은 이미 SST에 있다.
   - 참고: HAR의 SST 계열 목록에는 Noah NA·Noah SR이 있었고 Noah SA는 보이지 않았다.
2. **값까지 전부 새로**다. 표의 값도 원문서에서 다시 옮겨 적는다.
3. **참조하지 않는 것**: 2.5단계 코드·표·시험·문서와 legacy(VBA)는 근거로도 대조로도 쓰지 않는다.
4. **참조하는 것**: SST, AX2009 RQM(Inside Sales Guide Appendix 4), 볼트 노트, NOAH·삼보 원문서.
5. 원본 엑셀은 **구성 모델 1 + 가격 1**이다. 3개 안을 SST 기준으로 다시 봐서 바꿨다(아래 "원본 엑셀").
   - `master\configuration.xlsx`: 시트 = SST Data Admin 카드
   - `master\prices.xlsx`: 가격
6. 밸브 입력은 **SST Batch 양식**(Input 열 A–V)이다. 결과는 같은 양식의 Output 열을 채운 데이터시트로 낸다.
7. 화면은 **NiceGUI**다(Streamlit 대신, 아래 "화면 기술"). **nicegui 설치를 승인받았다.**
8. CLAUDE.md를 SST에 맞게 새로 쓴다(아래 초안).

## 역설계로 알아낸 것

### SST (스크린샷 · `SST_Electric_Batch_939_Datasheet.xlsx` · HAR `sst.rotork.com.har`)
**구조**
- Blazor Server + Syncfusion이다.
- Data Admin(Electric) 카드: **Actuator · Gearbox · Manual handwheel · Options · Combinations · Exclusions**
- 카드마다 **Excel Export/Import**가 있고, **변경 기록**(New / Modified / Deleted)을 표 단위로 남긴다.

**요구 속성 46개 (`a_*`)**: `Requirement` 필드 이름을 이것에 맞춘다.

| 묶음 | 속성 |
|---|---|
| 줄 | customer_line_id, valve_tag, quantity, valve_type, valve_size, valve_class |
| 형식·듀티 | required_turn_type, required_modulating_duty |
| 전원 | required_phase, required_voltage, required_frequency |
| 토크·추력 | required_seating_torque/thrust, required_modulating_torque/thrust, maximum_allowable_stem_torque/thrust(MAST) |
| SF | seating_safety_factor(Required %), modulating_safety_factor, included_safety_factor |
| 부착 | required_coupling_type, required_coupling_dimension, flange_type, required_output_flange_designation, required_flange_rated_torque, allow_adaption |
| 행정 | required_stroke_time, required_stroke_time_tolerance_min/max, required_number_of_turns, required_stroke_length, required_stroke_speed |
| 선택 | external_actuator_range_names, external_gearbox_range_names, required_min_number_of_starts_per_hour, required_option_card_names(Control type), required_enclosure_type, requires_control_module, required_fireproof_names, requires_gearbox, wiring_diagram_reference |
| 직접 지정 | actuator_name_external, gearbox_name_external |

**조합 값 (`CoreData.Cb*`)**: 결과 한 줄 = multi-turn 액추에이터(모터·속도) [+ 기어박스]
- 예: SST의 `IQ 10/IW4R`는 우리의 `MA01 0.4kW 19rpm / SBWG-35-1SM`과 같은 꼴이다.
- 조합: CbRatedTorque, CbRatedThrust, CbRatedStallTorque, CbRatedModulatingTorque/Thrust, CbMaxStartsPerHour, CbWeight, CbRankPrice
- 액추에이터: ActuatorSpeedRPM, ActuatorStemLead, ActuatorWeight
- 기어: GearboxName, GearboxRatio, GearboxMechanicalAdvantage, GearboxRatedTorque/Thrust, GearboxWeight
- 그 밖: Flange, Warnings

**계산 결과**: StrokeTimeResult, % of Seating·% of Modulating(토크·추력), ResultantThrustResult, 핸드휠 회전수·림풀

**구성(Product options)**
- Coupling: Name, Group, Type, Max/Min dim, Shaft dia, Thread
- PowerSupply: Name("380-3-50"), V, 상, Hz
- Handwheel: 형식, 비, 회전수, 림풀

**결과 목록**: 통과 조합을 **CbRankPrice 오름차순**으로 보인다. 같은 값은 "=1"처럼 동순위로 적고, ⚠ 열이 있다. 예: IQ 결과는 IW4R·IW46R·IW5R … 5쪽이었다.

**계산 방식 확인 (Batch 939)**
- 요구 = 100 × (1 + 20%) = 120 N·m. 작동시간 구간 = 90 × (1 ∓ 50%) = 45–135초.
- 원문서(GECK p.18) 기준 가장 작은 통과 크기가 SST 결과와 같다.
- % of Seating = 정격 ÷ 밸브 토크 × 100 = 1500.

### AX2009 RQM (Inside Sales Guide PUB000-120-00 Appendix 4 p.97–104, 볼트 `3_Resources/제품/Inside Sales Guide (Electric Powered Actuators).md`)
**General 탭 → 우리 1단계 기본 설정**
- 단위
- 계열(액추에이터·기어박스)
- 새 줄 기본값: Actuator type, Valve duty, Starts, Power supply, Voltage, Frequency, Max rim pull, Coupling type, Enclosure, Output flange, Stroke time −/+%
- **안전율 표**: Actuator type × Valve duty → Seating %, Modulating %, Included %
- Match torque only, Adaption allowed

**줄 탭 → 3·4단계**
- Valve input, Actuator details(줄별 덮어쓰기)
- Handwheel: 림풀이 최대를 넘으면 경고하고 형식을 바꾼다.
- **Warnings 10종**: Limited turns, Low torque, Low thrust, Stroke time, Resultant thrust, Coupling dimension, Stroke length, Output speed, Rim pull, Adaption
- Results, Alternatives, Datasheet
- 쪽 안의 스크린샷은 1단계에서 쪽 이미지로 다시 읽어 항목 이름을 확정한다.

**가이드 규칙** (판단 docstring에 쪽수를 단다)
- SF는 지정된 경우에만 넣는다(p.54–55). MAST(p.56–57).
- 듀티·starts(p.15–17). 작동시간(p.60–61). 기어 조합은 최소 5초다.
- turns = 행정 ÷ lead이고, lead = pitch × 줄 수다(p.69–70).
- 추력·resultant thrust와 최소 입력(p.67–72).
- 기어박스: 입력 토크 = 밸브 토크 ÷ MA. part-turn 입력 회전 = 비 ÷ 4, multi-turn = 비 × 밸브 회전(p.80–81). 크기 정하기(p.84–87).

### NOAH·삼보 원문서 (읽기만 한다)
**MA**
- GECK-Ver.A 종합 카탈로그(`<NOAH>\Archived\3PST\야탑 미팅-20251216\111\참고\`)
  - p.6: 토크 테이블, 표준·옵션 사양
  - p.7: 베이스·부싱, 전선 인입구·수동 핸들
  - p.8–9: 외형도(탑·사이드 핸들)
- Rev G 토크 상향표: `…\111\24.08.19_MA Series 토크상향 테이블(제출용).xlsx`
- MA 국문 카탈로그: `…\참고\MA Series Catalogue (Korean)_저용량.pdf`

**MS**
- GECK p.11(MS01)
- 볼트 `Noah MS.md`

**삼보**
- `…\111\삼보산업 카다로그 2020.pdf`(스캔본)
  - 베벨: SB-V, M 표준·HM 고추력
  - 웜: SBWG, M·-1SM

**NOAH 견적 워크북의 BACK DATA 3장** (볼트 `1_Projects\수원 EPC\에스제이브이\견적\Origin_세진밸브 확인 1R_0922.xlsm`)
- `TORQUE BACK DATA`(2024-02-15): MA01–06·MS01–04 × kW × rpm(50/60 Hz) → 최대 토크
- `기어박스 BACK DATA`: SB-V1M–V85HM, SBWG-BFM–11-1SM의 비, 최대 추력·출력·입력, MA, Turns to close
- `가격 BACK DATA`(2024-02-15)
  - MA·MS kW별 가격
  - 옵션: INCHING, PCU·MODULATING, Mechanical Indicator
  - 삼보 기어 원가와 "20% UP"(× 1.2)

**품명 관례**(정식 주문 코드는 없다): `MA01/0.75kW/43RPM/ON-OFF/SBWG-35-1SM` (볼트 `기어박스.md`)

ICO 2026에는 MA·MS·기어 가격이 없어 쓰지 않는다.

## 설계

### 원본 엑셀 — 구성 모델 1 + 가격 1 (재검토 결과)
> **2026-12-02부터 원본은 v2 세 파일(사이징 · 구성 · 가격)이다** — 아래 '객체지향 재구성' 절. 이 절의 표는 v1이다(P10에서 다시 쓴다).

**왜 3개(가격·액추에이터·기어박스)에서 바꿨나**
- SST는 데이터를 출처가 아니라 **엔티티(카드)**로 나누고, 카드마다 가져오기·내보내기와 변경 기록을 둔다.
- 3개로 나누면 Combinations(액추에이터 × 기어)·Exclusions(규칙)가 두 파일에 걸친다.
- 가격은 SST에서 조합의 순위 가격일 뿐이다. NOAH 가격은 바뀌는 이유·주기·보안이 달라 따로 둔다.

**공통 규칙**
- 1행 = 열 키(영문), 2행 = 한글 설명·단위, 3행부터 값.
- 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0.
- 열 묶음마다 `*_source`(= `Sources` id + 쪽)를 두고, 문서끼리 다르면 `Conflicts`에 적는다.
- 시트·열·형·허용값은 `sizing/master/schema.py` 한 곳에 정의한다. 빈 양식도 이 정의로 만든다(머리글, 설명, 허용값 드롭다운, 범례).

| 파일 · 시트 (SST 카드) | 한 행 | 주요 열 |
|---|---|---|
| configuration · `Actuators` (Actuator) | 크기 (MA01–06, MS01–04) | 계열, ISO 5210 플랜지, 베이스 형식, 최대 추력, 스템 보어·키 최대, 베이스 최대 토크, 듀티 정격, 외함, 무게 |
| configuration · `ActuatorSpeeds` (Actuator) | 크기 × kW × 상 × Hz × rpm | 최대 토크, 정격 토크, 정격전류 — 사이징의 중심 표 |
| configuration · `Gearboxes` (Gearbox) | 삼보 기어 (SB-V3M, SBWG-35-1SM …) | 형식(베벨·웜), 비, MA, 최대 입력·출력, 최대 추력(베벨), Turns to close(웜), 입력 플랜지·축, 출력 플랜지, 보어, 무게, IP |
| configuration · `ManualHandwheels` (Manual handwheel) | 크기 × 형식 | 탑·사이드, 비, 회전수, 림풀 |
| configuration · `Options`, `OptionAvailability` (Options) | 옵션 · 크기 × 옵션 | 묶음(제어·외함·표시·부싱·도장), Y / N / 빈 칸 |
| configuration · `Combinations` | 액추에이터 크기 × 기어 | 붙일 수 있는지(입력 플랜지·축), adaption, 근거 — 조합 값(Cb*)은 저장하지 않고 엔진이 계산한다 |
| configuration · `Exclusions` | 규칙 | "A면 B 불가"(옵션·조합·전원), 근거 |
| configuration · `Flanges`, `Couplings`, `PowerSupplies` | 참조 표 | ISO 5210·5211 한도, 커플링 형식·치수, 전원 이름(380-3-60)·V·상·Hz |
| configuration · `Sources`, `Conflicts` | | 문서 목록, 출처 충돌 |
| prices · `Meta`, `ActuatorPrices`, `OptionPrices`, `GearboxPrices`, `Customers` | | 가격표 이름·날짜·원본 / 모델 × kW / 옵션 / 삼보 원가·NOAH 배율 / 고객 배수(`*` = 1.25) |

**0단계 화면 = SST Data Admin**
- 카드마다 상태(✓ / ⚠ 원본이 바뀜 / ✗ 오류), 행 수, 빈 칸 수(제공 부서별), 충돌 수를 보인다.
- 지난번 불러온 것과 비교한 변경 기록(New / Modified / Deleted, 칸 단위)을 보인다.
- **Excel 내보내기**: 카드 한 장.
- **Excel 가져오기**: 다른 파일(예: NOAH 회신)에서 카드를 읽는다 → 점검 → 바뀐 칸을 보인다 → 확인하면 원본 시트에 쓴다. 쓰기 전에 원본 사본을 남기고, 임시 파일에 쓴 뒤 바꿔치기한다.
- 불러온 기록(시트별 해시, 시각, 행 수)과 비교용 스냅샷은 `%LOCALAPPDATA%\actuator-sizing\master\`에 둔다. 해시가 같으면 다음 실행 때 자동으로 ✓다.
- 점검 항목
  - 형, 키 중복, 참조(가격 키 ↔ 크기·kW, Combinations ↔ 기어)
  - 같은 rpm에서 kW가 크면 토크도 크거나 같은지
  - 웜 Turns to close ≈ 비 ÷ 4인지

### 화면 — NiceGUI, 6단계 (왼쪽 단계 목록에 ✓, 앞 단계가 끝나야 열린다)
0. **데이터**: 위 Data Admin
1. **기본 설정** (AX2009 RQM General)
   - 견적 머리말, 단위
   - 계열: MA·MS / 삼보 베벨·웜
   - 새 줄 기본값: turn type, duty(ON-OFF·INCHING·MODULATING), 전원, starts/hour, 외함(IP68·방폭), control, coupling type, flange, 작동시간 −/+%, max rim pull, requires gearbox
   - 안전율 표
   - Match torque only, Adaption allowed
2. **밸브 데이터**
   - SST Batch 양식(`templates\sst_batch.xlsx`)을 올린다. 단위 칸을 읽어 환산한다.
   - AG Grid로 줄을 편집하고, 줄마다 오류·확인을 표시한다.
   - Requires gearbox(Any · Yes · No)는 Batch 표에 열이 없어 이 격자에서 줄마다 고른다(4단계에서 더함).
3. **계산 → 깡통 모델** (SST 결과 화면)
   - 요약 격자: 줄마다 1순위, 판정, % of Seating, 작동시간
   - 줄을 고르면 결과 격자가 나온다: Rank, ⚠, Range, Matching result, Rated torque, % of Seating, Max starts, Stroke time, Actuator RPM, Gearbox ratio, Total weight
   - 상세 패널: performance, 경고, 가까운 탈락
   - 다른 조합을 고르면 그것이 깡통 모델이 된다.
4. **구성 → 최종 모델** (SST Product options 패널)
   - 구성 항목: 제어(ON-OFF·INCHING·PCU/MODULATING·Integral), 외함, 핸들, 부싱, Mechanical Indicator, 전원, 그 밖 옵션
   - 1단계 설정과 줄 요구로 기본값을 켜고, Exclusions로 막고 이유를 보인다.
   - 결과: NOAH 품명, 원가 줄(액추에이터 + 옵션 + 기어 × 1.2), × 고객 배수 = 제안가
   - 같은 구성을 여러 줄에 한 번에 적용한다.
5. **데이터시트**: SST Table 양식(58열)에 내부용 `구성·가격` 시트를 붙여 내려받는다. 견적서는 나중 단계다.

프로젝트는 `%LOCALAPPDATA%\actuator-sizing\projects\*.json`에 자동 저장한다. 결과는 열 때 다시 계산한다.

**화면 기술 평가 (Streamlit → NiceGUI)**
- 판단은 전부 `SizingSession` 뒤에 둔다. 화면은 얇게 유지한다.
- NiceGUI가 맞는 이유
  - 이벤트 방식이라 SST처럼 줄 선택 → 상세·구성 패널이 바뀌는 화면을 다시 실행 없이 짠다.
  - AG Grid(`ui.aggrid`)가 들어 있다. 58열 편집, 쪽 넘김, 열 고르기, 줄마다 다른 드롭다운이 된다.
  - `ui.upload`, `ui.download`, 대화상자가 있다. 화면 시험은 NiceGUI `User` fixture로 브라우저 없이 돈다.
- 비용과 위험
  - 새 패키지라 FastAPI·uvicorn이 따라온다.
  - Python 3.13·한글 경로에서 되는지는 0단계 연기 시험으로 본다. 안 되면 사용자에게 묻는다.

### 판단 (`sizing/domain/`, 순수 코드)
- **요구**: `Requirement` = 1단계 기본값 + 줄 값이다. 필드 이름은 SST `a_*`다. 단위는 값 객체로 다루고, 9.8은 한 곳에 둔다.
- **SF**: 요구 토크·추력 = 값 × (1 + Required %). Included %(밸브 값에 이미 들어 있는 SF)가 있으면 두 SF를 겹치지 않는다: 요구 = max(값, 값 ÷ (1 + Included %) × (1 + Required %)) (ISG p.55, 사용자 결정 2026-12-02 — 확인할 것 24번).
- **후보 = 조합** (SST Combinations)

| 밸브 | 조합 | 계산 |
|---|---|---|
| multi-turn | MA·MS 직결 | 작동시간 = turns ÷ rpm × 60. 추력 ≤ 베이스 최대 추력. 스템 ≤ 보어 |
| multi-turn | MA·MS + 삼보 베벨 | 액추에이터 회전 = 밸브 turns × 비. 출력 = 토크 × MA ≤ 기어 최대 출력. 토크 ≤ 기어 최대 입력. 추력 ≤ 기어 최대 추력 |
| part-turn | MA·MS + 삼보 웜 | 액추에이터 회전 = Turns to close × 각도/90. 같은 출력·입력 한도. 작동시간 ≥ 5초 |

- 조합 값(Cb*)은 SST 이름 그대로 계산한다. 무게 = 액추에이터 + 기어. 순위 가격 = 액추에이터(모델 × kW) + 필요 옵션 + 기어 × 1.2.
- **거르기(불가)**: 토크, modulating 토크, 추력, 작동시간 구간, starts/hour, 전원, 외함, 듀티, 커플링 형식·치수, 출력 플랜지, 기어 한도.
  - MAST는 stall과 비교해 ⚠로 둔다. 베이스 '최대토크'로만 모자라면 ⚠다. 둘 다 근거 배수 · 뜻이 확인필요라서다(아래 "리뷰 반영 (2026-12-02)").
- **Requires gearbox**(줄 값 또는 1단계 값): Any면 직결이 되는 한 직결을 먼저 세우고 기어 조합은 대안으로 둔다(ISG p.84, "4단계에서 정한 것" 절).
  - Adaption allowed면 플랜지 차이는 ⚠다.
  - Match torque only면 시간·플랜지·커플링은 경고만 한다.
- **경고**: RQM 10종 + 빈 칸(제공 부서) + 출처 충돌 + 근거 미확인 규칙.
- **판정**: ✅ 충족 · ⚠ 확인필요 · ❓ 입력 부족 · ❌ 불가 · ⬜ 평가 불가(계산 필수 값이 빈 칸)
- **결과**: 통과 조합을 순위 가격 오름차순으로 세우고, 동순위는 "=n"으로 적는다. 가격이 비면 정격 토크 → kW → rpm 순으로 세우고, 그렇게 했다고 적는다.
- **구성**: OptionAvailability + Exclusions → 고를 수 있는 옵션 → 최종 모델(NOAH 품명 + 원가 줄)
- **계산 근거 줄**(변수·식·대입·결과·출처)은 판단 객체가 낸다. 화면과 데이터시트가 같은 줄을 쓴다.

### 코드 배치
```
master/            ②③ sizing.xlsx · configuration.xlsx · prices.xlsx · sources/(옮겨 적기 대조 기록)
sizing/domain/     ④ units · status · catalog · requirement · matching · configuration · pricing · trace
sizing/master/     ②③ schema · reader(엑셀 → 표 → 점검) · registry(불러온 기록·변경 기록) · writer(카드 가져오기)
sizing/batch.py    ① SST Batch 양식 (58열, 단위 칸)
sizing/project.py  ① 프로젝트 JSON
sizing/service.py  SizingSession — 화면·명령줄이 부르는 한 곳
sizing/output/     ⑤ datasheet(내용 객체 + openpyxl 렌더러)
app/               ⑥ NiceGUI: main(ui.run 127.0.0.1:8510) · layout(단계 목록) · step0_data … step5_datasheet
tools/             빈 원본 양식, 빈 Batch 양식, PDF 쪽 이미지(env rotork-work)
tests/
```

## 단계 (작게 끝까지 도는 조각부터, 단계마다 커밋)
0. **정리**
   - 지금 HEAD에 태그 `v2.5`를 단다. 되돌릴 길만 남기고, 이후 읽지 않는다. push는 사용자가 한다.
   - 지운다: `sizing/`, `app/`, `tests/`, `tools/`, `templates/`, `data/`, `docs/`, `legacy/`, `.streamlit/`, `size.py`, `gaps.py`
   - 새 뼈대를 만든다. CLAUDE.md(위 초안), `README.md`, `docs/DESIGN.md`(이 계획)를 쓴다. `.gitignore`에 `!master/*.xlsx`를 넣는다.
   - nicegui를 깔고 연기 시험을 한다: Python 3.13, 한글 경로, `ui.aggrid`, 업로드·내려받기, `User` fixture.
   - 통과한 버전을 `requirements.txt`에 고정하고 streamlit을 뺀다. `run_app.bat`과 `.claude/launch.json`을 NiceGUI로 바꾼다.
1. **SST·RQM 마저 읽기 + 원본 엑셀 틀**
   - SST의 multi-turn + 기어 조합(IQ + IW·IB·IS를 예로)을 본다:
     - Gearbox ranges, multi-turn 커플링 형식
     - turns·stroke length·stem lead 입력
     - resultant thrust, Included %의 뜻, 순위·동순위 규칙
     - 남은 드롭다운 목록
   - 방법: multi-turn 줄에서 드롭다운을 모두 연 HAR을 받거나, Data Admin Export 권한이 있으면 그 파일을 받는다.
   - Inside Sales Guide p.97–104 스크린샷을 쪽 이미지로 읽어 RQM 화면 항목을 확정한다.
   - 결과는 `docs/sst.md`에 정리한다. HAR와 원본 파일은 저장소에 넣지 않는다.
   - `schema.py`와 빈 원본 양식 2개를 만든다.
2. **MA 직결(multi-turn) 세로 조각 — 첫 멈춤 지점**
   - 값을 두 번 옮겨 적어 대조한다.
     - Actuators·ActuatorSpeeds·ManualHandwheels·Options: Rev G, GECK p.6–7, MA 국문 카탈로그, TORQUE BACK DATA. 서로 다르면 Conflicts에 적고, 기준 문서를 사용자와 정한다.
     - 가격: 가격 BACK DATA
   - 코드: 원본 읽기·점검·변경 기록 → 0–5단계 화면 → MA 직결 판단 → 구성·가격 → SST 데이터시트
   - 인수 시험: NOAH 견적서 양식-2(`<NOAH>\Archived\3PST\노아 견적서 양식\견적서 양식-2.xlsm`)의 72대를 원본에서 새로 뽑는다.
   - 내장 브라우저로 사용자와 같이 클릭해 본다.
3. **삼보 웜 + MA (part-turn 밸브)**
   - 값: 카다로그 웜 쪽 + 기어박스 BACK DATA. Combinations를 채운다 → 근거가 없어 비웠다("3단계에서 정한 것" 절).
   - 인수 시험: 볼트 SJV 견적 15대를 원본에서 새로 뽑는다.
4. **삼보 베벨 + MA (multi-turn 고추력)**
   - 값: 카다로그 베벨 쪽(M·HM).
   - 인수 시험: 볼트 `1_Projects`의 베벨 실주문 건 → 볼트에는 베벨 건이 없어 NOAH 폴더의 삼신 SABIYA2 수주(L252016) 선정표를 썼다("4단계에서 정한 것" 절).
5. **MS**: GECK p.11, TORQUE BACK DATA, 볼트 `Noah MS.md`. MS + 기어 조합.
   - → 문서끼리 다르고 지금 파는 사양이 없어, 값은 NOAH 최신 MS 표를 받은 뒤에 넣는다. 지금은 계열 틀만 넣었다("5단계에서 정한 것" 절).
6. **견적서** (상업 조건을 확인한 뒤)

**모든 단계 공통**
- 인수 시험 자료는 원본에서 새로 뽑는다.
- 가격을 커밋하기 전에 저장소가 비공개인지 다시 확인한다.

## 검증
- `python -m pytest`
  - 구조: domain import 금지, app은 service만 부른다, 9.8은 한 곳
  - 원본 읽기: 빈 칸·N/A·0, 스키마 오류, 변경 기록, 카드 가져오기의 원자적 쓰기
  - 판단: 상태별 예, 가이드 쪽수 주석
  - Batch: 단위 칸 환산, 데이터시트 왕복
  - 화면: NiceGUI `User` 시험
  - 인수 시험: 양식-2 72대, SJV 15대
- 내장 브라우저: `.claude/launch.json`의 NiceGUI 설정(8510, `--no-browser` — 사용자 브라우저는 열지 않는다)으로 띄운다.
  `run_app.bat`은 서버가 뜨면 기본 브라우저를 연다.
  - 차례: 0단계 카드 ✓ → 1단계 → 2단계 Batch 올리기 → 3단계 깡통 모델 → 4단계 구성·가격 → 5단계 데이터시트를 받아 SST 열과 비교
  - 원본 한 칸을 고쳐 ⚠와 변경 기록이 나오는지 본다.
- 명령줄 `size.py batch.xlsx --out datasheet.xlsx`가 화면과 같은 결과를 내는지 본다.

## 1–2단계에서 사용자와 정할 것
- 가격 원본: 처음에는 가격 BACK DATA(2024-02-15)를 쓴다. 더 새 MA·MS·삼보 가격표가 있으면 그것으로 바꾼다.
- MA 토크 기준 문서: Rev G·GECK p.6·TORQUE BACK DATA가 다를 때 어느 것을 쓸지
- NOAH 관행(토크 스위치 설정 %, MODULATING 토크 50%)을 원문서(양식-2, GECK p.6 주석)에서 다시 확인해 넣을지
- ~~Included %의 뜻~~ — 밸브 토크에 이미 들어 있는 SF (사용자 확인 2026-12-02). SST 순위·동순위 규칙 — 더 캐지 않는다(아래 "SST 참조 범위")
- 최종 품명 표기(NOAH 관례)

## 2단계에서 정한 것과 설계와 달라진 점 (2026-12-01)
- **MA 값**
  - 토크: Rev G 엑셀을 기계로 읽은 값과, 서브에이전트가 MA 카탈로그 2025 p.4 쪽 이미지에서 옮겨 적은 값이 189칸 모두 같다(50/60 Hz로 378행).
  - 베이스·부싱: 직접 옮겨 적은 값과 서브에이전트 값, MA 카탈로그와 GECK p.7이 7행 모두 같다.
  - 기록: `master/sources/ma_2025/`.
  - GECK p.6 토크표·듀티·500 VAC는 이전 판이다. `Conflicts` 3건에 "현행 문서를 쓴다"로 적었다(사용자 확인 2026-12-01).
- **베이스 표 "최대토크"는 Non-Thrust(Key) 베이스의 한도로 읽는다.** 열 순서가 Key 크기 · 최대토크 · Screw 크기 · 최대 추력이기 때문이다.
  - Thrust 베이스의 토크 한도는 문서에 없다 → 빈 칸, 엔진은 ⚠ "최대 토크 미확인"(NOAH 기술).
  - 단서(메모에만): 양식-2는 MA01 0.4 kW 150 N·m, MA02 2.2 kW 540 N·m를 Thrust 베이스로 골랐다.
- **순위는 SST처럼 순위 가격이 먼저다.** 처음 설계의 "판정 수준 먼저"에서 바꿨다. ⚠는 순위를 바꾸지 않고 열로만 보인다.
  - 같은 가격 안에서는 요구 작동시간에 가까운 것 → 판정 → 문제 무게 → rpm 순이다.
  - 요구 시간에 가까운 것을 먼저 두면 "허용 상한 안에서 가장 느린 속도"가 된다.
- **NOAH 관행은 코드가 아니라 1단계 설정으로 넣는다.**
  - SF ×1.5 · 토크 여유 10% → Required % 66.67, 추력 SF 50%.
  - 작동시간 상한의 90% 안 → Time −% 100, Time +% −10.
- **인수 시험** (`tests/test_form2.py`): 양식-2 72대 가운데 63대가 NOAH 선정과 같다. 다른 9대는 다음과 같다.
  - 3대: 여유 0.1%인 MA03 3.7 kW 대신 NOAH는 5.5 kW를 골랐다.
  - 6대: MA05 베이스 최대 추력 670 kN < 요구 677 kN인데 NOAH는 MA05를 골랐다.
- **구성**: PCU를 켜면 모듈레이팅 기준(최대 토크의 50%)을 다시 보고, 모자라면 문제로 적는다(MA 카탈로그 p.4 각주).
- **가격** (`tools/build_prices.py`): NOAH 견적 BACK DATA(2024-02-15)에서 가져왔다.
  - MA·MS kW별 가격, PCU 200,000원, Mechanical Indicator 모델별.
  - INCHING은 E열 100,000원을 넣었다(H열 120,000원 = 1.2배, 확인필요).
  - 원가인지 판매가인지 문서에 없다. 고객 배수 기본값은 1.25다.
- **화면** (NiceGUI)
  - 원본이 바뀌면 0단계가 ⚠와 칸 단위 변경 기록을 보이고, [불러오기]를 누르기 전까지 다음 단계를 잠근다.
  - 앱을 열면 최근 프로젝트를 이어서 열고 결과를 다시 계산한다(3단계에서 바꿈: 서버를 켠 뒤 한 번만).
  - 2단계는 파일 올리기와 함께 "경로로 가져오기"도 된다. 3단계 결과 격자는 15줄씩 쪽을 나눈다.

## 3단계에서 정한 것과 알아낸 것 (2026-12-01)
- **삼보 웜기어 값** — 도구 `tools/build_worm_master.py`, 기록 `master/sources/sambo_2020/`
  - 카탈로그 2020 기술 자료 p.194–202(400행)를 서브에이전트가 두 배율로 두 번 읽었다.
  - 그 결과를 기계로 대조했다: 칸 경계, 칸마다 글리프 수(2,495칸), 글리프 윤곽 서명(14,423개). 어긋남은 0이다.
  - NOAH BACK DATA 웜 29행은 비 · 최대 출력 · MA · 최대 입력 · Turns to close가 칸마다 같다. 다르면 도구가 멈춘다.
  - BACK DATA에 없는 SBWG-10M · 11M · 11-1SM은 직접 p.201 쪽 이미지로 확인했다.
  - Gearboxes에는 NOAH가 쓰는 이름 32개만 넣었다(BACK DATA 29개 + 가격표에만 있는 3개).
  - NOAH 이름 = 카탈로그 모델 + "M"이다. M은 M·O·V 입력 플랜지로 읽었다(삼보 확인).
  - 빈 칸으로 둔 것: 입력 플랜지 · 축, 무게(수동 선정표 값은 메모에), IP. 웜 최대 추력은 N/A다.
  - 수동 조작 선정표와 기술 자료가 다른 SBWG-05 플랜지(F-20)는 `Conflicts`에 open으로 적었다.
- **Combinations는 비워 둔다.** 처음 설계("Combinations를 채운다")와 다르다.
  - 어느 MA 베이스가 어느 SBWG-xxM 입력에 맞는지 문서에 없다.
  - 엔진은 조합마다 ⚠ "입력 플랜지·축이 맞는지 미확인 (삼보)"를 낸다. 그래서 part-turn 결과는 모두 ⚠ 확인필요다.
- **엔진** — part-turn = MA non-thrust 베이스 + 웜 (ISG p.80–81)
  - 밸브 쪽 정격 = min(min(모터 최대, 베이스 최대, 기어 최대 입력) × MA, 기어 최대 출력)
  - 필요 입력(요구 ÷ MA)은 기어 최대 입력 이하여야 한다.
  - 액추에이터 최대가 기어 최대 입력보다 크면 ⚠를 낸다(토크 스위치를 낮춰 설정).
  - 작동시간 = Turns to close × 각도/90 ÷ rpm × 60이다. 최소 5초다(ISG p.61).
  - 보어 ≥ 스템, 출력 플랜지를 본다.
  - 순위 가격 = 액추에이터 + 기어 원가 × 1.2(가격 BACK DATA "기어박스 20% UP").
  - 단단 웜 SBWG-04M–09M은 가격이 없어 순위 끝으로 간다.
  - 확실히 안 되는 조합(토크 부족 · 5초 미만 · 시간 구간 밖)은 평가 전에 거르고 이유별로 센다.
- **인수 시험** (`tests/test_sjv.py`): SJV 버터플라이 15대, 440 V 60 Hz, Torque X1, 10~120 s
  - 3대가 NOAH와 같다: HV-10808 · 10818 · 10828 (MA01 0.2 kW + SBWG-0M).
  - 10대는 엔진이 더 싼 조합을 고른다(같은 기어에 작은 모터, 또는 모터 + 기어 합이 더 싼 것).
    - NOAH는 원본 'OUTPUT SETTING TORQUE' 45–75 %가 되는 큰 모터를 골랐다.
  - 2대(FCV-26001/2, 6,060 N·m)는 NOAH 조합이 엔진에서 토크 부족이었다.
    - NOAH 조합은 MA01 0.75 kW + SBWG-35-1SM이고, 기어 입력 149.3 N·m가 필요하다.
    - 엔진은 MA01 베이스 최대 138 N·m로 잘라 5,603 N·m로 본다. NOAH는 Rev G 최대 180 N·m로 봤다.
    - 리뷰 반영(2026-12-02): 이 한도는 뜻이 확인필요(7번)라 ❌ 대신 ⚠다. 엔진 1순위는 같은 기어에 작은 모터(MA01 0.4 kW)다.
  - 작동시간 식은 NOAH 표의 'Final Operating Time'과 15대 모두 같다.
  - NOAH는 MODULATING 6대에 카탈로그 50% 규칙을 쓰지 않았다. Modulating으로 돌리면 NOAH 조합은 모두 탈락한다.
  - 변경 요구 40~120 s로 보면 NOAH의 SBWG-0M 3대(28.4 s)는 구간 밖이다. 엔진은 SBWG-00-1SM(63.2 s)을 고른다.
  - NOAH 'OUTPUT SETTING TORQUE (N·m)' × MA는 밸브 토크의 81–97 %다(예: 108 × 40.6 = 4,385 < 4,808).
- **화면**
  - 세션은 앱 홈마다 하나다(`SizingSession.shared`).
    - 전에는 페이지를 열 때마다 다시 계산했다. part-turn 15줄은 2.1초가 걸려 이벤트 루프를 막고 브라우저 연결이 끊겼다.
    - 이제는 서버를 켠 뒤 처음 한 번만 최근 프로젝트를 이어서 열고 계산한다.
    - 원본 엑셀을 고치면 0단계 [다시 읽기]를 누른다.
  - [계산]과 프로젝트 열기는 스레드에서 돈다(`run.io_bound`).
  - 4단계 "구성 확정"을 프로젝트 파일에 저장한다. 설정을 적용하거나 줄을 다시 가져오면 풀린다.
  - 격자의 정격 토크는 소수 한 자리로 보인다.
  - 1단계 Turn type: Multi = MA·MS 직결, Part = MA·MS + 삼보 웜기어. Gearbox ranges는 Gearboxes 계열에서 고른다.

## 4단계에서 정한 것과 알아낸 것 (2026-12-02)
- **삼보 베벨기어 값** — 도구 `tools/build_bevel_master.py`, 기록 `master/sources/sambo_2020/` (`bevel_*.csv`)
  - 카탈로그 2020 기술 자료 p.184–191(328행), 수동 조작 선정표 p.29·53, 치수표 p.28·52를 서브에이전트가 두 배율로 두 번 읽었다.
  - 기계 대조: 두 읽기 4,090칸 같음, 칸 경계 0 어긋남, 칸마다 글리프 수(2,306칸 · 11,408개) 0 어긋남, 윤곽 서명 0 충돌.
  - NOAH가 쓰는 23종의 비 · TW · KEY · 플랜지는 직접 쪽 이미지로 다시 읽었다(`bevel_base_direct.csv`). 도구가 칸마다 비교하고, 다르면 멈춘다.
  - NOAH BACK DATA 베벨 23행은 비 · 최대 추력 · 최대 출력 · MA · 최대 입력이 칸마다 같다. 다른 칸은 SB-V5HM 비 하나다(카탈로그 6.55556:1, BACK DATA 6.56).
  - Gearboxes에 NOAH 이름 23개(SB-V1M … SB-V85HM)를 넣었다. 계열은 SB-V(V 시리즈, TYPE-A)와 SB-VH(V-H 고추력, TYPE-E)다.
  - 새 열 `stem_max_mm` = TW(나사 스템 최대, rising stem). `bore_max_mm`는 키 보어(웜 보어 · 베벨 KEY)다. 웜 행의 `stem_max_mm`는 N/A다.
    - 원본에 열을 제자리에 끼우는 `writer.sync_header`를 만들었다. 끼우기 전 원본과 칸마다 비교해 다른 값이 바뀌지 않은 것을 확인했다.
  - 외함 등급: p.29·53 Feature "O-Ring sealed … Ip67 class" → IP67. NOAH MA 표준은 IP68이다.
  - 빈 칸: 입력 플랜지·축, 무게(선정표 값은 메모). Combinations는 웜과 같은 이유로 비웠다 → 베벨 조합도 모두 ⚠다.
  - `Conflicts` 2건 open: SB-V5HM 비(BACK DATA · 선정표 p.53은 6.56), SB-V5M 플랜지(선정표 p.29는 F-40을 더 적었다).
  - 가격: 가격 BACK DATA 베벨 17종(원가 × 1.2, `build_prices.py --force --only GearboxPrices`). SB-V6HM · V75M · V75HM · V8M · V85M · V85HM은 가격이 없다.
- **엔진** — multi-turn + 베벨 (ISG p.81, p.84–85)
  - 밸브 쪽 정격 = min(min(액추에이터 토크, 기어 최대 입력) × MA, 기어 최대 출력). 필요 입력 = 요구 ÷ MA ≤ 최대 입력.
  - 작동시간 = 밸브 turns × 비 ÷ rpm × 60. Output RPM = rpm ÷ 비. 5초 규칙은 웜(part-turn)만이다.
  - 추력과 resultant thrust는 기어 최대 추력과 비교한다. resultant가 넘으면 직결 베이스와 같이 ⚠ "설정 토크를 낮춘다"다.
  - 스템: rising stem이면 TW, 아니면 KEY 보어와 비교한다. 데이터시트 AA·AB는 기어 출력 커플링(Thrust Base - Threaded (기어 출력), TW)이다.
  - **Requires gearbox (사용자 결정 2026-12-02)**: Any = 직결이 하나라도 통과하면 직결을 먼저 세우고, 기어 조합은 그 뒤 대안으로 둔다(ISG p.84 수동 사이징 순서). Yes = 기어 조합만, No = 직결만.
    - 가격 순(SST)으로만 세우면 삼보 베벨이 MA 한 크기 차이보다 싸서, 직결로 되는 밸브에도 베벨이 1순위가 됐다(게이트 600 N·m: MA02 1.5 kW + SB-V1M 257.6만 원 < MA03 직결 314.7만 원).
    - 줄마다 고를 수 있다(SST `a_requires_gearbox`는 줄 속성이다). Batch 표에는 열이 없어 2단계 격자에서 고르고 프로젝트 파일에 저장한다. 비우면 1단계 값이다.
- **인수 시험** (`tests/test_sabiya.py`): 삼신 SABIYA2 MOV, NOAH 수주 L252016(2025-11-05) 46줄
  - 볼트 `1_Projects`에는 베벨 건이 없어, NOAH 폴더의 선정표(`Archived\3PST\야탑 미팅-20251216\111\참고\L252016_삼신_SABIYA_1105.xlsx`)를 썼다. 같은 파일의 Summary · 수주서와 선정이 같다.
  - 조건: 415 V 3상 50 Hz, SF 토크·추력 50%(NOAH 표 X1.5), 작동시간 10~120 s(2" 이하 인칭 15~25 s). NOAH가 베벨을 쓴 5줄은 줄 값 Yes로 둔다.
  - 20줄이 NOAH와 같다. 33줄은 NOAH 선정이 엔진 1순위와 같은 가격이다(속도만 다르다 — NOAH는 더 빠른 속도를 골랐다).
  - 다른 13줄
    - 베벨 4줄: 엔진이 더 싼 조합을 고른다(1·3번 MA02 2.2 kW + SB-V35M, 7번 + SB-V3M, 18번 1.5 kW). NOAH는 MA03 2.2 kW + SB-V2HM(V-H 고추력)이나 큰 모터를 골랐다. NOAH 조합도 통과한다.
    - 5번: NOAH MA03 직결은 요구 추력 213.6 kN > MA03 베이스 160 kN이다(양식-2 MA05와 같은 꼴).
    - 인칭 4줄(11·12·13·21): NOAH MA01 0.75 kW 16 rpm은 13.8 s로 15 s 아래다. 직결로는 15 s가 안 돼 엔진은 베벨(MA01 0.2 kW + SB-V1M)로 늦춘다.
    - 4줄(35·37·39·40): 엔진은 느린 속도에서 0.4 kW로 맞춘다. NOAH는 빠른 속도를 위해 0.75 kW를 골랐다.
  - 12" 2500# P-GATE(19번)는 NOAH와 같다: MA03 3.7 kW 60 rpm + SB-V2HM, 112 s.
  - 베벨 작동시간 식은 NOAH 표 'Final Operating Time'과 5줄 모두 같다.
  - 줄 값을 비우면(Any) NOAH 베벨 5줄은 MA04 직결이 1순위다.
  - NOAH 표의 '인치당 5초'(= ISG p.84 "12 inch per minute")를 목표 시간으로 두어도 NOAH의 속도 선택과 맞지 않았다(6/46). 그래서 요구 시간은 상한으로 둔다.
- **양식-2 · SJV**: 직결 우선이라 양식-2는 63/72 그대로다. 가격 순이었다면 1번이 MA01 0.75 kW + SB-V1M으로 바뀌었다. SJV(part-turn)는 바뀌지 않는다.
- **계산 시간**: 베벨 후보가 줄마다 수천 개라 SABIYA 46줄은 약 10초, 양식-2 72줄은 약 2.5초 걸린다(직결만일 때 0.5초). 대부분 근거 문구를 만드는 시간이다. [계산]은 스레드에서 돌아 화면이 멈추지 않는다. 근거 문구를 필요할 때만 만들면 줄일 수 있다.
- **화면**
  - 2단계 격자 맨 오른쪽 "Requires gearbox ✎" 칸을 두 번 눌러 줄마다 고른다. 바꾸면 결과를 지우고 [계산]을 다시 누르게 한다.
  - 1단계 Turn type 설명: Multi = MA·MS 직결 또는 + 삼보 베벨기어, Part = + 웜기어. Requires gearbox 설명도 직결 우선으로 고쳤다.
  - 격자의 Output RPM은 소수 둘째 자리, 계산 근거의 줄 값(kgf에서 바꾼 값)은 소수 셋째 자리까지 보인다(계산은 원래 값으로 한다).

## 5단계에서 정한 것과 알아낸 것 (2026-12-02)
- **MS 문서** (기록 `master/sources/ms/README.md`)
  - GECK-A p.11: MS01만 있다. kW가 없다. 토크는 삼상 70 N·m(24.0–98.8 rpm 60 Hz)이고 단상 40 N·m다. 베이스는 F10 · Key Ø22 · Screw 32 · 40 kN이다.
  - NOAH-BACK-2024 TORQUE BACK DATA(2024-02-15): MS01–04 × kW이고 60 Hz 회전수만 있다(MS01 0.4 kW 110 N·m … MS04 7.5 kW 2,000 N·m). 상은 적혀 있지 않다.
  - 두 문서는 토크 · 회전수 격자가 다르다. 주문 · 견적 실적의 단상 0.55 kW(100–110 N·m)와 BLDC 0.3 · 0.5 kW는 두 문서 어디에도 없다. 50 Hz MS 회전수는 BACK DATA에 없다.
- **사용자 결정 (2026-12-02)**
  - MS 값은 NOAH 최신 MS 토크표를 받은 뒤에 넣는다. 지금은 `ActuatorRanges`에 MS 행(계열 틀)만 넣었다(`tools/build_ms_master.py`).
  - 새 프로젝트의 기본 Actuator ranges는 MA만이다. MS는 MA보다 싸서(예: MS01 0.4 kW 150만 원 < MA01 0.4 kW 188.3만 원), 기본에 넣으면 작은 밸브의 선정이 MS로 바뀐다.
- **화면 · 판단**
  - 1단계 Actuator ranges에 MS가 보인다. 그 아래에 "MS: 값이 아직 없어 골라도 후보가 없다 — (계열 설명)"을 보인다.
  - MS를 고르고 계산하면 줄마다 입력 문제로 "MS: 구성 모델에 3상 60 Hz 크기 · 속도 값이 없어 이 계열은 후보가 없다 (…)"를 적는다.
  - 문구는 계열 행의 설명에서 가져온다. 값을 추정해 채우지 않는다.
- **원본 도구 정리**
  - MA · 웜 · 베벨 · MS 도구는 이제 자기 행만 바꾼다(`tools/master_rows.py`: `upsert`, `replace_owned`).
  - 전에는 `build_ma_master.py --force`가 시트 전체를 다시 써서 다른 계열 · 기어 행을 지웠다. 새로 쓰는 행은 원래 자리에 들어간다.
  - 세 도구를 `--force`로 다시 돌려 원본이 칸마다 같은 것을 확인했다.
- **알아낸 것: 베이스 표 "최대 토크"의 뜻**
  - GECK p.11 MS01 베이스 표의 최대 토크(삼상 70 · 단상 40)는 같은 쪽 토크표의 최대값과 같다. 그래서 베이스 한도가 아니라 액추에이터 최대 토크로 보인다.
  - 2단계에서 MA 베이스 표 "최대토크"를 Non-Thrust 한도(MA01 138 N·m 등)로 읽은 것도 같은 꼴일 수 있다 → 확인할 것 7번에 더했다.

## 0단계 무결성 점검 (2026-12-02)
설계의 0단계 점검 항목(참조, 값 규칙, 제공 부서별 빈 칸)을 구현했다(`sizing/master/checks.py`). 시트 하나 안의 점검(열 머리 · 형 · 허용값 · 키)은 전처럼 reader가 한다.

**판정**
- **오류** — [불러오기]를 막고 계산하지 않는다.
  - 구성 모델 안의 끊긴 참조가 대상이다: 속도 · 커플링 · 핸들 · 옵션 가능 여부 · 전원 · Combinations · Exclusions가 가리키는 크기 · 계열 · 기어 · 옵션이 상대 시트에 없다.
  - 오타 하나가 조용히 "후보 없음"이나 "가격 미확인"으로 넘어가지 않게 한다.
- **경고** — 보이기만 한다.
  - 가격 → 구성 모델 참조
  - 가격 행이 없는 속도 · 기어
  - 플랜지가 한도 표(Flanges)에 없음
  - 출처 칸에 Sources id가 없음(사용자 결정은 인정)
  - Conflicts가 가리키는 시트 · 열 · 행이 없음
  - 값 규칙: 정격 ≤ 최대 토크, kW가 크면 토크 · 가격도 크거나 같다, MA < 비, 최대 입력 × MA ≈ 최대 출력(±2%), 웜 Turns to close ≈ 비 ÷ 4(±2%), 베벨 TW ≥ KEY, 배율 ≥ 1
  - 가격 참조를 오류로 두지 않는 이유: MS처럼 가격이 값보다 먼저 들어오는 정상 경우가 있다.
- **빈 칸(미확인)** — schema.py가 열마다 적은 채울 곳(NOAH 기술 · NOAH 영업 · 삼보 · RCK 내부)으로 센다.
  - 계산 · 점검 · 가격 열만 센다. N/A와 키 · 출처 · 설명 열은 세지 않는다.

**지금 원본에 돌린 결과**
- 오류 0
- 경고 5
  - 'F20' 출력 플랜지가 한도 표에 없다 (9종)
  - MS01–03 가격은 있는데 크기 행이 없다
  - 가격 행이 없는 기어 14종
- 빈 칸: NOAH 기술 35 · NOAH 영업 4 · 삼보 197
- 값 규칙 경고는 없다. 웜 32종의 Turns to close와 기어 55종의 입력 × MA가 규칙 범위 안이다.

**정의 변경**
- 무게(`Actuators.weight_kg` · `Gearboxes.weight_kg`): 용도를 표시 → 점검으로 바꿨다. 데이터시트 총무게에 쓰이고 NOAH · 삼보에 물을 값이라 빈 칸으로 센다.
- 옵션 조건(`OptionAvailability.condition`): 점검 → 표시로 바꿨다. 비어 있으면 "조건 없음"이라 미확인이 아니다. 원본 2행 설명도 맞췄다.
- 화면: 0단계 원본 카드에 "점검 경고 n건"을 펼쳐 보이고, 아래에 "채울 빈 칸 (미확인) — 채울 곳별" 카드를 둔다.

## SST 참조 범위와 실주문 자료 (사용자 결정 2026-12-02)
- **SST는 여기까지만 따른다:** 구조(Data Admin 카드), 이름(`a_*` · `Cb*`), 양식(Batch Table 58열), `docs/sst.md`에서 확인한 공식 다섯 개(요구 토크, 작동시간 구간, % of Seating, Resultant thrust, part-turn 핸드휠 회전수). 더 역설계하지 않는다.
- **나머지 판단 규칙:** 업계 best practice에서 근거를 찾는다(지금은 Inside Sales Guide). 근거가 없는 규칙은 확인필요다. 인수 시험으로 검증하되, 시험과 맞추려고 규칙을 고르지 않는다.
- **Included %:** 밸브 토크에 이미 들어 있는 safety factor다(사용자 확인).
  - ISG p.55: 밸브메이커 토크에 SF가 들어 있으면 사용자 SF를 넣기 전에 빼 달라고 한다. 둘 다 둘 공학적 이유가 없다.
  - 계산: 요구 = max(값, 값 ÷ (1 + Included %) × (1 + Required %)) — 확인할 것 24번에서 정해 넣었다.
- **실주문은 시험 자료다:** 양식-2 · SJV · SABIYA는 엔진 결과와 대조하는 데만 쓴다. 사이징 입력 · 원본 값 · 규칙 근거로 쓰지 않는다. 이날 확인한 것:
  - 엔진(`sizing/`)과 화면(`app/`)은 시험 자료를 읽지 않는다. 시험 자료는 `tools/extract_*_fixture.py`가 뽑고 `tests/`만 쓴다.
  - 원본 엑셀 값 칸에 실주문 값은 없다. Couplings `note` 7칸에 양식-2 단서가 있다(규칙대로 note).
  - 출처 `NOAH-BACK-2024`는 SJV 프로젝트 폴더에 있는 NOAH 견적 워크북이다. 쓰는 것은 그 안의 BACK DATA 표 3장(2024-02-15)뿐이고, SJV 발주 줄은 시험에만 쓴다.
  - 시험 결과를 보고 고른 규칙이 하나 있다. 같은 순위 가격 안에서 요구 작동시간에 가장 가까운 속도를 먼저 둔다(`Matcher.rank`). SST의 동순위 순서를 몰라 양식-2와 맞는 쪽을 골랐다 → 확인할 것 23번.

## 리뷰 반영 (2026-12-02)
엔진 · 원본 · 서비스 · 화면 · 설계를 네 갈래로 리뷰했다. 찾은 것 가운데 견적이 말없이 틀리거나 작업을 잃는 16건을 고쳤다. 시험은 147개에서 173개가 됐다.

**판정 (엔진)**
- 추력 0 kN · 모듈레이팅 토크 0은 실제 0이다. 빈 칸만 미확인으로 본다. 전에는 추력 0이면 모든 후보가 "non-thrust 베이스"로 ❌였다.
- MAST는 정격이 아니라 stall과 비교한다(ISG p.56–57).
  - stall = 모터 최대 토크(× 기어 MA) × 1.5–2다.
  - 2배로도 MAST 안이면 ✅, 아니면 ⚠ 확인필요다. MA 배수는 확인할 것 26번이다.
  - MAST 추력은 stall 토크가 낼 추력과 비교한다.
- 베이스 '최대토크'(뜻 확인필요, 7번)로 깎아서만 모자라면 ❌가 아니라 ⚠다. 기어 조합을 미리 거를 때는 모터 토크로 본다. SJV FCV-26001/2가 ⚠가 됐다.
- PCU 점검은 엔진의 모듈레이팅 정격(액추에이터 50%를 기어로 올린 값)을 쓴다. 전에는 기어 조합 정격의 절반으로 잘못 막았다.
- Match torque only면 출력 플랜지와 기어 보어 · 스템 불일치도 ⚠다(RQM p.98).
- 열린 출처 충돌(Conflicts)은 엔진이 쓰는 모든 원본 값에서 찾는다(속도 · 커플링 · 기어 · 전원 · 플랜지). 행 키 패턴은 원본 점검과 같은 fnmatch 규칙이다.

**전원 옵션 · 순위 가격**
- PowerSupplies에 `option` 열을 더했다. 500–600 V 행은 "옵션 / HV600"이고, 표준 행은 N/A다.
- 엔진은 필요한 옵션을 판정에 보이고 `RequiredOptions`에 적는다. 구성 기본값과 최종 품명에 들어간다.
- 순위 가격 = 액추에이터 + 필요 옵션 + 기어. 이 설계대로 이제 옵션을 넣는다.
  - 필요 옵션 = 1단계 Control type 카드, Modulating → PCU, Explosionproof → EXP, 옵션 전원.
  - 하나라도 가격이 없으면 미확인이다. 지금 EXP · HV600 가격이 없어 그 줄은 토크 순으로 세운다(25번).

**입력 (Batch)**
- Requested SF 칸은 엑셀 % 서식(20% → 0.2)과 "20%" 글자도 20으로 읽는다.
- 다음은 오류다. 고쳐서 다시 올릴 때까지 2단계가 끝나지 않는다.
  - 숫자로 못 읽는 값 (전에는 '요구 없음'으로 계산됐다)
  - 줄 영역의 병합 칸
  - Line ID 중복 (결과가 줄 ID로 저장돼 한 줄이 다른 줄을 덮었다)
  - 밸브 토크 빈 칸

**프로젝트 · 세션**
- 연 파일은 같은 파일에 다시 쓴다. 새 프로젝트는 이름이 겹치면 `-2`, `-3`을 붙인다. 전에는 같은 이름이면 말없이 덮어썼다.
- 열지 못하는 프로젝트 파일은 건너뛰고 화면에 알린다. 다른 판의 모르는 필드는 건너뛴다.
- 계산은 시작할 때의 원본 · 설정 · 줄로 한다. 그사이 무엇이 바뀌면 결과를 버리고 다시 계산하게 한다.
- 다음 경우 4단계를 다시 확정하게 한다: 조합을 바꿨을 때, 0단계에서 [다시 읽기]를 했을 때. 잠긴 단계는 ✓로 보이지 않는다.

**원본 · 도구**
- 도구(`tools/master_rows.py`)는 이제 손 값을 지킨다.
  - 도구 값이 비면 원본 값을 둔다.
  - 정한 충돌은 다시 열지 않는다.
  - 도구가 만들지 않는 행은 지우지 않고 알린다.
  - 바뀐 칸은 찍는다. 가격 도구도 같은 규칙을 쓰고, 읽기 오류가 있는 시트는 쓰지 않는다.
- 가격 파일에 읽기 오류가 있어도 구성 모델 점검은 한다. [불러오기]는 두 원본 모두 오류가 없을 때만 적는다.
- 원본 쓰기가 실패하면 임시 파일을 지운다. `.gitignore`가 `master/.*.tmp.xlsx`를 무시한다.

**남은 것** — 리뷰의 작은 버그 · 놓친 것(RQM 경고 4종, 핸들 회전수 · 림풀, 행정 길이 → turns, 탈락 이유 보이기, 외함 IP, 데이터시트 칸, 카드 가져오기, 명령줄, 구조 시험 보강)은 아직이다. 같은 가격 안의 속도 순서는 23번이다.

## 객체지향 재구성 — 원본 v2 (2026-12-02, 진행 중)
사용자 요청: 코드와 데이터를 유지보수하기 쉽게 객체 단위로. 계획 P0–P10, 단계마다 커밋한다. 순수 구조 단계는 엔진 스냅숏
(`tools/engine_snapshot.py`, `output/golden/`, git 무시)과 한 칸도 다르면 안 된다.

**사용자가 정한 데이터 원칙 (2026-12-02)**
- 사이징 원본은 액추에이터 · 기어박스 두 물건의 정보다. NOAH(기어는 삼보)가 이 양식만 채우면 사이징이 된다 — 빈 칸이 곧 요청 목록이고, 정합성도 이 표에서 본다.
- 옵션은 모델을 고른 뒤 구성 단계에서 붙인다("분칠"). 사이징 원본에 넣지 않는다.
- 가격은 사이징 물건의 이름(크기 × kW, 기어)으로 매긴다. 순위 가격 = 액추에이터 + 기어 — 옵션을 넣은 dcbec49는 P6에서 되돌린다.
- 파일은 셋(사이징 · 구성 · 가격), 저장은 엑셀 → 메모리 객체다(SQLite 안 씀). Actuators 한 행 = 모델 = 크기 + 출력 플랜지.
- 조합(액추에이터 × 기어)과 옵션 가능 여부는 계산하고, 예외만 적는다.

**P2 — 원본을 v2로 옮겼다**
| 파일 | 시트 (행) | 무엇 |
|---|---|---|
| `sizing.xlsx` | ActuatorRanges 2 · Actuators 7 · ActuatorSpeeds 378 · Gearboxes 55 · Flanges 12 · Sources 7 · Conflicts 7 | 사이징 원본. 모델 행에 베이스(thrust · key) · 핸들 · 전원(상 · Hz · 표준/옵션 전압) · 듀티 · 외함 · 방폭 · starts · turns 열 묶음과 묶음별 출처 |
| `configuration.xlsx` | Options 15 · OptionRules 3 · Exclusions 0 | 구성(분칠). 옵션의 쓸 수 있는 계열 · 크기와 예외, 옵션을 붙이는 규칙, 함께 못 쓰는 옵션 |
| `prices.xlsx` | 그대로 | 관계(가격 → 속도 · 기어)와 덮기만 스키마에 선언했다 |

- **장부** (`tools/migrate_master.py`, `output/migrations/v2/ledger.csv`): v1 값 칸 5,482개가 하나씩 처분됐다 — 옮김 4,683 · 합침 708 · 계산으로 대체 56 · 구조상 N/A 25 · 규칙으로 10. 합칠 값이 서로 다르면 멈추게 했고, 멈춘 곳은 없었다. 옛 원본 사본은 `master/_backup/`.
  - 합침: Couplings 14행 · ManualHandwheels 8행 → 모델 행의 열, PowerSupplies 28행 → 목록 열(계열 안에서 격자가 온전한지 확인), OptionAvailability 90행(모두 Y) → `available_for = MA`, `not_for = N/A`(쓸 수 없는 크기 없음).
  - 새로 생긴 규칙: OptionRules R1 Modulating → PCU · R2 Explosionproof → EXP(코드 `required_option_codes`에 있던 규칙), R3 옵션 전압 → HV600(PowerSupplies.option).
  - MA04는 플랜지 F25 · F30 두 모델이다. 크기 단위 값(핸들 · 무게 · 듀티 …)은 두 행에 같이 들어간다.
- **엔진은 그대로다.** `sizing/master/binding.py`가 v2 행을 엔진이 받던 v1 꼴로 펼친다(P4에서 객체 만들기로 바뀐다). 양식-2 · SJV · SABIYA 엔진 출력과 데이터시트가 P0 스냅숏과 한 칸도 다르지 않다.
- **점검은 스키마 선언에서 끌어낸다** (`checks.py`): 같은 원본 안 전체-부분(part) · 짝(assoc) 관계가 끊기면 오류, 기준표 찾기 · 출처 인용 · 다른 원본으로 가는 관계는 경고(같은 값은 한 줄로 묶는다). 종류에 없는 열(웜의 최대 추력)에 값이 있으면 경고. 못 읽은 원본을 가리키는 참조 · 출처 id · Conflicts는 건너뛴다.
  - 지금 원본: 오류 0, 경고 5(F20 플랜지 9행 · MS01–03 가격 3 · 가격 없는 기어 14).
  - 빈 칸: NOAH 기술 35 → 51(MA04 두 행에 겹친 값 +2, 새 열 max_starts_per_hour · max_turns +14), 삼보 197 → 252(새 열 max_input_rpm +55), NOAH 영업 4 그대로.
- **0단계**: 옛 승인본이 v1이면 새 구조로 옮겨 칸마다 비교하고 "구조 v1→v2 · 값 변경 N칸"을 보인다. [불러오기] 한 번이면 새 구조로 적고 ✓다.
  - [불러오기]는 원본 셋을 한 기록으로 적는다 — state.json을 끝에 한 번만 쓴다. 잇달아 세 번 바꿔치기하다가 Windows 파일 잠금(PermissionError)에 걸린 일이 시험에서 한 번 있었다.
  - 이 PC의 승인본(2026-12-02 03:23)은 HV600 전원 옵션 열(dcbec49) 전이다. 그래서 configuration에 OptionRules R3 한 행만 New로 보이고, 다른 값 변경은 0칸이다.
- **도구**: P2에서는 v1 시트를 쓰는 도구(MA · 웜 · 베벨 · 회신 양식)를 막아 두었다. P3에서 v2로 고쳤다(아래).

**P3 — 도구 v2 · 회신 양식을 스키마에서**
- **도구 = `MasterTool` 하위 클래스** (`tools/master_rows.py`)
  - MaTool · MsTool · PricesTool, 그리고 삼보 틀 `GearboxTool`(`tools/sambo.py`)의 WormTool · BevelTool.
  - 도구는 `tables`(쓸 시트와 행)와 `owned`(자기 행)만 정한다. 건너뛰기 · 손 값 지키기 · 열 끼우기(`sync_header`) · 원본 폴더(`--master`)는 틀이 한다.
  - 공유 시트(Sources · Conflicts · Options · 가격)의 자기 행은 이 도구가 쓰는 키의 행이다. 그래서 웜 도구가 처음 돌 때 Sources에 MA 출처가 있어도 SAMBO-2020 행을 더한다.
  - 읽을 수 없는 시트(정의에 없는 열 · 읽기 오류)는 쓰지 않고 알린 뒤 다음 시트로 간다. 하나라도 그러면 끝에 1을 돌려준다.
- **점검**: 원본 사본에 모든 도구를 `--force`로 돌리면 바뀐 칸 0, 행 순서도 같다(`tests/test_tools.py`). 원문서(Rev G · 견적 워크북)가 없는 PC에서는 건너뛴다.
- **회신 양식** (`tools/make_request_forms.py`)
  - 원본 시트 꼴 시트(Actuators · ActuatorSpeeds · Gearboxes · 가격 셋)와 질문 시트로 만든다.
  - 원본 시트 꼴은 시트 이름 · 1행 열 키 · 줄 순서가 원본과 같다. 그래서 회신의 노란 칸을 원본의 같은 칸으로 옮기면 된다.
  - 노란 칸 = 그 열의 채울 곳(schema provider)이 받는 곳이고 원본에서 빈 칸(미확인)인 칸, 그리고 더할 줄의 빈 키다. N/A = 해당 없음(종류에 없는 열 포함).
  - 삼보 양식은 출처 열을 빼고 메모 열을 비운 비고 칸으로 둔다 — NOAH 가격 · 내부 출처를 보내지 않는다.
  - 영업 양식은 가격이 없는 옵션 12개를 모두 묻는다(25번 EXP · HV600 포함).
  - 메일 초안(`docs/requests`)의 시트 이름을 바꾸고 25 · 26번을 더했다.
- **남은 것**
  - 회신 가져오기 도구는 아직 없다. 노란 칸을 손으로 옮기고 0단계에서 [불러오기]한다(P9 카드 가져오기 · 내보내기).
  - starts/hour가 ON-OFF와 MODULATING에서 다를 수 있다. 지금 `max_starts_per_hour`는 ON-OFF 한 열이고, MODULATING 값은 질문 D-1로 받는다. Starts 경고(P8)에서 열을 나눌지 정한다.

**P4 — 도메인 객체: 액추에이터 모델 · 기어박스 · 조합**
- 엔진(`Catalog`)이 원본 v2 행에서 바로 객체를 만든다. v2를 v1 꼴로 펼치던 `binding.py`는 지웠다.
  - `ActuatorModel`(크기 + 출력 플랜지)은 값 객체 `Base`(thrust · key) · `Handwheel` · `SupplyRange`를 갖는다. 베이스 이름(예: MA01 F10 NON-THRUST)은 v1 커플링 이름과 같아 판정 · 계산 근거 문구가 그대로다.
  - `Gearbox` ABC ◁ `WormGearbox` · `BevelGearbox`: 입력 회전수 · 밸브 추력을 받는가 · 스템 한도 · 최소 작동시간 · 밸브 쪽 rpm · 다는 밸브(Part · Multi)를 저마다 정한다.
  - `Combination` ABC ◁ `DirectDrive` · `GearedDrive` (`sizing/domain/combination.py`): 밸브 쪽 정격 · 깎지 않은 정격 · 모듈레이팅 정격 · stall 배수 · 입력 회전수 · 추력 한도 · 출력 플랜지 · 무게 · 미리 거르기.
  - 엔진 곳곳의 직결 · 웜 · 베벨 분기는 이 객체들의 다형성으로 바뀌었다. 웜 · 베벨을 가르는 분기는 엔진에 없다. 직결 · 기어는 평가 흐름 둘과 "기어가 있는가"(무게 · 방폭 · 순위 묶음)로만 나뉜다. 판정과 계산 근거 줄의 순서는 그대로이고, P5에서 규칙 객체로 바뀐다.
- **짝은 조합 표 대신 계산한다** (`ActuatorModel.mates`)
  - 기어 입력 플랜지가 모델 출력 플랜지와 같고 입력축이 key 보어 최소–최대 안이면 맞다.
  - 어긋나면 평가 전에 거른다("붙일 수 없는 조합").
  - 하나라도 비면 ⚠ 미확인이다. 지금은 삼보 입력 값과 MA key 보어 최소가 비어 모든 기어 조합이 전과 같은 ⚠다.
  - 어댑터 · 플레이트로 붙는 예외 표는 회신에 예외가 나오면 더한다.
- **빈 전원 목록은 미확인(⚠)으로 본다.** binding에서는 행이 없어 ❌였다. 지금 원본은 목록이 다 차 있어 결과가 같다.
- 화면 · 서비스가 쓰던 찾기는 바꿨다: 전압 목록 · 플랜지 목록은 `Catalog` 메서드, 핸들은 모델 속성이다(P6에서 서비스로 옮긴다).
- **점검**: 양식-2 · SJV · SABIYA 엔진 출력과 데이터시트가 P0 스냅숏과 한 칸도 다르지 않다.
- **속도**: 함수 호출 수가 옛 엔진보다 적다(양식-2 2,267만 대 2,527만, SABIYA 4,233만 대 4,300만).
  - 계산에 쓰는 수는 객체마다 한 번만 바꿔 둔다(cached_property). 전원 전압은 숫자 집합으로 둔다.
  - 같은 PC에서 번갈아 잰 CPU 시간은 SABIYA −2–+3%, SJV +1–+5%다. 이 PC는 클럭이 오르내려 같은 코드도 2배까지 달라, 바로 붙여 잰 짝만 비교했다.

**P5 — 규칙 객체 · 평가 결과 · 성능 값 · 순위**
- **판정은 규칙 객체가 낸다** (`sizing/domain/rules.py`)
  - RQM Warning마다 규칙 하나: ActuatorTorque · GearData(평가할 수 있는가) · SeatingTorque · GearboxInput · ModulatingTorque · Thrust · StrokeTime · Pairing · BaseDimension · StemDimension · OutputFlange · PowerSupply · Enclosure · Starts · Mast · SourceConflict.
  - 성능 값을 채우는 걸음(CombinationValues · RequiredOptions · RankPrice)도 같은 차례에 있다.
  - 규칙은 쓰이는 조합(kinds: 직결 · 기어)과 요구 조건(applies)을 스스로 안다. `STEPS` 차례가 곧 판정 · 계산 근거 줄의 차례다.
  - 규칙을 빼거나 바꿔 끼울 수 있다(`Matcher(steps=…)`). 판정 이름은 `CheckName`(RQM Warnings) 상수다.
- **평가 결과 `Evaluation`은 바뀌지 않는다**(frozen). 순위(`Ranking`, `ranking.py`)는 순위를 붙인 새 결과를 낸다. 옛 이름 `Match`는 별칭으로 남겼다(P10에서 정리).
- **성능 값 `Performance`는 타입 있는 필드다.** `as_sst()`가 SST 이름(CbRatedTorque …)으로 내고, 빈 값(None)은 뺀다. 화면 · 데이터시트가 쓰는 `values`가 이것이다.
  - 전에는 값이 없으면 이름이 아예 없거나 None이었다. 이제는 늘 빠진다. 그래서 화면 계산 근거의 값 목록에 None 줄이 보이지 않는다.
- 확인필요 규칙(근거 · confidence)은 P7에서 더한다.
- **점검**: 엔진 스냅숏이 P0와 한 칸도 다르지 않다.
- **속도**: 함수 호출 수는 P4보다 3–4% 많고, 옛 엔진(P3)과 견주면 양식-2 −7% · SABIYA +2%다.
  - 줄인 것: 성능 값 객체를 평가마다 한 번만 만든다(순위 가격은 쌓는 중인 값을 바로 읽는다). 요구에 따라 갈리는 규칙만 쓰일지 묻는다. 밸브 쪽 정격은 한 번만 계산한다.

**P6 — 구성 층(분칠) · 가격 조립 · 서비스 창구 (결과가 바뀌는 단계)**
- **사이징 엔진은 옵션을 모른다** (사용자 결정 2026-12-02)
  - 옵션 · 옵션 규칙 · 배제는 구성 층의 `OptionCatalog`(`sizing/domain/configuration.py`)로 옮겼다. 엔진의 `Catalog`는 사이징 원본만 본다.
  - 전원 판정은 모델이 받는 전압만 본다. 옵션 전압(500–600 V)이면 ✅ "옵션 전압 — 구성 단계에서 옵션을 붙인다"이다. 전에는 붙일 옵션(HV600)을 그 크기에 쓸 수 있는지까지 봤다(N이면 ❌, 미확인이면 ⚠). 이제 그것은 구성 단계의 문제(최종 모델 problems)로 보인다.
  - 방폭 판정은 모델의 방폭 칸(Actuators.exp, GECK-A p.6)을 본다. 전에는 EXP 옵션 가능 여부를 봤다 — 지금 원본은 둘 다 Y라 결과가 같다.
  - 엔진 출력에서 RequiredOptions가 빠졌다(엔진 스냅숏도 p5부터 이 값을 보지 않는다).
- **기본 옵션은 데이터다**: 1단계 옵션 카드 + 구성 원본 OptionRules(Modulating → PCU · Explosionproof → EXP · 옵션 전압 → HV600). 코드에 있던 규칙(`Requirement.required_option_codes`)은 지웠다.
- **순위 가격 = 액추에이터 + 기어** — 사이징 물건만이다. dcbec49(리뷰 반영)에서 넣은 "필요 옵션 포함"을 되돌렸다.
  - 옵션 가격(EXP · HV600 등)이 없어도 순위는 가격 순으로 돈다. 옵션은 최종 원가 · 견적에서 붙는다.
  - 가격이 없는 옵션이 있으면 최종 원가 · 견적이 미확인이다(확인할 것 25번).
- **가격 조립은 한 곳**: `PriceBook.cost(Bom)`가 원가 줄(액추에이터 → 옵션 → 기어)을 낸다. 순위 가격도 최종 원가도 이것을 쓴다.
  - `Quote`: 제안가 = 원가 × 고객 배수(원 단위), 금액 = 제안가 × 수량(밸브 줄 Quantity). 4단계 화면 dict에 수량 · 금액을 더했다.
- **서비스는 패키지다** (`sizing/service/`)
  - `SizingSession`(session.py)은 창구다. 화면 호출은 그대로 받는다.
  - 원본은 `MasterData`(master.py), 1단계 고를 거리 · 폼 ↔ Settings는 forms.py, 3단계 줄은 views.py, 단계 판정은 steps.py가 맡는다.
  - 화면은 계산 · 바꾸기를 하지 않는다. 1단계 화면이 하던 고를 거리(전압 · 옵션 카드 · 플랜지 · 계열)와 폼 → Settings 바꾸기를 서비스로 옮겼다.
- **자동 저장**: 프로젝트가 바뀔 때마다 서비스가 저장한다. 화면의 저장 호출 10곳을 지웠다.
  - 내용이 같으면 다시 쓰지 않는다. 잦은 바꿔치기가 Windows 파일 잠금에 걸린 일이 시험에서 있었다.
- **점검**: 양식-2 · SJV · SABIYA 엔진 출력과 데이터시트가 p5와 한 칸도 다르지 않다. 세 묶음에는 옵션이 필요한 줄이 없다(모두 Isolating · Watertight · 표준 전압). 그래서 순위 가격도 전부터 액추에이터 + 기어였다. 옵션이 필요한 줄의 바뀜은 시험이 본다(`test_rank_price_is_sizing_items_only`).

## 확인할 것 (NOAH · 삼보 · 사용자)
- 2–22번을 받는 곳별로 묶은 메일 초안: `docs/requests/2026-12-02_확인요청.md` (NOAH 기술 · NOAH 영업 · 삼보). 엑셀 회신 양식은 `tools/make_request_forms.py`가 `output/requests/`에 만든다. 회신을 받으면 원본에 넣고 번호를 닫는다.
- 25 · 26번(리뷰 반영)은 2026-12-02 P3에서 메일 초안에 더했다(메일 2 4 · 메일 1 A-3).

1. ~~`Conflicts` 3건: GECK p.6 이전 판 대신 현행 MA 카탈로그·Rev G를 쓰는 것~~ — 사용자 확인 2026-12-01
2. Thrust 베이스의 최대 토크
3. 여유가 작을 때 한 단계 큰 모터를 고르는 규칙이 있는가 (양식-2 행 41–43)
4. MA05 베이스 추력 1% 초과를 받아 준 이유 (양식-2 행 44–49)
5. 가격 BACK DATA가 원가인지 판매가인지, INCHING 가격, 비어 있는 MS02 2.2 kW·MS03 가격
6. MA 무게 · starts/hour · 핸들 지름 (문서에 없다)
7. (NOAH 기술) MA + 웜기어에서 베이스 최대 토크(MA01 138 N·m)를 넘는 입력을 쓰는가? SJV FCV-26001/2는 149.3 N·m를 썼다.
   - 리뷰 반영(2026-12-02): 답을 받을 때까지 엔진은 이 한도로만 모자란 조합을 ❌가 아니라 ⚠로 둔다.
   - 5단계 단서: GECK p.11 MS01 베이스 표의 "최대 토크"(삼상 70 · 단상 40)는 토크표 최대값과 같다. 베이스 표 "최대토크"가 베이스 한도가 아니라 (이전 판의) 액추에이터 최대 토크일 수 있다.
8. (NOAH 기술) 'OUTPUT SETTING TORQUE %'를 정하는 규칙이 있는가? 설정 토크 × MA가 밸브 토크보다 작은 이유는?
9. (NOAH 기술) MODULATING 밸브에 카탈로그 50% 규칙을 쓰는가?
10. (NOAH 영업) SJV 변경 요구 40~120 s에 SBWG-0M 28.4 s를 그대로 냈는가?
11. (NOAH 영업) 단단 웜 SBWG-04M–09M 가격
12. (삼보) `master/sources/sambo_2020/README.md` "확인이 필요한 것" 5가지
    - M의 뜻
    - MA ↔ SBWG 입력 짝 · 어댑터 → Combinations
    - M·O·V 무게 · IP · 방폭
    - `(F-20)` 괄호의 뜻과 SBWG-05의 F-20
    - 최대 출력에 들어 있는 안전율
13. (삼보) 같은 README 베벨 절 "확인이 필요한 것" 5가지
    - M의 뜻 (웜과 같다)
    - MA ↔ SB-V(H) 입력 짝 · 어댑터 → Combinations
    - M·O·V 무게 · 방폭, IP67이 M·O·V에도 같은가 (NOAH MA는 IP68)
    - SB-V5H 비 6.55556 / 6.56, SB-V5 플랜지 F-40
    - MA ±10%와 최대 출력에 들어 있는 안전율
14. (NOAH 기술) SABIYA 10" 2500# P-GATE에 SB-V2HM을 고른 이유 — 엔진은 MA02 2.2 kW + SB-V35M(83만 원 쌈)도 된다고 본다. 입력 짝 · 플랜지 · 관행?
15. (NOAH 기술) SABIYA 5번: 요구 추력 213.6 kN > MA03 베이스 160 kN인데 MA03 직결을 냈다 (4번 양식-2 MA05와 같은 질문)
16. (NOAH 영업) SABIYA 2" 이하 인칭 15~25 s 요구에 13.75 s를 냈다
17. (NOAH 기술) "직결이 되면 직결" (이번에 정한 기준)이 NOAH 관행과 같은가? 직결이 MA04 이상이 될 때(가격 약 2배)는 베벨을 먼저 보는가?
18. (NOAH 영업) 가격 없는 베벨 6종: SB-V6HM · V75M · V75HM · V8M · V85M · V85HM
19. (NOAH 기술) IP68 요구 건(SABIYA)에 IP67 베벨을 어떻게 냈는가
20. (NOAH 기술) MS 최신 토크표: MS01–04 × 상(삼상 · 단상) × kW × 50/60 Hz 회전수 → 최대 · 정격 토크, BLDC 형 포함 (`master/sources/ms/README.md` "NOAH에 요청할 자료")
21. (NOAH 기술) MS01–04 베이스 · 부싱 표, 듀티 · starts, 핸들, 무게, 옵션 가능 여부, MS와 삼보 기어의 입력 짝
22. (NOAH 영업) MS 가격: MS02 2.2 kW · MS03 · MS04 · 단상 0.55 kW · BLDC
23. (사용자) 같은 순위 가격 안의 속도 순서를 best practice로 다시 정한다. 지금은 요구 작동시간에 가장 가까운 것이 먼저다(양식-2와 맞춰 고름).
    - ISG에는 두 말이 있다: 이상 rpm = turns ÷ 요구 시간(p.70, 요구 시간에 맞춘다)과 "size as slow as the specification allows"(p.60, 구간 안에서 가장 느린 것).
    - 뒤쪽으로 바꾸면 인수 시험 숫자가 바뀔 수 있다.
24. ~~(사용자) Included %를 계산에 넣는 방식~~ — 사용자 결정 2026-12-02, 넣었다(`requirement.with_safety_factor`).
    - 요구 토크 = max(밸브 토크, 밸브 토크 ÷ (1 + Included %) × (1 + Required %)) (ISG p.55 — 두 SF를 겹치지 않는다). 밸브메이커가 준 값 아래로는 내리지 않는다.
    - 추력도 같은 식이다. 추력이 있는 줄은 밸브메이커가 추력에도 SF를 넣었는지 ⚠로 묻는다(p.55).
    - 입력은 1단계 안전율 표에만 있다(줄별 칸 없음). 모듈레이팅 토크에는 쓰지 않는다.
    - % of Seating은 SST대로 밸브 값 기준이다.
25. (NOAH 영업) EXP(방폭) · HV600(500–600 V) 옵션 가격 — 가격 행이 없어 이 옵션이 붙는 줄은 최종 원가 · 견적이 미확인이다. 순위 가격은 P6부터 옵션 없이 매긴다(메일 2 4).
26. (NOAH 기술) MA의 stall 배수 — MAST와 비교할 때 ISG p.56–57은 IQ·CKc 1.5배, 비지능형 2배를 쓴다. MA는 어느 쪽인가? 지금은 2배로도 MAST 안일 때만 ✅다.
