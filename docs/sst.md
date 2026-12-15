# Rotork Sizing & Selection (SST) — 역설계 기록

SST(https://sst.rotork.com, 전동 표준 사이징 `electric-standard-sizing/{batch}`)에서 확인한 것만 적는다.
확인하지 못한 동작은 "확인필요"로 둔다. HAR·데이터시트 원본은 저장소에 넣지 않는다(사용자 Downloads, 읽기만).

**범위 (사용자 결정 2026-12-02):** SST는 구조 · 이름 · 양식과 이 문서에서 확인한 공식까지만 따른다. 더 역설계하지 않는다.
나머지 판단 규칙은 업계 best practice(Inside Sales Guide 등)에서 근거를 찾고 NOAH 실견적 인수 시험으로 검증한다. 아래에 남은 "확인필요"는 더 캐지 않는다.

| 자료 | 날짜 | 내용 |
|---|---|---|
| 스크린샷 Batch 939 | 2026-12-01 | Inputs 패널, 결과 격자, Product options, 성능 패널 |
| `SST_Electric_Batch_939_Datasheet.xlsx` | 2026-12-01 받음 | Batch Table 양식 58열(시트 `Table`) |
| `sst.rotork.com.har` (1차) | 2026-12-01 | CSS만 담김. Data Admin 부품 이름이 나왔다 |
| `sst.rotork.com.har` (2차) | 2026-12-01 | Blazor WebSocket 1,064개 메시지. 요구 속성·조합 값·계열 목록·IQ 결과 |
| `sst.rotork.com_v1.har` (3차) | 2026-12-01 | Blazor WebSocket 2,254개 메시지. Multi-turn(IQ 직결) 결과 · 칸 도움말 · 상태 글 |
| SST 사용 안내서 "Sizing Electric Actuators (External Standard View)" PDF 13쪽 | 2026-12-05 읽음 | 입력 패널 · 안전율 식 · 상태 값 · 경고 · Product options · 데이터시트 (아래 "사용 안내서에서 확인한 것") |

## 기술 구조
- Blazor Server(`_blazor` SignalR, blazorpack) + Syncfusion Blazor(Fluent 테마). 화면 데이터는 JSON API가 아니라 WebSocket 렌더 묶음으로 온다.
- Data Admin 영역(`sstInternalUI.DataAdmin`) 부품: `ElectricActuatorCard` · `ElectricGearboxCard` · `ElectricManualHandwheelCard` ·
  `ElectricOptionsCard` · `ElectricCombinationsCard` · `ElectricExclusionsCard`(+ Fluid 쪽 카드), `ExcelDataExportButton` ·
  `ExcelDataImportButton`, 변경 기록 `EcmChanges` · `EcmTableChanges` · `NewEntityChange` · `ModifiedEntityChange` · `DeletedEntityChange`.
  → 기초 데이터는 카드(표)마다 엑셀로 내보내고 가져오며, 바뀐 것을 표 단위로 기록한다(ECM = Electric Configuration Model로 읽힌다 — 확인필요).
- 속성 형식 부품: ActuatorRange · ActuatorSize · ConfigurationOption · Coupling · Flange · GearboxRange · GearboxSize · HandwheelRange ·
  ModelRange · SpringPack(열거), 같은 것들의 다중 선택, Bool · Decimal · Enum · Int · MultiSelect · Text(일반).

## 요구 속성 (`a_*`, 46개)
| 묶음 | 속성 |
|---|---|
| 줄 | a_customer_line_id, a_valve_tag, a_quantity, a_valve_type, a_valve_size, a_valve_class / a_required_class |
| 형식·듀티 | a_required_turn_type, a_required_modulating_duty |
| 전원 | a_required_phase, a_required_voltage, a_required_frequency |
| 토크·추력 | a_required_seating_torque, a_required_seating_thrust, a_required_modulating_torque, a_required_modulating_thrust, a_maximum_allowable_stem_torque, a_maximum_allowable_stem_thrust |
| SF | a_seating_safety_factor, a_modulating_safety_factor, a_included_safety_factor |
| 부착 | a_required_coupling_type, a_required_coupling_dimension, a_flange_type, a_required_output_flange_designation, a_required_flange_rated_torque, a_allow_adaption |
| 행정 | a_required_stroke_time, a_required_stroke_time_tolerance_min, a_required_stroke_time_tolerance_max, a_required_number_of_turns, a_required_stroke_length, a_required_stroke_speed |
| 선택 | a_external_actuator_range_names, a_external_gearbox_range_names, a_required_min_number_of_starts_per_hour, a_required_option_card_names(화면 "Control type"), a_required_enclosure_type, a_requires_control_module, a_required_fireproof_names, a_requires_gearbox, a_wiring_diagram_reference |
| 직접 지정 | a_actuator_name_external, a_gearbox_name_external |

## 결과 한 줄 = 조합 (`SelectedMatchedProduct.CoreData`)
- 이름: SizingResultExternal(Matching result, 예 `Noah NA 150`, `IQ 10/IW4R`), ActuatorRangeNameExternal, ActuatorSizeNameInternal
- 조합 값(Cb = combination): CbRatedTorque, CbRatedThrust, CbRatedStallTorque, CbRatedModulatingTorque, CbRatedModulatingThrust,
  CbMaxStartsPerHour, CbWeight, **CbRankPrice**
- 액추에이터: ActuatorSpeedRPM, ActuatorLinearSpeed, ActuatorStemLead, ActuatorWeight, ModulatingDuty, HasControlModule
- 기어: GearboxName, GearboxRatio, GearboxMechanicalAdvantage, GearboxRatedTorque, GearboxRatedThrust, GearboxWeight
- 그 밖: Flange(FlangeName), Warnings(격자 ⚠ 열 = ErrorWarnings), IsAlternative
- 계산 결과: StrokeTimeResult, RatedTorqueSafetyFactorResult(% of Seating), RatedThrustSafetyFactorResult, ModulatingTorqueSafetyFactorResult,
  ModulatingThrustSafetyFactorResult(% of Modulating), ResultantThrustResult, ActuatorHandwheelTurnsResult, RimPullActuatorHandwheelResult

## 구성 (Product options)
- SelectedCoupling: CouplingName(예 `NH_NA_BK F14_F16`), CouplingGroupName, CouplingType(예 Bore and Rectangular Key), MaxDimension, MinDimension, ShaftDiameter, Thread (+ Linear coupling dia./pitch)
- SelectedPowerSupply: PowerSupplyName(예 `380-3-50`), Voltage, PsuPhase, Frequency
- SelectedActuatorHandWheel: cbActuatorHandwheelPullFactorType(Label)(예 Geared (SHW)), hwRatio, 회전수, 림풀
- SelectedEnclosureType

## 결과 목록과 순위
- 통과한 조합을 모두 보인다. 순서는 CbRankPrice 오름차순이고 같은 값이면 동순위로 "=1"처럼 적는다.
  2차 HAR의 IQ 결과: `IQ 10/IW4R`(CbRankPrice 9645, 비 92·138, 작동시간 57·76·86·115초, starts 60) → 같은 값 여러 줄이 "=1" /
  9673(starts 360) / `IQ 10/IW46R` 10460 "=11" / `IQ 10/IW5R` 10959 … 5쪽.
- Batch 939(Noah NA만 고름)는 1줄(NA 150)만 나왔다. 더 큰 NA200·NA250도 GECK 값으로는 조건을 맞추는데 보이지 않았다 → 계열마다 가장 작은 크기만 보이는지, SST 값이 다른지 확인필요.

## Multi-turn 결과 (3차 HAR `sst.rotork.com_v1.har`, IQ 직결)
- 결과 격자 열이 part-turn과 다르다: Rank · ⚠ · Range name · Matching result · Torque · % of Seating · Max starts per hour ·
  **Thrust · Resultant thrust** · Stroke time · **Output RPM** · Actuator RPM · Gearbox ratio · Total weight. 조합 값에 `CbOutputRPM`이 있다.
- 예(밸브 토크 100 N·m, 추력 10 kN로 보인다): `IQ 18` 108 N·m · 108% · 60 starts · 정격 추력 44,480 N · resultant 10,800 N · 비 1.00 · 30.87 kg ·
  CbRankPrice 6472 / `IQ 19` 135 N·m · 추력 70,000·100,000 N(베이스별) · resultant 13,500 N · 54.00 kg · 7595 / `IQ 20` 142·176·203 N·m … 동순위 "=13", "=19".
- **Resultant thrust = 요구 추력 × (정격 토크 ÷ 요구 토크)**: 10 kN × 108/100 = 10.8 kN, 10 × 135/100 = 13.5 kN. Inside Sales Guide p.67–72와 같다.
- 격자의 추력 단위는 N이고, 상세 패널은 kN이다(`44.48 kN`, `10.8 kN`).
- 상세: 커플링 `IQ3_Frame 1_A` · 형식 **Thrust Base - Threaded** · 최대 32 mm · 최소 15 mm, 출력 플랜지 F10, 핸드휠 림풀 667 N,
  Available enclosures "Hazardous, Watertight".
- 입력 칸 도움말: Required turn type "Type of actuator", Required duty "Duty for sizing actuator", Required actuator output flange,
  Required torque 0.000 – 1 000 000.000 Nm, PSU phase "The chosen power supply phase", "The chosen handwheel type".

## 화면 목록
- Actuator range names(2026-12-01): Noah NA, Noah SR, CK, CKQ, CKR, IQ, IQM, IQT, IQTM, IQTN, ROM, ROMP (Q 등 더 있을 수 있다 — 목록이 가상 스크롤). **Noah MA·MS·SA는 없다.**
- Inputs 기본값(Batch 939): Turn type Part · Duty Isolating · Phase 3 · 50 Hz · 380 V · Flange type Metric · Starts/hour 60 · Enclosure Watertight · Control module Any · Requires gearbox Any.
- Turn type: Linear · Multi · Part (3차 HAR).
- 커플링 형식(multi-turn): Thrust Base - Threaded (3차 HAR 상세 패널). Part-turn: Bore and Rectangular Key (Batch 939).
  Part-turn isolating의 목록 전체는 사용 안내서 6쪽에 있다(아래 "사용 안내서에서 확인한 것"). Multi-turn의 목록 전체는 못 잡았다(확인필요).
- 나머지 드롭다운 목록(Output flange, Control type, Enclosure type, Control module, Fireproofing, Gearbox ranges)은
  아직 못 잡았다 — Syncfusion 드롭다운 목록이 렌더 묶음에 나오지 않았다. 필요하면 화면 캡처로 채운다(확인필요).

## 화면 구조 (HAR 2026-12-01)
두 HAR(part-turn · multi-turn)의 첫 페이지와 Blazor 렌더 묶음 문자열에서 읽었다. 화면 구조와 라벨만 적는다(사용자 이름 · 메일 · 권한은 적지 않는다).
- 앱바 가운데 "Sizing & Selection", 경로 "Home / Batch". Home은 배치 목록이다.
- 배치 머리: "Batch reference number:" · "Assignee:" · "Access:", 단위 Length · Mass · Force · Rim pull · Torque.
- 도구줄: 열 보기 여섯 — **Valve details · Actuator details · Actuator options details · Safety factor details · Sizing data details ·
  Result details** (고른 보기는 selected-toolbar). 열 고르기(column chooser, Cancel · OK)와 쪽 크기("Items per page")가 있다.
- 줄 단추: **Reset** "Reset all values to defaults and clear outputs", **Match** "Find a match for the given requirements".
- Batch 격자(Syncfusion Grid) 한 줄 = 입력 열 + 결과 열. 맨 왼쪽은 줄 고르기 칸이다.
  - 줄 열: Line ID · Line ref ID · Status · **Warnings**("Warnings and errors belonging to the line") ·
    **Alternatives**("Alternative matches for the line") · Selection Line ID · Last Modified (뒤 둘과 Line ref ID는 숨김).
  - 입력 열(`a_*`): Valve tag · Quantity · **Valve**(a_valve_type · a_valve_size · a_valve_class) · Turn type · Duty · Mod. duty ·
    **Power supply**(a_required_voltage · a_required_phase · a_required_frequency) · **Available actuators**(a_external_actuator_range_names ·
    a_actuator_name_external) · **Available gearboxes**(a_requires_gearbox · a_external_gearbox_range_names · a_gearbox_name_external) ·
    **Seating**(a_required_seating_torque · a_required_seating_thrust) · **Modulating**(torque · thrust) ·
    **Coupling**(a_required_coupling_type · a_required_coupling_dimension) · Flange · Flange type · Turns ·
    **Stroke**(a_required_stroke_length · a_required_stroke_speed · a_required_stroke_time · tolerance min · max) · Starts / hour ·
    Fireproofing · Control type(a_required_option_card_names) · Control module · Adaption allowed · Enclosure type · Cust. line ID ·
    **MAST**(a_maximum_allowable_stem_torque · thrust) · **Safety factors**(a_seating_safety_factor · a_modulating_safety_factor ·
    a_included_safety_factor) · Flange rated torque · Wiring diagram ref.
  - 결과 열(회색 배경 `rgba(243, 242, 241, 0.5)`, `SelectedMatchedProduct.*`): Range name · Matching result · **Alt.**(IsAlternative) ·
    Mod. duty · Actuator size name · Stroke time · Output RPM · **Gearbox**(GearboxRatio · GearboxRatedTorque · GearboxRatedThrust) ·
    **Rated**(CbRatedStallTorque · CbRatedTorque · CbRatedThrust · CbRatedModulatingTorque · CbRatedModulatingThrust) · Linear speed ·
    **Calculated safety factors**(Rated/Modulating Torque/Thrust SafetyFactorResult) · Max starts per hour · Flange name ·
    Resultant thrust · **Weight**(ActuatorWeight · GearboxWeight · CbWeight) · Stem lead · Contains controls ·
    **Couplings**(SelectedCoupling: CouplingType · CouplingGroupName · MaxDimension · MinDimension · ShaftDiameter · Thread) ·
    **Power supplies**(SelectedPowerSupply: PowerSupplyName · Voltage · PsuPhase · Frequency) ·
    **Actuator handwheels**(SelectedActuatorHandWheel: pull factor type · hwRatio · turns · rim pull).
  - 굵은 글씨 = 묶음 머리(HeaderText). 묶음 아래 열의 머리 글은 렌더 묶음에 나오지 않았다 — 우리 화면은 뜻으로 붙였다(확인필요).
- 줄을 고르면: Matched 격자(대안, multi-turn 열은 위 "Multi-turn 결과") · Product options 드롭다운 셋(Actuator handwheel · Coupling ·
  Power supply) · 성능 패널 넷(Output performance · Coupling · Actuator performance · Gearbox performance).
- 줄 입력 옆 패널의 묶음 머리: Power supply · Torques/thrusts · Safety factors · Attachment · Stroke · Options.
- **확인하지 못한 것**: 열 보기마다 어느 열이 보이는지(HAR에는 보기 이름만 있다), 묶음 아래 열 머리 글, 드롭다운 목록 전체.
  우리 화면은 SST의 여섯 보기를 따르지 않는다 — 열의 종류(밸브 값 · 줄 입력 · 결과 · 경고)로 보기 넷(Input · Result · Warnings · All)을 두고(Warnings는 2026-12-08 — RQM Warnings 탭의 꼴, `docs/rqm.md`),
  고른 줄은 탭 다섯(Input · Result · Alternatives · Configuration · Price)으로 보인다(사용자 결정 2026-12-04 · 구성과 가격을 나눈 것은 2026-12-15, `sizing/service/views.py`).
  Configuration 탭의 `Product options` 카드가 SST의 Product options다(드롭다운 셋 + Flange). 원본 `Options`의 옵션은 그 옆 `Options` 카드에 묶음별로 보인다.

## 계산 방식 (Batch 939로 확인)
- 요구 토크 = 밸브 토크 × (1 + Required %) = 100 × 1.20 = 120 N·m.
- 작동시간 구간 = 요구 시간 × (1 − Time −%) … × (1 + Time +%) = 45–135초.
- % of Seating = 정격 토크 ÷ 밸브 토크 × 100 (SF를 넣기 전 값으로 나눈다) = 1,500 ÷ 100 × 100 = 1500.
- 핸드휠 회전수(part-turn) = 비 × 90/360 = 60 × 0.25 = 15.
- Included % = 밸브 토크에 이미 들어 있는 safety factor (사용자 확인 2026-12-02). 계산은 SST 식 그대로다(사용자 결정 2026-12-05): 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %), 하한 없음 — 아래 "사용 안내서에서 확인한 것" 7번.

## 사용 안내서에서 확인한 것 (2026-12-05)
SST 사용 안내서(External Standard View, 13쪽)와 3차 HAR에서 읽었다. 원문 파일은 저장소에 넣지 않는다(`docs/`에 두되 `.gitignore`).

| 쪽 | SST 동작 |
|---|---|
| 3 | 단위(Length · Mass · Force · Rim pull · Torque)를 바꾸면 이미 만든 줄의 값이 그 단위로 환산된다. |
| 4 | Inputs 패널 묶음: **Type**(Turn Type · Duty) · **Power Supply**(Phase · Frequency · Voltage) · **Torques/Thrusts**(Valve Required Torque · Valve Required Thrust · Modulating Torque · Modulating Thrust) · **Safety Factors**(Required % · Modulating % · Included %) · **Stroke**(Time · Time −% · Time +% · Turns · Length · Linear Speed) · **Options**(Actuator Range Names · Starts / Hour · Output Flange Designation · Enclosure Type · Coupling Dimension · Coupling Type · Control Type · Fireproofing Type · Requires Gearbox) · 단추 Reset · Match. 쓸 수 없는 칸은 빗금이고, 필수 칸이 비면 그 칸 아래에 빨간 글로 알린다. |
| 5 | Turn type(Linear · Multi · Part)과 Duty(Isolating · Modulating)는 필수이고, 고를 수 있는 계열을 좁힌다. Actuator Range Names에는 흔한 계열이 기본으로 골라져 있고, 켜고 끈 것은 turn type · duty 조합마다 따로 남는다. |
| 6 | Coupling type은 고르는 목록이다. **비우면 어떤 커플링이든 결과에 나온다.** Part-turn isolating의 목록: Bore and Rectangular Key · Bore and Square Key · Female Square · Flat Head · Male Square · Thrust Base - Key · Thrust Base - Threaded. |
| 7 | 안전율 기본값은 0이다. Required %는 시팅 토크 · 추력에, Modulating %는 모듈레이팅 토크 · 추력에 든다(Isolating이면 Modulating % 칸은 빗금). Included %는 뺀다 — **사이징 값 = 입력 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %)**. 하한은 없다(Included가 더 크면 입력 값보다 작아진다). |
| 8 | 줄 상태: **Capture**(Match를 부르기 전) · **Requested**(도는 중) · **Matched** · **No Match**(입력을 다시 보라고 한다) · **Error**. |
| 9 | 결과는 가격 차례이고 가장 싼 것이 기본으로 골라진다. 경고는 노란 세모로 달리고 그 조합은 결과에 그대로 나온다. 예: "Gearbox RPM" — 액추에이터 속도가 기어박스의 최대 입력 RPM을 넘는다. |
| 10 | Product options(Actuator Handwheel · Coupling · Power Supply)는 고른 제품(결과 줄)을 바꾸면 처음 값으로 돌아간다. |
| 11 | Outputs 묶음: Combination · Coupling · Flange · Actuator · Gearbox. 해당 없는 값은 N/A로 보인다. |
| 12 | 데이터시트 = 배치 정보 + 입력 + 지금 고른 결과의 출력. |

이 도구가 따르는 것: [Match]를 돌리지 않은 줄(Not sized = SST의 Capture)은 데이터시트의 Output 칸을 비운다 — "No match"는
돌렸는데 맞는 것이 없는 줄에만 적는다. 밸브 숫자 칸은 0 이상만 받는다.
안전율은 7번 식 그대로 쓴다(시팅 · 모듈레이팅, 토크 · 추력). 9번의 Gearbox RPM은 기어의 최대 입력 RPM이 원본에 있을 때만 경고한다.
Coupling type(6번)은 이 도구가 아는 이름만 thrust · non-thrust로 읽고, 비었거나 모르는 글자는 추력 요구로 정한다(모르는 글자는 Check) —
SST처럼 "비우면 어떤 커플링이든" 내지는 않는다(베이스 하나를 정해 평가한다). "Thrust Base - Key"의 뜻은 확인필요다.
Product options: 고른 조합을 바꾸면 그 줄에서 사람이 더한 것 · 뺀 것을 지운다(10쪽과 같다). 요구가 붙이는 옵션(PCU · EXP ·
HV600)은 SST에 없는 이 도구의 것이고, 저장하지 않고 늘 지금의 요구로 다시 계산한다.

3차 HAR에서 더 읽은 것:
- 숫자 칸: Valve required torque는 0.000 – 1 000 000.000 Nm(칸 도움말). Stroke time tolerance 기본값은 −50 · +50 %.
- 상태 글 Capture · Requested · Matched, 줄 상태 그림 `error.svg` · `matched.svg`.
- 성능 패널의 칸: Torque : % seating · Mod. torque : % modulating · Thrust : % seating · Mod. thrust : % modulating — 해당 없으면 N/A.
  모듈레이팅 추력도 결과 값이 있다(`ModulatingThrustSafetyFactorResult`).

## Batch Table 양식 (데이터시트, 시트 `Table`)
- 1–3행: Quote Number, Revision #, Customer, Description, Assignee, Created / 단위 칸(R2 Length=S2 mm, T2 Force=U2 kN, V2 Torque=W2 Nm, R3 Mass=S3 kg, T3 RimPull=U3 N).
- 4–5행 묶음 머리, 6행 열 이름, 7행부터 줄.
- Input A–V: Line ID · Valve tag · Quantity · Type · Size · Class · MAST torque [Nm] · MAST thrust [kN] · Valve required torque [Nm] ·
  Modulating torque [Nm] · Valve required thrust [kN] · Modulating thrust [kN] · Coupling type · Coupling dimension [mm] · Turns ·
  Stroke length [mm] · Stroke time [sec] · (R 빈 열) · Requested SF: Torque · Modulating Torque · Thrust · Modulating Thrust
- Output W–BC: Matching result · Actuator RPM [rpm] · Gearbox ratio · (Z 빈 열) · Coupling type · Coupling max dimension [mm] ·
  Linear coupling diameter [mm] · Actuator weight [kg] · Gearbox weight [kg] · Total weight [kg] · Handwheel type · Handwheel ratio ·
  Handwheel turns · Handwheel rim pull [N] · Rated stall torque [Nm] · Rated torque [Nm] · Rated modulating torque [Nm] ·
  Rated thrust [kN] · Rated modulating thrust [kN] · Resultant thrust [kN] · Output RPM [rpm] · Linear speed [mm/sec] · Stroke time [sec] ·
  % of Seating · % of Modulating (토크) · % of Seating · % of Modulating (추력) · Voltage [V] · Phase [Ø] · Frequency [Hz] ·
  (BA 빈 열) · Internal: Actuator size name · (BC 빈 열)
- 표는 **A–BC 55열**이다: 4행 Input A4:V4 · Output W4:BC4 병합, 5행 Internal Data BA5:BC5 병합 (6월 파일, Output이 채워진 것으로 확인 2026-12-02).
  시트 사용 범위는 BF까지(58열)인데, BD5에 병합되지 않은 "Internal Data" 글이 하나 더 있을 뿐 표 열이 아니다. 우리 데이터시트도 A–BC를 쓴다.
- **Linear speed [mm/sec](AR열)에 SST가 넣는 값은 확인하지 못했다(확인필요)** — 6월 파일에서는 빈 칸이었다. 이 도구는 Stroke length가 있는 Multi-turn 줄에
  Stroke length ÷ Stroke time(스템 속도)을 넣는다(2026-12-07). Stroke length가 없는 줄 · Part-turn 줄은 SST 파일처럼 빈 칸이다.
- 이 도구의 입력 양식(시트 `Valves`, 2026-12-07)은 SST 표가 아니다 — 밸브 값 16칸을 머리 이름으로 읽는다. SST 표 꼴은 데이터시트(A–BC 전부)로 내고,
  SST 표 꼴의 입력 파일도 그대로 읽는다(값은 열 자리로). 그때 SST 표 뒤의 열(줄 설정 BH–BW · 스템 BX–BY — 옛 입력 양식이 더한 열)은 SST에 없는 열이다 —
  6행 머리 글이 맞을 때만 읽고, 데이터시트에는 싣지 않는다.
- 12월 파일은 Output 열이 비어 있었다 — Match 전(Capture 상태)의 줄은 출력이 없다(사용 안내서 8 · 12쪽). 6월 파일은 X · AC · AP · AQ · AR · AU–AW가 빈 칸이고 나머지 Output이 찼다.
