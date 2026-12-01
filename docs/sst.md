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
- 나머지 드롭다운 목록(Coupling type 전체, Output flange, Control type, Enclosure type, Control module, Fireproofing, Gearbox ranges)은
  아직 못 잡았다 — Syncfusion 드롭다운 목록이 렌더 묶음에 나오지 않았다. 필요하면 화면 캡처로 채운다(확인필요).

## 계산 방식 (Batch 939로 확인)
- 요구 토크 = 밸브 토크 × (1 + Required %) = 100 × 1.20 = 120 N·m.
- 작동시간 구간 = 요구 시간 × (1 − Time −%) … × (1 + Time +%) = 45–135초.
- % of Seating = 정격 토크 ÷ 밸브 토크 × 100 (SF를 넣기 전 값으로 나눈다) = 1,500 ÷ 100 × 100 = 1500.
- 핸드휠 회전수(part-turn) = 비 × 90/360 = 60 × 0.25 = 15.
- Included % = 밸브 토크에 이미 들어 있는 safety factor (사용자 확인 2026-12-02). 계산은 ISG p.55를 따라 두 SF를 겹치지 않는다 → `docs/DESIGN.md` 확인할 것 24번.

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
  (BA 빈 열) · Internal: Actuator size name
- 받은 파일은 Output 열이 비어 있었다(내보내는 시점 문제인지 확인필요).
