# AX2009 RQM 전동 사이징 툴 — 화면 항목

출처: Inside Sales Guide for Electric Powered Actuators, PUB000-120-00 (Issue 01/26), Appendix 4 "Electric actuator
sizing in AX", p.97–104. 볼트 `C:\rotork-work\Attachments\PUB000-120-00_0126 Rotork Inside Sales Guide for Electric
Powered Actuators.pdf`의 스크린샷을 원래 해상도로 뽑아 읽었다(2026-12-01). RQM = Rotork Quotation Module.
가이드는 "웹 사이저(SST)와 RQM은 같은 사이징 데이터베이스를 써서 같은 결과를 낸다"고 적는다(p.97).

이 도구에서 쓰는 곳: Batch settings(Batch defaults의 [Edit]) = General 탭, 줄 격자 · Input 탭 = Valve input, [Match] · Result 탭(성능 패널 · Warnings) ·
Alternatives 탭(Matched) = Actuator details·Warnings·Results·Alternatives, 줄 격자의 Warnings 보기(전체 줄 × 경고 이름) = Warnings 탭,
Configuration 탭(Product options · Options) = Handwheel·구성, [Datasheet] = Datasheet.

## 창 오른쪽 버튼 (p.97)
Create lines · Import from Excel · Execute sizing · Alternatives · Datasheet · Reset executed · Motor performance

## General 탭 (p.97–98)
| 묶음 | 항목 | 스크린샷 값 |
|---|---|---|
| Actuator type (라디오) | Part-turn · Multi-turn · Linear | Part-turn |
| Valve duty (라디오) | Isolating · Modulating | Isolating |
| Units | Length · Mass · Force · Rim pull · Torque | mm · kg · kN · N · Nm |
| Default values | Number of starts | 60 |
| | Power Supply | 3-Phase (1-Phase, DC 24V, DC 110V도 쓰인다 — p.100) |
| | Voltage | 380 |
| | Frequency | 50 Hz |
| | Max. Rim pull | 350.000 |
| | Coupling type | Standard (Bore and Rectangular Key도 쓰인다 — p.99) |
| | Enclosure | ADB4 |
| | Output flange | All |
| Tolerance | Stroke time tolerance %− · %+ | 50 · 50 |
| Sizing parameters | Match torque only (체크) | 꺼짐 |
| | Adaption allowed (체크) | 꺼짐 |
| Safety factors (표) | Actuator type × Valve duty → Seating % · Modulating % · Included % | 6행(Part·Multi·Linear × Isolating·Modulating), 값 비어 있음 |
| Actuator selection | Model Range마다 Select 체크, [Yes to all] [No to all] | A, A-Pak, AWT, AWT-Pak, CK, IQ, IQ3, IQD, IQD3, IQS, IQS3, IQT, IQT3, Max, Q, Q-Pak, ROM, ROM3P, ROMdc, ROMP, ROMP3P, ROMPdc |
| Gearbox selection | Model Range마다 Select 체크 | ABM, IW, IWD, LIW |

- 가이드 글: Match torque only는 seating torque/thrust만 맞추고 stroke time·output flange·coupling dimension을 무시하며 경고를 띄운다. Adaption allowed는 adaption 부품으로 출력 플랜지를 맞추는 결과도 보인다(p.98).
- 안전율은 "사이징에 쓰는 토크·추력을 늘린다. 조심해서 쓴다"(p.98). Included %는 밸브 토크에 이미 들어 있는 SF다(사용자 확인 2026-12-02). 가이드 p.55: 밸브메이커 토크에 SF가 들어 있으면 사용자 SF를 넣기 전에 빼 달라고 한다 — 둘 다 둘 공학적 이유가 없다. 이 도구의 식은 SST 식이다(`docs/sst.md`): 값 × (1 + Seating 또는 Modulating %) ÷ (1 + Included %).

## Valve input 탭 (p.99)
열: Executed · Line · Tag · Quantity · Valve Type · Valve size · Class · Actuator type · Valve duty · Torque · Modulating torque ·
Thrust · Modulating thrust · Coupling type · Coupling dimension · Turns · Stroke length · Linear speed · Stroke time · Time…(화면 밖)

- Part-turn 줄의 Turns는 0.25(90°)로 채워진다.
- Linear 줄은 Thrust · Stroke length · Linear speed · Stroke time을 쓴다.

## Actuator details 탭 (p.100) — 줄별로 General 기본값을 덮어쓴다
열: Line No · Executed · Tag · **Sizing result** · Item number · Item name · Search name · Alternative · Model Range ·
Number of starts · Power Supply · Voltage · Frequency · Enclosure · Output flange · Stroke…

- Sizing result 예: `IQT125`, `IQ3 18A`, `14MA`, `11M/IB4`(액추에이터 + 기어박스), `IQL10`.
- Item name 예: `IQT 125 F05/F07/F10 ATEX`, `A 11A M F10 B4 ATEX`. Search name 예: `IQT/IQT-125A`.
- 줄 앞 아이콘: ✓ 통과, ⚠ 경고 있음, 빈 칸 미실행.

## Handwheel 탭 (p.101)
열: Line No · Executed · Tag · Sizing result · Item number · Item name · Search name · Max. Rim pull · Handwheel Ratio · Type · Turns · Rim pull

- Type: THW(top), SHW(side), SSHW. 예: IQT125 비 352 · SSHW · 88회전 · 림풀 29.455 N, IQ3 18A 비 1 · THW · 0.25회전 · 667 N(> 최대 350 → ⚠).
- 림풀이 줄의 Max. Rim pull을 넘으면 경고하고 Handwheel type을 바꿔 고를 수 있다(가이드 글, p.101).

## Warnings 탭 (p.102)
줄마다 체크: **Limited turns · Low torque · Low thrust · Stroke time · Resultant thrust · Coupling dimension · Stroke length ·
Output speed · Rim pull · Adaption**. 가이드는 진행하기 전에 검토하고 대안을 고르라고 한다.

이 도구: 줄 격자의 열 보기 `Warnings`가 같은 꼴이다(2026-12-08) — 줄마다 한 행, 경고 이름마다 한 열. 열은 우리 판정 이름 17개(`WARNING_NAMES`)와
맨 앞의 `Input`(입력에서 빠진 것)이다. 위 열 가운데 여덟은 이름이 같고, Stroke length · Output speed는 우리 판정 이름에 없다.
우리에만 있는 이름은 Coupling type · Flange rating · Gearbox · Gearbox RPM · Power supply · Enclosure · Starts · MAST · Thrust compensation base다.

## Results 탭 (p.103) — 고른 줄 하나
| 묶음 | 항목 |
|---|---|
| (머리) | Sizing result · Item name |
| Requirements | Coupling type · Coupling dimension · Stroke time · Min. Stroke time · Max. Stroke time · Turns · Power Supply · Output flange |
| Performance | Coupling type · Coupling dimension · NRS dia. (max) · RS dia. (max) · Number of starts · Stroke time rated · AC 1-phase · AC 3-phase · DC 24 V · DC 48 V · DC 110 V power supply(가능 여부 체크) |
| Solution | Speed actuator · Gearbox ratio · Output flange · Actuator flange · Gearbox flange · Thrust resultant · Actuator weight · Gearbox weight · Total weight |
| Motor performance | Starting current · Starting power factor · Rated load current · Current at average load · Power factor at average load · Motor power at average load · Number of poles |

## Alternatives 창 (p.104) — 줄 하나의 모든 해
- 위 Sizing data: Match torque only · Adaption allowed · Torque · Modulating torque · Max. Rim pull · Coupling type · Coupling dimension ·
  Stroke time · Stroke time tolerance %− · %+ · Seating % · Modulating % · Included % (줄마다 바꿔 다시 계산). 탭: Sizing data · Range filter.
- 버튼: Calculate more · Reset
- 격자: Select · Line · Sizing result · Torque rated · Stroke time rated · Speed actuator · Gearbox ratio · Actuator coupling · Handwheel Ratio · Type · Turns · Rim pull
- 예: `7A/IW3` — 330 N·m, 5.21초, 115 rpm, 비 40 / 405 N·m, 6.94초, 86 rpm, 비 40 / 506 N·m, 9.11초, 115 rpm, 비 70.
  같은 액추에이터 + 기어 이름에 속도·비가 다른 조합이 여러 줄로 나온다.
- 가이드: 여러 줄 결과는 "가장 알맞은 해를 늘 고르지는 않는다" → 대안을 본다(p.104).
