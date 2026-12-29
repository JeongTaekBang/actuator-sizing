# 마스터 데이터 안내 — master 엑셀의 값이 어디에 쓰이고, 무엇을 채워야 하는가

이 도구는 제품의 사양과 가격을 프로그램 안에 두지 않습니다. 모두 `master` 폴더의 엑셀 파일 2개에서 읽습니다. 이 두 파일을 **마스터 데이터**(줄여서 마스터)라고 부릅니다.

- `master\sizing.xlsx` — 액추에이터 · 기어박스 · 플랜지 · 옵션 (시트 8개)
- `master\prices.xlsx` — 가격 (시트 5개, 내부 자료)

엑셀에 적힌 값이 그대로 결과가 됩니다. 값이 틀리면 결과도 틀립니다. 값이 비어 있으면 그 값을 쓰는 판정은 OK가 되지 못하고 Check(확인필요)로 남습니다.

**하려는 일에 따라 볼 곳**

- 값을 채우거나 수정할 때 → 2절(작성 규칙), 5절(지금 채울 항목), 7절(수정 후 확인)
- 화면의 결과나 경고가 어느 값에서 나왔는지 찾을 때 → 3절
- 값이 비어 있으면 어떻게 되는지 확인할 때 → 3절 · 4절
- 열 하나의 의미와 쓰임을 자세히 볼 때 → 4절
- 크기 · 기어 · 옵션 같은 행을 추가할 때 → 6절

시간이 없으면 2절과 5절만 읽어도 됩니다.

**이 문서의 용어**

- **줄** — 배치 표의 한 줄입니다. 밸브 한 건의 입력과 그 결과를 뜻합니다.
- **조합** — 결과의 단위입니다. 액추에이터 하나이거나, 액추에이터와 기어박스 한 쌍입니다.
- **직결** — 기어박스 없이 액추에이터를 밸브에 바로 장착하는 조합입니다.

화면의 메시지는 글자 그대로 인용합니다(예: "마스터 데이터 파일이 변경됨 …").

## 1. 개요

### 시트 간 관계

```
sizing.xlsx
  ActuatorRanges   계열 (MA)                      계열의 모든 크기에 공통인 값: 전원 · 방폭 · starts …
    └ ActuatorSizes    크기 (MA01 …)              크기마다 다른 값: 무게 · 핸드휠
        ├ Actuators        모델 = 크기 + 출력 플랜지   베이스 값: 추력 · 스템 · 보어
        └ ActuatorSpeeds   토크표 한 칸               크기 × 상 × kW × Hz × rpm → 최대 토크
  GearboxRanges    기어 계열 (SBWG · SB-V · SB-VH)   종류(웜 · 베벨) · 방폭
    └ Gearboxes        기어 한 종                    비 · MA · 입력/출력 한도 · 추력 · 플랜지 · 보어 · 스템
  Flanges          플랜지 기준표 (ISO 5210 · 5211)   플랜지 이름 · 규격이 정한 한도
  Options          옵션 (PCU · EXP · HV600 …)       적용 계열 · 크기, 자동으로 추가되는 조건

prices.xlsx
  Meta             가격표 이름 · 통화 · 날짜 · 기준
  ActuatorPrices   크기 × kW → 가격
  OptionPrices     옵션 × (크기 · 계열 · 모두) → 가격
  GearboxPrices    기어 → 원가 × 배율
  Customers        고객 → 배수 (* = 기본)
```

- 값은 그 값이 속한 대상의 시트에 **한 번만** 적습니다. 계열 전체에 공통인 값(전원 · 방폭 …)은 계열 행에, 크기마다 다른 값(무게 · 핸드휠)은 크기 행에 적습니다. 같은 값을 아래 시트에 다시 적지 않습니다.
- 아래 시트의 행은 위 시트의 행을 **이름으로 참조**합니다(크기 행의 `range` → 계열 행의 `range`). 참조하는 이름이 위 시트에 없으면 오류입니다.
- 조합(액추에이터 × 기어박스)과 조합의 성능 값은 적지 않습니다. 프로그램이 계산합니다.

### 결과가 나오는 과정

| 단계 | 하는 일 | 읽는 시트 |
|---|---|---|
| 1. 후보 | 선택한 계열의 모델 × 그 줄의 전원(상 · Hz)에 맞는 토크표 행 = 직결 후보. 직결 후보 × 기어 = 기어 조합 후보 | ActuatorRanges · ActuatorSizes · Actuators · ActuatorSpeeds · GearboxRanges · Gearboxes |
| 2. 판정 | 후보마다 토크 · 추력 · 작동시간 · 치수 · 플랜지 · 전원 · 외함 · starts · MAST를 확인합니다 (Warnings) | ActuatorRanges · ActuatorSizes · Actuators · ActuatorSpeeds · GearboxRanges · Gearboxes · Flanges |
| 3. 순위 | 통과한 후보를 순위 가격(Rank price)이 낮은 순으로 정렬합니다 | ActuatorPrices · GearboxPrices |
| 4. Configuration · Price | 선택한 조합에 옵션을 추가해 Item name을 만들고(Configuration), 원가를 계산합니다(Price) | Options · OptionPrices |
| 5. 견적 | 원가 × 고객 배수 = 단가 | Customers |

Multi-turn 밸브는 직결과 베벨기어 조합이, Part-turn 밸브는 웜기어 조합이 후보가 됩니다.

## 2. 작성 규칙

### 2.1 빈 칸 · N/A · 0의 구분

**빈 칸, `N/A`, `0`은 서로 다른 뜻입니다. 섞어 쓰지 않습니다.**

| 적는 것 | 의미 | 프로그램의 처리 |
|---|---|---|
| (빈 칸) | 아직 모름 (미확인) | 그 값을 쓰는 판정을 Check로 두거나 비교하지 않습니다. Data Admin의 Blank cells에 집계됩니다 |
| `N/A` | 그런 값이 없음 (해당 없음) | "없음"으로 처리합니다. 예: 웜기어의 최대 추력, 탑 핸드휠이 없는 크기의 탑 핸드휠 비 |
| `0` | 실제 값이 0 | 숫자 0으로 계산합니다. 예: 하한이 없는 베이스의 스템 최소 |

**모르는 값을 0이나 추정값으로 채우지 않습니다.** 카탈로그 · 도면 · 제조사 회신으로 확인한 값만 적습니다. 빈 칸은 "아직 확인하지 않은 값"의 목록 역할을 합니다. 추정값으로 채우면 그 목록에서 사라지고, 틀린 값이 OK 판정으로 나옵니다.

### 2.2 행과 열

- **1행은 열 키**입니다. 이름을 바꾸거나 열을 추가 · 삭제하지 않습니다. 1행이 달라지면 그 시트를 읽지 못합니다(오류).
- **2행은 설명과 단위**입니다. 값을 적지 않습니다.
- **값은 3행부터** 적습니다. 행의 순서는 상관없습니다.
- **굵게 표시된 열이 키**입니다. 한 시트 안에서 중복될 수 없고, 비워 둘 수 없습니다.
- 메모나 출처를 적는 열은 없습니다. 열을 추가하지 않습니다.
- `README` 시트는 안내문입니다. 고치지 않아도 됩니다.

### 2.3 값을 적는 법

- **단위는 항상 N·m · kN · mm · kg · rpm · 원**입니다. 화면을 kgf·m로 보고 있어도 마스터에는 N·m로 적습니다(1 kgf = 9.8 N. 예: 10 kgf·m = 98 N·m, 1,000 kgf = 9.8 kN).
- **숫자 칸에는 숫자만** 적습니다. 단위를 함께 적지 않습니다(`75 Nm`이 아니라 `75`).
- **한 칸에 여러 값을 적는 열은 8개**입니다. 2행의 설명에 "('|'로 나눈다)"가 적혀 있는 열입니다. 값은 **세로줄(`|`)** 로 구분합니다. 예: 표준 전압 `380|400|440`. 쉼표로 구분하면 오류입니다.
    - `ActuatorRanges.phases` · `frequencies` · `volts_std` · `volts_option`
    - `Gearboxes.input_flanges` · `output_flanges`
    - `Options.available_for` · `not_for`
- **그 밖의 열은 한 칸에 값 하나**입니다. 문자를 적는 칸(듀티 정격 · 외함 등급 · 설명 …)에서는 세로줄을 구분 기호가 아니라 일반 문자로 취급합니다. 적은 내용 전체를 하나의 값으로 읽습니다.
- **선택 칸**(Y · N, worm · bevel, top · side …)에는 2행에 적힌 허용값 중 하나만 적습니다. 2개를 적으면 오류입니다.
- **다른 시트를 참조하는 칸**(크기 · 계열 · 플랜지 · 기어 이름)에는 그 시트에 적힌 이름을 글자 그대로 적습니다(하이픈과 대소문자까지).

수정한 뒤에는 저장하고 화면의 **Data Admin → [Reload]** 를 클릭합니다(7절).

## 3. 결과에서 열 찾기 — 화면의 값과 경고는 어느 열에서 오는가

판정은 5가지입니다. 마스터의 빈 칸은 주로 **Check**와 **Not evaluable**로 나타납니다.

| 판정 | 의미 | 선택 가능 |
|---|---|---|
| ✅ OK | 확인된 값으로 통과 | 예 |
| ⚠ Check | 통과했지만 확인할 것이 남아 있습니다. 대부분 마스터의 빈 칸 때문입니다 | 예 |
| ❓ Input missing | 그 줄의 입력이 누락됨 (마스터와 무관) | 예 |
| ⬜ Not evaluable | 계산에 꼭 필요한 마스터 값이 비어 있음 | 아니오 |
| ❌ Fail | 요구를 충족하지 못함 | 아니오 |

### 3.1 후보가 되기 위한 조건

조합이 Matching result와 Alternatives에 나오려면 아래의 행과 값이 있어야 합니다.

| 있어야 하는 것 | 마스터의 열 | 없으면 |
|---|---|---|
| 계열 행과, 그 계열을 참조하는 크기 행 | `ActuatorRanges` · `ActuatorSizes.range` | 계열 칸이 비어 있는 크기와, 마스터에 없는 계열을 참조하는 크기는 오류입니다. [Match]를 실행할 수 없습니다 |
| 크기마다 모델 행 (크기 + 출력 플랜지) | `Actuators` | 그 크기는 토크표와 가격이 있어도 후보가 되지 않습니다 (점검 경고) |
| 그 줄의 상 · Hz에 맞는 토크표 행 | `ActuatorSpeeds.phase` · `frequency_hz` | 그 계열은 후보가 없습니다. 줄의 Warnings에 "마스터 데이터에 … 크기 · 속도 값이 없어 이 계열은 후보 없음"이 표시됩니다 |
| 토크표 행의 최대 토크 | `ActuatorSpeeds.max_torque_nm` | 그 조합은 Not evaluable |
| 기어 계열의 종류 (웜 · 베벨) | `GearboxRanges.gear_type` | 그 계열의 기어는 후보가 되지 않습니다 (점검 경고) |
| 기어 행의 비 · MA · 최대 출력 토크 | `Gearboxes.ratio` · `mech_advantage` · `max_output_torque_nm` | 그 기어가 포함된 조합은 Not evaluable |

### 3.2 결과 값

| 화면 · 데이터시트의 값 | 계산 방법 | 마스터의 열 |
|---|---|---|
| Matching result | 크기 · 플랜지 · kW · rpm [/ 기어 품명 · 출력 플랜지] | `ActuatorSpeeds.size` · `motor_kw` · `rpm` · `Actuators.flange` · `Gearboxes.gearbox` · `output_flanges` |
| Range name | 표시용 계열 이름 [/ 기어 계열] | `ActuatorRanges.name_external` · `Gearboxes.series` |
| Rated Torque | 직결: 모터 최대 토크(토크표의 값 그대로). 기어 조합: (모터 최대 토크와 기어 최대 입력 중 작은 값) × MA. 단, 기어 최대 출력을 넘지 않습니다 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` |
| Rated Mod. torque | 액추에이터 토크 × 모듈레이팅 비율 (기어 조합은 그 토크를 기어로 증폭한 값) | `ActuatorRanges.modulating_torque_pct` |
| Rated Thrust | 직결: Thrust 베이스 최대 추력. 베벨기어 조합: 기어 최대 추력 | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` |
| % Seating torque · % Modulating torque · % Seating thrust | 정격 ÷ 밸브 요구 × 100 | 정격 값의 열: `ActuatorSpeeds.max_torque_nm` · `Actuators.thrust_max_kn` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` · `max_thrust_kn` · `ActuatorRanges.modulating_torque_pct` |
| Torque switch setting (min · max) | 요구 토크와 정격 토크를 내는 데 필요한 액추에이터 토크, 그리고 그 토크 ÷ 모터 최대 토크 × 100 (%) | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` |
| Stroke time | 직결: Turns ÷ rpm × 60. 베벨: Turns × 기어비 ÷ rpm × 60. 웜: 기어비 ÷ 4 ÷ rpm × 60 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` |
| Output RPM | 직결: rpm. 베벨: rpm ÷ 기어비. 웜: 없음 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` |
| Gearbox Ratio · Torque · Thrust | 기어 행의 값 그대로 | `Gearboxes.ratio` · `max_output_torque_nm` · `max_thrust_kn` |
| Couplings Max dim | 직결: 베이스의 스템 · 보어 최대. 기어 조합: 기어의 TW 스템 최대 또는 키 보어 최대 | `Actuators.thrust_stem_max_mm` · `key_bore_max_mm` · `Gearboxes.stem_max_mm` · `bore_max_mm` |
| Flange name | 직결: 모델의 출력 플랜지. 기어 조합: 기어의 출력 플랜지. 2개 이상이면 조합의 플랜지 하나를 정합니다(기본은 정격이 규격 한도 이내인 플랜지 중 가장 작은 것. Product options의 Flange에서 변경) | `Actuators.flange` · `Gearboxes.output_flanges` |
| Weight (Actuator · Gearbox · Total) | 크기 무게 + 기어 무게. 하나라도 비어 있으면 Total도 빈 칸 | `ActuatorSizes.weight_kg` · `Gearboxes.weight_kg` |
| Max starts per hour | 계열 값 그대로 | `ActuatorRanges.max_starts_per_hour` |
| Actuator handwheels (Type · Ratio) | 계열의 표준 핸드휠과 그 크기의 핸드휠 비 | `ActuatorRanges.hw_standard` · `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` |
| Rank price | 액추에이터 가격 + 기어 원가 × 배율. 옵션은 포함하지 않습니다 | `ActuatorPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` |
| Item name | 크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지 | `Actuators.flange` · `Gearboxes.output_flanges` · `Options.item_name_token` · `ActuatorRanges.default_control` |
| Price (KRW) | (액추에이터 + 기어 + 옵션 원가) × 고객 배수 | `ActuatorPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` · `OptionPrices.price_krw` · `Customers.multiplier` |

순위 가격을 알 수 없는 조합은 Rank price가 빈 칸으로 표시됩니다. 이런 조합은 가격을 아는 조합 뒤에 놓이며, 정격 토크가 작은 순, 그다음 kW가 작은 순으로 정렬됩니다. 가격 행이 없으면 순위가 달라집니다.

### 3.3 Warnings — 경고 이름별

화면의 Warnings 열과 Warnings 보기에 나오는 이름 17개입니다. 이 표는 요약입니다. 자세한 조건과 예외는 4절의 열 설명에 있습니다. "비어 있으면"은 그 열이 빈 칸일 때를 말합니다.

| Warning | 확인하는 것 | 읽는 마스터 열 | 비어 있으면 |
|---|---|---|---|
| Low torque | 요구 토크 ≤ 밸브 쪽 정격 토크. Duty가 Modulating이면 모듈레이팅 요구 ≤ 모듈레이팅 정격도 확인합니다 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` · `ActuatorRanges.modulating_torque_pct` | 모터 최대 토크, 기어의 MA · 최대 출력 · 비: Not evaluable. 모듈레이팅 비율: Check "모듈레이팅 정격 비율 미확인" |
| Low thrust | 요구 추력 ≤ 추력 한도(직결: Thrust 베이스 최대 추력, 베벨기어 조합: 기어 최대 추력). 넘으면 Fail입니다. Coupling type이 thrust인데 추력 값이 없는 줄은 비교하지 않고 Check로 알립니다 | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` | 추력 요구가 있는 줄에서 Not evaluable "최대 추력 빈 칸" |
| Resultant thrust | 토크 스위치를 정격까지 사용할 때의 추력이 추력 한도를 넘으면 Check | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` (Low thrust와 같습니다) | 비교하지 않습니다 |
| Stroke time | 작동시간이 요구 시간의 허용 범위 이내인지 확인합니다. 요구 시간은 입력의 Stroke time이며, 비어 있으면 밸브 크기 1인치당 5초입니다. 웜기어 조합은 5초 이상인지도 확인합니다 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` | rpm은 키이므로 비울 수 없습니다. 기어비: Not evaluable |
| Limited turns | 액추에이터의 회전수가 계열의 최대 출력 회전수를 넘으면 Check | `ActuatorRanges.max_turns` | 비교하지 않습니다 (경고가 나오지 않습니다) |
| Coupling type | 줄의 Coupling type이 프로그램이 인식하는 이름인지 확인합니다 | 마스터를 읽지 않습니다 (입력만 확인) | — |
| Coupling dimension | 밸브 스템 · 축 치수가 베이스(직결) 또는 기어의 한도 이내인지 확인합니다. 웜기어는 연장형 부시의 한도도 확인합니다. Coupling type이 thrust인데 스템 지름이 없는 줄은 비교하지 않고 Check로 알립니다 | 직결 thrust: `Actuators.thrust_stem_max_mm` · `thrust_stem_min_mm`. 직결 non-thrust: `key_bore_max_mm` · `key_bore_min_mm`. 베벨 thrust: `Gearboxes.stem_max_mm`. 웜 · 베벨 non-thrust: `Gearboxes.bore_max_mm`. 웜의 연장형 부시: `Gearboxes.bore_extended_max_mm` | 치수를 적은 줄에서 Check "최대 치수 미확인" · "최소 치수 미확인" · "… 미확인" |
| Adaption | ① 액추에이터를 기어 입력 쪽에 장착할 수 있는지(플랜지 · 입력축). ② 줄의 Flange가 조합의 출력 플랜지와 같은지 | ① `Gearboxes.input_flanges` · `input_shaft_max_mm` · `Actuators.flange` · `key_bore_max_mm` · `key_bore_min_mm`. ② `Actuators.flange` · `Gearboxes.output_flanges` | ① 하나라도 비어 있으면 그 조합이 Check "마스터 데이터에 없는 값: …". ② Flange를 적은 줄에서 Check "출력 플랜지 미확인" |
| Flange rating | 조합의 정격 토크가 밸브 쪽 플랜지의 규격 한도 이내인지 확인합니다. 추력이 있는 Multi-turn 줄은 Resultant thrust도 확인합니다. 넘으면 Check이며 후보에서 제외하지 않습니다 | `Flanges.max_torque_nm` · `max_thrust_kn` · `Actuators.flange` · `Gearboxes.output_flanges` | 한도 미확인은 Check입니다. 기어 출력 플랜지 이름이 비면 줄의 Flange 입력 여부에 따라 Adaption 또는 Flange rating에서 Check로 알립니다 |
| Gearbox | 기어에 필요한 입력 토크 ≤ 기어 최대 입력. 액추에이터 최대 토크가 기어 최대 입력보다 크면 Check (토크 스위치 설정) | `Gearboxes.max_input_torque_nm` · `mech_advantage` | Check "최대 입력 토크 미확인" |
| Gearbox RPM | 액추에이터 rpm이 기어의 최대 입력 회전수를 넘으면 Check | `Gearboxes.max_input_rpm` | 비교하지 않습니다 |
| Power supply | 줄의 전원(전압-상-Hz)이 계열의 전원 사양에 있는지 확인합니다. 목록이 모두 채워져 있는데 줄의 전원이 목록에 없으면 Fail "전원 사양에 없음" | `ActuatorRanges.phases` · `frequencies` · `volts_std` · `volts_option` | 상 · Hz 목록: Check "가능 여부 미확인". 전압 목록: 다른 목록에도 없는 전압은 Check |
| Enclosure | Enclosure type이 Explosionproof인 줄에서 액추에이터와 기어가 방폭 사양으로 제작되는지 확인합니다. `N`이면 Fail | `ActuatorRanges.exp` · `GearboxRanges.exp` | Check "방폭(Ex d) 미확인"(액추에이터) · "방폭 미확인"(기어) |
| Starts | 줄의 Starts / hour ≤ 계열의 최대 starts/h | `ActuatorRanges.max_starts_per_hour` | Starts / hour를 적은 줄에서 Check "최대 starts/h 미확인" |
| MAST | 줄에 MAST(밸브 최대 허용 스템 토크 · 추력)를 적었을 때, stall 토크(모터 최대 토크 × [기어 MA] × stall 배수)가 MAST 이하인지 확인합니다 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `ActuatorRanges.stall_factor` | stall 배수가 비어 있으면 1.5–2배 범위로 판정합니다. 2배로 계산해도 MAST 이내이면 OK, 아니면 Check "배수 미확인" |
| Rim pull | Batch settings에 Max rim pull을 적었을 때 핸드휠 림풀과 비교합니다 | 비교할 열이 마스터에 아직 없습니다 | 항상 Check "핸드휠 림풀 값이 마스터 데이터에 없어 비교 불가" |
| Thrust compensation base | 직결 thrust 줄에서 스템 속도(Stroke length ÷ 작동시간)가 완충 베이스(TCB) 추천 속도 이상이면 Check | `ActuatorRanges.tcb_gate_mm_min` · `tcb_globe_mm_min` | 비교하지 않습니다 |

"비교하지 않습니다"로 적힌 값은 비어 있어도 경고가 나오지 않습니다. 놓치지 않도록 Data Admin의 Blank cells에서 확인합니다. 판정에 쓰는 열의 빈 칸은 `Sizing`이라는 이름으로 맨 위에 별도로 모여 있습니다.

### 3.4 Configuration · Item name · Price

| 화면에서 | 정해지는 방법 | 마스터의 열 | 비어 있거나 없으면 |
|---|---|---|---|
| Configuration의 Options에 표시되는 순서와 이름 | 그룹 순서(control · signal · fieldbus · enclosure · indicator · power · mechanical · coating · other)대로, 그룹 안에서는 시트의 행 순서대로 표시합니다. 표시 형식은 `코드 — 이름`입니다 | `Options.group` · `name` | 그룹이 비어 있는 옵션은 맨 뒤 `—` 아래에 표시됩니다. 이름이 비어 있거나 코드와 같으면 코드만 표시됩니다 |
| 줄의 Control type에서 선택하는 옵션 | 그룹이 control · signal · fieldbus인 옵션 | `Options.group` · `name` | 그룹이 비어 있는 옵션은 목록에 나오지 않습니다 |
| 옵션 적용 가능 여부 | 적용할 수 없는 크기를 먼저 확인하고, 그다음 적용할 수 있는 계열 · 크기를 확인합니다 | `Options.not_for` · `available_for` | 그 크기 · 계열이 어느 쪽에도 없으면 Problems "가능 여부 미확인" |
| 자동으로 추가되는 옵션 | 줄의 요구에 따라 추가됩니다: Duty Modulating · Enclosure type Explosionproof · 옵션 전압 | `Options.added_when` · `ActuatorRanges.volts_option` | 자동으로 추가되지 않는 옵션은 `N/A`로 적습니다. 빈 칸이면 추가되지 않고 Blank cells에 집계됩니다 |
| 옵션 옆의 조건 문구 | 마스터에 적힌 문구 그대로 | `Options.condition` | 문구가 표시되지 않습니다 |
| 모듈레이팅 정격 재확인 | `Y`인 옵션을 추가했는데 줄의 Duty가 Modulating이 아니면 모듈레이팅 정격과 비교하고, 부족하면 Problems에 표시합니다 | `Options.modulating_rating` · `ActuatorRanges.modulating_torque_pct` | 재확인하지 않습니다 |
| Item name의 제어 자리 | 추가한 옵션의 표기. 없으면 계열의 기본 표기 | `Options.item_name_token` · `ActuatorRanges.default_control` | 표기가 없는 옵션은 옵션 코드로 표시됩니다 |
| Actuator handwheel | 비가 `N/A`가 아닌 핸드휠이 그 크기에서 선택할 수 있는 핸드휠입니다. 표준은 계열 값입니다 | `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` · `ActuatorRanges.hw_standard` | 비가 빈 칸이면 핸드휠은 있는 것으로 처리하며, Ratio만 빈 칸으로 표시됩니다 |
| 원가 (Price 탭) | 액추에이터(크기 × kW) + 옵션 + 기어(원가 × 배율) | `ActuatorPrices.price_krw` · `OptionPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` | 한 항목이라도 가격이 없으면 합계와 단가가 미확인입니다 |
| 옵션 가격을 찾는 순서 | 그 크기의 행 → 그 계열의 행 → `*`(모두) 행. 가장 구체적인 행을 씁니다 | `OptionPrices.applies_to` | 맞는 행이 없으면 "가격 행 없음" |
| 단가 · 금액 | 원가 × 고객 배수. Batch settings의 Customer와 이름이 같은 행을 쓰고, 없으면 `*` 행을 씁니다 | `Customers.multiplier` | `*` 행도 없으면 "고객 배수 미확인" |
| Data Admin의 "Price list: …" | 가격표 이름 · 날짜 · 통화 | `Meta.value` (name · date · currency 행) | 그 내용이 표시되지 않습니다 |

### 3.5 적어 두지만 현재 판정에 쓰지 않는 값

아래 열은 마스터에 열은 있지만, 현재 프로그램은 판정 · 계산 · 결과물 어디에서도 읽지 않습니다. 급하게 채울 필요가 없습니다.

Blank cells는 이 열들의 빈 칸을 `Not read`로 별도 집계합니다. 판정에 쓰는 열(`Sizing`)이나 결과에 표시만 하는 열(`Display only`: 무게 · 핸드휠 비 · 표준 핸드휠 · 가격표 이름)의 빈 칸과 섞이지 않습니다.

- `ActuatorSpeeds.rated_torque_nm` (정격 토크) — 점검에서 "정격 ≤ 최대"만 확인합니다. 사이징은 최대 토크로 합니다.
- `ActuatorRanges`의 `duty_rating` · `ip` · `ambient_min_c` · `ambient_max_c`, `GearboxRanges.ip`
- `ActuatorSizes`의 `hw_side_diameter_mm` · `hw_top_diameter_mm`
- `Flanges.pcd_mm` — P.C.D(볼트 원)는 플랜지 이름으로 비교합니다(플랜지 이름에 따라 P.C.D와 볼트가 정해집니다). 이 열과 `bolts`(참고용 열)는 치수만 적힌 밸브 자료에서 플랜지 이름을 찾을 때 사람이 참고하는 표입니다.
- 참고용 열(제조사 · 설명 · 입력 형식 · 볼트) — 빈 칸으로 집계하지도 않습니다.

## 4. 시트별 열 설명

시트마다 열을 엑셀의 순서대로 적었습니다. **굵게 표시된 열**이 키입니다.

- "쓰이는 곳" 칸에 **참고용**이라고 적힌 열은 사람이 읽으려고 적어 두는 열입니다. 비어 있어도 Blank cells에 집계하지 않습니다.
- "비어 있으면" 칸에 **"결과는 달라지지 않습니다"** 라고 적힌 열은 현재 프로그램이 판정 · 계산 · 결과물 어디에서도 읽지 않는 열입니다(3.5절). 채우든 비우든 결과가 같습니다. 비어 있으면 Blank cells에 `Not read`로 별도 집계될 뿐입니다.

표 아래의 **열 설명**은 결과와 경고에 쓰이는 열을 하나씩(짝을 이루는 열은 묶어서) 4개 항목으로 설명합니다. 값을 요청할 때 "왜 필요한지"는 '사이징에서'와 '비어 있으면'의 내용을 그대로 전달하면 됩니다.

- **의미** — 그 값의 뜻과 적는 방법.
- **사이징에서** — 그 값이 어느 판정과 결과에 쓰이는지, 무엇과 비교하는지, 넘거나 부족하면 어떻게 되는지. 괄호 안의 이름(Low torque · Starts …)은 화면의 Warnings 이름입니다.
- **비어 있으면** — 빈 칸일 때 화면에 나타나는 것과, 사람이 별도로 확인해야 하는 것.
- **문의할 것** — 누구에게 무엇을 문의하면 되는지. 문의처는 5절의 "문의처"와 같은 이름으로 적었습니다: NOAH 기술(연구소) · 삼보(기어 제조사) · NOAH 영업(가격).

수식의 예에 쓴 숫자는 계산 방법을 보여 주려고 임의로 정한 것입니다. 제품의 값이 아닙니다. 프로그램이 읽지 않는 열(3.5절)과 참고용 열에는 열 설명이 없습니다.

### ActuatorRanges

계열 하나가 한 행입니다. 그 계열의 모든 크기와 모델에 공통으로 적용되는 값입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`range`** | 계열 이름 (예: MA) | 줄의 Actuator ranges에서 선택하는 이름. 크기 · 옵션 · 옵션 가격이 이 이름을 참조합니다 | 키. 비울 수 없습니다 |
| `maker` | 제조사 | 참고용 | 집계하지 않습니다 |
| `name_external` | 표시용 계열 이름 (예: Noah MA) | Range name · 판정 사유 | `range` 값을 씁니다 |
| `turn_type` | 회전 형식 (Multi-turn · Part-turn · Linear) | `Multi-turn`인 계열의 액추에이터만 후보가 됩니다(밸브에 직결하거나 기어의 입력축을 돌립니다) | 그 계열의 액추에이터가 모두 후보에서 제외됩니다. 경고 "회전 형식 빈 칸" |
| `default_selected` | 새 배치에서 이 계열을 기본으로 선택할지 여부 (Y · N) | 줄의 Actuator ranges를 비웠을 때 쓰는 계열 | 선택하지 않는 것으로 처리합니다. Y인 계열이 하나도 없으면 모든 계열을 씁니다 |
| `description` | 설명 | 계열 선택 목록 · "후보 없음" 알림 | 집계하지 않습니다 |
| `phases` | 상 (3 · 1). 여러 개면 세로줄로 구분 | Power supply | Check "가능 여부 미확인" |
| `frequencies` | 주파수 Hz (50 · 60). 여러 개면 세로줄로 구분 | Power supply | Check "가능 여부 미확인" |
| `volts_std` | 표준 전압 (V). 세로줄로 구분 | Power supply. 이 목록의 전압은 "표준"입니다 | 어느 목록에도 없는 전압이 Check가 됩니다 |
| `volts_option` | 옵션 전압 (V). 세로줄로 구분. 없으면 `N/A` | Power supply. 이 목록의 전압은 "옵션 전압"이며, `added_when`이 `supply=option`인 옵션이 자동으로 추가됩니다 | 표준 목록에 없는 전압이 Check가 됩니다 |
| `duty_rating` | 듀티 정격 (예: S2-15분). 문자를 적는 칸입니다. 정격이 2개면 한 칸에 함께 적습니다 (예: S2-15분 (ON-OFF), S4-35% (MODULATING)) | 현재 판정에 쓰지 않습니다. 판정에 쓰는 숫자는 `modulating_torque_pct` · `max_starts_per_hour`에 별도로 적습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `ip` | 외함 등급 (예: IP68). 문자를 적는 칸입니다. 등급이 2개면 한 칸에 함께 적습니다 | 현재 판정에 쓰지 않습니다. Enclosure는 `exp`만 확인합니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `ambient_min_c` | 주위온도 최저 (°C) | 현재 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `ambient_max_c` | 주위온도 최고 (°C) | 현재 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `exp` | 방폭(Ex d) 사양 제작 가능 여부 (Y · N). `N/A`는 적지 않습니다 | Enclosure | Explosionproof 줄이 Check |
| `max_starts_per_hour` | 시간당 최대 기동 횟수 (starts/h) | Starts · 결과의 Max starts per hour | Starts / hour를 적은 줄이 Check |
| `max_turns` | 최대 출력 회전수 (turns) | Limited turns | 비교하지 않습니다 |
| `modulating_torque_pct` | 모듈레이팅 정격 = 최대 토크 × 이 값 (%). 모듈레이팅 정격이 없는 계열은 `N/A` | Low torque(Modulating 줄) · Rated Mod. torque · 옵션의 모듈레이팅 정격 재확인 | Modulating 줄이 Check |
| `stall_factor` | stall 배수. stall 토크 = 모터 최대 토크 × 이 값 | MAST | 1.5–2배 범위로 판정합니다 |
| `hw_standard` | 표준 핸드휠 (top · side). 하나만 적습니다 | Actuator handwheel의 기본값 · 결과의 Handwheel Type | 표준 핸드휠을 정하지 못합니다. 핸드휠을 선택하기 전에는 Handwheel Type · Ratio가 빈 칸으로 표시됩니다 |
| `default_control` | Item name의 제어 표기 기본값 (예: ON-OFF). 문구 하나를 적습니다 | Item name의 제어 자리. 표기(`Options.item_name_token`)가 있는 옵션이 하나도 추가되지 않은 줄에 씁니다 | 집계하지 않습니다. 제어 표기가 생략됩니다 |
| `tcb_gate_mm_min` | 완충 베이스(TCB) 추천 동작 속도, gate 밸브 (mm/min) | Thrust compensation base | 비교하지 않습니다 |
| `tcb_globe_mm_min` | 완충 베이스(TCB) 추천 동작 속도, globe 밸브 (mm/min) | Thrust compensation base | 비교하지 않습니다 |

#### `name_external` — 표시용 계열 이름

- **의미** — 결과 · 데이터시트 · 판정 사유에 표시되는 계열 이름입니다(예: Noah MA). 마스터 안에서 시트끼리 참조하는 이름(`range`, 예: MA)과는 별도로 둡니다.
- **사이징에서** — 계산에는 쓰지 않습니다. 결과의 Range name과 판정 사유의 계열 이름("Noah MA 최대 starts/h 미확인" 등)으로 표시됩니다.
- **비어 있으면** — `range`에 적은 이름을 그대로 씁니다. 판정은 달라지지 않습니다.
- **문의할 것** — 없음. 견적과 데이터시트에 표시할 이름을 정해서 적습니다.

#### `phases` · `frequencies` · `volts_std` · `volts_option` — 계열이 지원하는 전원

- **의미** — 이 계열이 지원하는 전원 사양의 목록 4개입니다: 상(3 · 1), 주파수(50 · 60 Hz), 표준 전압, 옵션 전압. 값이 여러 개면 세로줄로 구분합니다(`380|400|440`). 옵션 전압이 없는 계열은 `volts_option`에 `N/A`를 적습니다.
- **사이징에서** — Power supply 판정에 씁니다. 줄의 전원(전압-상-Hz, 예: 380-3-60)을 이 목록과 비교합니다.
    - 상이나 Hz가 목록에 없으면 Fail "전원 사양에 없음"입니다. 계열 값이므로 그 계열의 조합이 모두 제외됩니다.
    - 전압이 표준 목록에 있으면 OK입니다.
    - 전압이 옵션 목록에 있으면 OK "옵션 전압"이고, `Options.added_when`이 `supply=option`인 옵션이 자동으로 추가됩니다.
    - 두 목록이 모두 채워져 있는데 어느 쪽에도 없는 전압은 Fail입니다.
- **비어 있으면** — 상 · 주파수 목록이 비어 있으면 전압을 적은 모든 줄이 Check "가능 여부 미확인"입니다. 전압 목록 중 하나가 비어 있으면, 채워진 목록에 없는 전압이 Fail이 아니라 Check로 남습니다. 그 결과 제작할 수 없는 전압의 줄에도 후보가 나옵니다.
- **문의할 것** — NOAH 기술: 계열이 지원하는 상 · 주파수, 기본으로 제작되는 전압(표준)과 추가 사양으로 제작되는 전압(옵션). 크기마다 다르면 그것도 확인합니다. 현재 열은 계열당 목록 하나입니다.

#### `exp` — 방폭(Ex d) 사양 제작 가능 여부 (Y · N)

- **의미** — 이 계열을 방폭 사양으로 제작할 수 있는지 나타냅니다. `Y` 또는 `N`을 적습니다.
- **사이징에서** — Enclosure 판정에 씁니다. 줄의 Enclosure type이 Explosionproof일 때만 확인합니다.
    - `Y`이면 OK입니다.
    - `N`이면 Fail이고, 그 계열의 조합이 모두 제외됩니다.
    - 방폭 옵션의 추가는 이 값과 별개입니다. `Options.added_when`이 `enclosure=Explosionproof`인 옵션이 추가됩니다.
- **비어 있으면** — Explosionproof 줄의 모든 조합이 Check "방폭(Ex d) 미확인"입니다.
- **`N/A`는 적지 않습니다** — 제작할 수 없으면 `N`을 적습니다. `N/A`를 적으면 오류 "N/A 불가 (허용: Y, N)"로 [Match]가 막힙니다.
- **문의할 것** — NOAH 기술: 계열 전체가 방폭 사양으로 제작되는지, 방폭이 되지 않는 크기가 있는지(있으면 계열 값 하나로는 적을 수 없습니다).

#### `max_starts_per_hour` — 시간당 최대 기동 횟수 (회/h)

- **의미** — 모터를 1시간에 기동할 수 있는 최대 횟수입니다. 계열당 값 하나를 적습니다.
- **사이징에서** — Starts 판정에 씁니다.
    - 줄(또는 Batch settings)에 Starts / hour를 적으면 `요구 ≤ 이 값`인지 확인합니다.
    - 이 값이 요구보다 작으면 Fail입니다. 계열 값이므로 그 계열의 조합이 모두 제외됩니다.
    - 결과의 Max starts per hour에 이 값이 그대로 표시됩니다.
- **비어 있으면** — Starts / hour를 적은 줄의 모든 조합이 Check "최대 starts/h 미확인"이 됩니다. 선택은 할 수 있지만, 그 횟수를 견디는지는 별도로 확인해야 합니다.
- **문의할 것** — NOAH 기술: 계열의 시간당 최대 기동 횟수. ON-OFF 정격과 모듈레이팅 정격에서 값이 다른지도 확인합니다. 다르면 현재 열(계열당 값 하나)로는 나눠 적을 수 없습니다.

#### `max_turns` — 최대 출력 회전수 (turns)

- **의미** — 한 번의 행정(열림 ↔ 닫힘) 동안 액추에이터 출력축이 회전할 수 있는 횟수의 한도입니다. 계열당 값 하나를 적습니다.
- **사이징에서** — Limited turns 판정에 씁니다.
    - 액추에이터의 회전수가 이 값을 넘으면 Check입니다. 조합을 제외하지는 않습니다.
    - 액추에이터의 회전수는 직결이면 밸브 Turns, 베벨기어 조합이면 Turns × 기어비, 웜기어 조합이면 기어비 ÷ 4입니다.
    - 예: Turns 60인 밸브에 기어비 6인 베벨기어를 장착하면 액추에이터는 360회전합니다.
- **비어 있으면** — 비교하지 않습니다. 경고도 나오지 않으므로, 회전수가 많은 줄(긴 스템 · 베벨기어 조합)이 한도를 넘는지 화면에서는 알 수 없습니다.
- **문의할 것** — NOAH 기술: 계열의 최대 출력 회전수, 크기마다 다른지, 한도를 넘는 밸브에는 어떻게 대응하는지(리미트 기어 등).

#### `modulating_torque_pct` — 모듈레이팅 정격 비율 (%)

- **의미** — 조절(모듈레이팅) 운전에 쓸 수 있는 토크가 액추에이터 토크의 몇 %인지 나타냅니다. 모듈레이팅 정격 = 액추에이터 토크(토크표의 모터 최대 토크) × 이 값입니다. 기어 조합은 그 토크를 기어로 증폭한 값입니다.
- **사이징에서** — Low torque 판정(Modulating 줄)에 씁니다.
    - Duty가 Modulating인 줄은 시팅 토크와 별도로 `모듈레이팅 요구 ≤ 모듈레이팅 정격`인지 확인합니다. 부족하면 Fail입니다.
    - 모듈레이팅 요구는 줄의 Modulating torque에 안전율을 반영한 값입니다. 그 칸이 비어 있으면 시팅 요구 토크를 씁니다.
    - 예: 액추에이터 토크 100 N·m에 이 값이 50이면 모듈레이팅 정격은 50 N·m입니다. 같은 밸브라도 ON-OFF 줄보다 큰 크기가 선정됩니다.
    - 결과의 Rated Mod. torque와 % Modulating torque도 이 값으로 계산합니다.
    - 모듈레이팅 정격을 재확인하는 옵션(`Options.modulating_rating` = `Y`)도 이 값을 씁니다.
- **비어 있으면** — Modulating 줄의 모든 조합이 Check "모듈레이팅 정격 비율 미확인"이고, Rated Mod. torque가 빈 칸으로 표시됩니다. 기본값을 임의로 넣지 않습니다.
- **`N/A`이면** — 그 계열에 모듈레이팅 정격이 없다는 뜻입니다. Modulating 줄에서 그 계열의 조합이 모두 Fail "… 모듈레이팅 정격 없음"입니다. 모듈레이팅 정격을 재확인하는 옵션을 추가한 줄은 Problems에 같은 문구가 표시됩니다.
- **문의할 것** — NOAH 기술: 모듈레이팅 정격이 최대 토크의 몇 %인지, 크기나 속도에 따라 달라지는지(달라지면 계열 값 하나로는 적을 수 없습니다).

#### `stall_factor` — stall 배수

- **의미** — 오작동으로 토크 스위치가 차단하지 못해 모터가 멈춰 설 때(stall) 내는 토크가 토크표 최대 토크의 몇 배인지 나타냅니다. stall 토크 = 모터 최대 토크 × [기어 MA] × 이 값.
- **사이징에서** — MAST 판정에 씁니다. 줄에 MAST(밸브가 견디는 최대 스템 토크 · 추력)를 적었을 때만 확인합니다.
    - stall 토크가 MAST 이하이면 OK, 넘으면 Check "토크 스위치 설정과 밸브메이커 확인"입니다. 조합을 제외하지는 않습니다.
    - 예: 모터 최대 토크 100 N·m에 배수 1.8이면 stall 토크는 180 N·m입니다. MAST가 200 N·m이면 OK, 150 N·m이면 Check입니다.
    - MAST 추력은 stall 토크가 내는 추력(밸브 추력 × stall 토크 ÷ 밸브 토크)과 비교합니다.
- **비어 있으면** — 1.5–2배 범위로 판정합니다. 2배로 계산해도 MAST 이내이면 OK, 아니면 Check "배수 미확인"으로 남습니다. MAST가 1.5배와 2배 사이에 있는 밸브는 배수를 알기 전에는 판정이 확정되지 않습니다.
- **문의할 것** — NOAH 기술: 모터가 stall할 때의 토크가 토크표 최대 토크의 몇 배인지, 계열이나 모터에 따라 다른지.

#### `hw_standard` — 표준 핸드휠 (top · side)

- **의미** — 별도로 선택하지 않아도 기본으로 장착되는 수동 핸드휠이 탑인지 사이드인지 나타냅니다. 하나만 적습니다. 표준이 아닌 핸드휠은 여기에 적지 않습니다.
- **사이징에서** — 판정에는 쓰지 않습니다.
    - Product options의 Actuator handwheel 기본값과, 결과 · 데이터시트의 Handwheel Type을 정합니다.
    - Ratio는 그 크기의 `ActuatorSizes.hw_side_ratio` · `hw_top_ratio`에서 가져옵니다.
    - 표준이 아닌 핸드휠도 그 크기의 비가 `N/A`가 아니면 Product options에서 선택할 수 있습니다. 선택해도 Item name과 가격은 달라지지 않습니다.
- **비어 있으면** — 표준 핸드휠을 정하지 못합니다. 핸드휠을 직접 선택하기 전에는 Handwheel Type과 Ratio가 빈 칸으로 표시됩니다.
- **문의할 것** — NOAH 기술: 계열의 표준 핸드휠이 무엇인지, 크기에 따라 표준이 달라지는지(달라지면 계열 값 하나로는 적을 수 없습니다).

#### `default_control` — Item name의 제어 표기 기본값

- **의미** — 제어 옵션을 추가하지 않은 기본 사양을 Item name에 어떻게 표기할지 정합니다(예: ON-OFF). 문구 하나를 적습니다. MODULATING은 여기가 아니라 해당 옵션의 표기 칸(`Options.item_name_token`)에 적습니다(PCU → MODULATING).
- **사이징에서** — 판정에는 쓰지 않습니다. Item name(크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지)의 제어 자리에 들어갑니다. 표기(`Options.item_name_token`)가 있는 옵션이 하나도 추가되지 않았을 때 이 문구를 씁니다.
- **비어 있으면** — 제어 표기가 생략된 Item name이 만들어집니다.
- **문의할 것** — 없음. 견적서 품명에 쓰는 표기를 정해서 적습니다.

#### `tcb_gate_mm_min` · `tcb_globe_mm_min` — 완충 베이스(TCB) 추천 동작 속도 (mm/min)

- **의미** — 완충 베이스(TCB)를 권장하는 스템 속도입니다. TCB는 스프링이 내장된 Thrust 베이스 옵션으로, 빠르게 움직일 때의 스템 하중을 받아 줍니다. gate 밸브와 globe 밸브의 값을 각각 적습니다.
- **사이징에서** — Thrust compensation base 판정에 씁니다.
    - 추력이 있는 직결 줄에서 스템 속도(Stroke length ÷ 작동시간)가 이 값 이상이면 Check "완충 베이스(TCB) 적용 확인 필요"입니다.
    - 줄의 Type이 Gate이면 gate 값, Globe이면 globe 값과 비교합니다. 둘 다 아니면 낮은 쪽 값과 비교합니다.
    - 조합을 제외하지 않습니다. 속도가 느리다고 OK를 표시하지도 않습니다.
    - Stroke length가 없는 줄은 확인하지 않습니다.
    - 예: Stroke length 200 mm를 20초에 움직이면 스템 속도는 600 mm/min입니다.
- **비어 있으면** — 비교하지 않습니다. 경고가 나오지 않으므로, 빠른 밸브에 완충 베이스가 필요한지 화면에서는 알 수 없습니다.
- **문의할 것** — NOAH 기술: 추천 속도가 "이 속도 이상이면 적용한다"는 뜻이 맞는지(현재는 그렇게 해석합니다), gate · globe가 아닌 밸브는 어느 값을 적용하는지.

### ActuatorSizes

크기 하나가 한 행입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 (예: MA01) | 모델 · 토크표 · 가격 행이 이 이름을 참조합니다 | 키. 비울 수 없습니다 |
| `range` | 계열. `ActuatorRanges`에 있는 이름 | 계열 값(전원 · 방폭 …)을 그 계열 행에서 찾습니다 | 오류. [Match]를 실행할 수 없습니다 |
| `weight_kg` | 무게 (kg) | Weight (Actuator · Total) | Weight가 빈 칸으로 표시됩니다 |
| `hw_side_ratio` | 사이드 핸드휠 비 (:1). 사이드 핸드휠이 없으면 `N/A` | 그 크기에서 선택할 수 있는 핸드휠 · Handwheel ratio | 핸드휠은 있는 것으로 처리하며, Ratio만 빈 칸으로 표시됩니다 |
| `hw_side_diameter_mm` | 사이드 핸드휠 지름 (mm) | 현재 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `hw_top_ratio` | 탑 핸드휠 비 (:1). 탑 핸드휠이 없으면 `N/A` | 그 크기에서 선택할 수 있는 핸드휠 · Handwheel ratio | 핸드휠은 있는 것으로 처리하며, Ratio만 빈 칸으로 표시됩니다 |
| `hw_top_diameter_mm` | 탑 핸드휠 지름 (mm) | 현재 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |

#### `range` — 이 크기가 속한 계열

- **의미** — `ActuatorRanges`에 적힌 계열 이름입니다(예: MA). 글자 그대로 적습니다.
- **사이징에서** — 이 크기의 계열 값(전원 · 방폭 · starts/h · 모듈레이팅 비율 …)을 그 계열 행에서 찾습니다. 줄의 Actuator ranges에서 선택한 계열의 크기만 후보가 됩니다.
- **비어 있으면** — 비어 있거나 `ActuatorRanges`에 없는 이름이면 오류이고, [Match]를 실행할 수 없습니다.
- **문의할 것** — 없음.

#### `weight_kg` — 액추에이터 무게 (kg)

- **의미** — 그 크기 액추에이터의 무게입니다. 크기당 값 하나를 적습니다.
- **사이징에서** — 판정에는 쓰지 않습니다. 결과 · 데이터시트의 Weight(Actuator)에 표시됩니다. 기어 조합에서는 기어 무게(`Gearboxes.weight_kg`)와 더해 Total이 됩니다.
- **비어 있으면** — Weight가 빈 칸으로 표시됩니다. 기어 조합은 한쪽 무게만 비어 있어도 Total이 빈 칸으로 표시됩니다.
- **문의할 것** — NOAH 기술: 크기별 무게. 모터 kW나 베이스에 따라 달라지는지도 확인합니다. 현재 열은 크기당 값 하나입니다.

#### `hw_side_ratio` · `hw_top_ratio` — 핸드휠 비 (:1)

- **의미** — 핸드휠을 몇 바퀴 돌리면 출력축이 한 바퀴 도는지 나타냅니다. 사이드 핸드휠과 탑 핸드휠의 값을 각각 적습니다. 그 크기에 없는 핸드휠은 `N/A`로 적습니다(빈 칸과 다릅니다).
- **사이징에서** — 판정에는 쓰지 않습니다.
    - `N/A`가 아닌 핸드휠이 그 크기에서 선택할 수 있는 핸드휠이 됩니다(Product options의 Actuator handwheel).
    - 비는 결과 · 데이터시트의 Handwheel Ratio에 표시됩니다.
- **비어 있으면** — 핸드휠은 있는 것으로 처리하며, Ratio만 빈 칸으로 표시됩니다. 없는 핸드휠을 빈 칸으로 두면 선택할 수 있는 핸드휠로 표시됩니다.
- **문의할 것** — NOAH 기술: 크기별로 탑 · 사이드 핸드휠이 있는지와 각각의 비.

### Actuators

모델 한 행은 크기 하나와 출력 플랜지 하나로 정해집니다. 플랜지가 2종인 크기는 행도 2개입니다. 베이스 2종(Thrust · Key)의 값을 적습니다.

- Thrust 베이스는 나사 스템을 받아 추력을 지지합니다.
- Key 베이스(non-thrust)는 보어와 키로 축을 돌립니다.
- **기어 조합은 항상 Key 베이스로 기어 입력축을 돌립니다.**

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기. `ActuatorSizes`에 있는 이름 | 그 크기의 모델 | 키. 없는 크기를 참조하면 오류 |
| **`flange`** | 출력 플랜지 (ISO 5210, 예: F10) | 직결의 Flange name · Adaption(줄의 Flange와 비교) · Flange rating · 기어 입력 플랜지 목록과의 비교 · Matching result와 Item name(크기 뒤) | 키. `Flanges`에 없는 이름이면 경고 |
| `thrust_max_kn` | Thrust 베이스 최대 추력 (kN) | Low thrust · Resultant thrust · Rated Thrust (직결) | 추력이 있는 직결 줄이 Not evaluable |
| `thrust_stem_max_mm` | Thrust 베이스 스템 최대 (mm). Thrust 베이스가 없는 크기는 `N/A` | Coupling dimension (직결 thrust) · Couplings Max dim | Check "최대 치수 미확인" |
| `thrust_stem_min_mm` | Thrust 베이스 스템 최소 (mm). 하한이 없으면 `0` | Coupling dimension (직결 thrust) | Check "최소 치수 미확인" |
| `key_bore_max_mm` | Key 베이스 보어 최대 (mm). Key 베이스가 없는 크기는 `N/A` | Coupling dimension (직결 non-thrust) · Adaption(기어 입력축과 비교) | Check |
| `key_bore_min_mm` | Key 베이스 보어 최소 (mm). 하한이 없으면 `0` | Coupling dimension (직결 non-thrust) · Adaption(기어 입력축과 비교) | Check. 모든 기어 조합의 Adaption이 Check로 남습니다 |

#### `flange` — 출력 플랜지 (ISO 5210)

- **의미** — 그 모델을 밸브(또는 기어)에 장착하는 플랜지의 이름입니다(예: F10). `Flanges`에 적힌 이름을 글자 그대로 적습니다. 한 크기가 플랜지 2종으로 제작되면 행도 2개입니다.
- **사이징에서** — 5곳에 씁니다.
    - **Adaption (직결)** — 직결 줄에 Flange를 적었으면 이 값과 같은지 확인합니다. 다르면 Fail입니다. Adaption allowed나 Match torque only를 켠 줄은 Check입니다.
    - **Adaption (기어 조합)** — 이 값이 기어의 입력 플랜지 목록(`Gearboxes.input_flanges`)에 있어야 장착 가능한 조합입니다. 없으면 후보에서 제외됩니다.
    - **Flange name** — 직결 결과의 Flange name에 표시됩니다.
    - **Flange rating** — 직결 줄에서 이 플랜지의 규격 한도(`Flanges.max_torque_nm` · `max_thrust_kn`)를 조합의 정격 토크 · Resultant thrust와 비교합니다. 줄에 다른 Flange를 적었으면 밸브 쪽 한도도 비교합니다.
    - **이름** — Matching result와 Item name에서 크기 뒤에 표시됩니다(`MA03 F16 3.7kW 56rpm` · `MA03/F16/3.7kW/56RPM/ON-OFF`).
- **비어 있으면** — 키이므로 비울 수 없습니다. 모델 행이 없는 크기는 토크표와 가격이 있어도 후보가 되지 않습니다.
- **문의할 것** — NOAH 기술: 크기별 출력 플랜지(2종 이상이면 모두).

#### `thrust_max_kn` — Thrust 베이스 최대 추력 (kN)

- **의미** — 나사 스템을 받는 Thrust 베이스가 견디는 축 방향 힘(추력)의 한도입니다. 현재 값은 NOAH MA 카탈로그 베이스 표(p.8)의 "최대 추력"입니다. 같은 표의 "최대토크"는 옛 정보로 확인되어 2026-12-15에 마스터에서 삭제했습니다. 이 추력 값이 맞는지는 아직 확인하지 못했습니다.
- **사이징에서** — 직결의 추력 한도입니다. 기어 조합에서는 쓰지 않습니다(추력은 기어가 받습니다).
    - **Low thrust** — 추력이 있는 직결 줄에서 `요구 추력 ≤ 이 값`인지 확인합니다. 부족하면 Fail입니다("베이스 125 < 132.0 kN"). 요구 추력은 줄의 밸브 추력에 안전율을 반영한 값입니다.
    - **Resultant thrust** — 토크 스위치를 정격까지 사용할 때의 추력(밸브 추력 × 정격 토크 ÷ 밸브 토크)이 이 값을 넘으면 Check "설정 토크를 낮춰야 함"입니다.
    - **결과 값** — Rated Thrust와 % Seating thrust를 이 값으로 계산합니다.
    - **플랜지 규격과의 관계** — 그 모델 플랜지의 규격 추력(`Flanges.max_thrust_kn`, ISO 5210)이 이 값보다 작아도 한도는 이 값입니다. 규격 추력은 Flange rating에서만 비교하며, 규격 값을 넘으면 Check로 알립니다. 예: F14 모델은 이 값 125 kN이 한도입니다. 요구 추력이 규격 값 100 kN을 넘으면 제외하지 않고 Check "밸브메이커에 밸브 플랜지 확인 필요"가 됩니다.
    - **추력 값이 없는 줄** — Coupling type을 thrust로 정했는데 추력 값이 없는 줄(밸브메이커가 추력을 주지 않은 경우)은 비교하지 않습니다. 대신 Check "Valve required thrust 없음 — 추력 비교하지 않음 (베이스 최대 … kN)"에 이 값을 표시합니다.
- **비어 있으면** — 추력을 적은 직결 줄에서 그 모델이 Not evaluable "베이스 최대 추력 빈 칸"이 되어 선택할 수 없습니다. 플랜지의 규격 추력으로 대신하지 않습니다.
- **문의할 것** — NOAH 기술: 크기 · 플랜지별 Thrust 베이스의 최대 허용 추력. 카탈로그 베이스 표의 값(67 · 125 · 160 · 265 · 395 · 670 · 1,050 kN)이 현재도 맞는 값인지.

#### `thrust_stem_max_mm` · `thrust_stem_min_mm` — Thrust 베이스에 맞는 스템 지름 (mm)

- **의미** — 나사 스템을 받는 Thrust 베이스에 끼울 수 있는 밸브 스템 지름의 최대와 최소입니다. 하한이 없으면 최소에 `0`을 적습니다.
- **사이징에서** — Coupling dimension 판정(직결 thrust)에 씁니다.
    - 추력이 있는 직결 줄에 Coupling dimension(스템 지름)을 적으면 `최소 ≤ 스템 ≤ 최대`인지 확인합니다.
    - 범위를 벗어나면 Fail이고 그 모델이 제외됩니다(Match torque only를 켠 줄은 Check).
    - 결과의 Couplings Max dim에 최대가 표시됩니다.
    - 스템 지름을 적지 않은 thrust 줄은 비교하지 않습니다. 대신 Check "Coupling dimension 없음 — 스템 지름 비교하지 않음 (… 최대 … mm)"에 최대를 표시합니다.
- **비어 있으면** — 한쪽 한도만 있어도 그 한도를 벗어나면 Fail입니다(Match torque only를 켠 줄은 Check). 한도를 벗어나지 않으면 빈 칸에 따라 Check "최대 치수 미확인" 또는 "최소 치수 미확인"입니다. 스템이 들어가는지 도면으로 별도 확인해야 합니다.
- **최대가 `N/A`이면** — 그 크기에 Thrust 베이스가 없다는 뜻입니다. Coupling이 thrust인 직결 줄에서 그 모델이 Fail "… THRUST 베이스 없음"입니다(Match torque only를 켠 줄은 Check). 스템 지름을 적지 않은 줄도 같습니다.
- **문의할 것** — NOAH 기술: 크기 · 플랜지별로 Thrust 베이스에 가공할 수 있는 스템 지름의 최대. 최소는 문의하지 않습니다. 스템 너트는 가공하지 않은 상태로 공급되어 스템에 맞춰 가공하므로 하한이 없습니다. 최소에는 `0`을 적습니다.

#### `key_bore_max_mm` · `key_bore_min_mm` — Key 베이스 보어 (mm)

- **의미** — 보어와 키로 축을 돌리는 Key 베이스(non-thrust)에 가공할 수 있는 축 구멍 지름의 최대와 최소입니다. 하한이 없으면 최소에 `0`을 적습니다.
- **사이징에서** — 2곳에 씁니다.
    - **Coupling dimension (직결 non-thrust)** — 추력이 없는 직결 줄에 Coupling dimension(축 지름)을 적으면 `최소 ≤ 축 ≤ 최대`인지 확인합니다. 범위를 벗어나면 Fail입니다(Match torque only를 켠 줄은 Check).
    - **Adaption (기어 조합)** — 기어 조합은 항상 Key 베이스로 기어 입력축을 돌립니다. 그래서 기어 입력축 최대 지름(`Gearboxes.input_shaft_max_mm`)을 이 범위와 비교합니다. 범위 이내이면 장착 가능한 조합입니다. 최소보다 작으면 후보에서 제외됩니다. 최대를 넘으면 더 가는 축으로 제작할 수 있는지 확인하라는 Check가 됩니다.
- **비어 있으면** — 직결 non-thrust 줄은 한쪽 한도만 있어도 그 한도를 벗어나면 Fail입니다(Match torque only를 켠 줄은 Check). 한도를 벗어나지 않으면 빈 칸에 따라 Check "최대 치수 미확인" 또는 "최소 치수 미확인"입니다. 기어 조합은 하나만 비어 있어도 그 모델의 모든 기어 조합이 Check "마스터 데이터에 없는 값: 베이스 보어 …"로 남습니다. 기어 쪽 값이 모두 채워져 있어도 OK가 되지 못합니다.
- **최대가 `N/A`이면** — 그 크기에 Key 베이스가 없다는 뜻입니다. 추력이 없는 직결 줄에서 그 모델이 Fail "… NON-THRUST 베이스 없음"입니다(Match torque only를 켠 줄은 Check). 축 지름을 적지 않은 줄도 같습니다. 기어를 장착할 수 없으므로 그 모델의 기어 조합은 모두 후보에서 제외됩니다.
- **문의할 것** — NOAH 기술: 크기 · 플랜지별 Key 베이스 보어의 최대. 최소는 문의하지 않습니다. 보어는 축이나 기어 입력축에 맞춰 가공하므로 하한이 없습니다. 최소에는 `0`을 적습니다.

### ActuatorSpeeds

토크표의 한 칸이 한 행입니다(크기 × 상 × kW × Hz × rpm).

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기. `ActuatorSizes`에 있는 이름 | 그 크기의 속도 행 | 키. 없는 크기를 참조하면 오류 |
| **`phase`** | 상 (3 · 1) | 줄의 Phase와 같은 행만 후보가 됩니다 | 키 |
| **`motor_kw`** | 모터 출력 (kW) | Matching result의 이름 · 가격 행(`ActuatorPrices`)을 찾는 키 | 키 |
| **`frequency_hz`** | 주파수 (50 · 60 Hz) | 줄의 Frequency와 같은 행만 후보가 됩니다 | 키 |
| **`rpm`** | 출력 회전수 (rpm) | Stroke time · Output RPM · Gearbox RPM | 키. 0 이하는 오류 |
| `max_torque_nm` | 최대 토크 (N·m) | Rated Torque · Low torque · MAST의 stall 토크 · 토크 스위치 설정 % | 그 조합이 Not evaluable |
| `rated_torque_nm` | 정격 토크 (N·m) | 현재 판정에 쓰지 않습니다 (점검: 정격 ≤ 최대) | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |

#### `size` · `phase` · `motor_kw` · `frequency_hz` — 토크표의 한 칸을 지정하는 값

- **의미** — 토크표의 그 칸이 어느 크기 · 상 · 모터 출력(kW) · 주파수에 해당하는지 나타냅니다. `rpm`과 함께 5개 열이 키입니다.
- **사이징에서** — 줄의 Phase · Frequency와 같은 행만 후보가 됩니다. 크기 · kW · rpm은 Matching result의 이름이 됩니다. 크기와 kW는 가격 행(`ActuatorPrices`)을 찾는 키입니다.
- **비어 있으면** — 키이므로 비울 수 없습니다. 줄의 상 · Hz에 맞는 행이 하나도 없는 계열은 후보가 없습니다. 이때 줄의 Warnings에 "마스터 데이터에 … 크기 · 속도 값이 없어 이 계열은 후보 없음"이 표시됩니다.
- **문의할 것** — NOAH 기술: 토크표에 있는 크기 × 상 × kW × Hz의 모든 칸. 50 Hz와 60 Hz는 행을 별도로 적습니다.

#### `rpm` — 출력 회전수 (rpm)

- **의미** — 그 모터와 주파수에서 액추에이터 출력축이 회전하는 속도입니다.
- **사이징에서** — 작동시간을 결정합니다(Stroke time).
    - 작동시간 = 액추에이터 회전수 ÷ rpm × 60초.
    - 액추에이터 회전수는 직결이면 밸브 Turns, 베벨기어 조합이면 Turns × 기어비, 웜기어 조합이면 기어비 ÷ 4입니다.
    - 이 시간이 요구 시간의 허용 범위(Time tolerance − % … + %)를 벗어나면 Fail입니다(Match torque only를 켠 줄은 Check).
    - 예: Turns 30인 밸브를 60 rpm 직결로 돌리면 30초입니다.
    - 결과의 Output RPM · Linear speed와, 기어 최대 입력 회전수와의 비교(Gearbox RPM)에도 씁니다.
- **비어 있으면** — 키이므로 비울 수 없습니다. 0 이하는 오류입니다.
- **문의할 것** — NOAH 기술: 토크표의 kW · Hz별 출력 rpm.

#### `max_torque_nm` — 최대 토크 (N·m)

- **의미** — 토크표의 그 칸(크기 · 모터 · 속도)에 적힌 최대 토크입니다. 사이징에서는 이 값을 그 액추에이터가 낼 수 있는 토크로 간주합니다.
- **사이징에서** — 사이징의 중심이 되는 값입니다.
    - **Low torque** — 액추에이터 토크 = 이 값입니다(직결에서는 이 값이 정격입니다). `요구 토크 ≤ 정격 토크`인지 확인하고, 부족하면 Fail입니다. 요구 토크는 줄의 밸브 토크에 안전율을 반영한 값입니다. 기어 조합의 정격은 이 토크에 기어 MA를 곱한 값입니다.
    - **결과 값** — % Seating torque(정격 ÷ 밸브 토크 × 100), 모듈레이팅 정격, 토크 스위치 설정 %(필요한 액추에이터 토크 ÷ 이 값 × 100)를 이 값으로 계산합니다.
    - **MAST** — MAST와 비교하는 stall 토크도 이 값으로 계산합니다.
    - **베이스 표의 "최대토크"** — 카탈로그 베이스 표(p.8)의 "최대토크"는 옛 정보이므로 쓰지 않습니다(NOAH 확인 2026-12-15). 그 값으로 토크를 제한하지 않습니다.
- **비어 있으면** — 그 칸의 조합은 Not evaluable "최대 토크 빈 칸"이 되어 선택할 수 없습니다.
- **문의할 것** — NOAH 기술: 토크표 칸별 최대 토크. 토크 스위치의 설정 눈금(%)이 이 값을 100 %로 하는지도 확인합니다. 현재는 그렇게 가정하고 설정 %를 표시만 합니다(판정에는 쓰지 않습니다).

### GearboxRanges

기어 계열 하나가 한 행입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`series`** | 기어 계열 (예: SBWG) | 줄의 Gearbox ranges에서 선택하는 이름. 기어 행이 이 이름을 참조합니다 | 키. 비울 수 없습니다 |
| `maker` | 제조사 | 참고용 | 집계하지 않습니다 |
| `gear_type` | 종류 (worm = part-turn 밸브, bevel = multi-turn 밸브) | 어느 밸브의 후보가 되는지와 계산 방식(입력 회전수 · 추력 · 스템)을 정합니다 | 그 계열의 기어는 후보가 되지 않습니다 (경고) |
| `input_type` | 입력 형식 | 참고용 | 집계하지 않습니다 |
| `ip` | 외함 등급 | 현재 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `exp` | 방폭 사양 제작 가능 여부 (Y · N). `N/A`는 적지 않습니다 | Enclosure (기어 조합) | Explosionproof 줄의 기어 조합이 Check |
| `description` | 설명 | 참고용 | 집계하지 않습니다 |

#### `gear_type` — 기어의 종류 (worm · bevel)

- **의미** — 그 계열이 웜기어인지 베벨기어인지 나타냅니다. 하나만 적습니다.
- **사이징에서** — 그 계열의 계산 방식 전체를 정합니다.
    - **worm** — part-turn 밸브의 후보입니다. 액추에이터 회전수 = 기어비 ÷ 4(90° 회전)이고, 밸브 추력을 받지 않습니다. 조합의 작동시간이 5초보다 짧으면 Fail입니다(Match torque only를 켠 줄은 Check).
    - **bevel** — multi-turn 밸브의 후보입니다. 액추에이터 회전수 = Turns × 기어비이고, 밸브 추력을 기어가 받습니다(`Gearboxes.max_thrust_kn`).
    - 밸브 치수를 비교하는 열(`Gearboxes.bore_max_mm` · `stem_max_mm`)도 종류에 따라 달라집니다.
- **비어 있으면** — 그 계열의 기어는 후보가 되지 않습니다(점검 경고).
- **문의할 것** — 없음. 기어 계열의 종류는 카탈로그에서 바로 확인할 수 있습니다.

#### `exp` — 기어의 방폭 사양 제작 가능 여부 (Y · N)

- **의미** — 그 기어 계열을 방폭 사양의 줄에 쓸 수 있는지 나타냅니다. `Y` 또는 `N`을 적습니다.
- **사이징에서** — Enclosure 판정(기어 조합)에 씁니다. Enclosure type이 Explosionproof인 줄의 기어 조합에서 액추에이터와 별도로 확인합니다.
    - `Y`이면 OK입니다.
    - `N`이면 Fail이고, 그 계열의 기어가 포함된 조합이 모두 제외됩니다.
- **비어 있으면** — Explosionproof 줄의 기어 조합이 모두 Check "방폭 미확인"입니다. 액추에이터가 `Y`여도 OK가 되지 않습니다.
- **`N/A`는 적지 않습니다** — 쓸 수 없으면 `N`을 적습니다. `N/A`를 적으면 오류 "N/A 불가 (허용: Y, N)"로 [Match]가 막힙니다.
- **문의할 것** — 삼보: 계열별로 방폭 사양에 쓸 수 있게 제작되는지.

### Gearboxes

기어 한 종이 한 행입니다. 그 종류에 없는 값은 `N/A`로 적습니다(웜기어의 `max_thrust_kn` · `stem_max_mm`, 베벨기어의 `bore_extended_max_mm`).

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`gearbox`** | 기어박스 품명 | Matching result · Item name. 기어 가격 행이 이 이름을 참조합니다 | 키. 비울 수 없습니다 |
| `series` | 기어 계열. `GearboxRanges`에 있는 이름 | 종류와 방폭 값을 그 계열 행에서 찾습니다 | 오류. [Match]를 실행할 수 없습니다 |
| `ratio` | 기어비 (:1) | Stroke time(입력 회전수) · Output RPM · Gearbox Ratio | 그 기어의 조합이 Not evaluable |
| `mech_advantage` | 기계적 이득 (MA) | Rated Torque · Low torque · Gearbox · MAST | 그 기어의 조합이 Not evaluable |
| `max_input_torque_nm` | 최대 입력 토크 (N·m) | Gearbox · Rated Torque의 입력 한도 | Check "최대 입력 토크 미확인" |
| `max_output_torque_nm` | 최대 출력 토크 (N·m) | Rated Torque의 상한 · Gearbox Torque | 그 기어의 조합이 Not evaluable |
| `max_thrust_kn` | 최대 추력 (kN). 베벨기어의 값이며 웜기어는 `N/A` | Low thrust · Resultant thrust · Rated Thrust | 추력이 있는 줄의 베벨기어 조합이 Not evaluable |
| `max_input_rpm` | 최대 입력 회전수 (rpm) | Gearbox RPM | 비교하지 않습니다 |
| `input_flanges` | 입력 플랜지 (ISO 5210). 장착 가능한 것 모두. 여러 개면 세로줄로 구분 | Adaption. 액추에이터 모델의 출력 플랜지가 이 목록에 있어야 장착됩니다 | 그 기어의 조합이 Check |
| `input_shaft_max_mm` | 입력축 최대 지름 (mm). 카탈로그의 Max. ΦD | Adaption. Key 베이스 보어의 최소–최대와 비교합니다 | 그 기어의 조합이 Check |
| `output_flanges` | 출력 플랜지. 여러 개면 세로줄로 구분 | Adaption(줄의 Flange와 비교) · Flange name · 조합의 플랜지 결정(Flange rating · Product options의 Flange) · Matching result와 Item name(기어 뒤) | 출력 플랜지 미확인은 Check입니다. 줄에 Flange를 적었으면 Adaption, 비웠으면 Flange rating에서 알립니다 |
| `bore_max_mm` | 키 보어 최대 (mm). 웜기어는 일반 부시의 보어, 베벨기어는 KEY 형. 키 보어가 없는 기어는 `N/A` | Coupling dimension (웜 · 베벨 non-thrust) · Couplings Max dim | 치수를 적은 줄이 Check |
| `bore_extended_max_mm` | 연장형 부시의 키 보어 최대 (mm). 웜기어의 값이며, 연장형이 기본이 아닌 웜기어와 베벨기어는 `N/A` | Coupling dimension (웜) | 치수를 적은 줄이 Check |
| `stem_max_mm` | TW 나사 스템 최대 (mm). 베벨기어의 값이며 웜기어와 나사 스템 출력이 없는 베벨기어는 `N/A` | Coupling dimension (베벨 thrust) · Couplings Max dim | 치수를 적은 줄이 Check |
| `weight_kg` | 무게 (kg) | Weight (Gearbox · Total) | Weight가 빈 칸으로 표시됩니다 |

#### `gearbox` · `series` — 기어 품명과 계열

- **의미** — `gearbox`는 기어 한 종의 품명(키)입니다. `series`는 그 기어가 속한 계열이며, `GearboxRanges`에 적힌 이름을 글자 그대로 적습니다.
- **사이징에서** — 품명과 계열을 각각 다음과 같이 씁니다.
    - 품명은 Matching result와 Item name에 표시되고, 가격 행(`GearboxPrices`)을 찾는 키입니다.
    - 계열은 종류(웜 · 베벨)와 방폭 값을 찾는 데 씁니다. 결과의 Range name에도 표시됩니다.
    - 줄의 Gearbox ranges에서 선택한 계열의 기어만 후보가 됩니다.
- **비어 있으면** — 품명은 키이므로 비울 수 없습니다. 계열이 비어 있거나 `GearboxRanges`에 없는 이름이면 오류이고, [Match]를 실행할 수 없습니다.
- **문의할 것** — 없음. 품명은 카탈로그 · 가격표와 같은 글자로 적습니다.

#### `ratio` — 기어비 (:1)

- **의미** — 기어 입력축이 몇 바퀴 돌 때 출력축이 한 바퀴 도는지 나타냅니다.
- **사이징에서** — 액추에이터가 돌아야 하는 회전수와 작동시간을 정합니다(Stroke time).
    - 베벨기어: 액추에이터 회전수 = 밸브 Turns × 기어비.
    - 웜기어: 액추에이터 회전수 = 기어비 ÷ 4(90° 회전).
    - 작동시간 = 그 회전수 ÷ rpm × 60초.
    - 예: 기어비 40인 웜기어를 24 rpm 액추에이터로 돌리면 10회전 ÷ 24 × 60 = 25초입니다.
    - 결과의 Output RPM(베벨기어: rpm ÷ 기어비)과 Gearbox Ratio, 그리고 Limited turns에도 씁니다.
    - 토크 계산에는 쓰지 않습니다. 토크는 `mech_advantage`로 계산합니다.
- **비어 있으면** — 그 기어가 포함된 조합은 Not evaluable "… 빈 칸"이 되어 선택할 수 없습니다.
- **문의할 것** — 삼보: 품명별 기어비.

#### `mech_advantage` — 기계적 이득 (MA)

- **의미** — 기어에 입력한 토크가 출력에서 몇 배가 되는지 나타냅니다(출력 토크 ÷ 입력 토크). 기어비와는 다른 값입니다. 효율이 반영되어 있어 보통 기어비보다 작습니다.
- **사이징에서** — 토크 계산에 곱하는 값입니다.
    - **Rated Torque · Low torque** — 밸브 쪽 정격 토크 = (액추에이터 토크와 기어 최대 입력 중 작은 값) × MA입니다. 단, 기어 최대 출력이 상한입니다.
    - **Gearbox** — 기어에 필요한 입력 토크 = 요구 토크 ÷ MA입니다. 이 값을 기어 최대 입력과 비교합니다.
    - 예: 요구 토크 1,000 N·m에 MA 10이면 액추에이터는 100 N·m를 내야 합니다.
    - 토크 스위치 설정과 MAST의 stall 토크에도 곱합니다.
- **비어 있으면** — 그 기어가 포함된 조합은 Not evaluable "… 빈 칸"이 되어 선택할 수 없습니다.
- **문의할 것** — 삼보: 품명별 기계적 이득(MA). 기어비가 아니라, 토크가 몇 배로 커지는지를 나타내는 값입니다.

#### `max_input_torque_nm` — 기어 최대 입력 토크 (N·m)

- **의미** — 기어 입력축에 가할 수 있는 토크의 한도입니다.
- **사이징에서** — Gearbox 판정에서 2가지를 확인합니다.
    - 기어에 필요한 입력 토크(요구 토크 ÷ MA)가 이 값을 넘으면 Fail입니다.
    - 액추에이터 토크가 이 값보다 크면, 정격 토크는 이 값까지만 입력한 것으로 계산하고 Check "토크 스위치를 최대 입력 이하로 설정"을 남깁니다. 액추에이터가 기어의 한도보다 큰 토크를 낼 수 있다는 알림입니다.
- **비어 있으면** — 그 기어의 모든 조합이 Check "최대 입력 토크 미확인"입니다. 이때는 액추에이터 토크를 그대로 입력하는 것으로 계산합니다.
- **문의할 것** — 삼보: 품명별 최대 허용 입력 토크.

#### `max_output_torque_nm` — 기어 최대 출력 토크 (N·m)

- **의미** — 기어가 밸브 쪽으로 낼 수 있는 토크의 한도입니다.
- **사이징에서** — 밸브 쪽 정격 토크의 상한입니다(Rated Torque · Low torque).
    - 액추에이터 토크 × MA가 이 값보다 커도 정격은 이 값입니다.
    - 예: 액추에이터 150 N·m × MA 10 = 1,500 N·m라도 최대 출력이 1,200 N·m이면 정격은 1,200 N·m입니다.
    - 결과의 Gearbox Torque에 표시됩니다.
- **비어 있으면** — 그 기어가 포함된 조합은 Not evaluable "… 빈 칸"이 되어 선택할 수 없습니다.
- **문의할 것** — 삼보: 품명별 최대 출력 토크.

#### `max_thrust_kn` — 기어 최대 추력 (kN)

- **의미** — 베벨기어가 받는 밸브 스템 추력의 한도입니다. 웜기어는 추력을 받지 않으므로 `N/A`를 적습니다.
- **사이징에서** — 베벨기어 조합에서는 밸브 추력을 액추에이터 베이스가 아니라 기어가 받습니다.
    - **Low thrust** — 추력이 있는 줄에서 `요구 추력 ≤ 이 값`인지 확인합니다. 부족하면 Fail입니다. 토크에 여유가 있어도 그 기어는 제외됩니다.
    - **Resultant thrust** — 토크 스위치를 정격까지 사용할 때의 추력(밸브 추력 × 정격 토크 ÷ 밸브 토크)이 이 값을 넘으면 Check "설정 토크를 낮춰야 함"입니다.
    - **결과 값** — Rated Thrust와 Gearbox Thrust에 표시됩니다.
    - **추력 값이 없는 줄** — Coupling type을 thrust로 정했는데 추력 값이 없는 줄은 비교하지 않고, Check 사유에 이 값을 표시합니다.
- **비어 있으면** — 추력을 적은 줄에서 그 베벨기어의 조합이 Not evaluable "… 최대 추력 빈 칸"이 되어 선택할 수 없습니다.
- **문의할 것** — 삼보: 베벨기어 품명별 최대 허용 추력.

#### `max_input_rpm` — 기어 최대 입력 회전수 (rpm)

- **의미** — 기어 입력축을 돌릴 수 있는 속도의 한도입니다.
- **사이징에서** — Gearbox RPM 판정에 씁니다. 액추에이터 rpm이 이 값을 넘으면 Check입니다. 조합을 제외하지는 않습니다.
- **비어 있으면** — 비교하지 않습니다. 경고가 나오지 않으므로, 빠른 액추에이터를 장착한 조합이 기어의 한도를 넘는지 화면에서는 알 수 없습니다.
- **문의할 것** — 삼보: 품명별 최대 허용 입력 회전수.

#### `input_flanges` · `input_shaft_max_mm` — 기어의 입력 쪽 (액추에이터 장착부)

- **의미** — 두 열의 의미는 다음과 같습니다.
    - `input_flanges`에는 액추에이터를 장착할 수 있는 기어 입력 플랜지(ISO 5210)의 이름을 모두 적습니다. F10 · F14 · F16 · F25 · F30 · F35 · F40 중 장착 가능한 것을 적습니다(Support Type은 F30까지).
    - `input_shaft_max_mm`은 기어 입력축으로 제작할 수 있는 가장 굵은 지름입니다(카탈로그의 Max. ΦD).
    - 삼보 카탈로그의 M·O·V Type Selection Chart(2026년판 p.36, 2020년판 p.20)가 이 형식으로 적혀 있으므로 그대로 옮겨 적습니다(예: `F10|F14|F16|F25|F30|F35|F40`, `35`).
- **사이징에서** — 그 기어에 그 액추에이터를 장착할 수 있는지 확인합니다(Adaption).
    - **플랜지** — 액추에이터 모델의 출력 플랜지(`Actuators.flange`)가 이 목록에 없으면 그 조합은 후보에서 제외됩니다.
    - **입력축** — 입력축 최대 지름을 Key 베이스 보어(`Actuators.key_bore_min_mm` · `key_bore_max_mm`)와 비교합니다. 보어는 축에 맞춰 가공하므로, 최대 지름이 보어 최대 이내이면 장착 가능한 조합(OK)입니다.
    - **보어 최대보다 굵은 경우** — 기어가 더 가는 축으로 제작되어야 장착됩니다. 카탈로그에는 최대만 있으므로 Check "축을 … 이하로 제작할 수 있는지 확인 필요"로 남기고, 후보에서 제외하지 않습니다.
    - **보어 최소보다 가는 경우** — 가장 굵은 축도 보어 최소에 미치지 못하면 후보에서 제외됩니다.
- **비어 있으면** — 하나라도 비어 있으면 그 기어의 모든 조합이 Check "마스터 데이터에 없는 값: 기어 입력 플랜지 · 입력축"으로 남습니다. 장착할 수 없는 조합이 제외되지 않아 Matched와 Alternatives가 길어지고, 장착 여부를 사람이 도면으로 확인해야 합니다.
- **문의할 것** — 삼보: 카탈로그의 이 표에 없는 기어의 입력 플랜지와 입력축 최대 지름. 입력축을 Max. ΦD보다 가늘게 제작해 주는지도 확인합니다. 가늘게 제작할 수 있다면 보어가 작은 액추에이터에도 장착할 수 있어 위의 Check가 해소됩니다.

#### `output_flanges` — 기어 출력 플랜지

- **의미** — 기어를 밸브에 장착하는 플랜지의 이름입니다. 여러 종으로 제작되면 세로줄로 구분해 모두 적습니다(`F14|F16`). 여기에 적은 이름은 모델의 `flange`와 함께, 줄과 Batch settings의 Flange 칸에서 선택할 수 있는 이름이 됩니다.
- **사이징에서** — 줄에 Flange를 적었는지에 따라 다르게 씁니다.
    - **Flange를 적은 줄 (Adaption)** — 그 플랜지가 이 목록에 있는지 확인합니다. 없으면 Fail입니다. Adaption allowed를 켠 줄은 Check "어댑터 필요"이고, Match torque only를 켠 줄도 Check입니다.
    - **Flange를 적지 않은 줄** — 이 목록의 플랜지마다 규격 한도를 조합의 정격 토크 · Resultant thrust와 비교해 조합의 플랜지 하나를 정합니다. 정격이 한도 이내인 플랜지 중 가장 작은 것이 기본입니다. Product options의 Flange에서 이 목록의 다른 플랜지로 바꿀 수 있습니다.
    - **결과 표시** — 선택된 기어 출력 플랜지는 Flange name에 표시됩니다. 밸브와 기어의 플랜지가 다르면 두 한도를 Flange rating 한 줄에 표시합니다. Matching result와 Item name에서는 기어 뒤에 표시됩니다(`… / SB-V55M F40`).
- **비어 있으면** — 기어 출력 플랜지 이름이 없으면 Check "출력 플랜지 미확인"입니다. 줄에 Flange를 적었으면 Adaption에서 알리고, Flange rating은 밸브 쪽 한도를 비교합니다. 줄의 Flange도 비었으면 Flange rating에서 알립니다. 품명에 출력 플랜지 이름을 임의로 붙이지 않습니다. `N/A`는 출력 플랜지가 없는 경우입니다.
- **문의할 것** — 삼보: 품명별 밸브 쪽 플랜지(선택할 수 있는 것 모두).

#### `bore_max_mm` · `stem_max_mm` — 기어에 맞는 밸브 축 · 스템 (mm)

- **의미** — `bore_max_mm`은 키로 돌리는 축 구멍의 최대 지름입니다(웜기어는 일반 부시의 보어, 베벨기어는 KEY 형). `stem_max_mm`은 베벨기어가 받는 나사 스템(TW 형)의 최대 지름이며, 웜기어는 `N/A`입니다.
- **사이징에서** — Coupling dimension 판정(기어 조합)에 씁니다.
    - 줄에 Coupling dimension을 적으면 `밸브 치수 ≤ 이 값`인지 확인합니다. 넘으면 Fail입니다(Match torque only를 켠 줄은 Check).
    - 추력이 있는 줄의 베벨기어는 `stem_max_mm`과 비교합니다. 웜기어와, 추력이 없는 줄의 베벨기어는 `bore_max_mm`과 비교합니다.
    - 결과의 Couplings Max dim에 표시됩니다.
    - Coupling이 thrust인 베벨기어 줄에 스템 지름이 없으면 비교하지 않고, Check 사유에 `stem_max_mm` 값을 표시합니다.
- **비어 있으면** — 치수를 적은 줄에서 그 기어의 조합이 Check "… 미확인"입니다. 밸브 축 · 스템이 들어가는지 도면으로 별도 확인해야 합니다.
- **`N/A`이면** — 그 기어에 그 출력이 없다는 뜻입니다. `stem_max_mm`이 `N/A`인 베벨기어는 Coupling이 thrust인 줄에서 Fail "… 나사 스템 출력 없음"입니다. `bore_max_mm`이 `N/A`인 기어는 추력이 없는 줄에서 Fail "… 키 보어 없음"입니다. 치수를 적지 않은 줄도 같습니다(Match torque only를 켠 줄은 Check). 웜기어의 `stem_max_mm`은 판정에 쓰지 않으므로 `N/A`로 두면 됩니다.
- **문의할 것** — 삼보: 품명별 최대 보어(키)와, 베벨기어는 나사 스템(TW)의 최대 지름.

#### `bore_extended_max_mm` — 웜기어의 연장형 부시에 맞는 밸브 축 (mm)

- **의미** — 연장형 부시는 기어 바닥까지 길게 만든 부시입니다. 이 열에는 그 부시에 맞는 가장 굵은 밸브 축 지름(키)을 적습니다.
    - 부시를 BLANK로 발주하면 삼보는 연장형 부시를 넣어 출하합니다(삼보 공지 2026-12-23, 2027년부터 본격 적용). SBWG-BF와 SBWG-0은 제외됩니다.
    - 연장형 부시에 맞는 축은 일반 부시보다 가늡니다. 그래서 일반 부시의 한도(`bore_max_mm`)와 따로 적습니다.
- **사이징에서** — Coupling dimension 판정(웜기어 조합)에 씁니다. 줄에 Coupling dimension을 적으면 밸브 축을 두 한도와 비교합니다.
    - 밸브 축이 이 값 이내이면 OK입니다.
    - 이 값보다 굵고 `bore_max_mm` 이내이면 Check "… 일반 부시로 발주 필요"입니다. 조합은 선택할 수 있습니다. 기어를 발주할 때 일반 부시로 주문해야 합니다.
    - `bore_max_mm`보다 굵으면 Fail입니다(Match torque only를 켠 줄은 Check).
    - 예: 일반 부시 75 mm, 연장형 부시 65 mm인 기어에 70 mm 축을 연결하는 줄은 Check입니다.
    - Coupling dimension을 적지 않은 줄은 비교하지 않습니다. 경고도 나오지 않습니다.
    - 두 한도는 키 축의 값입니다. 사각 축에 맞는 치수는 더 작으므로 삼보 자료에서 별도로 확인해야 합니다.
    - 결과의 Couplings Max dim에는 일반 부시의 한도(`bore_max_mm`)가 표시됩니다.
- **비어 있으면** — 치수를 적은 줄에서 그 기어의 조합이 Check "… 연장형 부시 보어 최대 미확인"입니다. 축이 연장형 부시에 맞는지 삼보에 확인해야 합니다.
- **`N/A`이면** — 연장형 부시가 기본이 아닌 기어라는 뜻입니다. 이 한도는 비교하지 않고 `bore_max_mm`만 비교합니다.
- **문의할 것** — 삼보: 품명별 연장형 부시의 최대 축 지름(키).

#### `weight_kg` — 기어 무게 (kg)

- **의미** — 그 기어 한 종의 무게입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. 결과 · 데이터시트의 Weight(Gearbox)에 표시되고, 액추에이터 무게(`ActuatorSizes.weight_kg`)와 더해 Total이 됩니다.
- **비어 있으면** — Weight(Gearbox)와 Total이 빈 칸으로 표시됩니다.
- **문의할 것** — 삼보: 품명별 무게.

### Flanges

플랜지 이름의 기준표이자, 규격이 그 이름에 정한 한도의 표입니다. 모델 · 기어 행에 적는 플랜지 이름은 여기에 있어야 합니다(없으면 경고).

- 행은 규격의 표 그대로입니다. multi-turn용 ISO 5210이 12행(F05–F60), part-turn용 ISO 5211이 16행(F03–F100)입니다.
- 같은 이름이라도 한도는 규격마다 다릅니다. 예: F10은 ISO 5210에서 100 N·m · 40 kN입니다. ISO 5211에서는 500 N·m이고, 추력은 정해져 있지 않아 `N/A`입니다.
- 최대 토크 · 추력 · P.C.D · 볼트는 규격의 값이므로 제조사에 문의하지 않습니다. 두 규격의 표에 없는 이름(현재는 F20)만 그 이름을 쓴 제조사에 문의합니다.
- ISO 5211 행의 P.C.D · 볼트는 F07–F16만 적혀 있습니다. 나머지 11행은 규격의 치수 표를 보고 채웁니다(판정에는 쓰지 않습니다).

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`standard`** | 규격 (ISO5210 · ISO5211) | 키 | 키. 비울 수 없습니다 |
| **`flange`** | 플랜지 이름 (예: F10) | `Actuators.flange` · `Gearboxes.input_flanges` · `output_flanges`가 참조하는 이름 | 키. 비울 수 없습니다 |
| `max_torque_nm` | 규격이 정한 최대 토크 (N·m) | Flange rating. 조합의 정격 토크와 비교합니다 | 그 플랜지는 Flange rating이 Check입니다 ("토크 한도 미확인") |
| `max_thrust_kn` | 규격이 정한 최대 추력 (kN). ISO 5211은 `N/A` | Flange rating. 추력이 있는 Multi-turn 줄의 Resultant thrust와 비교합니다 | 추력이 있는 Multi-turn 줄에서 그 플랜지는 Flange rating이 Check입니다 ("추력 한도 미확인") |
| `pcd_mm` | P.C.D (mm) | 현재 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다. Blank cells의 `Not read`로 집계됩니다 |
| `bolts` | 볼트 (예: 4-M10) | 참고용 | 집계하지 않습니다 |

#### `max_torque_nm` · `max_thrust_kn` — 규격이 정한 플랜지의 한도 (N·m · kN)

- **의미** — 그 이름의 플랜지로 전달할 수 있다고 규격이 정한 최대 토크와 최대 추력입니다. 같은 이름이라도 규격마다 다릅니다. multi-turn용(ISO5210)은 토크와 추력을 정하고, part-turn용(ISO5211)은 토크만 정합니다(추력은 `N/A`).
- **사이징에서** — Flange rating 판정에 씁니다. 조합의 밸브 쪽 플랜지에 대한 한도입니다.
    - **비교하는 값** — 정격 토크를 최대 토크와 비교합니다. 추력이 있는 Multi-turn 줄은 요구 추력과 Resultant thrust(정격 토크를 모두 사용할 때의 추력)를 최대 추력과 비교합니다. 밸브 토크가 0이면 Resultant thrust를 계산할 수 없어도 요구 추력의 한도 초과를 알립니다.
    - **읽는 행** — Multi-turn 줄은 ISO5210 행, Part-turn 줄은 ISO5211 행을 읽습니다.
    - **대상 플랜지** — 실제로 사용하는 출력 플랜지를 확인합니다. 어댑터로 다른 밸브 플랜지에 연결하면 양쪽을 비교합니다. 하나라도 한도를 넘거나 한도를 모르면 Flange rating 한 건으로 알립니다. 선택하지 않은 후보는 판정에 포함하지 않습니다.
    - **기어 조합의 플랜지 결정** — 기어는 플랜지가 여러 개이므로 플랜지마다 한도와 비교해, 정격이 한도 이내인 플랜지 중 가장 작은 것을 조합의 플랜지로 정합니다. 그런 플랜지가 없으면 요구가 한도 이내인 가장 작은 것으로, 그것도 없으면 가장 큰 것으로 정합니다. 한도를 모르는 플랜지는 기본값으로 정하지 않습니다. 후보가 여러 개이고 모두 한도를 확인할 수 없으면 Product options에서 직접 선택합니다. 선택해도 한도 미확인 경고는 남습니다.
    - **다른 플랜지** — Product options의 Flange에서 선택합니다. 규격을 넘거나 한도를 모르는 플랜지에는 ⚠가 표시됩니다. 플랜지별 비교 결과는 그 목록 아래와 Result 탭의 Calculation(출력 플랜지)에 표시됩니다.
    - **판정** — 한도 이내이면 OK, 넘으면 Check입니다. 한도를 모르는 플랜지도 Check입니다. 요구는 한도 이내이고 정격만 넘으면 "설정 토크를 낮추거나 밸브메이커에 정격 전달 필요"입니다. 요구 자체가 한도를 넘으면 "밸브메이커에 밸브 플랜지 확인 필요"입니다.
    - **제외하지 않는 이유** — 넘어도 조합을 제외하지 않습니다. 제조사 정격이 그 플랜지의 규격 값보다 큰 모델과 기어가 많기 때문입니다. 직결의 추력 한도는 제조사의 Thrust 베이스 최대 추력(`Actuators.thrust_max_kn`)입니다.
- **비어 있으면** — 그 플랜지는 Check입니다. 비교하지 못한 한도가 사유에 표시됩니다("F14: 정격 390 ≤ 한도 400 N·m · 추력 한도 미확인 (ISO 5210) — 플랜지 한도 확인 필요"). 추력이 없는 줄은 추력 한도를 확인하지 않습니다. `N/A`(ISO5211의 추력)는 해당 없음이므로 비교하지 않습니다.
- **행이 없으면** — 그 규격에 그 이름의 행이 없는 플랜지(현재는 F20)도 Check입니다("F20: 규격 한도 미확인 (ISO 5210) — 플랜지 한도 확인 필요"). 줄에 그 플랜지를 적었거나 Product options에서 선택했을 때 나옵니다. 조합의 기본 플랜지로는 선택하지 않습니다.
- **문의할 것** — 없음. 규격의 표에 있는 값입니다. 두 규격에 없는 이름(F20)만 그 이름을 쓴 제조사(삼보)에 한도와 치수를 문의합니다.

### Options

옵션 하나가 한 행입니다. 사이징은 액추에이터와 기어박스만으로 하고, 옵션은 조합을 선택한 뒤에 추가합니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`option`** | 옵션 코드 (예: PCU) | Configuration의 Options · Item name. 옵션 가격 행이 이 이름을 참조합니다 | 키. 비울 수 없습니다 |
| `group` | 그룹 (control · signal · fieldbus · enclosure · indicator · power · mechanical · coating · other) | Configuration의 Options에서 그룹 제목이 됩니다. control · signal · fieldbus 그룹은 줄의 Control type에서도 선택합니다 | Control type 목록에 나오지 않고, Options에서는 맨 뒤 `—` 아래에 표시됩니다 |
| `name` | 이름 | 옵션 목록에 표시되는 이름 (`코드 — 이름`. 코드와 같으면 코드만) | 집계하지 않습니다. 옵션 코드가 표시됩니다 |
| `description` | 설명 | 참고용 | 집계하지 않습니다 |
| `available_for` | 적용할 수 있는 계열 · 크기. 여러 개면 세로줄로 구분 (예: MA) | 그 조합에 옵션을 적용할 수 있는지 | Problems "가능 여부 미확인" |
| `not_for` | 적용할 수 없는 크기. 없으면 `N/A` | 그 크기에서 "사용 불가" | 적용할 수 없는 크기가 없는 것으로 처리합니다(결과는 `N/A`와 같습니다). 다만 빈 칸은 Blank cells에 집계되므로, 없다고 확인했으면 `N/A`로 적습니다 |
| `added_when` | 이 요구가 있으면 자동으로 추가됩니다: `duty=Modulating` · `enclosure=Explosionproof` · `supply=option`. 자동으로 추가되지 않으면 `N/A` | Configuration의 기본 옵션 | 자동으로 추가되지 않습니다 |
| `item_name_token` | Item name 표기 (예: PCU → MODULATING) | Item name의 제어 자리 | 집계하지 않습니다. 옵션 코드로 표시됩니다 |
| `modulating_rating` | 이 옵션을 추가했을 때의 모듈레이팅 정격 재확인 여부 (Y · N) | Item name 아래의 구성 문제(Problems) | 재확인하지 않습니다 |
| `condition` | 조건 문구 | 옵션 옆에 표시되는 문구 | 집계하지 않습니다 |

#### `group` · `name` — 옵션의 그룹과 이름

- **의미** — `group`은 옵션이 속한 그룹(control · signal · fieldbus · enclosure …)이고, `name`은 옵션 목록에 표시되는 이름입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. 그룹이 control · signal · fieldbus인 옵션은 줄의 Control type에서 선택하는 목록이 됩니다. Control type으로 선택한 옵션은 그 줄의 기본 옵션으로 추가됩니다.
- **비어 있으면** — 그룹이 비어 있으면 그 옵션은 Control type 목록에 나오지 않습니다. 이름이 비어 있으면 옵션 코드가 표시됩니다.
- **문의할 것** — 없음.

#### `available_for` · `not_for` — 옵션을 적용할 수 있는 범위

- **의미** — `available_for`는 그 옵션을 적용할 수 있는 계열 · 크기이고, `not_for`는 적용할 수 없는 크기입니다. 여러 개면 세로줄로 구분합니다. 적용할 수 없는 크기가 없으면 `not_for`에 `N/A`를 적습니다.
- **사이징에서** — 조합을 선택한 뒤 옵션을 추가할 때 확인합니다.
    - 그 크기가 `not_for`에 있으면 Problems "…에서 사용 불가"입니다.
    - 그 크기나 계열이 `available_for`에 있으면 적용할 수 있습니다.
    - 적용할 수 없는 크기를 먼저 확인합니다. 따라서 계열을 `available_for`에 적고, 적용되지 않는 크기만 `not_for`에 적으면 됩니다.
- **비어 있으면** — 어느 쪽에도 없는 크기 · 계열에서는 Problems "가능 여부 미확인"으로 남습니다. 옵션은 추가되지만, 그 크기에 적용되는지는 별도로 확인해야 합니다.
- **문의할 것** — NOAH 기술: 옵션별로 적용할 수 있는 계열 · 크기와 적용할 수 없는 크기.

#### `added_when` — 자동으로 추가되는 조건

- **의미** — 그 옵션이 줄의 어떤 요구에서 자동으로 추가되는지 나타냅니다. 적을 수 있는 값은 3가지입니다: `duty=Modulating` · `enclosure=Explosionproof` · `supply=option`. 자동으로 추가되지 않는 옵션은 `N/A`입니다.
- **사이징에서** — 아래 조건 중 하나에 해당하면 그 옵션이 Configuration의 Options에서 기본으로 선택되고 가격에 포함됩니다. 기본으로 추가된 옵션을 해제하면 Problems에 "이 줄의 요구(…)로 추가되는 옵션이 빠져 있음"이 남습니다.
    - 줄의 Duty가 Modulating인 경우
    - Enclosure type이 Explosionproof인 경우
    - 줄의 전압이 그 계열의 옵션 전압(`ActuatorRanges.volts_option`)인 경우
- **비어 있으면** — 자동으로 추가되지 않습니다. 방폭 줄인데 방폭 옵션의 가격이 누락된 견적이 나올 수 있습니다.
- **문의할 것** — NOAH 기술 · NOAH 영업: 모듈레이팅 · 방폭 · 옵션 전압 사양이 각각 어느 옵션 코드에 해당하는지.

#### `item_name_token` — Item name에 적는 표기

- **의미** — 그 옵션을 추가했을 때 Item name의 제어 자리에 적는 문구입니다(예: PCU → MODULATING).
- **사이징에서** — 판정에는 쓰지 않습니다. Item name(크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지)에 다음과 같이 들어갑니다.
    - 표기가 있는 옵션은 제어 자리에 이 문구로 들어갑니다.
    - 표기가 없는 옵션은 그 뒤에 옵션 코드로 표시됩니다.
- **비어 있으면** — 옵션 코드로 표시됩니다. 표기가 있는 옵션이 하나도 없으면 제어 자리에는 계열의 기본 표기(`ActuatorRanges.default_control`)가 들어갑니다.
- **문의할 것** — 없음. 견적서 품명에 쓰는 표기를 정해서 적습니다.

#### `modulating_rating` — 모듈레이팅 정격 재확인 여부 (Y · N)

- **의미** — 그 옵션을 추가하면 액추에이터를 모듈레이팅 정격으로 선정해야 하는지 나타냅니다. `Y` 또는 `N`을 적습니다.
- **사이징에서** — ON-OFF로 선정한 크기에 모듈레이팅 옵션을 추가해 토크가 부족해지는 경우를 알려 줍니다.
    - `Y`인 옵션을 추가했는데 줄의 Duty가 Modulating이 아니면, 모듈레이팅 정격(`ActuatorRanges.modulating_torque_pct`로 계산한 값)을 모듈레이팅 요구(없으면 시팅 요구)와 비교합니다.
    - 부족하면 Problems에 "모듈레이팅 정격(최대 토크의 …%)으로 선정 필요 — … 줄의 Duty를 Modulating으로 바꾼 뒤 [Match] 다시 실행"이 표시됩니다.
- **비어 있으면** — 재확인하지 않습니다.
- **문의할 것** — NOAH 기술: 어느 옵션이 모듈레이팅 운전용인지.

#### `condition` — 조건 문구

- **의미** — 그 옵션을 선택할 때 알아야 하는 조건을 적은 문구입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. Configuration의 Options에서 그 옵션 옆에 문구 그대로 표시됩니다. 그 조합에 대한 적용 가능 여부가 확인된 옵션에만 표시됩니다.
- **비어 있으면** — 문구가 표시되지 않습니다.
- **문의할 것** — 없음. 옵션을 선택하는 사람이 알아야 할 조건이 있으면 적습니다.

### Meta

가격표가 어느 것인지 적는 4개 행입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`item`** | 항목: name · currency · date · basis | 키 | 키. 비울 수 없습니다 |
| `value` | 값. 가격표 이름 · 통화 · 날짜 · 기준(원가인지 판매가인지) | name · date · currency는 Data Admin의 "Price list: …"에 표시됩니다. basis는 기록용 값입니다 | 그 내용이 표시되지 않습니다 |

#### `value` — 가격표 정보

- **의미** — 4개 행(name · currency · date · basis)의 값입니다: 가격표의 이름, 통화, 날짜, 기준(원가인지 판매가인지).
- **사이징에서** — 판정과 가격 계산에는 쓰지 않습니다. name · date · currency가 Data Admin의 "Price list: …"에 표시되어, 현재 어느 가격표로 견적하는지 알려 줍니다. basis는 기록용 값입니다.
- **비어 있으면** — 그 내용이 표시되지 않습니다. 가격은 그대로 계산합니다.
- **문의할 것** — NOAH 영업: 받은 가격표의 이름과 날짜, 그 가격이 원가인지 판매가인지.

### ActuatorPrices

크기와 모터 kW별 액추에이터 가격입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기. `ActuatorSizes`에 있는 이름 | 가격을 찾는 키 | 키. 없는 크기면 경고 |
| **`motor_kw`** | 모터 출력 (kW). 토크표(`ActuatorSpeeds`)의 kW와 같아야 합니다 | 가격을 찾는 키 | 키. 토크표에 없는 kW면 경고 |
| `price_krw` | 가격 (원) | Rank price · 원가 · 단가 | 그 액추에이터가 포함된 조합의 Rank price와 단가가 미확인 |

#### `price_krw` — 액추에이터 가격 (원)

- **의미** — 크기 × 모터 kW 하나에 대한 가격입니다. 행의 크기 · kW는 토크표(`ActuatorSpeeds`)와 일치해야 합니다. rpm에 따라 가격이 달라지지는 않습니다.
- **사이징에서** — 2곳에 씁니다.
    - **순위** — Rank price = 이 값 + 기어 값(`GearboxPrices.cost_krw` × `markup`)입니다. 통과한 조합을 Rank price가 낮은 순으로 정렬합니다. 옵션은 포함하지 않습니다.
    - **견적** — 원가 = 이 값 + 옵션 + 기어 값, 단가 = 원가 × 고객 배수(`Customers.multiplier`)입니다.
- **비어 있으면** — 그 크기 · kW가 포함된 조합은 Rank price가 비어, 가격을 아는 조합 뒤로 밀립니다. 그 줄의 단가와 금액도 미확인입니다. 가격이 없는 조합은 실제로는 저렴해도 뒤에 놓이므로, 순위가 실제와 달라집니다.
- **문의할 것** — NOAH 영업: 크기 × kW별 가격과 그 가격표의 날짜. 토크표에 있는 크기 · kW 중 가격이 없는 칸.

### OptionPrices

옵션별 가격입니다. 크기마다 가격이 다른 옵션은 크기별로 행을 둡니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`option`** | 옵션 코드. `Options`에 있는 이름 | 가격을 찾는 키 | 키. 없는 옵션이면 경고 |
| **`applies_to`** | 이 가격의 적용 범위: 크기 · 계열 · `*`(모두) | 크기 행 → 계열 행 → `*` 행의 순서로 찾습니다 | 키. 비울 수 없습니다 |
| `price_krw` | 가격 (원) | 원가 · 단가 | 그 옵션이 추가된 줄의 단가가 미확인 |

#### `applies_to` · `price_krw` — 옵션 가격과 적용 범위

- **의미** — `price_krw`는 옵션 하나의 가격이고, `applies_to`는 그 가격의 적용 범위입니다: 크기 이름 · 계열 이름 · `*`(모두). 크기마다 가격이 다른 옵션은 크기별로 행을 둡니다.
- **사이징에서** — 사이징과 순위에는 쓰지 않습니다(Rank price에 옵션은 포함하지 않습니다). 견적의 원가에 더합니다. 그 조합의 크기 행을 먼저 찾고, 없으면 계열 행, 그것도 없으면 `*` 행을 씁니다.
- **비어 있으면** — 맞는 행이 없으면 "가격 행 없음"이고, 행은 있는데 값이 비어 있으면 가격 미확인입니다. 어느 경우든 그 옵션이 추가된 줄의 단가와 금액이 미확인입니다.
- **문의할 것** — NOAH 영업: 옵션별 가격과, 크기 · 계열에 따라 가격이 다른지.

### GearboxPrices

기어박스의 원가와 배율입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`gearbox`** | 기어박스 품명. `Gearboxes`에 있는 이름 | 가격을 찾는 키 | 키. 없는 기어면 경고 |
| `cost_krw` | 원가 (원) | 기어 값 = 원가 × 배율 → Rank price · 원가 · 단가 | 그 기어가 포함된 조합의 Rank price와 단가가 미확인 |
| `markup` | 배율 (예: 1.2) | 기어 값 = 원가 × 배율 | 그 기어가 포함된 조합의 Rank price와 단가가 미확인 |

#### `cost_krw` · `markup` — 기어 원가와 배율

- **의미** — `cost_krw`는 기어 한 종의 구매 원가이고, `markup`은 그 원가에 곱하는 배율입니다(예: 1.2). 기어 값 = 원가 × 배율.
- **사이징에서** — 기어 값이 Rank price(액추에이터 가격 + 기어 값)에 포함되어 기어 조합 간의 순위를 정합니다. 견적의 원가에도 포함됩니다.
- **비어 있으면** — 행이 없거나 둘 중 하나가 비어 있으면 "원가 · 배율 미확인"입니다. 그 기어가 포함된 조합은 Rank price가 비어 순위가 뒤로 밀리고, 선택하면 단가와 금액이 미확인입니다.
- **문의할 것** — NOAH 영업: 기어 품명별 원가와 견적에 쓰는 배율.

### Customers

고객별 배수입니다.

| 열 | 의미 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`customer`** | 고객 이름. `*` = 기본 | Batch settings의 Customer와 글자가 같은 행을 씁니다. 없으면 `*` 행을 씁니다 | 키. 비울 수 없습니다 |
| `multiplier` | 고객 배수 | 단가 = 원가 × 배수 | 단가와 금액이 미확인 |

#### `multiplier` — 고객 배수

- **의미** — 원가에 곱해 그 고객의 단가를 계산하는 배수입니다. 고객 이름이 `*`인 행이 기본값입니다.
- **사이징에서** — 사이징과 순위에는 쓰지 않습니다.
    - 단가 = 원가 × 이 값입니다.
    - Batch settings의 Customer와 이름이 글자 그대로 같은 행을 쓰고, 없으면 `*` 행을 씁니다.
    - 견적서에는 단가와 금액만 표시됩니다. 원가와 이 배수는 표시하지 않습니다.
- **비어 있으면** — 맞는 행도 `*` 행도 없거나 값이 비어 있으면 "고객 배수 미확인"이고, 단가와 금액이 나오지 않습니다.
- **문의할 것** — NOAH 영업: 고객별 배수와 기본 배수.

## 5. 지금 채울 항목

아래 내용은 **2026-12-29의 마스터** 기준입니다. 최신 목록은 Data Admin의 경고와 Blank cells에서 항상 확인할 수 있습니다. 배포판에 들어 있는 이 문서의 끝에는 그 배포판을 만들 때의 점검 결과가 첨부되어 있습니다.

**현재 들어 있는 것**

- 액추에이터: MA 계열 1개, 크기 MA01–MA06, 모델 7개(MA01–03 · MA04 F25 · MA04 F30 · MA05 F35 · MA06 F40), 토크표 378칸
- 기어박스: 삼보 52종(웜 SBWG, 베벨 SB-V · SB-VH). 출력 플랜지 · 보어 · 스템까지 들어 있고, H형 11종을 제외하면 입력 플랜지와 입력축 최대 지름도 들어 있습니다. 베벨기어의 값은 삼보 카탈로그 2026년판의 값입니다
- 플랜지: 28행(ISO 5210 F05–F60 12행, ISO 5211 F03–F100 16행)
- 옵션: 16개(줄의 요구에 따라 추가되는 PCU · EXP · HV600과, 2026-12-15에 받은 13개)

**최근에 바뀐 것**

- **2026-12-13** — NOAH MA 카탈로그와 삼보 카탈로그 2020으로 MA04–06 모델 행과 기어의 밸브 쪽 값을 채웠습니다. 무엇을 어디에서 옮겼고 무엇을 넣지 않았는지는 `docs/reports/2026-12-13_master_catalog_fill.md`에 있습니다.
- **2026-12-13** — 베이스의 스템 · 보어 지름에는 하한이 없으므로 최소 칸에 `0`을 적었습니다. 기어의 입력 쪽은 열을 카탈로그의 형식(장착 가능한 플랜지 목록 · 입력축 최대 지름)으로 바꾸고 삼보 p.20의 41종을 넣었습니다.
- **2026-12-15** — 2026-12-13에 함께 넣었던 베이스 최대 토크 2개 열(Thrust 베이스 · Key 베이스)을 마스터에서 삭제했습니다. 카탈로그 베이스 표의 "최대토크"가 옛 정보로 확인되었기 때문입니다.
- **2026-12-15** — 받은 옵션 13개(SPD · SPL-STAND · SPL-WALL · MECH-IND · LITE · BASIC · MS-X · CPT · HART · MODBUS · PROFIBUS · SIL2 · PAINT)를 `Options`에 행만 추가했습니다.
    - 가격은 아직 확인되지 않아 `OptionPrices`에 행이 없습니다. 선택할 수 있고 Item name에도 표시되지만, 그 옵션을 선택한 줄은 Price 탭의 Cost · Price가 비어 있고 Missing prices에 그 옵션이 표시됩니다.
    - 모두 MA 전 크기에 적용할 수 있는 것으로 적었습니다. 설명 칸은 NOAH MA 카탈로그에 있는 내용만 적었습니다.
    - 함께 쓸 수 없는 옵션(스탠드형과 벽부착형, LITE와 BASIC)을 동시에 선택하지 못하게 하는 규칙은 없습니다.
- **2026-12-29** — 웜기어에 연장형 부시의 한도(`Gearboxes.bore_extended_max_mm`) 열을 추가했습니다. 삼보가 BLANK로 발주한 부시를 연장형으로 출하하기로 했기 때문입니다.
    - 공지에서 연장형으로 바뀌는 웜 가운데 값이 적힌 20종을 넣었습니다. 일반 부시의 한도(`bore_max_mm`)는 그대로입니다.
    - 밸브 축이 두 한도 사이인 줄은 Coupling dimension이 Check "일반 부시로 발주 필요"로 나옵니다. 전에는 OK였습니다.
- **2026-12-29** — 베벨기어 23종의 값을 삼보 카탈로그 2026년판으로 바꿨습니다. 옮긴 값과 확인하지 못한 값은 `docs/reports/2026-12-29_sambo_2026_catalog.md`에 있습니다.
    - 최대 추력은 17종이 22–70 % 작아졌습니다. 전에 선택한 조합이 추력 부족으로 후보에서 제외될 수 있습니다.
    - 밸브 스템 · 축의 한도(TW · KEY)는 17종이 2–25 mm 작아졌습니다.
    - MA와 최대 입력 토크는 10종이 5 % 이내로 바뀌었습니다.

**예시 배치로 본 현재 상태**

예시(`templates\example_batch.xlsx`)의 첫 줄(직결)은 OK입니다. 둘째 · 셋째 줄(웜 · 베벨)은 Flange rating 때문에 Check로 나옵니다. 요구 토크와 정격 토크가 플랜지의 규격 한도를 넘는다는 계산 결과이므로, 빈 칸을 채워도 이 Check는 남습니다.

**채울 우선순위**

채웠을 때 효과가 큰 순서입니다. "문의처"는 그 값을 문의할 곳입니다.

| 순서 | 채울 것 (시트.열) | 현재 | 채우면 | 문의처 |
|---|---|---|---|---|
| 1 | 기어의 입력 쪽: `Gearboxes.input_flanges` · `input_shaft_max_mm` (베벨 H형 11종. 카탈로그의 M·O·V Type Selection Chart에 없습니다) | 그 기어 조합의 Adaption이 Check | 장착 가능한 조합은 OK가 되고, 장착할 수 없는 조합은 후보에서 제외되어 Matched 수가 줄어듭니다 | 삼보 |
| 2 | 가격: 기어 14종의 `GearboxPrices` 행, 옵션 15개(PCU를 제외한 전부. EXP · HV600과 2026-12-15에 받은 13개)의 `OptionPrices` 행, `Meta.value`의 basis 행 | 그 기어가 포함된 조합은 Rank price가 비어 순위가 뒤로 밀리고, 그 옵션이 추가된 줄은 단가가 미확인입니다 | 순위와 단가가 나옵니다 | NOAH 영업 |
| 3 | 계열 값: `ActuatorRanges.max_starts_per_hour` · `stall_factor` · `max_turns`, `GearboxRanges.exp` (3행), `Gearboxes.max_input_rpm` (52종) · `bore_extended_max_mm` (웜 7종: SBWG-75 · 08 · 09는 기본형과 -1SM형, SBWG-10은 -1SM형) | Starts · Enclosure(기어)는 Check입니다. MAST는 1.5–2배 범위로 판정하고, Limited turns · Gearbox RPM은 비교하지 않습니다. 웜 7종의 Coupling dimension은 치수를 적은 줄에서 Check입니다 | 판정이 OK 또는 Fail로 확정됩니다 | NOAH 기술 · 삼보 |
| 4 | 무게 · 핸드휠: `ActuatorSizes.weight_kg` (6행) · `hw_side_ratio` (MA04–06), `Gearboxes.weight_kg` (52종) | 결과와 데이터시트의 Weight · Handwheel ratio가 빈 칸으로 표시됩니다. 두 카탈로그에 없는 값입니다 | 그 칸이 채워집니다 | NOAH 기술 · 삼보 |
| 5 | `Flanges`의 F20 행. F20은 ISO 5210 · ISO 5211의 표에 없는 이름이라 규격으로는 채울 수 없습니다 | 베벨 3종(SB-V2M · SB-V3M · SB-V2HM)과 웜 6종(SBWG-03M · 03-1SM · 35M · 35-1SM · 04M · 04-1SM)의 출력 플랜지 F20이 `Flanges`에 없다는 경고가 나옵니다. 줄에 F20을 적거나 Product options에서 F20을 선택하면 Flange rating이 Check입니다("F20: 규격 한도 미확인 (ISO 5210) — 플랜지 한도 확인 필요"). 조합의 기본 플랜지로는 선택하지 않습니다 | F20이 어떤 플랜지인지(볼트 원 · 볼트 · 한도) 확인되면 행을 추가합니다. 그러면 경고가 사라지고 한도를 비교합니다 | 삼보 |
| 6 | 판정에 쓰지 않는 값: `ActuatorSpeeds.rated_torque_nm` (333칸), 핸드휠 지름 `ActuatorSizes.hw_side_diameter_mm` · `hw_top_diameter_mm`, `Flanges.pcd_mm` (ISO 5211의 11행) | Blank cells의 `Not read`로 별도 집계됩니다 | 결과는 달라지지 않습니다. 급하지 않습니다 | NOAH 기술 · ISO 5211의 치수 표 |

Blank cells(와 `python -m sizing check`)는 빈 칸을 이 표의 순서에 맞춰 3개 그룹으로 나눠 표시합니다. 현재 빈 칸은 501칸입니다.

- `Sizing` — 판정에 쓰는 열(순서 1 · 3). 87칸
- `Display only` — 결과에 표시만 하는 열(순서 4와 가격표의 basis 행). 62칸
- `Not read` — 현재 읽지 않는 열(순서 6). 352칸

순서 2 · 5의 가격 행과 플랜지 행은 빈 칸이 아니라 없는 행이므로 경고로 표시됩니다.

**마스터에 아직 없는 것**

값이 정해지면 행을 추가합니다(6절).

- **MS 계열** — 계열 · 크기 · 모델 · 토크표 · 가격 행이 없습니다. 최신 토크표를 받은 뒤에 넣습니다.
- **핸드휠 림풀** — 비교할 열이 마스터에 없어 Rim pull은 항상 Check입니다. 열을 추가하려면 프로그램을 수정해야 하므로, 값을 알게 되면 알려 주세요.

## 6. 자주 하는 작업

**크기 추가** (예: 계열에 새 크기)

1. `ActuatorSizes`에 1행 — 크기 · 계열 · 무게 · 핸드휠.
2. `Actuators`에 출력 플랜지마다 1행 — 베이스 값. 이 행이 없으면 후보가 되지 않습니다.
3. `ActuatorSpeeds`에 토크표의 칸마다 1행 — 상 × kW × Hz × rpm → 최대 토크.
4. `ActuatorPrices`에 kW마다 1행.
5. 플랜지 이름이 `Flanges`에 없으면 `Flanges`에도 1행.

**계열 추가** (예: MS)

1. `ActuatorRanges`에 1행 — 전원 · 방폭 · starts 등. 새 배치에서 기본으로 선택되게 하려면 `default_selected`에 `Y`.
2. 위의 "크기 추가"를 크기마다 반복합니다.
3. 그 계열에 적용하는 옵션의 `Options.available_for`에 계열 이름을 세로줄로 추가합니다. 옵션 가격이 다르면 `OptionPrices`에 그 계열의 행을 추가합니다.

**기어 추가**

1. `Gearboxes`에 1행. `series`는 `GearboxRanges`에 있는 이름이어야 합니다(새 계열이면 `GearboxRanges`에 먼저 1행을 추가합니다. `gear_type`은 필수입니다).
2. 웜기어이면 `max_thrust_kn` · `stem_max_mm`에 `N/A`. 베벨기어이면 `bore_extended_max_mm`에 `N/A`.
3. `GearboxPrices`에 1행 — 원가와 배율.

**옵션 추가**

1. `Options`에 1행 — 코드 · 그룹 · 적용할 수 있는 계열(`available_for`) · 자동으로 추가되는 조건(`added_when`, 없으면 `N/A`).
2. `OptionPrices`에 1행 — `applies_to`는 `*`(모두) 또는 계열 · 크기. 크기마다 가격이 다르면 크기마다 1행.

**전압 추가** — `ActuatorRanges.volts_std`(표준) 또는 `volts_option`(옵션 전압) 칸에 세로줄로 추가합니다.

**가격 수정** — 해당 시트의 가격 칸을 수정합니다. 가격표 자체가 바뀌었으면 `Meta`의 name · date도 수정합니다.

**고객 배수 추가** — `Customers`에 1행. 이름은 Batch settings의 Customer에 적는 글자와 같아야 합니다. `*` 행은 지우지 않습니다.

## 7. 수정 후 확인

1. 엑셀을 **저장**합니다.
2. 화면의 **Data Admin → [Reload]** 를 클릭합니다. (명령줄을 사용할 때는 배포판 폴더에서 `runtime\python.exe -X utf8 -m sizing check`를 실행합니다.)
3. 파일별로 아래 내용을 확인합니다.

| 표시 | 의미 | 할 일 |
|---|---|---|
| ✓ | 읽었고 오류가 없습니다 | — |
| ⚠ File changed since it was read | 읽은 뒤에 파일이 바뀌어 [Match]와 [Quotation]을 실행할 수 없습니다 | [Reload] 후 [Match] |
| ✗ 와 [오류] 메시지 | 읽지 못했거나 틀린 값이 있습니다. **[Match]를 실행할 수 없습니다** | 메시지에 적힌 시트 · 행 · 열을 수정합니다 |
| [경고] 메시지 | 읽었지만 확인할 것이 있습니다. [Match]는 실행됩니다 | 내용을 확인하고, 채우거나 그대로 둡니다 |
| Blank cells (unknown) — Sizing n · Display only n · Not read n | 빈 칸(미확인)을 시트 · 열별로 집계한 것입니다. 그 열의 용도(Used for)에 따라 3개 그룹으로 나뉩니다: `Sizing`(판정 · 후보 · 가격에 사용) · `Display only`(결과와 데이터시트에 표시만 함) · `Not read`(현재 읽지 않음. 3.5절) | `Sizing`부터, 5절의 순서대로 채웁니다 |

**자주 보는 오류**

| 오류 메시지 | 원인 |
|---|---|
| 1행 열 키가 정의와 다름 | 1행의 이름을 바꿨거나 열을 추가 · 삭제했습니다 |
| 2행은 설명 · 단위 행 | 값을 2행에 적었습니다. 3행부터 적습니다 |
| 키가 빈 칸이거나 N/A · 키가 n행과 중복 | 굵게 표시된 열이 비어 있거나 키가 같은 행이 2개입니다 |
| 숫자 아님 | 숫자 칸에 문자가 있습니다 (단위 · 쉼표 …) |
| 수식 오류 값 | 고객명 등 글자 열도 확인합니다. 엑셀에서 `#REF!`나 `#N/A` 등의 오류를 고쳐 저장한 뒤 [Reload]를 클릭합니다 |
| 수식의 계산값이 파일에 없어 빈 칸으로 읽힘 | 엑셀이 아닌 프로그램이 넣은 수식입니다. 엑셀에서 그 파일을 열어 저장한 뒤 [Reload]를 클릭합니다 |
| 허용값 아님 | 선택 칸에 2행에 없는 값이 있습니다. 상 · 주파수 목록의 항목도 허용값(3 · 1, 50 · 60)만 가능합니다 |
| N/A 불가 | 방폭(`exp`) 칸에 `N/A`가 있습니다. `Y` 또는 `N`을 적습니다. 모르면 빈 칸으로 둡니다 |
| '…': …에 없음 — 이름이 틀렸거나 그 행이 없음 | 참조하는 이름이 위 시트에 없습니다 (오타 · 누락된 행) |
| 0보다 커야 함 | 숫자 칸(rpm · kW · 토크 · 추력 · 치수 · 무게 · 기어비 · MA · 배수 …)에 0 이하의 값이 있습니다. 없는 값은 `N/A`로 적고, 모르는 값은 빈 칸으로 둡니다. 주위온도와 가격 칸에는 이 검사를 적용하지 않습니다 |
| 0 이상이어야 함 | 스템 · 보어 최소(`thrust_stem_min_mm` · `key_bore_min_mm`)에 음수가 있습니다. 하한이 없으면 `0`을 적습니다 |
| 최소가 최대보다 큼 | 같은 행의 스템 · 보어 · 주위온도 최소가 최대보다 큽니다. 두 칸을 바꿔 적지 않았는지 확인합니다 |
| 0보다 큰 숫자가 아닌 항목 | 전압 목록을 쉼표로 구분했거나, 문자 또는 0 이하의 값이 있습니다. 세로줄로 구분합니다 (2.3절의 예) |
| 파일을 열 수 없음 | 엑셀이 저장 중이거나 동기화 중입니다. 잠시 뒤에 [Reload]를 클릭합니다. 계속되면 엑셀에서 그 파일을 닫습니다 |

**자주 보는 경고**

| 경고 메시지 | 의미 |
|---|---|
| Actuators 행이 없는 크기 | 그 크기는 후보가 되지 않습니다 |
| 회전 형식 … — 이 계열의 액추에이터는 후보에서 제외 | `ActuatorRanges.turn_type`이 `Multi-turn`이 아니거나 비어 있습니다. 프로그램은 Multi-turn 액추에이터만 다룹니다 |
| …Prices 행이 없는 액추에이터 · 기어박스 · 옵션 | 해당 항목이 포함된 조합의 Rank price와 단가가 미확인입니다 |
| '…': Flanges.flange에 없음 | 플랜지 이름이 기준표에 없습니다. 오타이거나 `Flanges`에 행이 없습니다 |
| … 기어에는 없는 값 — N/A로 입력 | 웜기어의 추력 · 스템 칸 또는 베벨기어의 연장형 부시 칸이 빈 칸입니다 |
| MA … ≥ 비 · 최대 입력 × MA ≠ 최대 출력 · TW < KEY · 연장형 부시 > 일반 부시 · 정격 > 최대 · kW가 큰데 토크 · 가격이 작다 | 값끼리 서로 맞지 않습니다. 옮겨 적다가 틀렸을 수 있으므로 원문서와 다시 비교합니다 |
| 기본 배수(*) 행 없음 | `Customers`에 이름이 없는 고객의 단가가 미확인이 됩니다 |

**결과로 확인하기**

마스터를 다시 읽으면 이미 Match한 줄은 Not sized로 돌아갑니다. [Match]를 다시 클릭합니다.

- **예시로 확인** — Home → New batch → [Import Excel]로 `templates\example_batch.xlsx`를 불러오고 [Match]를 클릭합니다. 줄을 클릭해 Result 탭의 Warnings를 확인합니다. 판정 사유에 "미확인"이 들어 있는 줄이 마스터의 빈 칸에서 나온 것입니다.
- **채운 뒤 확인** — 값을 채우고 [Reload] → [Match]를 하면 그 Check가 OK(또는 Fail)로 바뀝니다. 바뀌지 않으면 다른 행이나 다른 열을 채운 것입니다. 판정 사유에 적힌 이름(예: "MA02 F14 THRUST")이 채워야 할 행입니다.
- **기어 입력 쪽을 채웠을 때** — 기어의 입력 플랜지와 입력축을 채우면 Alternatives 탭의 Matched 수가 줄어듭니다. 장착할 수 없는 조합이 후보에서 제외되었기 때문입니다.

수정한 마스터를 전달할 때는 `master\sizing.xlsx`와 `master\prices.xlsx` 파일을 그대로 보냅니다. `prices.xlsx`는 내부 자료입니다.
