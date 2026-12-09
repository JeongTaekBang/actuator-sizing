# 원본 안내 — master 엑셀의 값이 어디에 쓰이고, 무엇을 채우면 되는가

이 도구는 제품의 사양 값과 가격을 프로그램 안에 두지 않습니다. 모두 `master` 폴더의 엑셀 두 파일에서 읽습니다.

- `master\sizing.xlsx` — 액추에이터 · 기어박스 · 플랜지 · 옵션 (시트 8)
- `master\prices.xlsx` — 가격 (시트 5, 내부 자료)

엑셀에 적힌 값이 곧 결과입니다. 값이 틀리면 결과가 틀리고, 값이 비어 있으면 그 값에 달린 판정이 OK가 되지 못하고
Check(확인필요)로 남습니다. 이 문서는 세 가지를 적습니다.

1. 어느 시트 · 열이 화면의 어느 결과 · 경고(Warnings)에 쓰이는가 — 3절 · 4절
2. 그 값이 비어 있으면 어떻게 되는가 — 3절 · 4절
3. 지금 무엇을 채우면 되는가 — 5절

급하면 2절(적는 규칙)과 5절(무엇을 채우면 되나)만 읽어도 됩니다.

## 1. 한눈에

### 표 사이의 관계

```
sizing.xlsx
  ActuatorRanges   계열 (MA)                      그 계열의 모든 크기에 같은 값: 전원 · 방폭 · starts …
    └ ActuatorSizes    크기 (MA01 …)              크기마다 다른 값: 무게 · 핸들
        ├ Actuators        모델 = 크기 + 출력 플랜지   베이스 값: 추력 · 스템 · 보어 · 최대 토크
        └ ActuatorSpeeds   토크표 한 칸               크기 × 상 × kW × Hz × rpm → 최대 토크
  GearboxRanges    기어 계열 (SBWG · SB-V · SB-VH)   종류(웜 · 베벨) · 방폭
    └ Gearboxes        기어 한 종                    비 · MA · 입력/출력 한도 · 추력 · 플랜지 · 보어 · 스템
  Flanges          플랜지 이름의 기준표 (ISO 5210)
  Options          옵션 (PCU · EXP · HV600 …)       어느 계열 · 크기에 쓰는가, 언제 기본으로 붙는가

prices.xlsx
  Meta             가격표 이름 · 통화 · 날짜 · 기준
  ActuatorPrices   크기 × kW → 가격
  OptionPrices     옵션 × (크기 · 계열 · 모두) → 가격
  GearboxPrices    기어 → 원가 × 배율
  Customers        고객 → 배수 (* = 기본)
```

- 값은 그 값이 달린 대상의 시트에 **한 번만** 적습니다. 계열 전체에 같은 값(전원 · 방폭 …)은 계열 행에, 크기마다 다른 값(무게 · 핸들)은
  크기 행에 있습니다. 같은 값을 아래 시트에 다시 적지 않습니다.
- 아래 시트의 행은 위 시트의 행을 **이름으로** 가리킵니다(크기 행의 `range` → 계열 행의 `range`). 가리키는 이름이 위 시트에 없으면 오류입니다.
- 조합(액추에이터 × 기어박스)과 조합의 성능 값은 적지 않습니다. 프로그램이 계산합니다.

### 결과 한 줄이 만들어지는 길

| 단계 | 하는 일 | 읽는 시트 |
|---|---|---|
| 1. 후보 | 고른 계열의 모델 × 그 줄의 전원(상 · Hz)에 맞는 토크표 행 = 직결 후보. 여기에 기어를 곱한 것 = 기어 조합 후보 | ActuatorRanges · ActuatorSizes · Actuators · ActuatorSpeeds · GearboxRanges · Gearboxes |
| 2. 판정 | 후보마다 토크 · 추력 · 작동시간 · 치수 · 플랜지 · 전원 · 외함 · starts · MAST를 봅니다 (Warnings) | ActuatorRanges · ActuatorSizes · Actuators · ActuatorSpeeds · GearboxRanges · Gearboxes |
| 3. 순위 | 통과한 후보를 순위 가격(Rank price)이 싼 차례로 세웁니다 | ActuatorPrices · GearboxPrices |
| 4. Product options | 고른 조합에 옵션을 붙여 Item name과 원가를 냅니다 | Options · OptionPrices |
| 5. 견적 | 원가 × 고객 배수 = 단가 | Customers |

Multi-turn 밸브는 직결과 베벨기어 조합이, Part-turn 밸브는 웜기어 조합이 후보가 됩니다.

## 2. 적는 규칙

**빈 칸 · `N/A` · `0`은 서로 다른 뜻입니다. 섞지 않습니다.**

| 적는 것 | 뜻 | 프로그램이 하는 일 |
|---|---|---|
| (빈 칸) | 아직 모른다 — 미확인 | 그 값으로 하는 판정을 Check로 두거나 견주지 않습니다. Data Admin의 Blank cells에 셉니다 |
| `N/A` | 그런 값이 없다 — 해당 없음 | "없다"로 봅니다. 예: 웜기어의 최대 추력, 탑 핸들이 없는 크기의 탑 핸들 비 |
| `0` | 실제로 0이다 | 숫자 0으로 계산합니다. 예: 아래 한도가 없는 베이스의 스템 최소 |

**모르는 값을 0이나 짐작한 값으로 채우지 않습니다.** 카탈로그 · 도면 · 제조사 회신에서 확인한 값만 적습니다. 빈 칸은 "아직 묻지 않은 것"의
목록이 됩니다 — 짐작으로 채우면 그 목록에서 사라지고, 틀린 값이 OK 판정으로 나옵니다.

- **1행은 열 키**입니다. 이름을 바꾸거나 열을 더하거나 빼지 않습니다 — 1행이 달라지면 그 시트를 읽지 못합니다(오류).
- **2행은 설명 · 단위**입니다. 값을 적지 않습니다. **값은 3행부터** 적습니다. 행의 차례는 상관없습니다.
- **굵은 열이 키**입니다. 한 시트 안에서 겹치면 안 되고, 비울 수 없습니다.
- **단위는 늘 N·m · kN · mm · kg · rpm · 원**입니다. 화면을 kgf·m로 보고 있어도 원본에는 N·m로 적습니다
  (1 kgf = 9.8 N — 10 kgf·m = 98 N·m, 1,000 kgf = 9.8 kN).
- **숫자는 숫자만** 적습니다. 단위 글자를 같이 적지 않습니다(`75 Nm`이 아니라 `75`).
- **여러 값을 한 칸에 적는 열은 일곱**입니다 — 2행의 설명에 "('|'로 나눈다)"가 붙은 열입니다: `ActuatorRanges.phases` · `frequencies` ·
  `volts_std` · `volts_option`, `Gearboxes.output_flanges`, `Options.available_for` · `not_for`. 이 열에서는 값을 **세로줄(`|`)** 로 나눕니다.
  표준 전압 칸의 보기: `380|400|440`. 쉼표로 나누면 오류입니다.
- **그 밖의 열은 한 칸에 값 하나**입니다. 글을 적는 칸(듀티 정격 · 외함 등급 · 설명 …)에서는 세로줄이 나누는 표시가 아니라 글자일 뿐입니다 —
  적은 글 그대로 한 값으로 읽습니다.
- **고르는 칸**(Y · N, worm · bevel, top · side …)에는 2행에 적힌 허용값 가운데 하나만 적습니다. 둘을 적으면 오류입니다.
- **다른 시트를 가리키는 칸**(크기 · 계열 · 플랜지 · 기어 이름)에는 그 시트에 적힌 이름을 글자 그대로 적습니다(하이픈 · 대소문자까지).
- 메모 · 출처를 적는 열은 없습니다. 열을 더하지 않습니다.
- `README` 시트는 안내 글입니다. 고치지 않아도 됩니다.
- 고친 뒤에는 저장하고 화면의 **Data Admin → [Reload]** 를 누릅니다(7절).

## 3. 결과에서 거꾸로 — 화면의 값 · 경고는 어느 열에서 오는가

판정은 다섯 가지입니다. 원본의 빈 칸은 주로 **Check**와 **Not evaluable**을 만듭니다.

| 판정 | 뜻 | 고를 수 있나 |
|---|---|---|
| ✅ OK | 확인된 값으로 통과 | 예 |
| ⚠ Check | 통과했지만 확인할 것이 남았다 — 원본의 빈 칸이 대부분의 까닭입니다 | 예 |
| ❓ Input missing | 그 줄의 입력이 빠졌다 (원본과 상관없음) | 예 |
| ⬜ Not evaluable | 계산에 꼭 필요한 원본 값이 비었다 | 아니오 |
| ❌ Fail | 요구를 넘지 못한다 | 아니오 |

### 3.1 후보가 되려면

조합이 Matching result · Alternatives에 나오려면 아래 행과 값이 있어야 합니다.

| 있어야 하는 것 | 원본 | 없으면 |
|---|---|---|
| 계열 행과 그 계열을 가리키는 크기 행 | `ActuatorRanges` · `ActuatorSizes.range` | 계열이 빈 크기 · 없는 계열을 가리키는 크기는 오류 — [Match]가 막힙니다 |
| 크기마다 모델 행 (크기 + 출력 플랜지) | `Actuators` | 그 크기는 토크표 · 가격이 있어도 후보가 되지 않습니다 (점검 경고) |
| 그 줄의 상 · Hz에 맞는 토크표 행 | `ActuatorSpeeds.phase` · `frequency_hz` | 그 계열은 후보가 없습니다 — 줄의 Warnings에 "원본에 … 크기 · 속도 값이 없어 이 계열은 후보가 없다"로 나옵니다 |
| 토크표 행의 최대 토크 | `ActuatorSpeeds.max_torque_nm` | 그 조합은 Not evaluable |
| 기어 계열의 종류 (웜 · 베벨) | `GearboxRanges.gear_type` | 그 계열의 기어는 후보가 되지 않습니다 (점검 경고) |
| 기어 행의 비 · MA · 최대 출력 토크 | `Gearboxes.ratio` · `mech_advantage` · `max_output_torque_nm` | 그 기어가 든 조합은 Not evaluable |

### 3.2 결과 값

| 화면 · 데이터시트의 값 | 어떻게 나오나 | 원본 열 |
|---|---|---|
| Matching result | 크기 · kW · rpm [/ 기어 품명] | `ActuatorSpeeds.size` · `motor_kw` · `rpm` · `Gearboxes.gearbox` |
| Range name | 계열의 밖에 보이는 이름 [/ 기어 계열] | `ActuatorRanges.name_external` · `Gearboxes.series` |
| Rated Torque | 직결: 모터 최대 토크와 베이스 최대 토크 중 작은 값. 기어: (액추에이터 토크와 기어 최대 입력 중 작은 값) × MA와 기어 최대 출력 중 작은 값 | `ActuatorSpeeds.max_torque_nm` · `Actuators.thrust_max_torque_nm` · `key_max_torque_nm` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` |
| Rated Mod. torque | 액추에이터 토크 × 모듈레이팅 비율 (기어 조합은 기어로 올린 값) | `ActuatorRanges.modulating_torque_pct` |
| Rated Thrust | 직결: Thrust 베이스 최대 추력. 베벨기어 조합: 기어 최대 추력 | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` |
| % Seating torque · % Modulating torque · % Seating thrust | 정격 ÷ 밸브 요구 × 100 | 정격 값의 열: `ActuatorSpeeds.max_torque_nm` · `Actuators.thrust_max_torque_nm` · `key_max_torque_nm` · `thrust_max_kn` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` · `max_thrust_kn` · `ActuatorRanges.modulating_torque_pct` |
| Torque switch setting (min · max) | 요구 토크 · 정격 토크를 내는 액추에이터 토크와, 그 토크 ÷ 모터 최대 토크 × 100 (%) | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` |
| Stroke time | 직결: Turns ÷ rpm × 60. 베벨: Turns × 기어비 ÷ rpm × 60. 웜: 기어비 ÷ 4 ÷ rpm × 60 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` |
| Output RPM | 직결: rpm. 베벨: rpm ÷ 기어비. 웜: 없음 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` |
| Gearbox Ratio · Torque · Thrust | 기어 행의 값 그대로 | `Gearboxes.ratio` · `max_output_torque_nm` · `max_thrust_kn` |
| Couplings Max dim | 직결: 베이스의 스템 · 보어 최대. 기어: 기어의 TW 스템 최대 또는 키 보어 최대 | `Actuators.thrust_stem_max_mm` · `key_bore_max_mm` · `Gearboxes.stem_max_mm` · `bore_max_mm` |
| Flange name | 직결: 모델의 출력 플랜지. 기어: 기어의 출력 플랜지 | `Actuators.flange` · `Gearboxes.output_flanges` |
| Weight (Actuator · Gearbox · Total) | 크기 무게 + 기어 무게. 하나라도 비면 Total도 빈 칸 | `ActuatorSizes.weight_kg` · `Gearboxes.weight_kg` |
| Max starts per hour | 계열 값 그대로 | `ActuatorRanges.max_starts_per_hour` |
| Actuator handwheels (Type · Ratio) | 계열의 표준 핸들과 그 크기의 핸들 비 | `ActuatorRanges.hw_standard` · `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` |
| Rank price | 액추에이터 가격 + 기어 원가 × 배율. 옵션은 들지 않습니다 | `ActuatorPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` |
| Item name | 크기/kW/RPM/제어 표기/옵션/기어 | `Options.item_name_token` · `ActuatorRanges.default_control` |
| Price (KRW) | (액추에이터 + 기어 + 옵션 원가) × 고객 배수 | `ActuatorPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` · `OptionPrices.price_krw` · `Customers.multiplier` |

순위 가격을 모르는 조합은 Rank price가 비고, 가격을 아는 조합 뒤에 정격 토크 → kW가 작은 차례로 놓입니다. 가격 행이 빠지면 순위가 달라집니다.

### 3.3 Warnings — 경고 이름마다

화면의 Warnings 열 · Warnings 보기에 나오는 이름 열여섯입니다. "비면"은 그 열이 빈 칸일 때입니다.

| Warning | 무엇을 견주나 | 보는 원본 열 | 비면 |
|---|---|---|---|
| Low torque | 요구 토크 ≤ 밸브 쪽 정격 토크. Duty가 Modulating이면 모듈레이팅 요구 ≤ 모듈레이팅 정격도 봅니다 | `ActuatorSpeeds.max_torque_nm` · `Actuators.thrust_max_torque_nm` · `key_max_torque_nm` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` · `ActuatorRanges.modulating_torque_pct` | 모터 최대 토크 · 기어 MA · 최대 출력 · 비: Not evaluable. 베이스 최대 토크: Check "최대 토크 미확인 — 모터 최대 토크로 봤다". 모듈레이팅 비율: Check "모듈레이팅 정격 비율 미확인" |
| Low thrust | 요구 추력 ≤ 추력 한도 (직결 = Thrust 베이스, 베벨기어 조합 = 기어. 웜기어는 추력을 받지 않습니다) | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` | 추력 요구가 있는 줄에서 Not evaluable "최대 추력이 비었다" |
| Resultant thrust | 토크 스위치를 정격까지 쓸 때의 추력이 추력 한도를 넘으면 Check | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` (Low thrust와 같습니다) | 견주지 않습니다 |
| Stroke time | 작동시간이 요구 시간의 허용 구간 안인가. 웜기어 조합은 5초 이상인가 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` | rpm은 키라 비울 수 없습니다. 기어비: Not evaluable |
| Limited turns | 액추에이터가 도는 회전수가 계열의 최대 출력 회전수를 넘으면 Check | `ActuatorRanges.max_turns` | 견주지 않습니다 (경고가 나오지 않습니다) |
| Coupling type | 줄의 Coupling type이 아는 이름인가 | 원본을 보지 않습니다 (입력만) | — |
| Coupling dimension | 밸브 스템 · 축 치수가 베이스(직결) 또는 기어의 한도 안인가 | 직결 thrust: `Actuators.thrust_stem_max_mm` · `thrust_stem_min_mm`. 직결 non-thrust: `key_bore_max_mm` · `key_bore_min_mm`. 베벨 thrust: `Gearboxes.stem_max_mm`. 웜 · 베벨 non-thrust: `Gearboxes.bore_max_mm` | 치수를 적은 줄에서 Check "최대 치수 미확인" · "최소 치수 미확인" · "… 미확인" |
| Adaption | ① 기어 입력이 액추에이터에 붙는가: 기어 입력 플랜지 = 모델 출력 플랜지, 기어 입력축이 Key 베이스 보어 최소–최대 안. ② 줄의 Flange가 조합의 출력 플랜지와 같은가 | ① `Gearboxes.input_flange` · `input_shaft_mm` · `Actuators.flange` · `key_bore_max_mm` · `key_bore_min_mm`. ② `Actuators.flange` · `Gearboxes.output_flanges` | ① 하나라도 비면 모든 기어 조합이 Check "원본에 없는 값: …". 다 차면 맞는 조합은 OK, 붙지 않는 조합은 후보에서 빠집니다. ② Flange를 적은 줄에서 Check "출력 플랜지 미확인" |
| Gearbox | 기어에 필요한 입력 토크 ≤ 기어 최대 입력. 액추에이터 최대 토크가 기어 최대 입력보다 크면 Check (토크 스위치 설정) | `Gearboxes.max_input_torque_nm` · `mech_advantage` | Check "최대 입력 토크 미확인" |
| Gearbox RPM | 액추에이터 rpm이 기어의 최대 입력 회전수를 넘으면 Check | `Gearboxes.max_input_rpm` | 견주지 않습니다 |
| Power supply | 줄의 전원(전압-상-Hz)이 계열의 전원 사양에 있는가 | `ActuatorRanges.phases` · `frequencies` · `volts_std` · `volts_option` | 상 · Hz 목록: Check "가능 여부 미확인". 전압 목록: 다른 목록에도 없는 전압은 Check. 목록이 다 차 있으면 없는 전압은 Fail "전원 사양에 없다" |
| Enclosure | Enclosure type이 Explosionproof인 줄에서 액추에이터와 기어가 방폭으로 나오는가 | `ActuatorRanges.exp` · `GearboxRanges.exp` | Check "방폭 미확인". `N`이면 Fail |
| Starts | 줄의 Starts / hour ≤ 계열의 최대 starts/h | `ActuatorRanges.max_starts_per_hour` | Starts / hour를 적은 줄에서 Check "최대 starts/h 미확인" |
| MAST | 줄에 MAST(밸브 최대 허용 스템 토크 · 추력)를 적었을 때, stall 토크(모터 최대 토크 × [기어 MA] × stall 배수)가 MAST 이하인가 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `ActuatorRanges.stall_factor` | stall 배수: 1.5–2배의 띠로 봅니다 — 2배로도 MAST 안이면 OK, 아니면 Check "배수 미확인" |
| Rim pull | Batch settings에 Max rim pull을 적었을 때 핸드휠 림풀과 견줍니다 | 견줄 열이 원본에 아직 없습니다 | 늘 Check "핸드휠 림풀 값이 원본에 없어 비교하지 못했다" |
| Thrust compensation base | 직결 thrust 줄에서 스템 속도(Stroke length ÷ 작동시간)가 완충 베이스(TCB) 추천 속도 이상이면 Check | `ActuatorRanges.tcb_gate_mm_min` · `tcb_globe_mm_min` | 견주지 않습니다 |

"견주지 않습니다"인 값은 비어 있어도 경고가 나오지 않습니다 — 조용히 넘어갑니다. 빠뜨리지 않게 Data Admin의 Blank cells에서 봅니다.

### 3.4 Product options · Item name · 가격

| 화면에서 | 어떻게 정해지나 | 원본 열 | 비면 · 없으면 |
|---|---|---|---|
| 줄의 Control type에서 고르는 옵션 | 묶음이 control · signal · fieldbus인 옵션 | `Options.group` · `name` | 묶음이 빈 옵션은 그 목록에 나오지 않습니다 |
| 그 조합에 옵션을 쓸 수 있는가 | 쓸 수 없는 크기가 먼저, 그다음 쓸 수 있는 계열 · 크기 | `Options.not_for` · `available_for` | 그 크기 · 계열이 어느 쪽에도 없으면 Problems "가능 여부 미확인" |
| 기본으로 붙는 옵션 | 줄의 요구가 붙입니다: Duty Modulating · Enclosure type Explosionproof · 옵션 전압 | `Options.added_when` · `ActuatorRanges.volts_option` | 저절로 붙지 않는 옵션은 `N/A`. 빈 칸이면 붙지 않고 Blank cells에 셉니다 |
| 옵션 옆의 조건 글 | 원본의 글 그대로 | `Options.condition` | 글이 없습니다 |
| 옵션을 붙이면 모듈레이팅 정격으로 다시 보기 | `Y`인 옵션을 붙였는데 줄의 Duty가 Modulating이 아니면 모듈레이팅 정격과 견줘 Problems에 알립니다 | `Options.modulating_rating` · `ActuatorRanges.modulating_torque_pct` | 다시 보지 않습니다 |
| Item name의 제어 자리 | 붙인 옵션의 표기, 없으면 계열의 기본 표기 | `Options.item_name_token` · `ActuatorRanges.default_control` | 표기가 없는 옵션은 옵션 코드로 붙습니다 |
| Actuator handwheel | 비가 `N/A`가 아닌 핸들이 그 크기에 있는 핸들. 표준은 계열 값 | `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` · `ActuatorRanges.hw_standard` | 비가 빈 칸이면 핸들은 있는 것으로 보고 Ratio만 빕니다 |
| 원가 (Options & price) | 액추에이터(크기 × kW) + 옵션 + 기어(원가 × 배율) | `ActuatorPrices.price_krw` · `OptionPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` | 한 줄이라도 가격이 없으면 합계 · 단가가 미확인입니다 |
| 옵션 가격을 찾는 차례 | 그 크기의 행 → 그 계열의 행 → `*`(모두) 행. 가장 구체적인 행이 이깁니다 | `OptionPrices.applies_to` | 맞는 행이 없으면 "가격 행이 없다" |
| 단가 · 금액 | 원가 × 고객 배수. Batch settings의 Customer와 이름이 같은 행, 없으면 `*` 행 | `Customers.multiplier` | `*` 행도 없으면 "고객 배수 미확인" |
| Data Admin의 "Price list: …" | 가격표 이름 · 날짜 · 통화 | `Meta.value` (name · date · currency 행) | 그 글이 빠집니다 |

### 3.5 적어 두지만 지금은 판정에 쓰지 않는 값

아래 열은 원본에 자리가 있고 Blank cells에도 세지만, 지금 프로그램은 판정 · 계산에 쓰지 않습니다. 급하지 않습니다.

- `ActuatorSpeeds.rated_torque_nm` (정격 토크) — 점검에서 "정격 ≤ 최대"만 봅니다. 사이징은 최대 토크로 합니다.
- `ActuatorRanges`의 `turn_type` · `duty_rating` · `ip` · `ambient_min_c` · `ambient_max_c`, `GearboxRanges.ip`
- `ActuatorSizes`의 `hw_side_diameter_mm` · `hw_top_diameter_mm`
- `Flanges`의 `max_torque_nm` · `max_thrust_kn` · `pcd_mm` · `bolts` — `Flanges`는 지금 플랜지 이름의 기준표로만 씁니다.
- 설명 열(제조사 · 설명 · 입력 형식) — 빈 칸으로 세지도 않습니다.

## 4. 시트별 열

시트마다 열을 엑셀의 차례대로 적습니다. **굵은 열**이 키입니다. "설명"이라고 적은 열은 비어 있어도 Blank cells에 세지 않습니다.

"비어 있으면" 칸의 "결과는 달라지지 않습니다"는 지금 프로그램이 그 열을 판정 · 계산 · 결과물 어디에서도 읽지 않는다는 뜻입니다(3.5절).
채워도 비워도 결과가 같고, 비어 있으면 Data Admin의 Blank cells(빈 칸 수)에 잡히는 것이 전부입니다.

### ActuatorRanges

계열 한 행. 그 계열의 모든 크기 · 모델에 같은 값입니다.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`range`** | 계열 이름 (예: MA) | 줄의 Actuator ranges에서 고르는 이름. 크기 · 옵션 · 옵션 가격이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `maker` | 제조사 | 설명 | 세지 않습니다 |
| `name_external` | 밖에 보이는 계열 이름 (예: Noah MA) | Range name · 판정 글 | `range` 값을 씁니다 |
| `turn_type` | 회전 형식 (Multi-turn · Part-turn · Linear) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `default_selected` | 새 배치에서 이 계열을 고르는가 (Y · N) | 줄의 Actuator ranges를 비웠을 때 쓰는 계열 | 고르지 않는 것으로 봅니다. Y인 계열이 하나도 없으면 모든 계열을 씁니다 |
| `description` | 설명 | 계열을 고르는 목록 · "후보가 없다" 알림 글 | 세지 않습니다 |
| `phases` | 상 (3 · 1 · DC). 여럿이면 세로줄로 나눕니다 | Power supply | Check "가능 여부 미확인" |
| `frequencies` | 주파수 Hz (50 · 60). 여럿이면 세로줄로 나눕니다 | Power supply | Check "가능 여부 미확인" |
| `volts_std` | 표준 전압 (V). 세로줄로 나눕니다 | Power supply — 이 목록의 전압은 "표준" | 어느 목록에도 없는 전압이 Check가 됩니다 |
| `volts_option` | 옵션 전압 (V). 세로줄로 나눕니다. 없으면 `N/A` | Power supply — 이 목록의 전압은 "옵션 전압"이고, `added_when`이 `supply=option`인 옵션이 기본으로 붙습니다 | 표준 목록에 없는 전압이 Check가 됩니다 |
| `duty_rating` | 듀티 정격 (예: S2-15분). 글 칸입니다 — 정격이 둘이면 한 칸에 글로 같이 적습니다 (예: S2-15분 (ON-OFF), S4-35% (MODULATING)) | 지금 판정에 쓰지 않습니다. 판정이 읽는 숫자는 `modulating_torque_pct` · `max_starts_per_hour`에 따로 적습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `ip` | 외함 등급 (예: IP68). 글 칸입니다 — 등급이 둘이면 한 칸에 글로 같이 적습니다 | 지금 판정에 쓰지 않습니다. Enclosure는 `exp`만 봅니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `ambient_min_c` | 주위온도 최저 (°C) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `ambient_max_c` | 주위온도 최고 (°C) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `exp` | 방폭(Ex d)으로 나오는가 (Y · N) | Enclosure | Explosionproof 줄이 Check |
| `max_starts_per_hour` | 최대 starts/h | Starts · 결과의 Max starts per hour | Starts / hour를 적은 줄이 Check |
| `max_turns` | 최대 출력 회전수 (turns) | Limited turns | 견주지 않습니다 |
| `modulating_torque_pct` | 모듈레이팅 정격 = 최대 토크 × 이 값 (%) | Low torque(Modulating 줄) · Rated Mod. torque · 옵션의 모듈레이팅 정격 다시 보기 | Modulating 줄이 Check |
| `stall_factor` | stall 배수 — stall 토크 = 모터 최대 토크 × 이 값 | MAST | 1.5–2배의 띠로 봅니다 |
| `hw_standard` | 표준 핸들 (top · side) — 하나만 적습니다 | Actuator handwheel의 기본값 · 결과의 Handwheel Type. 표준이 아닌 핸들은 여기에 적지 않습니다 — 그 크기의 비(`ActuatorSizes.hw_side_ratio` · `hw_top_ratio`)가 `N/A`가 아니면 Product options에서 고를 수 있습니다. 골라도 Item name · 가격은 그대로입니다 | 표준 핸들을 정하지 못합니다 — 핸들을 고르기 전에는 Handwheel Type · Ratio가 빕니다 |
| `default_control` | Item name의 제어 표기 기본값 (예: ON-OFF) — 글 하나입니다 | Item name — 표기(`Options.item_name_token`)가 있는 옵션이 하나도 붙지 않은 줄의 제어 자리. MODULATING은 여기가 아니라 그 옵션의 표기 칸에 적습니다 (PCU → MODULATING) | 세지 않습니다. 제어 자리가 빠집니다 |
| `tcb_gate_mm_min` | 완충 베이스(TCB) 추천 동작 속도 — gate 밸브 (mm/min) | Thrust compensation base | 견주지 않습니다 |
| `tcb_globe_mm_min` | 완충 베이스(TCB) 추천 동작 속도 — globe 밸브 (mm/min) | Thrust compensation base | 견주지 않습니다 |

### ActuatorSizes

크기 한 행.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 (예: MA01) | 모델 · 토크표 · 가격 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `range` | 계열 — `ActuatorRanges`에 있는 이름 | 계열 값(전원 · 방폭 …)을 이 행에서 찾습니다 | 오류 — [Match]가 막힙니다 |
| `weight_kg` | 무게 (kg) | Weight (Actuator · Total) | Weight가 빕니다 |
| `hw_side_ratio` | 사이드 핸들 비 (:1). 사이드 핸들이 없으면 `N/A` | 그 크기에 있는 핸들 · Handwheel ratio | 핸들은 있는 것으로 보고 Ratio만 빕니다 |
| `hw_side_diameter_mm` | 사이드 핸들 지름 (mm) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `hw_top_ratio` | 탑 핸들 비 (:1). 탑 핸들이 없으면 `N/A` | 그 크기에 있는 핸들 · Handwheel ratio | 핸들은 있는 것으로 보고 Ratio만 빕니다 |
| `hw_top_diameter_mm` | 탑 핸들 지름 (mm) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |

### Actuators

모델 한 행 = 크기 + 출력 플랜지. 플랜지가 둘인 크기는 두 행입니다. 베이스 둘(Thrust · Key)의 값을 적습니다.
Thrust 베이스는 나사 스템을 받아 추력을 받고, Key 베이스(non-thrust)는 보어와 키로 돌립니다. **기어 조합은 늘 Key 베이스로 기어 입력축을 돌립니다.**

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 — `ActuatorSizes`에 있는 이름 | 그 크기의 모델 | 키 — 없는 크기를 가리키면 오류 |
| **`flange`** | 출력 플랜지 (ISO 5210, 예: F10) | 직결의 Flange name · Adaption(줄의 Flange와 견줍니다) · 기어 입력 플랜지와의 짝 | 키 — `Flanges`에 없는 이름이면 경고 |
| `thrust_max_kn` | Thrust 베이스 최대 추력 (kN) | Low thrust · Resultant thrust · Rated Thrust (직결) | 추력이 있는 직결 줄이 Not evaluable |
| `thrust_stem_max_mm` | Thrust 베이스 스템 최대 (mm) | Coupling dimension (직결 thrust) · Couplings Max dim | Check "최대 치수 미확인" |
| `thrust_stem_min_mm` | Thrust 베이스 스템 최소 (mm). 아래 한도가 없으면 `0` | Coupling dimension (직결 thrust) | Check "최소 치수 미확인" |
| `thrust_max_torque_nm` | Thrust 베이스 최대 토크 (N·m) | Low torque — 직결 thrust 줄의 정격 = 모터 최대 토크와 이 값 중 작은 값 | Check "최대 토크 미확인 — 모터 최대 토크로 봤다" |
| `key_bore_max_mm` | Key 베이스 보어 최대 (mm) | Coupling dimension (직결 non-thrust) · Adaption(기어 입력축과 견줍니다) | Check |
| `key_bore_min_mm` | Key 베이스 보어 최소 (mm). 아래 한도가 없으면 `0` | Coupling dimension (직결 non-thrust) · Adaption(기어 입력축과 견줍니다) | Check — 모든 기어 조합의 Adaption이 Check로 남습니다 |
| `key_max_torque_nm` | Key 베이스 최대 토크 (N·m) | Low torque — 직결 non-thrust 줄과 모든 기어 조합의 액추에이터 토크 = 모터 최대 토크와 이 값 중 작은 값 | Check "최대 토크 미확인 — 모터 최대 토크로 봤다" |

### ActuatorSpeeds

토크표 한 칸이 한 행입니다 (크기 × 상 × kW × Hz × rpm).

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 — `ActuatorSizes`에 있는 이름 | 그 크기의 속도 행 | 키 — 없는 크기를 가리키면 오류 |
| **`phase`** | 상 (3 · 1 · DC) | 줄의 Phase와 같은 행만 후보가 됩니다 | 키 |
| **`motor_kw`** | 모터 출력 (kW) | Matching result 이름 · 가격 행(`ActuatorPrices`)을 찾는 키 | 키 |
| **`frequency_hz`** | 주파수 (50 · 60 Hz) | 줄의 Frequency와 같은 행만 후보가 됩니다 | 키 |
| **`rpm`** | 출력 회전수 (rpm) | Stroke time · Output RPM · Gearbox RPM | 키. 0 이하는 오류 |
| `max_torque_nm` | 최대 토크 (N·m) | Rated Torque · Low torque · MAST의 stall · 토크 스위치 설정 % | 그 조합이 Not evaluable |
| `rated_torque_nm` | 정격 토크 (N·m) | 지금 판정에 쓰지 않습니다 (점검: 정격 ≤ 최대) | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |

### GearboxRanges

기어 계열 한 행.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`series`** | 기어 계열 (예: SBWG) | 줄의 Gearbox ranges에서 고르는 이름. 기어 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `maker` | 제조사 | 설명 | 세지 않습니다 |
| `gear_type` | 종류 (worm = part-turn 밸브, bevel = multi-turn 밸브) | 어느 밸브의 후보가 되는지와 계산 방식(입력 회전수 · 추력 · 스템)을 정합니다 | 그 계열의 기어는 후보가 되지 않습니다 (경고) |
| `input_type` | 입력 형식 | 설명 | 세지 않습니다 |
| `ip` | 외함 등급 | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `exp` | 방폭으로 나오는가 (Y · N) | Enclosure — 기어 조합 | Explosionproof 줄의 기어 조합이 Check |
| `description` | 설명 | 설명 | 세지 않습니다 |

### Gearboxes

기어 한 종이 한 행입니다. 그 종류에 없는 값은 `N/A`로 적습니다 — 웜기어의 `max_thrust_kn` · `stem_max_mm`.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`gearbox`** | 기어박스 품명 | Matching result · Item name. 기어 가격 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `series` | 기어 계열 — `GearboxRanges`에 있는 이름 | 종류 · 방폭을 이 행에서 찾습니다 | 오류 — [Match]가 막힙니다 |
| `ratio` | 기어비 (:1) | Stroke time(입력 회전수) · Output RPM · Gearbox Ratio | 그 기어의 조합이 Not evaluable |
| `mech_advantage` | 기계적 이득 (MA) | Rated Torque · Low torque · Gearbox · MAST | 그 기어의 조합이 Not evaluable |
| `max_input_torque_nm` | 최대 입력 토크 (N·m) | Gearbox · Rated Torque의 입력 한도 | Check "최대 입력 토크 미확인" |
| `max_output_torque_nm` | 최대 출력 토크 (N·m) | Rated Torque의 상한 · Gearbox Torque | 그 기어의 조합이 Not evaluable |
| `max_thrust_kn` | 최대 추력 (kN) — 베벨. 웜은 `N/A` | Low thrust · Resultant thrust · Rated Thrust | 추력이 있는 줄의 베벨 조합이 Not evaluable |
| `max_input_rpm` | 최대 입력 회전수 (rpm) | Gearbox RPM | 견주지 않습니다 |
| `input_flange` | 입력 플랜지 (ISO 5210) | Adaption — 액추에이터 모델의 출력 플랜지와 같아야 붙습니다 | 그 기어의 조합이 Check |
| `input_shaft_mm` | 입력축 지름 (mm) | Adaption — Key 베이스 보어 최소–최대 안이어야 붙습니다 | 그 기어의 조합이 Check |
| `output_flanges` | 출력 플랜지. 여럿이면 세로줄로 나눕니다 | Adaption(줄의 Flange와 견줍니다) · Flange name | Flange를 적은 줄이 Check "출력 플랜지 미확인" |
| `bore_max_mm` | 키 보어 최대 (mm) — 웜의 보어, 베벨의 KEY | Coupling dimension (웜 · 베벨 non-thrust) · Couplings Max dim | 치수를 적은 줄이 Check |
| `stem_max_mm` | TW 나사 스템 최대 (mm) — 베벨. 웜은 `N/A` | Coupling dimension (베벨 thrust) · Couplings Max dim | 치수를 적은 줄이 Check |
| `weight_kg` | 무게 (kg) | Weight (Gearbox · Total) | Weight가 빕니다 |

### Flanges

플랜지 이름의 기준표입니다. 모델 · 기어 행에 적는 플랜지 이름이 여기에 있어야 합니다(없으면 경고).

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`standard`** | 규격 (ISO5210 · ISO5211) | 키 | 키 — 비울 수 없습니다 |
| **`flange`** | 플랜지 이름 (예: F10) | `Actuators.flange` · `Gearboxes.input_flange` · `output_flanges`가 가리키는 이름 | 키 — 비울 수 없습니다 |
| `max_torque_nm` | 최대 토크 (N·m) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `max_thrust_kn` | 최대 추력 (kN). ISO 5211은 `N/A` | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `pcd_mm` | P.C.D (mm) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 빈 칸 수만 늘어납니다 |
| `bolts` | 볼트 (예: 4-M10) | 설명 | 세지 않습니다 |

### Options

옵션 한 행. 사이징은 액추에이터 · 기어박스로만 하고, 옵션은 조합을 고른 뒤에 붙습니다.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`option`** | 옵션 코드 (예: PCU) | Product options · Item name. 옵션 가격 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `group` | 묶음 (control · signal · fieldbus · enclosure · indicator · power · mechanical · coating · other) | control · signal · fieldbus 묶음은 줄의 Control type에서 고릅니다 | Control type 목록에 나오지 않습니다 |
| `name` | 이름 | 옵션 목록에 보이는 이름 | 세지 않습니다. 옵션 코드가 보입니다 |
| `description` | 설명 | 설명 | 세지 않습니다 |
| `available_for` | 쓸 수 있는 계열 · 크기. 여럿이면 세로줄로 나눕니다 (예: MA) | 그 조합에 옵션을 쓸 수 있는가 | Problems "가능 여부 미확인" |
| `not_for` | 쓸 수 없는 크기. 없으면 `N/A` | 그 크기에서 "쓸 수 없다" | 쓸 수 없는 크기가 없는 것으로 봅니다 — 결과는 `N/A`와 같습니다. 빈 칸은 Blank cells에 세므로, 없다고 확인했으면 `N/A`로 적습니다 |
| `added_when` | 이 요구가 있으면 기본으로 붙습니다: `duty=Modulating` · `enclosure=Explosionproof` · `supply=option`. 저절로 붙지 않으면 `N/A` | Product options의 기본 옵션 | 저절로 붙지 않습니다 |
| `item_name_token` | Item name 표기 (예: PCU → MODULATING) | Item name의 제어 자리 | 세지 않습니다. 옵션 코드로 붙습니다 |
| `modulating_rating` | 이 옵션을 붙이면 모듈레이팅 정격으로 다시 보는가 (Y · N) | Product options의 Problems | 다시 보지 않습니다 |
| `condition` | 조건 글 | 옵션 옆에 보이는 글 | 세지 않습니다 |

### Meta

가격표가 어느 것인지 적는 네 행입니다.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`item`** | 항목: name · currency · date · basis | 키 | 키 — 비울 수 없습니다 |
| `value` | 값 — 가격표 이름 · 통화 · 날짜 · 기준(원가인가 판매가인가) | name · date · currency는 Data Admin의 "Price list: …". basis는 적어 두는 값입니다 | 그 글이 빠집니다 |

### ActuatorPrices

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 — `ActuatorSizes`에 있는 이름 | 가격을 찾는 키 | 키 — 없는 크기면 경고 |
| **`motor_kw`** | 모터 출력 (kW) — 토크표(`ActuatorSpeeds`)의 kW와 같아야 합니다 | 가격을 찾는 키 | 키 — 토크표에 없는 kW면 경고 |
| `price_krw` | 가격 (원) | Rank price · 원가 · 단가 | 그 액추에이터가 든 조합의 Rank price · 단가가 미확인 |

### OptionPrices

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`option`** | 옵션 코드 — `Options`에 있는 이름 | 가격을 찾는 키 | 키 — 없는 옵션이면 경고 |
| **`applies_to`** | 이 가격이 쓰이는 곳: 크기 · 계열 · `*`(모두) | 크기 행 → 계열 행 → `*` 행의 차례로 찾습니다 | 키 — 비울 수 없습니다 |
| `price_krw` | 가격 (원) | 원가 · 단가 | 그 옵션이 붙은 줄의 단가가 미확인 |

### GearboxPrices

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`gearbox`** | 기어박스 품명 — `Gearboxes`에 있는 이름 | 가격을 찾는 키 | 키 — 없는 기어면 경고 |
| `cost_krw` | 원가 (원) | 기어 값 = 원가 × 배율 → Rank price · 원가 · 단가 | 그 기어가 든 조합의 Rank price · 단가가 미확인 |
| `markup` | 배율 (예: 1.2) | 기어 값 = 원가 × 배율 | 그 기어가 든 조합의 Rank price · 단가가 미확인 |

### Customers

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`customer`** | 고객 이름. `*` = 기본 | Batch settings의 Customer와 글자가 같은 행을 씁니다. 없으면 `*` 행 | 키 — 비울 수 없습니다 |
| `multiplier` | 고객 배수 | 단가 = 원가 × 배수 | 단가 · 금액이 미확인 |

## 5. 지금 무엇을 채우면 되나

아래는 **2026-12-09의 원본** 기준입니다. 지금의 목록은 Data Admin의 경고와 Blank cells가 늘 맞습니다
(배포판으로 받은 이 문서의 끝에는 그 배포판을 만들 때의 점검 결과가 붙어 있습니다).

지금 들어 있는 것: MA 계열 1 · 크기 MA01–MA06 · 모델 3(MA01–03) · 토크표 378칸 · 삼보 기어 52종(웜 SBWG · 베벨 SB-V · SB-VH) · 플랜지 9 · 옵션 3(PCU · EXP · HV600).
예시(`templates\example_batch.xlsx`)의 세 줄이 OK가 아니라 Check로 나오는 까닭은 모두 아래의 빈 칸입니다.

채우면 풀리는 것이 큰 차례입니다. "아는 곳"은 그 값을 물을 곳입니다.

| 차례 | 채울 것 (시트.열) | 지금 | 채우면 | 아는 곳 |
|---|---|---|---|---|
| 1 | 기어의 입력 쪽: `Gearboxes.input_flange` · `input_shaft_mm` (52종)과 `Actuators.key_bore_min_mm` (3행) | 모든 기어 조합의 Adaption이 Check | 붙는 조합은 OK가 되고, 붙지 않는 조합은 후보에서 빠져 Matched가 짧아집니다 | 삼보 (기어 입력) · NOAH 기술 (보어 최소) |
| 2 | 직결 Thrust 베이스: `Actuators.thrust_max_torque_nm` · `thrust_stem_min_mm` (3행) | 직결 thrust 줄마다 Low torque Check, 스템 치수를 적은 줄은 Coupling dimension Check | OK가 됩니다. 아래 한도가 없는 베이스는 `0`을 적습니다 | NOAH 기술 |
| 3 | MA04–MA06의 모델 행: `Actuators`에 출력 플랜지와 베이스 값 | 토크표 · 가격은 있는데 후보가 되지 않습니다 (경고) | MA04–06이 후보가 됩니다. 플랜지가 `Flanges`에 없는 이름이면 `Flanges`에도 행을 더합니다 | NOAH 기술 |
| 4 | 기어의 밸브 쪽: `Gearboxes.output_flanges` · `bore_max_mm` (44종), `stem_max_mm` (베벨 18종) | 스템 · 축 치수나 Flange를 적은 줄의 기어 조합이 Check | 치수 · 플랜지가 맞는지 판정합니다 | NOAH 기술 · 삼보 |
| 5 | 가격: 기어 14종의 `GearboxPrices` 행, 옵션 EXP · HV600의 `OptionPrices` 행, `Meta.value`의 basis 행 | 그 기어가 든 조합은 Rank price가 비어 순위가 뒤로 밀리고, 그 옵션이 붙은 줄은 단가가 미확인 | 순위와 단가가 나옵니다 | NOAH 영업 |
| 6 | 계열 값: `ActuatorRanges.max_starts_per_hour` · `stall_factor` · `max_turns`, `GearboxRanges.exp` (3행) · `ip` (SBWG), `Gearboxes.max_input_rpm` (52종) | Starts · Enclosure(기어)는 Check, MAST는 1.5–2배의 띠, Limited turns · Gearbox RPM은 견주지 않습니다 | 판정이 OK · Fail로 갈립니다 | NOAH 기술 · 삼보 |
| 7 | 무게 · 핸들: `ActuatorSizes.weight_kg` (6행) · `hw_side_ratio` (MA04–06), `Gearboxes.weight_kg` (52종) | 결과와 데이터시트의 Weight · Handwheel ratio가 빕니다 | 그 칸이 찹니다 | NOAH 기술 · 삼보 |
| 8 | `Flanges`의 F20 행 | 베벨 3종의 출력 플랜지 F20이 `Flanges`에 없다는 경고 | 경고가 사라집니다 | 삼보 |
| 9 | 판정에 쓰지 않는 값: `ActuatorSpeeds.rated_torque_nm` (333칸), 핸들 지름 `ActuatorSizes.hw_side_diameter_mm` · `hw_top_diameter_mm`, `Flanges.pcd_mm` | Blank cells의 수만 늘립니다 | 결과는 달라지지 않습니다 — 급하지 않습니다 | NOAH 기술 |

원본에 아직 없는 것 — 값이 정해지면 행을 더합니다 (6절).

- **MS 계열** — 계열 · 크기 · 모델 · 토크표 · 가격 행이 없습니다. 최신 토크표를 받은 뒤 넣습니다.
- **핸드휠 림풀** — 견줄 열이 원본에 없어 Rim pull은 늘 Check입니다. 열을 더하는 일은 프로그램을 고치는 일이라 값을 알게 되면 알려 주세요.

## 6. 자주 하는 일

**크기 하나를 더한다** (예: 계열에 새 크기)

1. `ActuatorSizes`에 1행 — 크기 · 계열 · 무게 · 핸들.
2. `Actuators`에 출력 플랜지마다 1행 — 베이스 값. 이 행이 없으면 후보가 되지 않습니다.
3. `ActuatorSpeeds`에 토크표의 칸마다 1행 — 상 × kW × Hz × rpm → 최대 토크.
4. `ActuatorPrices`에 kW마다 1행.
5. 플랜지 이름이 `Flanges`에 없으면 `Flanges`에도 1행.

**계열 하나를 더한다** (예: MS)

1. `ActuatorRanges`에 1행 — 전원 · 방폭 · starts 등. 새 배치에서 기본으로 고르려면 `default_selected`에 `Y`.
2. 위의 "크기 하나를 더한다"를 크기마다.
3. 그 계열에 쓰는 옵션의 `Options.available_for`에 계열 이름을 세로줄로 더하고, 옵션 가격이 다르면 `OptionPrices`에 그 계열의 행을 더합니다.

**기어 한 종을 더한다**

1. `Gearboxes`에 1행. `series`는 `GearboxRanges`에 있는 이름이어야 합니다(새 계열이면 `GearboxRanges`에 먼저 1행 — `gear_type` 필수).
2. 웜기어면 `max_thrust_kn` · `stem_max_mm`에 `N/A`.
3. `GearboxPrices`에 1행 — 원가와 배율.

**옵션을 더한다**

1. `Options`에 1행 — 코드 · 묶음 · 쓸 수 있는 계열(`available_for`) · 기본으로 붙는 요구(`added_when`, 없으면 `N/A`).
2. `OptionPrices`에 1행 — `applies_to`는 `*`(모두) 또는 계열 · 크기. 크기마다 값이 다르면 크기마다 1행.

**전압을 더한다** — `ActuatorRanges.volts_std`(표준) 또는 `volts_option`(옵션 전압) 칸에 세로줄로 더합니다.

**가격을 고친다** — 그 시트의 가격 칸을 고치고, 가격표가 바뀐 것이면 `Meta`의 name · date도 고칩니다.

**고객 배수를 더한다** — `Customers`에 1행. 이름은 Batch settings의 Customer에 적는 글자와 같아야 합니다. `*` 행은 지우지 않습니다.

## 7. 고친 뒤 확인

1. 엑셀을 **저장**합니다.
2. 화면의 **Data Admin → [Reload]** 를 누릅니다. (명령줄로는 배포판 폴더에서 `runtime\python.exe -X utf8 -m sizing check`)
3. 파일마다 아래를 봅니다.

| 보이는 것 | 뜻 | 할 일 |
|---|---|---|
| ✓ | 읽었고 오류가 없습니다 | — |
| ⚠ File changed since it was read | 읽은 뒤 파일이 바뀌었습니다 | [Reload] |
| ✗ 와 [오류] 줄 | 읽지 못했거나 틀린 값이 있습니다. **[Match]가 막힙니다** | 줄에 적힌 시트 · 행 · 열을 고칩니다 |
| [경고] 줄 | 읽었지만 볼 것이 있습니다. [Match]는 됩니다 | 뜻을 보고 채우거나 그대로 둡니다 |
| Blank cells (unknown) | 빈 칸(미확인)을 시트 · 열별로 센 것 | 5절의 차례로 채웁니다 |

**자주 보는 오류**

| 오류 글 | 까닭 |
|---|---|
| 1행 열 키가 정의와 다르다 | 1행의 이름을 바꿨거나 열을 더했습니다 · 뺐습니다 |
| 2행은 설명 · 단위 행이다 | 값을 2행에 적었습니다 — 3행부터 적습니다 |
| 키가 비었거나 N/A다 · 키가 n행과 겹친다 | 굵은 열이 비었거나 같은 행이 둘입니다 |
| 숫자가 아니다 | 숫자 칸에 글자가 있습니다 (단위 글자 · 쉼표 …) |
| 허용값이 아니다 | 고르는 칸에 2행에 없는 값이 있습니다 |
| '…'이 …에 없다 — 이름이 틀렸거나 그 행이 빠졌다 | 가리키는 이름이 위 시트에 없습니다 (오타 · 빠진 행) |
| 0보다 커야 한다 | rpm · kW · 토크 · 기어비 · MA · 배수에 0 이하가 있습니다 — 없는 값은 `N/A`, 모르는 값은 빈 칸 |
| 전압이 숫자가 아니다 | 전압 목록을 쉼표로 나눴습니다 — 세로줄로 나눕니다 |
| 파일을 열 수 없다 | 엑셀이 저장하는 중이거나 동기화 중입니다 — 잠시 뒤 [Reload]. 계속되면 엑셀에서 그 파일을 닫습니다 |

**자주 보는 경고**

| 경고 글 | 뜻 |
|---|---|
| Actuators 행이 없는 크기 | 그 크기는 후보가 되지 않습니다 |
| …Prices 행이 없는 액추에이터 · 기어박스 · 옵션 | 그것이 든 조합의 Rank price · 단가가 미확인입니다 |
| '…'이 Flanges.flange에 없다 | 플랜지 이름이 기준표에 없습니다 — 오타이거나 `Flanges`에 행이 없습니다 |
| … 기어에는 없는 값이다 — N/A로 적는다 | 웜기어의 추력 · 스템 칸이 빈 칸입니다 |
| MA … ≥ 비 · 최대 입력 × MA ≠ 최대 출력 · TW < KEY · 정격 > 최대 · kW가 큰데 토크 · 가격이 작다 | 값끼리 맞지 않습니다 — 옮겨 적다가 틀린 것일 수 있으니 원문서와 다시 견줍니다 |
| 기본 배수(*) 행이 없다 | `Customers`에 이름이 없는 고객의 단가가 미확인이 됩니다 |

**결과로 확인하기**

원본을 다시 읽으면 이미 Match한 줄은 Not sized로 돌아갑니다. [Match]를 다시 누릅니다.

- 예시로 보기: Home → New batch → [Import Excel]로 `templates\example_batch.xlsx`를 넣고 [Match] → 줄을 눌러 Result 탭의 Warnings를 봅니다.
  판정 글에 "미확인"이 든 줄이 원본의 빈 칸에서 온 것입니다.
- 값을 채우고 [Reload] → [Match]를 하면 그 Check가 OK(또는 Fail)로 바뀝니다. 바뀌지 않으면 다른 행 · 다른 열을 채운 것입니다 —
  판정 글에 적힌 이름(예: "MA02 F14 THRUST")이 채울 행입니다.
- 기어의 입력 플랜지 · 입력축을 채우면 Alternatives 탭의 Matched 수가 줄어듭니다. 붙지 않는 조합이 후보에서 빠진 것입니다.

고친 원본을 보낼 때는 `master\sizing.xlsx` · `master\prices.xlsx` 파일을 그대로 보냅니다. `prices.xlsx`는 내부 자료입니다.
