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
        ├ Actuators        모델 = 크기 + 출력 플랜지   베이스 값: 추력 · 스템 · 보어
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
| 4. Configuration · Price | 고른 조합에 옵션을 붙여 Item name을 내고(Configuration), 원가를 냅니다(Price) | Options · OptionPrices |
| 5. 견적 | 원가 × 고객 배수 = 단가 | Customers |

Multi-turn 밸브는 직결과 베벨기어 조합이, Part-turn 밸브는 웜기어 조합이 후보가 됩니다.

## 2. 적는 규칙

**빈 칸 · `N/A` · `0`은 서로 다른 뜻입니다. 섞지 않습니다.**

| 적는 것 | 뜻 | 프로그램이 하는 일 |
|---|---|---|
| (빈 칸) | 아직 모른다 — 미확인 | 그 값으로 하는 판정을 Check로 두거나 비교하지 않습니다. Data Admin의 Blank cells에 셉니다 |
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
| Matching result | 크기 · 플랜지 · kW · rpm [/ 기어 품명 · 출력 플랜지] | `ActuatorSpeeds.size` · `motor_kw` · `rpm` · `Actuators.flange` · `Gearboxes.gearbox` · `output_flanges` |
| Range name | 계열의 밖에 보이는 이름 [/ 기어 계열] | `ActuatorRanges.name_external` · `Gearboxes.series` |
| Rated Torque | 직결: 모터 최대 토크(토크표의 값 그대로). 기어: (모터 최대 토크와 기어 최대 입력 중 작은 값) × MA와 기어 최대 출력 중 작은 값 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` |
| Rated Mod. torque | 액추에이터 토크 × 모듈레이팅 비율 (기어 조합은 기어로 올린 값) | `ActuatorRanges.modulating_torque_pct` |
| Rated Thrust | 직결: Thrust 베이스 최대 추력. 베벨기어 조합: 기어 최대 추력 | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` |
| % Seating torque · % Modulating torque · % Seating thrust | 정격 ÷ 밸브 요구 × 100 | 정격 값의 열: `ActuatorSpeeds.max_torque_nm` · `Actuators.thrust_max_kn` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` · `max_thrust_kn` · `ActuatorRanges.modulating_torque_pct` |
| Torque switch setting (min · max) | 요구 토크 · 정격 토크를 내는 액추에이터 토크와, 그 토크 ÷ 모터 최대 토크 × 100 (%) | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` |
| Stroke time | 직결: Turns ÷ rpm × 60. 베벨: Turns × 기어비 ÷ rpm × 60. 웜: 기어비 ÷ 4 ÷ rpm × 60 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` |
| Output RPM | 직결: rpm. 베벨: rpm ÷ 기어비. 웜: 없음 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` |
| Gearbox Ratio · Torque · Thrust | 기어 행의 값 그대로 | `Gearboxes.ratio` · `max_output_torque_nm` · `max_thrust_kn` |
| Couplings Max dim | 직결: 베이스의 스템 · 보어 최대. 기어: 기어의 TW 스템 최대 또는 키 보어 최대 | `Actuators.thrust_stem_max_mm` · `key_bore_max_mm` · `Gearboxes.stem_max_mm` · `bore_max_mm` |
| Flange name | 직결: 모델의 출력 플랜지. 기어: 기어의 출력 플랜지 — 둘 이상이면 그 조합의 플랜지 하나(기본은 규격 한도 안의 가장 작은 것, Product options의 Flange에서 바꿉니다) | `Actuators.flange` · `Gearboxes.output_flanges` |
| Weight (Actuator · Gearbox · Total) | 크기 무게 + 기어 무게. 하나라도 비면 Total도 빈 칸 | `ActuatorSizes.weight_kg` · `Gearboxes.weight_kg` |
| Max starts per hour | 계열 값 그대로 | `ActuatorRanges.max_starts_per_hour` |
| Actuator handwheels (Type · Ratio) | 계열의 표준 핸들과 그 크기의 핸들 비 | `ActuatorRanges.hw_standard` · `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` |
| Rank price | 액추에이터 가격 + 기어 원가 × 배율. 옵션은 들지 않습니다 | `ActuatorPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` |
| Item name | 크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지 | `Actuators.flange` · `Gearboxes.output_flanges` · `Options.item_name_token` · `ActuatorRanges.default_control` |
| Price (KRW) | (액추에이터 + 기어 + 옵션 원가) × 고객 배수 | `ActuatorPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` · `OptionPrices.price_krw` · `Customers.multiplier` |

순위 가격을 모르는 조합은 Rank price가 비고, 가격을 아는 조합 뒤에 정격 토크 → kW가 작은 차례로 놓입니다. 가격 행이 빠지면 순위가 달라집니다.

### 3.3 Warnings — 경고 이름마다

화면의 Warnings 열 · Warnings 보기에 나오는 이름 열일곱입니다. "비면"은 그 열이 빈 칸일 때입니다.

| Warning | 무엇을 비교하나 | 보는 원본 열 | 비면 |
|---|---|---|---|
| Low torque | 요구 토크 ≤ 밸브 쪽 정격 토크. Duty가 Modulating이면 모듈레이팅 요구 ≤ 모듈레이팅 정격도 봅니다 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `max_input_torque_nm` · `max_output_torque_nm` · `ActuatorRanges.modulating_torque_pct` | 모터 최대 토크 · 기어 MA · 최대 출력 · 비: Not evaluable. 모듈레이팅 비율: Check "모듈레이팅 정격 비율 미확인" |
| Low thrust | 요구 추력 ≤ 추력 한도 (직결 = Thrust 베이스 최대 추력, 베벨기어 조합 = 기어. 웜기어는 추력을 받지 않습니다). 넘으면 Fail입니다. Coupling type이 thrust인데 추력 값이 없는 줄은 비교하지 않고 Check로 알리며 사유에 이 한도를 적습니다 | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` | 추력 요구가 있는 줄에서 Not evaluable "최대 추력이 비었다" |
| Resultant thrust | 토크 스위치를 정격까지 쓸 때의 추력이 추력 한도를 넘으면 Check | `Actuators.thrust_max_kn` · `Gearboxes.max_thrust_kn` (Low thrust와 같습니다) | 비교하지 않습니다 |
| Stroke time | 작동시간이 요구 시간(입력의 Stroke time — 비우면 밸브 크기 1인치당 5초)의 허용 구간 안인가. 웜기어 조합은 5초 이상인가 | `ActuatorSpeeds.rpm` · `Gearboxes.ratio` | rpm은 키라 비울 수 없습니다. 기어비: Not evaluable |
| Limited turns | 액추에이터가 도는 회전수가 계열의 최대 출력 회전수를 넘으면 Check | `ActuatorRanges.max_turns` | 비교하지 않습니다 (경고가 나오지 않습니다) |
| Coupling type | 줄의 Coupling type이 아는 이름인가 | 원본을 보지 않습니다 (입력만) | — |
| Coupling dimension | 밸브 스템 · 축 치수가 베이스(직결) 또는 기어의 한도 안인가. Coupling이 thrust인데 스템 지름이 없는 줄은 비교하지 않고 Check로 알리며 사유에 스템 최대를 적습니다 | 직결 thrust: `Actuators.thrust_stem_max_mm` · `thrust_stem_min_mm`. 직결 non-thrust: `key_bore_max_mm` · `key_bore_min_mm`. 베벨 thrust: `Gearboxes.stem_max_mm`. 웜 · 베벨 non-thrust: `Gearboxes.bore_max_mm` | 치수를 적은 줄에서 Check "최대 치수 미확인" · "최소 치수 미확인" · "… 미확인" |
| Adaption | ① 기어 입력이 액추에이터에 붙는가: 모델 출력 플랜지가 기어 입력 플랜지 목록에 있는가, 기어 입력축 최대 지름이 Key 베이스 보어 최소–최대 안인가. ② 줄의 Flange가 조합의 출력 플랜지와 같은가 | ① `Gearboxes.input_flanges` · `input_shaft_max_mm` · `Actuators.flange` · `key_bore_max_mm` · `key_bore_min_mm`. ② `Actuators.flange` · `Gearboxes.output_flanges` | ① 하나라도 비면 그 조합이 Check "원본에 없는 값: …". 다 차면 맞는 조합은 OK, 목록에 없는 플랜지의 조합은 후보에서 빠지고, 입력축 최대가 보어 최대보다 굵은 조합은 Check "축을 … 이하로 낼 수 있는지 확인필요". ② Flange를 적은 줄에서 Check "출력 플랜지 미확인" |
| Flange rating | 밸브 쪽 플랜지의 규격 한도와 조합의 출력 — 정격 토크 ≤ 최대 토크, 추력이 있는 Multi-turn 줄은 Resultant thrust ≤ 최대 추력. Multi-turn 줄은 규격이 ISO5210인 행, Part-turn 줄은 ISO5211인 행과 비교합니다. 줄에 Flange를 적었으면 그 플랜지, 적지 않았으면 그 조합의 플랜지 하나입니다 — 기어가 내는 플랜지가 둘 이상이면 한도 안의 가장 작은 것이 기본이고(없으면 요구가 한도 안인 가장 작은 것, 그것도 없으면 가장 큰 것), Product options의 Flange에서 바꿉니다. 넘으면 Check입니다 — 떨어뜨리지 않습니다. 직결 모델의 제 플랜지도 봅니다 — 추력 한도(Low thrust)는 베이스 값이고, 플랜지의 규격 추력은 여기서만 비교합니다 | `Flanges.max_torque_nm` · `max_thrust_kn` · `Actuators.flange` · `Gearboxes.output_flanges` | 한도가 비었거나 그 규격에 그 이름의 행이 없으면 그 플랜지는 비교하지 않습니다. 기어의 출력 플랜지가 비면 Flange를 적은 줄에서만 비교합니다 |
| Gearbox | 기어에 필요한 입력 토크 ≤ 기어 최대 입력. 액추에이터 최대 토크가 기어 최대 입력보다 크면 Check (토크 스위치 설정) | `Gearboxes.max_input_torque_nm` · `mech_advantage` | Check "최대 입력 토크 미확인" |
| Gearbox RPM | 액추에이터 rpm이 기어의 최대 입력 회전수를 넘으면 Check | `Gearboxes.max_input_rpm` | 비교하지 않습니다 |
| Power supply | 줄의 전원(전압-상-Hz)이 계열의 전원 사양에 있는가 | `ActuatorRanges.phases` · `frequencies` · `volts_std` · `volts_option` | 상 · Hz 목록: Check "가능 여부 미확인". 전압 목록: 다른 목록에도 없는 전압은 Check. 목록이 다 차 있으면 없는 전압은 Fail "전원 사양에 없다" |
| Enclosure | Enclosure type이 Explosionproof인 줄에서 액추에이터와 기어가 방폭으로 나오는가 | `ActuatorRanges.exp` · `GearboxRanges.exp` | Check "방폭 미확인". `N`이면 Fail |
| Starts | 줄의 Starts / hour ≤ 계열의 최대 starts/h | `ActuatorRanges.max_starts_per_hour` | Starts / hour를 적은 줄에서 Check "최대 starts/h 미확인" |
| MAST | 줄에 MAST(밸브 최대 허용 스템 토크 · 추력)를 적었을 때, stall 토크(모터 최대 토크 × [기어 MA] × stall 배수)가 MAST 이하인가 | `ActuatorSpeeds.max_torque_nm` · `Gearboxes.mech_advantage` · `ActuatorRanges.stall_factor` | stall 배수: 1.5–2배의 띠로 봅니다 — 2배로도 MAST 안이면 OK, 아니면 Check "배수 미확인" |
| Rim pull | Batch settings에 Max rim pull을 적었을 때 핸드휠 림풀과 비교합니다 | 비교할 열이 원본에 아직 없습니다 | 늘 Check "핸드휠 림풀 값이 원본에 없어 비교하지 못했다" |
| Thrust compensation base | 직결 thrust 줄에서 스템 속도(Stroke length ÷ 작동시간)가 완충 베이스(TCB) 추천 속도 이상이면 Check | `ActuatorRanges.tcb_gate_mm_min` · `tcb_globe_mm_min` | 비교하지 않습니다 |

"비교하지 않습니다"인 값은 비어 있어도 경고가 나오지 않습니다 — 조용히 넘어갑니다. 빠뜨리지 않게 Data Admin의 Blank cells에서 봅니다 — 판정에 쓰는 열의 빈 칸이 `Sizing`으로 맨 위에 따로 모여 있습니다.

### 3.4 Configuration · Item name · Price

| 화면에서 | 어떻게 정해지나 | 원본 열 | 비면 · 없으면 |
|---|---|---|---|
| Configuration의 Options에 보이는 차례 · 글 | 묶음 차례(control · signal · fieldbus · enclosure · indicator · power · mechanical · coating · other)로, 묶음 안에서는 시트의 차례로 보입니다. 글은 `코드 — 이름` | `Options.group` · `name` | 묶음이 빈 옵션은 맨 뒤 `—` 아래에 보입니다. 이름이 비었거나 코드와 같으면 코드만 보입니다 |
| 줄의 Control type에서 고르는 옵션 | 묶음이 control · signal · fieldbus인 옵션 | `Options.group` · `name` | 묶음이 빈 옵션은 그 목록에 나오지 않습니다 |
| 그 조합에 옵션을 쓸 수 있는가 | 쓸 수 없는 크기가 먼저, 그다음 쓸 수 있는 계열 · 크기 | `Options.not_for` · `available_for` | 그 크기 · 계열이 어느 쪽에도 없으면 Problems "가능 여부 미확인" |
| 기본으로 붙는 옵션 | 줄의 요구가 붙입니다: Duty Modulating · Enclosure type Explosionproof · 옵션 전압 | `Options.added_when` · `ActuatorRanges.volts_option` | 저절로 붙지 않는 옵션은 `N/A`. 빈 칸이면 붙지 않고 Blank cells에 셉니다 |
| 옵션 옆의 조건 글 | 원본의 글 그대로 | `Options.condition` | 글이 없습니다 |
| 옵션을 붙이면 모듈레이팅 정격으로 다시 보기 | `Y`인 옵션을 붙였는데 줄의 Duty가 Modulating이 아니면 모듈레이팅 정격과 비교해 Problems에 알립니다 | `Options.modulating_rating` · `ActuatorRanges.modulating_torque_pct` | 다시 보지 않습니다 |
| Item name의 제어 자리 | 붙인 옵션의 표기, 없으면 계열의 기본 표기 | `Options.item_name_token` · `ActuatorRanges.default_control` | 표기가 없는 옵션은 옵션 코드로 붙습니다 |
| Actuator handwheel | 비가 `N/A`가 아닌 핸들이 그 크기에 있는 핸들. 표준은 계열 값 | `ActuatorSizes.hw_side_ratio` · `hw_top_ratio` · `ActuatorRanges.hw_standard` | 비가 빈 칸이면 핸들은 있는 것으로 보고 Ratio만 빕니다 |
| 원가 (Price 탭) | 액추에이터(크기 × kW) + 옵션 + 기어(원가 × 배율) | `ActuatorPrices.price_krw` · `OptionPrices.price_krw` · `GearboxPrices.cost_krw` · `markup` | 한 줄이라도 가격이 없으면 합계 · 단가가 미확인입니다 |
| 옵션 가격을 찾는 차례 | 그 크기의 행 → 그 계열의 행 → `*`(모두) 행. 가장 구체적인 행이 이깁니다 | `OptionPrices.applies_to` | 맞는 행이 없으면 "가격 행이 없다" |
| 단가 · 금액 | 원가 × 고객 배수. Batch settings의 Customer와 이름이 같은 행, 없으면 `*` 행 | `Customers.multiplier` | `*` 행도 없으면 "고객 배수 미확인" |
| Data Admin의 "Price list: …" | 가격표 이름 · 날짜 · 통화 | `Meta.value` (name · date · currency 행) | 그 글이 빠집니다 |

### 3.5 적어 두지만 지금은 판정에 쓰지 않는 값

아래 열은 원본에 자리가 있지만, 지금 프로그램은 판정 · 계산 · 결과물 어디에서도 읽지 않습니다. 급하지 않습니다.
Blank cells는 이 열들의 빈 칸을 `Not read`로 따로 셉니다 — 판정에 쓰는 열(`Sizing`) · 결과에 보이기만 하는 열(`Display only`,
무게 · 핸들 비 · 표준 핸들 · 가격표 이름)의 빈 칸과 섞이지 않습니다.

- `ActuatorSpeeds.rated_torque_nm` (정격 토크) — 점검에서 "정격 ≤ 최대"만 봅니다. 사이징은 최대 토크로 합니다.
- `ActuatorRanges`의 `duty_rating` · `ip` · `ambient_min_c` · `ambient_max_c`, `GearboxRanges.ip`
- `ActuatorSizes`의 `hw_side_diameter_mm` · `hw_top_diameter_mm`
- `Flanges`의 `pcd_mm` · `bolts` — 볼트 원은 플랜지 이름으로 비교합니다(이름이 볼트 원과 볼트를 정합니다). 이 두 열은 치수만 적힌 밸브 자료에서 플랜지 이름을 찾을 때 사람이 보는 표입니다.
- 설명 열(제조사 · 설명 · 입력 형식) — 빈 칸으로 세지도 않습니다.

## 4. 시트별 열

시트마다 열을 엑셀의 차례대로 적습니다. **굵은 열**이 키입니다. "설명"이라고 적은 열은 비어 있어도 Blank cells에 세지 않습니다.

"비어 있으면" 칸의 "결과는 달라지지 않습니다"는 지금 프로그램이 그 열을 판정 · 계산 · 결과물 어디에서도 읽지 않는다는 뜻입니다(3.5절).
채워도 비워도 결과가 같고, 비어 있으면 Data Admin의 Blank cells에 `Not read`로 따로 잡히는 것이 전부입니다.

표 아래의 **풀이**는 결과 · 경고가 읽는 열을 하나씩(짝인 열은 묶어서) 네 줄로 풉니다. 값을 달라고 할 때 "왜 필요한가"는 '사이징에서'와 '없으면'을 그대로 전하면 됩니다.

- **무엇인가** — 그 값의 뜻과 적는 법.
- **사이징에서** — 어느 판정 · 결과가 그 값을 읽고, 무엇과 비교하며, 넘거나 모자라면 어떻게 되는가. 괄호 안의 이름(Low torque · Starts …)은 화면의 Warnings 이름입니다.
- **없으면** — 빈 칸일 때 화면에 남는 것과, 사람이 따로 확인해야 하는 것.
- **물을 것** — 누구에게 무엇을 물으면 되는가. 물을 곳은 5절의 "아는 곳"과 같은 이름으로 적습니다 — NOAH 기술(연구소) · 삼보(기어 제조사) · NOAH 영업(가격).

식의 보기에 든 숫자는 계산을 보이려고 지은 쉬운 숫자입니다 — 제품의 값이 아닙니다. 프로그램이 읽지 않는 열(3.5절)과 설명 열에는 풀이가 없습니다.

### ActuatorRanges

계열 한 행. 그 계열의 모든 크기 · 모델에 같은 값입니다.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`range`** | 계열 이름 (예: MA) | 줄의 Actuator ranges에서 고르는 이름. 크기 · 옵션 · 옵션 가격이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `maker` | 제조사 | 설명 | 세지 않습니다 |
| `name_external` | 밖에 보이는 계열 이름 (예: Noah MA) | Range name · 판정 글 | `range` 값을 씁니다 |
| `turn_type` | 회전 형식 (Multi-turn · Part-turn · Linear) | `Multi-turn`인 계열의 액추에이터만 후보가 됩니다 — 밸브에 바로 달거나(직결) 기어의 입력축을 돌립니다 | 그 계열의 액추에이터가 모두 후보에서 빠집니다 — 경고 "회전 형식이 비었다" |
| `default_selected` | 새 배치에서 이 계열을 고르는가 (Y · N) | 줄의 Actuator ranges를 비웠을 때 쓰는 계열 | 고르지 않는 것으로 봅니다. Y인 계열이 하나도 없으면 모든 계열을 씁니다 |
| `description` | 설명 | 계열을 고르는 목록 · "후보가 없다" 알림 글 | 세지 않습니다 |
| `phases` | 상 (3 · 1). 여럿이면 세로줄로 나눕니다 | Power supply | Check "가능 여부 미확인" |
| `frequencies` | 주파수 Hz (50 · 60). 여럿이면 세로줄로 나눕니다 | Power supply | Check "가능 여부 미확인" |
| `volts_std` | 표준 전압 (V). 세로줄로 나눕니다 | Power supply — 이 목록의 전압은 "표준" | 어느 목록에도 없는 전압이 Check가 됩니다 |
| `volts_option` | 옵션 전압 (V). 세로줄로 나눕니다. 없으면 `N/A` | Power supply — 이 목록의 전압은 "옵션 전압"이고, `added_when`이 `supply=option`인 옵션이 기본으로 붙습니다 | 표준 목록에 없는 전압이 Check가 됩니다 |
| `duty_rating` | 듀티 정격 (예: S2-15분). 글 칸입니다 — 정격이 둘이면 한 칸에 글로 같이 적습니다 (예: S2-15분 (ON-OFF), S4-35% (MODULATING)) | 지금 판정에 쓰지 않습니다. 판정이 읽는 숫자는 `modulating_torque_pct` · `max_starts_per_hour`에 따로 적습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `ip` | 외함 등급 (예: IP68). 글 칸입니다 — 등급이 둘이면 한 칸에 글로 같이 적습니다 | 지금 판정에 쓰지 않습니다. Enclosure는 `exp`만 봅니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `ambient_min_c` | 주위온도 최저 (°C) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `ambient_max_c` | 주위온도 최고 (°C) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `exp` | 방폭(Ex d)으로 나오는가 (Y · N) | Enclosure | Explosionproof 줄이 Check |
| `max_starts_per_hour` | 최대 starts/h | Starts · 결과의 Max starts per hour | Starts / hour를 적은 줄이 Check |
| `max_turns` | 최대 출력 회전수 (turns) | Limited turns | 비교하지 않습니다 |
| `modulating_torque_pct` | 모듈레이팅 정격 = 최대 토크 × 이 값 (%) | Low torque(Modulating 줄) · Rated Mod. torque · 옵션의 모듈레이팅 정격 다시 보기 | Modulating 줄이 Check |
| `stall_factor` | stall 배수 — stall 토크 = 모터 최대 토크 × 이 값 | MAST | 1.5–2배의 띠로 봅니다 |
| `hw_standard` | 표준 핸들 (top · side) — 하나만 적습니다 | Actuator handwheel의 기본값 · 결과의 Handwheel Type. 표준이 아닌 핸들은 여기에 적지 않습니다 — 그 크기의 비(`ActuatorSizes.hw_side_ratio` · `hw_top_ratio`)가 `N/A`가 아니면 Product options에서 고를 수 있습니다. 골라도 Item name · 가격은 그대로입니다 | 표준 핸들을 정하지 못합니다 — 핸들을 고르기 전에는 Handwheel Type · Ratio가 빕니다 |
| `default_control` | Item name의 제어 표기 기본값 (예: ON-OFF) — 글 하나입니다 | Item name — 표기(`Options.item_name_token`)가 있는 옵션이 하나도 붙지 않은 줄의 제어 자리. MODULATING은 여기가 아니라 그 옵션의 표기 칸에 적습니다 (PCU → MODULATING) | 세지 않습니다. 제어 자리가 빠집니다 |
| `tcb_gate_mm_min` | 완충 베이스(TCB) 추천 동작 속도 — gate 밸브 (mm/min) | Thrust compensation base | 비교하지 않습니다 |
| `tcb_globe_mm_min` | 완충 베이스(TCB) 추천 동작 속도 — globe 밸브 (mm/min) | Thrust compensation base | 비교하지 않습니다 |

#### `name_external` — 밖에 보이는 계열 이름

- **무엇인가** — 결과 · 데이터시트 · 판정 글에 적히는 계열의 이름입니다(예: Noah MA). 원본 안에서 시트끼리 가리키는 이름(`range`, 예: MA)과 따로 둡니다.
- **사이징에서** — 계산에는 쓰지 않습니다. 결과의 Range name과 판정 글의 계열 이름("Noah MA 최대 starts/h 미확인" 같은 글)으로 나옵니다.
- **없으면** — `range`에 적은 이름을 그대로 씁니다. 판정은 달라지지 않습니다.
- **물을 것** — 없습니다. 견적 · 데이터시트에 보일 이름을 정해 적습니다.

#### `phases` · `frequencies` · `volts_std` · `volts_option` — 계열이 받는 전원

- **무엇인가** — 이 계열로 만들 수 있는 전원의 목록 넷입니다: 상(3 · 1), 주파수(50 · 60 Hz), 표준 전압, 옵션 전압. 값이 여럿이면 세로줄로 나눕니다(`380|400|440`). 옵션 전압이 없는 계열은 `volts_option`에 `N/A`를 적습니다.
- **사이징에서** — 줄의 전원(전압-상-Hz, 예: 380-3-60)을 이 목록과 비교합니다(Power supply). 상이나 Hz가 목록에 없으면 Fail "전원 사양에 없다"이고, 계열 값이라 그 계열의 조합이 모두 빠집니다. 전압이 표준 목록에 있으면 OK, 옵션 목록에 있으면 OK "옵션 전압"이고 `Options.added_when`이 `supply=option`인 옵션이 기본으로 붙습니다. 두 목록이 다 차 있는데 어느 쪽에도 없는 전압은 Fail입니다.
- **없으면** — 상 · 주파수 목록이 비면 전압을 적은 모든 줄이 Check "가능 여부 미확인"입니다. 전압 목록 하나가 비면, 찬 목록에 없는 전압이 Fail이 아니라 Check로 남습니다 — 만들 수 없는 전압의 줄에도 후보가 나옵니다.
- **물을 것** (NOAH 기술) — 계열이 받는 상 · 주파수, 그대로 나오는 전압(표준)과 추가 사양으로 나오는 전압(옵션). 크기마다 다르면 그것도 묻습니다 — 지금 열은 계열에 목록 하나입니다.

#### `exp` — 방폭(Ex d)으로 나오는가 (Y · N)

- **무엇인가** — 이 계열을 방폭 사양으로 만들 수 있는가입니다. `Y` · `N` 가운데 하나를 적습니다.
- **사이징에서** — 줄의 Enclosure type이 Explosionproof일 때만 봅니다(Enclosure). `Y`면 OK, `N`이면 Fail이고 그 계열의 조합이 모두 빠집니다. 방폭 옵션을 붙이는 일은 따로입니다 — `Options.added_when`이 `enclosure=Explosionproof`인 옵션이 붙습니다.
- **없으면** — Explosionproof 줄의 모든 조합이 Check "방폭(Ex d) 미확인"입니다.
- **물을 것** (NOAH 기술) — 계열 전체가 방폭으로 나오는지, 방폭이 안 되는 크기가 있는지(있으면 계열 값 하나로는 적지 못합니다).

#### `max_starts_per_hour` — 한 시간에 기동할 수 있는 횟수 (회/h)

- **무엇인가** — 모터를 한 시간에 몇 번까지 기동해도 되는가의 한도입니다. 계열에 값 하나를 적습니다.
- **사이징에서** — 줄(또는 Batch settings)에 Starts / hour를 적으면 `요구 ≤ 이 값`을 봅니다(Starts). 요구보다 작으면 Fail이고, 계열 값이라 그 계열의 조합이 모두 빠집니다. 결과의 Max starts per hour에도 이 값이 그대로 나옵니다.
- **없으면** — Starts / hour를 적은 줄의 모든 조합이 Check "최대 starts/h 미확인"으로 남습니다. 고를 수는 있지만 그 횟수를 견디는지는 사람이 따로 확인해야 합니다.
- **물을 것** (NOAH 기술) — 계열의 시간당 최대 기동 횟수. ON-OFF 정격과 모듈레이팅 정격에서 값이 다른지도 묻습니다 — 다르면 지금 열(계열에 값 하나)로는 나눠 적지 못합니다.

#### `max_turns` — 최대 출력 회전수 (turns)

- **무엇인가** — 한 번의 행정(열림 ↔ 닫힘)에 액추에이터 출력축이 돌 수 있는 회전수의 한도입니다. 계열에 값 하나를 적습니다.
- **사이징에서** — 액추에이터가 도는 회전수가 이 값을 넘으면 Check입니다(Limited turns). 조합을 빼지는 않습니다. 액추에이터 회전수는 직결이면 밸브 Turns, 베벨기어 조합이면 Turns × 기어비, 웜기어 조합이면 기어비 ÷ 4입니다. 보기: Turns 60인 밸브에 기어비 6인 베벨기어를 달면 액추에이터는 360회전을 돕니다.
- **없으면** — 비교하지 않습니다. 경고도 나오지 않으므로, 회전수가 많은 줄(긴 스템 · 베벨기어 조합)이 한도를 넘는지 화면으로는 알 수 없습니다.
- **물을 것** (NOAH 기술) — 계열의 최대 출력 회전수, 크기마다 다른지, 넘는 밸브에는 어떻게 하는지(리미트 기어 등).

#### `modulating_torque_pct` — 모듈레이팅 정격 비율 (%)

- **무엇인가** — 조절(모듈레이팅) 운전에 쓸 수 있는 토크가 액추에이터 토크의 몇 %인가입니다. 모듈레이팅 정격 = 액추에이터 토크(토크표의 모터 최대 토크) × 이 값이고, 기어 조합은 그 토크를 기어로 올린 값입니다.
- **사이징에서** — Duty가 Modulating인 줄은 시팅 토크와 따로 `모듈레이팅 요구 ≤ 모듈레이팅 정격`을 봅니다(Low torque) — 모자라면 Fail입니다. 모듈레이팅 요구는 줄의 Modulating torque에 안전율을 넣은 값이고, 그 칸이 비면 시팅 요구 토크입니다. 보기: 액추에이터 토크 100 N·m에 이 값이 50이면 모듈레이팅 정격은 50 N·m입니다 — 같은 밸브라도 ON-OFF 줄보다 큰 크기가 골라집니다. 결과의 Rated Mod. torque · % Modulating torque도 이 값으로 나오고, 모듈레이팅 정격으로 다시 보는 옵션(`Options.modulating_rating` = `Y`)도 이 값을 씁니다.
- **없으면** — Modulating 줄의 모든 조합이 Check "모듈레이팅 정격 비율 미확인"이고 Rated Mod. torque가 빕니다. 기본값을 지어 넣지 않습니다.
- **물을 것** (NOAH 기술) — 모듈레이팅 정격이 최대 토크의 몇 %인지, 크기 · 속도에 따라 달라지는지(달라지면 계열 값 하나로는 적지 못합니다).

#### `stall_factor` — stall 배수

- **무엇인가** — 오작동으로 토크 스위치가 끊지 못해 모터가 멈춰 설 때(stall) 내는 토크가 토크표 최대 토크의 몇 배인가입니다. stall 토크 = 모터 최대 토크 × [기어 MA] × 이 값.
- **사이징에서** — 줄에 MAST(밸브가 견디는 최대 스템 토크 · 추력)를 적었을 때만 봅니다(MAST). stall 토크가 MAST 이하면 OK, 넘으면 Check "토크 스위치 설정과 밸브메이커 확인"입니다. 조합을 빼지는 않습니다. 보기: 모터 최대 100 N·m에 배수 1.8이면 stall은 180 N·m입니다 — MAST가 200 N·m면 OK, 150 N·m면 Check입니다. MAST 추력은 stall 토크가 내는 추력(밸브 추력 × stall 토크 ÷ 밸브 토크)과 비교합니다.
- **없으면** — 1.5배–2배의 띠로 봅니다. 2배로도 MAST 안이면 OK, 아니면 Check "배수 미확인"으로 남습니다 — MAST가 1.5배와 2배 사이에 있는 밸브는 배수를 알기 전에는 판정이 나지 않습니다.
- **물을 것** (NOAH 기술) — 모터가 stall할 때의 토크가 토크표 최대 토크의 몇 배인지, 계열 · 모터에 따라 다른지.

#### `hw_standard` — 표준 핸들 (top · side)

- **무엇인가** — 따로 고르지 않아도 달려 나오는 수동 핸들이 탑인지 사이드인지입니다. 하나만 적습니다.
- **사이징에서** — 판정에는 쓰지 않습니다. Product options의 Actuator handwheel 기본값과 결과 · 데이터시트의 Handwheel Type을 정합니다. Ratio는 그 크기의 `ActuatorSizes.hw_side_ratio` · `hw_top_ratio`에서 옵니다.
- **없으면** — 표준 핸들을 정하지 못합니다 — 핸들을 직접 고르기 전에는 Handwheel Type · Ratio가 빕니다.
- **물을 것** (NOAH 기술) — 계열의 표준 핸들이 무엇인지, 크기에 따라 표준이 달라지는지(달라지면 계열 값 하나로는 적지 못합니다).

#### `default_control` — Item name의 제어 표기 기본값

- **무엇인가** — 제어 옵션을 붙이지 않은 기본 사양을 Item name에 무엇이라고 적는가입니다(예: ON-OFF). 글 하나입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. Item name(크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지)의 제어 자리에, 표기(`Options.item_name_token`)가 있는 옵션이 하나도 붙지 않았을 때 이 글이 들어갑니다.
- **없으면** — 제어 자리가 빠진 Item name이 나옵니다.
- **물을 것** — 없습니다. 견적서 품명에 쓰는 표기를 정해 적습니다.

#### `tcb_gate_mm_min` · `tcb_globe_mm_min` — 완충 베이스(TCB) 추천 동작 속도 (mm/min)

- **무엇인가** — 완충 베이스(TCB — 스프링을 넣어 빠르게 움직일 때의 스템 하중을 받는 Thrust 베이스 옵션)를 권하는 스템 속도입니다. gate 밸브와 globe 밸브의 값을 따로 적습니다.
- **사이징에서** — 추력이 있는 직결 줄에서 스템 속도(Stroke length ÷ 작동시간)가 이 값 이상이면 Check "완충 베이스(TCB) 적용을 확인한다"입니다(Thrust compensation base). 줄의 Type이 Gate면 gate 값, Globe면 globe 값, 둘 다 아니면 낮은 쪽과 비교합니다. 조합을 빼지 않고, 느리다고 OK를 내지도 않습니다. Stroke length가 없는 줄은 보지 않습니다. 보기: Stroke length 200 mm를 20초에 움직이면 스템 속도는 600 mm/min입니다.
- **없으면** — 비교하지 않습니다. 경고가 나오지 않아, 빠른 밸브에 완충 베이스가 필요한지 화면이 알리지 못합니다.
- **물을 것** (NOAH 기술) — 추천 속도가 "이 속도 이상이면 쓴다"는 뜻이 맞는지(지금은 이상으로 읽습니다), gate · globe가 아닌 밸브는 어느 값을 보는지.

### ActuatorSizes

크기 한 행.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 (예: MA01) | 모델 · 토크표 · 가격 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `range` | 계열 — `ActuatorRanges`에 있는 이름 | 계열 값(전원 · 방폭 …)을 이 행에서 찾습니다 | 오류 — [Match]가 막힙니다 |
| `weight_kg` | 무게 (kg) | Weight (Actuator · Total) | Weight가 빕니다 |
| `hw_side_ratio` | 사이드 핸들 비 (:1). 사이드 핸들이 없으면 `N/A` | 그 크기에 있는 핸들 · Handwheel ratio | 핸들은 있는 것으로 보고 Ratio만 빕니다 |
| `hw_side_diameter_mm` | 사이드 핸들 지름 (mm) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `hw_top_ratio` | 탑 핸들 비 (:1). 탑 핸들이 없으면 `N/A` | 그 크기에 있는 핸들 · Handwheel ratio | 핸들은 있는 것으로 보고 Ratio만 빕니다 |
| `hw_top_diameter_mm` | 탑 핸들 지름 (mm) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |

#### `range` — 이 크기가 속한 계열

- **무엇인가** — `ActuatorRanges`에 적힌 계열 이름입니다(예: MA). 글자 그대로 적습니다.
- **사이징에서** — 이 크기의 계열 값(전원 · 방폭 · starts/h · 모듈레이팅 비율 …)을 그 계열 행에서 찾습니다. 줄의 Actuator ranges에서 고른 계열의 크기만 후보가 됩니다.
- **없으면** — 비었거나 `ActuatorRanges`에 없는 이름이면 오류이고 [Match]가 막힙니다.
- **물을 것** — 없습니다.

#### `weight_kg` — 액추에이터 무게 (kg)

- **무엇인가** — 그 크기 액추에이터의 무게입니다. 크기에 값 하나를 적습니다.
- **사이징에서** — 판정에는 쓰지 않습니다. 결과 · 데이터시트의 Weight(Actuator)에 나오고, 기어 조합은 기어 무게(`Gearboxes.weight_kg`)와 더해 Total이 됩니다.
- **없으면** — Weight가 빕니다. 기어 조합은 한쪽 무게만 비어도 Total이 빕니다.
- **물을 것** (NOAH 기술) — 크기별 무게. 모터 kW나 베이스에 따라 달라지는지도 묻습니다 — 지금 열은 크기에 값 하나입니다.

#### `hw_side_ratio` · `hw_top_ratio` — 핸들 비 (:1)

- **무엇인가** — 핸들을 몇 바퀴 돌리면 출력이 한 바퀴 도는가입니다. 사이드 핸들과 탑 핸들의 값을 따로 적고, 그 크기에 없는 핸들은 `N/A`로 적습니다 — 빈 칸과 다릅니다.
- **사이징에서** — 판정에는 쓰지 않습니다. `N/A`가 아닌 핸들이 그 크기에서 고를 수 있는 핸들이 되고(Product options의 Actuator handwheel), 비는 결과 · 데이터시트의 Handwheel Ratio에 나옵니다.
- **없으면** — 핸들은 있는 것으로 보고 Ratio만 빕니다. 없는 핸들을 빈 칸으로 두면 고를 수 있는 핸들로 나옵니다.
- **물을 것** (NOAH 기술) — 크기별로 탑 · 사이드 핸들이 있는지와 각각의 비.

### Actuators

모델 한 행 = 크기 + 출력 플랜지. 플랜지가 둘인 크기는 두 행입니다. 베이스 둘(Thrust · Key)의 값을 적습니다.
Thrust 베이스는 나사 스템을 받아 추력을 받고, Key 베이스(non-thrust)는 보어와 키로 돌립니다. **기어 조합은 늘 Key 베이스로 기어 입력축을 돌립니다.**

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 — `ActuatorSizes`에 있는 이름 | 그 크기의 모델 | 키 — 없는 크기를 가리키면 오류 |
| **`flange`** | 출력 플랜지 (ISO 5210, 예: F10) | 직결의 Flange name · Adaption(줄의 Flange와 비교합니다) · 기어 입력 플랜지와의 짝 · Matching result와 Item name의 크기 뒤 | 키 — `Flanges`에 없는 이름이면 경고 |
| `thrust_max_kn` | Thrust 베이스 최대 추력 (kN) | Low thrust · Resultant thrust · Rated Thrust (직결) | 추력이 있는 직결 줄이 Not evaluable |
| `thrust_stem_max_mm` | Thrust 베이스 스템 최대 (mm) | Coupling dimension (직결 thrust) · Couplings Max dim | Check "최대 치수 미확인" |
| `thrust_stem_min_mm` | Thrust 베이스 스템 최소 (mm). 아래 한도가 없으면 `0` | Coupling dimension (직결 thrust) | Check "최소 치수 미확인" |
| `key_bore_max_mm` | Key 베이스 보어 최대 (mm) | Coupling dimension (직결 non-thrust) · Adaption(기어 입력축과 비교합니다) | Check |
| `key_bore_min_mm` | Key 베이스 보어 최소 (mm). 아래 한도가 없으면 `0` | Coupling dimension (직결 non-thrust) · Adaption(기어 입력축과 비교합니다) | Check — 모든 기어 조합의 Adaption이 Check로 남습니다 |

#### `flange` — 출력 플랜지 (ISO 5210)

- **무엇인가** — 그 모델이 밸브(또는 기어)에 붙는 장착 플랜지의 이름입니다(예: F10). `Flanges`에 적힌 이름을 글자 그대로 적습니다. 한 크기가 플랜지 둘로 나오면 행도 둘입니다.
- **사이징에서** — 다섯 곳에서 씁니다. ① 직결 줄에 Flange를 적었으면 이 값과 같은지 봅니다(Adaption) — 다르면 Fail이고, Adaption allowed나 Match torque only를 켠 줄은 Check입니다. ② 기어 조합에서는 이 값이 기어의 입력 플랜지 목록(`Gearboxes.input_flanges`)에 있어야 붙는 조합입니다 — 없으면 후보에서 빠집니다. ③ 직결 결과의 Flange name에 나옵니다. ④ 직결 줄에서 이 플랜지의 규격 한도(`Flanges.max_torque_nm` · `max_thrust_kn`)를 조합의 정격 토크 · Resultant thrust와 비교합니다(Flange rating) — 줄에 Flange를 적었으면 그 플랜지의 한도와 비교합니다. ⑤ Matching result와 Item name에 크기 뒤에 붙습니다(`MA03 F16 3.7kW 56rpm` · `MA03/F16/3.7kW/56RPM/ON-OFF`).
- **없으면** — 키라서 비울 수 없습니다. 모델 행이 없는 크기는 토크표와 가격이 있어도 후보가 되지 않습니다.
- **물을 것** (NOAH 기술) — 크기마다 나오는 출력 플랜지(둘 이상이면 모두).

#### `thrust_max_kn` — Thrust 베이스 최대 추력 (kN)

- **무엇인가** — 나사 스템을 받는 Thrust 베이스가 견디는 축 방향 힘(추력)의 한도입니다. 지금 값은 NOAH MA 카탈로그 베이스 표(p.8)의 "최대 추력"입니다 — 같은 표의 "최대토크"는 옛 정보로 확인되어 원본에서 뺐고(2026-12-15), 이 추력 값이 맞는지는 아직 확인하지 못했습니다.
- **사이징에서** — 직결의 추력 한도입니다. 추력이 있는 직결 줄에서 `요구 추력 ≤ 이 값`을 봅니다(Low thrust) — 모자라면 Fail입니다("베이스 125 < 132.0 kN"). 요구 추력은 줄의 밸브 추력에 안전율을 넣은 값입니다. 또 토크 스위치를 정격까지 쓸 때 나오는 추력(밸브 추력 × 정격 토크 ÷ 밸브 토크)이 이 값을 넘으면 Check "설정 토크를 낮춘다"입니다(Resultant thrust). 결과의 Rated Thrust · % Seating thrust도 이 값에서 나옵니다. 그 모델 플랜지의 규격 추력(`Flanges.max_thrust_kn`, ISO 5210)이 이 값보다 작아도 한도는 이 값입니다 — 규격 값을 넘는 것은 Flange rating이 Check로 알립니다(보기: F14 모델은 이 값 125 kN이 한도이고, 요구 추력이 규격 값 100 kN을 넘으면 떨어뜨리지 않고 Check "밸브 플랜지를 밸브메이커에 확인한다"). 기어 조합에서는 쓰지 않습니다 — 추력은 기어가 받습니다. Coupling type을 thrust로 정했는데 추력 값이 없는 줄(밸브메이커가 추력을 주지 않은 줄)은 비교하지 않고 Check "Valve required thrust가 없다 — 추력은 비교하지 않았다 (베이스 최대 … kN)"로 이 값을 보입니다.
- **없으면** — 추력을 적은 직결 줄에서 그 모델이 Not evaluable "베이스 최대 추력이 비었다"입니다 — 고를 수 없습니다. 플랜지의 규격 추력을 대신 쓰지 않습니다.
- **물을 것** (NOAH 기술) — 크기 · 플랜지별 Thrust 베이스의 최대 허용 추력. 카탈로그 베이스 표의 값(67 · 125 · 160 · 265 · 395 · 670 · 1,050 kN)이 지금도 맞는 값인지.

#### `thrust_stem_max_mm` · `thrust_stem_min_mm` — Thrust 베이스가 받는 스템 지름 (mm)

- **무엇인가** — 나사 스템을 받는 Thrust 베이스에 끼울 수 있는 밸브 스템 지름의 최대 · 최소입니다. 아래 한도가 없으면 최소에 `0`을 적습니다.
- **사이징에서** — 추력이 있는 직결 줄에 Coupling dimension(스템 지름)을 적으면 `최소 ≤ 스템 ≤ 최대`를 봅니다(Coupling dimension). 벗어나면 Fail로 그 모델이 빠집니다(Match torque only를 켠 줄은 Check). 결과의 Couplings Max dim에 최대가 나옵니다. 스템 지름을 적지 않은 thrust 줄은 비교하지 않고 Check "Coupling dimension이 없다 — 스템 지름은 비교하지 않았다 (… 최대 … mm)"로 최대를 보입니다.
- **없으면** — 최대가 비면 Check "최대 치수 미확인", 최대 안인데 최소가 비면 Check "최소 치수 미확인"입니다. 스템이 들어가는지 도면으로 따로 봐야 합니다.
- **물을 것** (NOAH 기술) — 크기 · 플랜지마다 Thrust 베이스에 가공할 수 있는 스템 지름의 최대. 최소는 묻지 않습니다 — 스템 너트는 가공하지 않은 채 와서 스템에 맞춰 가공하므로 아래 한도가 없습니다. 최소에는 `0`을 적습니다.

#### `key_bore_max_mm` · `key_bore_min_mm` — Key 베이스 보어 (mm)

- **무엇인가** — 보어와 키로 축을 돌리는 Key 베이스(non-thrust)에 낼 수 있는 축 구멍 지름의 최대 · 최소입니다. 아래 한도가 없으면 최소에 `0`을 적습니다.
- **사이징에서** — 두 곳에서 씁니다. ① 추력이 없는 직결 줄에 Coupling dimension(축 지름)을 적으면 `최소 ≤ 축 ≤ 최대`를 봅니다(Coupling dimension) — 벗어나면 Fail입니다(Match torque only를 켠 줄은 Check). ② 기어 조합은 늘 Key 베이스로 기어 입력축을 돌리므로, 기어 입력축 최대 지름(`Gearboxes.input_shaft_max_mm`)을 이 구간과 비교합니다(Adaption) — 안이면 붙는 조합이고, 최소에 못 미치면 후보에서 빠지고, 최대를 넘으면 더 가는 축이 되는지 확인하라는 Check입니다.
- **없으면** — ①은 Check "최대 치수 미확인" · "최소 치수 미확인"입니다. ②는 하나만 비어도 그 모델의 모든 기어 조합이 Check "원본에 없는 값: 베이스 보어 …"로 남습니다 — 기어 쪽 값이 다 차 있어도 OK가 되지 못합니다.
- **물을 것** (NOAH 기술) — 크기 · 플랜지별 Key 베이스 보어의 최대. 최소는 묻지 않습니다 — 보어는 축이나 기어 입력축에 맞춰 가공하므로 아래 한도가 없습니다. 최소에는 `0`을 적습니다.

### ActuatorSpeeds

토크표 한 칸이 한 행입니다 (크기 × 상 × kW × Hz × rpm).

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 — `ActuatorSizes`에 있는 이름 | 그 크기의 속도 행 | 키 — 없는 크기를 가리키면 오류 |
| **`phase`** | 상 (3 · 1) | 줄의 Phase와 같은 행만 후보가 됩니다 | 키 |
| **`motor_kw`** | 모터 출력 (kW) | Matching result 이름 · 가격 행(`ActuatorPrices`)을 찾는 키 | 키 |
| **`frequency_hz`** | 주파수 (50 · 60 Hz) | 줄의 Frequency와 같은 행만 후보가 됩니다 | 키 |
| **`rpm`** | 출력 회전수 (rpm) | Stroke time · Output RPM · Gearbox RPM | 키. 0 이하는 오류 |
| `max_torque_nm` | 최대 토크 (N·m) | Rated Torque · Low torque · MAST의 stall · 토크 스위치 설정 % | 그 조합이 Not evaluable |
| `rated_torque_nm` | 정격 토크 (N·m) | 지금 판정에 쓰지 않습니다 (점검: 정격 ≤ 최대) | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |

#### `size` · `phase` · `motor_kw` · `frequency_hz` — 토크표의 한 칸을 가리키는 값

- **무엇인가** — 토크표의 그 칸이 어느 크기 · 상 · 모터 출력(kW) · 주파수의 것인가입니다. `rpm`과 함께 다섯이 키입니다.
- **사이징에서** — 줄의 Phase · Frequency와 같은 행만 후보가 됩니다. 크기 · kW · rpm은 Matching result의 이름이 되고, 크기와 kW는 가격 행(`ActuatorPrices`)을 찾는 키입니다.
- **없으면** — 키라서 비울 수 없습니다. 줄의 상 · Hz에 맞는 행이 하나도 없는 계열은 후보가 없습니다 — 줄의 Warnings에 "원본에 … 크기 · 속도 값이 없어 이 계열은 후보가 없다"로 나옵니다.
- **물을 것** (NOAH 기술) — 토크표에 있는 크기 × 상 × kW × Hz의 칸 전부. 50 Hz와 60 Hz는 행을 따로 적습니다.

#### `rpm` — 출력 회전수 (rpm)

- **무엇인가** — 그 모터 · 주파수에서 액추에이터 출력축이 도는 속도입니다.
- **사이징에서** — 작동시간을 정합니다(Stroke time): 작동시간 = 액추에이터 회전수 ÷ rpm × 60초. 액추에이터 회전수는 직결이면 밸브 Turns, 베벨기어 조합이면 Turns × 기어비, 웜기어 조합이면 기어비 ÷ 4입니다. 이 시간이 요구 시간의 허용 구간(Time tolerance − % … + %) 밖이면 Fail입니다(Match torque only를 켠 줄은 Check). 보기: Turns 30인 밸브를 60 rpm 직결로 돌리면 30초입니다. 결과의 Output RPM · Linear speed와 기어 최대 입력 회전수와의 비교(Gearbox RPM)에도 씁니다.
- **없으면** — 키라서 비울 수 없습니다. 0 이하는 오류입니다.
- **물을 것** (NOAH 기술) — 토크표의 kW · Hz별 출력 rpm.

#### `max_torque_nm` — 최대 토크 (N·m)

- **무엇인가** — 토크표의 그 칸(크기 · 모터 · 속도)에 적힌 최대 토크입니다. 사이징은 이 값을 그 액추에이터가 낼 수 있는 토크로 씁니다.
- **사이징에서** — 사이징의 중심 값입니다. 액추에이터 토크 = 이 값이고(직결에서는 이 값이 정격입니다), `요구 토크 ≤ 정격 토크`를 봅니다(Low torque) — 모자라면 Fail입니다. 카탈로그 베이스 표(p.8)의 "최대토크"는 옛 정보라 쓰지 않습니다(NOAH 확인 2026-12-15) — 그 값으로 토크를 제한하지 않습니다. 요구 토크는 줄의 밸브 토크에 안전율을 넣은 값이고, 기어 조합의 정격은 이 토크에 기어 MA를 곱한 값입니다. % Seating torque(정격 ÷ 밸브 토크 × 100), 모듈레이팅 정격, 토크 스위치 설정 %(필요한 액추에이터 토크 ÷ 이 값 × 100), MAST와 비교하는 stall 토크도 이 값에서 나옵니다.
- **없으면** — 그 칸의 조합은 Not evaluable "최대 토크가 비었다"입니다 — 고를 수 없습니다.
- **물을 것** (NOAH 기술) — 토크표 칸마다의 최대 토크. 토크 스위치의 설정 눈금(%)이 이 값을 100 %로 하는지도 묻습니다 — 지금은 그렇게 보고 설정 %를 보여 주기만 합니다(판정에는 쓰지 않습니다).

### GearboxRanges

기어 계열 한 행.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`series`** | 기어 계열 (예: SBWG) | 줄의 Gearbox ranges에서 고르는 이름. 기어 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `maker` | 제조사 | 설명 | 세지 않습니다 |
| `gear_type` | 종류 (worm = part-turn 밸브, bevel = multi-turn 밸브) | 어느 밸브의 후보가 되는지와 계산 방식(입력 회전수 · 추력 · 스템)을 정합니다 | 그 계열의 기어는 후보가 되지 않습니다 (경고) |
| `input_type` | 입력 형식 | 설명 | 세지 않습니다 |
| `ip` | 외함 등급 | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `exp` | 방폭으로 나오는가 (Y · N) | Enclosure — 기어 조합 | Explosionproof 줄의 기어 조합이 Check |
| `description` | 설명 | 설명 | 세지 않습니다 |

#### `gear_type` — 기어의 종류 (worm · bevel)

- **무엇인가** — 그 계열이 웜기어인지 베벨기어인지입니다. 하나만 적습니다.
- **사이징에서** — 그 계열의 계산 방식을 통째로 정합니다. worm은 part-turn 밸브의 후보이고 액추에이터 회전수 = 기어비 ÷ 4(90° 회전)이며, 밸브 추력을 받지 않고, 조합의 작동시간이 5초보다 짧으면 Fail입니다(Match torque only를 켠 줄은 Check). bevel은 multi-turn 밸브의 후보이고 액추에이터 회전수 = Turns × 기어비이며, 밸브 추력을 기어가 받습니다(`Gearboxes.max_thrust_kn`). 밸브 치수를 비교하는 열(`Gearboxes.bore_max_mm` · `stem_max_mm`)도 종류에 따라 갈립니다.
- **없으면** — 그 계열의 기어는 후보가 되지 않습니다(점검 경고).
- **물을 것** — 없습니다. 기어 계열의 종류는 카탈로그에서 바로 압니다.

#### `exp` — 기어가 방폭으로 나오는가 (Y · N)

- **무엇인가** — 그 기어 계열을 방폭 사양의 줄에 쓸 수 있는가입니다. `Y` · `N` 가운데 하나를 적습니다.
- **사이징에서** — Enclosure type이 Explosionproof인 줄의 기어 조합에서 액추에이터와 따로 봅니다(Enclosure). `Y`면 OK, `N`이면 Fail이고 그 계열의 기어가 든 조합이 모두 빠집니다.
- **없으면** — Explosionproof 줄의 기어 조합이 모두 Check "방폭 미확인"입니다 — 액추에이터가 `Y`여도 OK가 되지 않습니다.
- **물을 것** (삼보) — 계열별로 방폭 사양에 쓸 수 있게 나오는지.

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
| `max_input_rpm` | 최대 입력 회전수 (rpm) | Gearbox RPM | 비교하지 않습니다 |
| `input_flanges` | 입력 플랜지 (ISO 5210) — 붙는 것 모두. 여럿이면 세로줄로 나눕니다 | Adaption — 액추에이터 모델의 출력 플랜지가 이 목록에 있어야 붙습니다 | 그 기어의 조합이 Check |
| `input_shaft_max_mm` | 입력축 최대 지름 (mm) — 카탈로그의 Max. ΦD | Adaption — Key 베이스 보어 최소–최대와 비교합니다 | 그 기어의 조합이 Check |
| `output_flanges` | 출력 플랜지. 여럿이면 세로줄로 나눕니다 | Adaption(줄의 Flange와 비교합니다) · Flange name · 조합의 플랜지 고르기(Flange rating · Product options의 Flange) · Matching result와 Item name의 기어 뒤 | Flange를 적은 줄이 Check "출력 플랜지 미확인" |
| `bore_max_mm` | 키 보어 최대 (mm) — 웜의 보어, 베벨의 KEY | Coupling dimension (웜 · 베벨 non-thrust) · Couplings Max dim | 치수를 적은 줄이 Check |
| `stem_max_mm` | TW 나사 스템 최대 (mm) — 베벨. 웜은 `N/A` | Coupling dimension (베벨 thrust) · Couplings Max dim | 치수를 적은 줄이 Check |
| `weight_kg` | 무게 (kg) | Weight (Gearbox · Total) | Weight가 빕니다 |

#### `gearbox` · `series` — 기어 품명과 계열

- **무엇인가** — `gearbox`는 기어 한 종의 품명(키)이고, `series`는 그 기어가 속한 계열입니다 — `GearboxRanges`에 적힌 이름을 글자 그대로 적습니다.
- **사이징에서** — 품명은 Matching result · Item name에 나오고 가격 행(`GearboxPrices`)을 찾는 키입니다. 계열은 종류(웜 · 베벨)와 방폭 값을 찾는 데 쓰고, 줄의 Gearbox ranges에서 고른 계열의 기어만 후보가 됩니다. 결과의 Range name에도 붙습니다.
- **없으면** — 품명은 키라 비울 수 없습니다. 계열이 비었거나 `GearboxRanges`에 없는 이름이면 오류이고 [Match]가 막힙니다.
- **물을 것** — 없습니다. 품명은 카탈로그 · 가격표와 같은 글자로 적습니다.

#### `ratio` — 기어비 (:1)

- **무엇인가** — 기어 입력축이 몇 바퀴 돌 때 출력이 한 바퀴 도는가입니다.
- **사이징에서** — 액추에이터가 돌아야 하는 회전수와 작동시간을 정합니다(Stroke time). 베벨기어: 액추에이터 회전수 = 밸브 Turns × 기어비. 웜기어: 기어비 ÷ 4(90° 회전). 작동시간 = 그 회전수 ÷ rpm × 60초. 보기: 기어비 40인 웜기어를 24 rpm 액추에이터로 돌리면 10회전 ÷ 24 × 60 = 25초입니다. 결과의 Output RPM(베벨기어: rpm ÷ 기어비) · Gearbox Ratio와 Limited turns에도 씁니다. 토크 계산에는 쓰지 않습니다 — 토크는 `mech_advantage`로 합니다.
- **없으면** — 그 기어가 든 조합은 Not evaluable "…가 비었다"입니다 — 고를 수 없습니다.
- **물을 것** (삼보) — 품명별 기어비.

#### `mech_advantage` — 기계적 이득 (MA)

- **무엇인가** — 기어에 넣은 토크가 출력에서 몇 배가 되는가입니다(출력 토크 ÷ 입력 토크). 기어비와 다른 값입니다 — 효율이 들어 있어 보통 기어비보다 작습니다.
- **사이징에서** — 토크 계산의 곱수입니다. 밸브 쪽 정격 토크 = (액추에이터 토크와 기어 최대 입력 중 작은 값) × MA이고, 기어 최대 출력을 넘지 않습니다(Rated Torque · Low torque). 거꾸로 기어에 필요한 입력 토크 = 요구 토크 ÷ MA이고 이것을 기어 최대 입력과 비교합니다(Gearbox). 보기: 요구 토크 1,000 N·m에 MA 10이면 액추에이터는 100 N·m를 내야 합니다. 토크 스위치 설정과 MAST의 stall 토크에도 곱합니다.
- **없으면** — 그 기어가 든 조합은 Not evaluable "…가 비었다"입니다 — 고를 수 없습니다.
- **물을 것** (삼보) — 품명별 기계적 이득(MA) — 기어비가 아니라 토크가 몇 배가 되는가의 값.

#### `max_input_torque_nm` — 기어 최대 입력 토크 (N·m)

- **무엇인가** — 기어 입력축에 넣어도 되는 토크의 한도입니다.
- **사이징에서** — 두 가지를 봅니다(Gearbox). ① 기어에 필요한 입력 토크(요구 토크 ÷ MA)가 이 값을 넘으면 Fail입니다. ② 액추에이터 토크가 이 값보다 크면 정격 토크를 이 값까지만 넣은 것으로 계산하고 Check "토크 스위치를 최대 입력 이하로 설정"을 남깁니다 — 액추에이터가 기어의 한도보다 큰 토크를 낼 수 있다는 알림입니다.
- **없으면** — 그 기어의 모든 조합이 Check "최대 입력 토크 미확인"이고, 액추에이터 토크를 그대로 넣는 것으로 계산합니다.
- **물을 것** (삼보) — 품명별 최대 허용 입력 토크.

#### `max_output_torque_nm` — 기어 최대 출력 토크 (N·m)

- **무엇인가** — 기어가 밸브 쪽으로 낼 수 있는 토크의 한도입니다.
- **사이징에서** — 밸브 쪽 정격 토크의 상한입니다 — 액추에이터 토크 × MA가 이 값보다 커도 정격은 이 값입니다(Rated Torque · Low torque). 보기: 액추에이터 150 N·m × MA 10 = 1,500 N·m라도 최대 출력이 1,200 N·m면 정격은 1,200 N·m입니다. 결과의 Gearbox Torque에 나옵니다.
- **없으면** — 그 기어가 든 조합은 Not evaluable "…가 비었다"입니다 — 고를 수 없습니다.
- **물을 것** (삼보) — 품명별 최대 출력 토크.

#### `max_thrust_kn` — 기어 최대 추력 (kN)

- **무엇인가** — 베벨기어가 받는 밸브 스템 추력의 한도입니다. 웜기어는 추력을 받지 않으므로 `N/A`를 적습니다.
- **사이징에서** — 베벨기어 조합에서는 밸브 추력을 액추에이터 베이스가 아니라 기어가 받습니다. 추력이 있는 줄에서 `요구 추력 ≤ 이 값`을 보고(Low thrust) 모자라면 Fail입니다 — 토크가 남아도 그 기어는 빠집니다. 토크 스위치를 정격까지 쓸 때 나오는 추력(밸브 추력 × 정격 토크 ÷ 밸브 토크)이 이 값을 넘으면 Check "설정 토크를 낮춘다"입니다(Resultant thrust). 결과의 Rated Thrust · Gearbox Thrust에 나옵니다. Coupling type을 thrust로 정했는데 추력 값이 없는 줄은 비교하지 않고 Check로 이 값을 보입니다.
- **없으면** — 추력을 적은 줄에서 그 베벨기어의 조합이 Not evaluable "… 최대 추력이 비었다"입니다 — 고를 수 없습니다.
- **물을 것** (삼보) — 베벨기어 품명별 최대 허용 추력.

#### `max_input_rpm` — 기어 최대 입력 회전수 (rpm)

- **무엇인가** — 기어 입력축을 돌려도 되는 속도의 한도입니다.
- **사이징에서** — 액추에이터 rpm이 이 값을 넘으면 Check입니다(Gearbox RPM). 조합을 빼지는 않습니다.
- **없으면** — 비교하지 않습니다. 경고가 나오지 않아, 빠른 액추에이터를 단 조합이 기어의 한도를 넘는지 화면으로는 알 수 없습니다.
- **물을 것** (삼보) — 품명별 최대 허용 입력 회전수.

#### `input_flanges` · `input_shaft_max_mm` — 기어의 입력 쪽 (액추에이터가 붙는 곳)

- **무엇인가** — 액추에이터를 올릴 수 있는 기어 입력 플랜지(ISO 5210)의 이름 모두와, 기어가 낼 수 있는 입력축의 가장 굵은 지름입니다. 삼보 카탈로그 p.20(M·O·V Type Selection Chart)이 이 꼴로 적습니다 — 플랜지는 F10 · F14 · F16 · F25 · F30 · F35 · F40 가운데 붙는 것(Support Type은 F30까지), 축은 Max. ΦD. 그대로 옮겨 적습니다(예: `F10|F14|F16|F25|F30|F35|F40`, `35`).
- **사이징에서** — 그 기어가 그 액추에이터에 붙는가를 봅니다(Adaption). 액추에이터 모델의 출력 플랜지(`Actuators.flange`)가 이 목록에 없으면 그 조합은 후보에서 빠집니다. 입력축 최대 지름은 Key 베이스 보어(`Actuators.key_bore_min_mm` · `key_bore_max_mm`)와 비교합니다 — 보어는 축에 맞춰 가공하므로 최대 지름이 보어 최대 안이면 붙는 조합(OK)입니다. 보어 최대보다 굵으면 기어가 더 가는 축으로 나와야 붙는데, 카탈로그는 최대만 적어 Check "축을 … 이하로 낼 수 있는지 확인필요"로 남기고 후보에서 빼지 않습니다. 가장 굵은 축도 보어 최소에 못 미치면 후보에서 빠집니다.
- **없으면** — 하나라도 비면 그 기어의 모든 조합이 Check "원본에 없는 값: 기어 입력 플랜지 · 입력축"으로 남습니다. 붙지 않는 조합이 제외되지 않아 Matched · Alternatives가 길어지고, 붙는지를 사람이 도면으로 봐야 합니다.
- **물을 것** (삼보) — 카탈로그 p.20에 없는 기어의 입력 플랜지와 입력축 최대 지름. 그리고 입력축을 Max. ΦD보다 가늘게 만들어 주는지 — 그러면 보어가 작은 액추에이터에도 붙어 위의 Check가 풀립니다.

#### `output_flanges` — 기어 출력 플랜지

- **무엇인가** — 기어가 밸브에 붙는 플랜지의 이름입니다. 여럿으로 나오면 세로줄로 나눠 모두 적습니다(`F14|F16`). 여기 적은 이름은 줄 · Batch settings의 Flange 칸에서 고를 수 있는 이름이 됩니다(모델의 `flange`와 함께).
- **사이징에서** — 줄에 Flange를 적었으면 이 목록에 있는지 봅니다(Adaption). 없으면 Fail이고, Adaption allowed를 켠 줄은 Check "어댑터가 필요하다", Match torque only를 켠 줄도 Check입니다. Flange를 적지 않은 줄에서는 이 목록의 플랜지마다 규격 한도를 조합의 정격 토크 · Resultant thrust와 비교해 조합의 플랜지를 하나 정합니다 — 한도 안의 가장 작은 것이 기본이고, Product options의 Flange에서 이 목록의 다른 플랜지로 바꿀 수 있습니다. 그 플랜지가 기어 조합 결과의 Flange name이고, Flange rating은 그 플랜지 한 줄이며, Matching result · Item name의 기어 뒤에 붙습니다(`… / SB-V55M F40`).
- **없으면** — Flange를 적은 줄에서 그 기어의 조합이 Check "출력 플랜지 미확인"입니다. Flange를 적지 않은 줄에서는 그 기어의 Flange rating을 비교하지 않습니다(경고가 나오지 않습니다) — 이름에도 기어 뒤의 플랜지가 붙지 않습니다.
- **물을 것** (삼보) — 품명별 밸브 쪽 플랜지(고를 수 있는 것 모두).

#### `bore_max_mm` · `stem_max_mm` — 기어가 받는 밸브 축 · 스템 (mm)

- **무엇인가** — `bore_max_mm`은 키로 돌리는 축 구멍의 최대 지름입니다(웜기어의 보어, 베벨기어의 KEY 형). `stem_max_mm`은 베벨기어가 받는 나사 스템(TW 형)의 최대 지름이고, 웜기어는 `N/A`입니다.
- **사이징에서** — 기어 조합에서 줄에 Coupling dimension을 적으면 `밸브 치수 ≤ 이 값`을 봅니다(Coupling dimension). 추력이 있는 줄의 베벨기어는 `stem_max_mm`, 웜기어와 추력이 없는 줄의 베벨기어는 `bore_max_mm`과 비교합니다. 넘으면 Fail입니다(Match torque only를 켠 줄은 Check). 결과의 Couplings Max dim에 나옵니다. Coupling이 thrust인 베벨기어 줄에 스템 지름이 없으면 비교하지 않고 Check로 `stem_max_mm`을 보입니다.
- **없으면** — 치수를 적은 줄에서 그 기어의 조합이 Check "… 미확인"입니다. 밸브 축 · 스템이 들어가는지 도면으로 따로 봐야 합니다.
- **물을 것** (삼보) — 품명별 최대 보어(키)와, 베벨기어는 나사 스템(TW)의 최대 지름.

#### `weight_kg` — 기어 무게 (kg)

- **무엇인가** — 그 기어 한 종의 무게입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. 결과 · 데이터시트의 Weight(Gearbox)에 나오고, 액추에이터 무게(`ActuatorSizes.weight_kg`)와 더해 Total이 됩니다.
- **없으면** — Weight(Gearbox)와 Total이 빕니다.
- **물을 것** (삼보) — 품명별 무게.

### Flanges

플랜지 이름의 기준표이고, 규격이 그 이름에 정한 한도의 표입니다. 모델 · 기어 행에 적는 플랜지 이름이 여기에 있어야 합니다(없으면 경고).
행은 규격의 표 그대로입니다 — multi-turn 쪽 ISO 5210이 열둘(F05–F60), part-turn 쪽 ISO 5211이 열여섯(F03–F100)입니다.
같은 이름이라도 한도는 규격마다 다릅니다(F10: ISO 5210은 100 N·m · 40 kN, ISO 5211은 500 N·m이고 추력은 정하지 않아 `N/A`).
최대 토크 · 추력 · P.C.D · 볼트는 규격의 값이라 제조사에 묻지 않습니다. 두 규격의 표에 없는 이름(지금은 F20)만 그 이름을 쓴 제조사에 묻습니다.
ISO 5211 행의 P.C.D · 볼트는 F07–F16만 적혀 있습니다 — 나머지 열한 행은 규격의 치수 표를 보고 채웁니다(판정에는 쓰지 않습니다).

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`standard`** | 규격 (ISO5210 · ISO5211) | 키 | 키 — 비울 수 없습니다 |
| **`flange`** | 플랜지 이름 (예: F10) | `Actuators.flange` · `Gearboxes.input_flanges` · `output_flanges`가 가리키는 이름 | 키 — 비울 수 없습니다 |
| `max_torque_nm` | 규격이 정한 최대 토크 (N·m) | Flange rating — 조합의 정격 토크와 비교합니다 | 그 플랜지는 토크를 비교하지 않습니다 (경고가 나오지 않습니다) |
| `max_thrust_kn` | 규격이 정한 최대 추력 (kN). ISO 5211은 `N/A` | Flange rating — 추력이 있는 Multi-turn 줄의 Resultant thrust와 비교합니다 | 그 플랜지는 추력을 비교하지 않습니다 (경고가 나오지 않습니다) |
| `pcd_mm` | P.C.D (mm) | 지금 판정에 쓰지 않습니다 | 결과는 달라지지 않습니다 — Blank cells의 `Not read`에 따로 셉니다 |
| `bolts` | 볼트 (예: 4-M10) | 설명 | 세지 않습니다 |

#### `max_torque_nm` · `max_thrust_kn` — 규격이 정한 플랜지의 한도 (N·m · kN)

- **무엇인가** — 그 이름의 플랜지로 넘길 수 있다고 규격이 정한 최대 토크와 최대 추력입니다. 같은 이름이라도 규격마다 다릅니다 — multi-turn 쪽(ISO5210)은 토크와 추력을, part-turn 쪽(ISO5211)은 토크만 정합니다(추력은 `N/A`).
- **사이징에서** — 조합의 밸브 쪽 플랜지의 한도입니다 — 정격 토크를 최대 토크와, 추력이 있는 Multi-turn 줄은 Resultant thrust(정격 토크를 다 쓸 때의 추력)를 최대 추력과 비교합니다(Flange rating). Multi-turn 줄은 ISO5210 행, Part-turn 줄은 ISO5211 행을 봅니다. 줄에 Flange를 적었으면 그 플랜지, 적지 않았으면 그 조합의 플랜지 하나를 봅니다. 기어는 플랜지가 여럿이라, 플랜지마다 한도와 비교해 한도 안의 가장 작은 것을 조합의 플랜지로 정합니다(한도 안인 것이 없으면 요구가 한도 안인 가장 작은 것, 그것도 없으면 가장 큰 것 — 한도가 빈 플랜지는 고르지 않습니다). 다른 플랜지는 Product options의 Flange에서 고르고, 플랜지마다 비교한 것은 그 목록 아래와 Result 탭의 Calculation(출력 플랜지)에 보입니다. 한도 안이면 OK, 넘으면 Check입니다: 요구는 한도 안이고 정격만 넘으면 "설정 토크를 낮추거나 밸브메이커에 정격을 알린다", 요구부터 넘으면 "밸브 플랜지를 밸브메이커에 확인한다". 넘어도 조합을 떨어뜨리지 않습니다 — 제조사 정격이 제 플랜지의 규격 값보다 큰 모델 · 기어가 많습니다(직결의 추력 한도는 제조사의 Thrust 베이스 최대 추력 `Actuators.thrust_max_kn`입니다).
- **없으면** — 그 플랜지는 비교하지 않습니다(경고가 나오지 않습니다). 그 규격에 그 이름의 행이 없을 때(지금은 F20)도 같습니다.
- **물을 것** — 없습니다. 규격의 표에 있는 값입니다. 두 규격에 없는 이름(F20)만 그 이름을 쓴 제조사(삼보)에 한도와 치수를 묻습니다.

### Options

옵션 한 행. 사이징은 액추에이터 · 기어박스로만 하고, 옵션은 조합을 고른 뒤에 붙습니다.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`option`** | 옵션 코드 (예: PCU) | Configuration의 Options · Item name. 옵션 가격 행이 이 이름을 가리킵니다 | 키 — 비울 수 없습니다 |
| `group` | 묶음 (control · signal · fieldbus · enclosure · indicator · power · mechanical · coating · other) | Configuration의 Options에서 묶음 머리가 됩니다. control · signal · fieldbus 묶음은 줄의 Control type에서도 고릅니다 | Control type 목록에 나오지 않고, Options에서는 맨 뒤 `—` 아래에 보입니다 |
| `name` | 이름 | 옵션 목록에 보이는 이름 (`코드 — 이름`. 코드와 같으면 코드만) | 세지 않습니다. 옵션 코드가 보입니다 |
| `description` | 설명 | 설명 | 세지 않습니다 |
| `available_for` | 쓸 수 있는 계열 · 크기. 여럿이면 세로줄로 나눕니다 (예: MA) | 그 조합에 옵션을 쓸 수 있는가 | Problems "가능 여부 미확인" |
| `not_for` | 쓸 수 없는 크기. 없으면 `N/A` | 그 크기에서 "쓸 수 없다" | 쓸 수 없는 크기가 없는 것으로 봅니다 — 결과는 `N/A`와 같습니다. 빈 칸은 Blank cells에 세므로, 없다고 확인했으면 `N/A`로 적습니다 |
| `added_when` | 이 요구가 있으면 기본으로 붙습니다: `duty=Modulating` · `enclosure=Explosionproof` · `supply=option`. 저절로 붙지 않으면 `N/A` | Configuration의 기본 옵션 | 저절로 붙지 않습니다 |
| `item_name_token` | Item name 표기 (예: PCU → MODULATING) | Item name의 제어 자리 | 세지 않습니다. 옵션 코드로 붙습니다 |
| `modulating_rating` | 이 옵션을 붙이면 모듈레이팅 정격으로 다시 보는가 (Y · N) | Item name 아래의 구성 문제(Problems) | 다시 보지 않습니다 |
| `condition` | 조건 글 | 옵션 옆에 보이는 글 | 세지 않습니다 |

#### `group` · `name` — 옵션의 묶음과 이름

- **무엇인가** — `group`은 옵션이 속한 묶음(control · signal · fieldbus · enclosure …)이고, `name`은 옵션 목록에 보이는 이름입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. 묶음이 control · signal · fieldbus인 옵션이 줄의 Control type에서 고르는 목록이 됩니다. Control type으로 고른 옵션은 그 줄의 기본 옵션으로 붙습니다.
- **없으면** — 묶음이 비면 그 옵션은 Control type 목록에 나오지 않습니다. 이름이 비면 옵션 코드가 보입니다.
- **물을 것** — 없습니다.

#### `available_for` · `not_for` — 옵션을 쓸 수 있는 곳

- **무엇인가** — `available_for`는 그 옵션을 쓸 수 있는 계열 · 크기이고, `not_for`는 쓸 수 없는 크기입니다. 여럿이면 세로줄로 나눕니다. 쓸 수 없는 크기가 없으면 `not_for`에 `N/A`를 적습니다.
- **사이징에서** — 조합을 고른 뒤 옵션을 붙일 때 봅니다. 그 크기가 `not_for`에 있으면 Problems "…에서 쓸 수 없다"이고, 그 크기나 계열이 `available_for`에 있으면 쓸 수 있습니다. 쓸 수 없는 크기를 먼저 봅니다 — 계열을 `available_for`에 적고 안 되는 크기만 `not_for`에 적으면 됩니다.
- **없으면** — 어느 쪽에도 없는 크기 · 계열에서는 Problems "가능 여부 미확인"으로 남습니다. 옵션은 붙지만 그 크기에 되는지는 따로 확인해야 합니다.
- **물을 것** (NOAH 기술) — 옵션마다 적용할 수 있는 계열 · 크기와 적용할 수 없는 크기.

#### `added_when` — 이 요구가 있으면 기본으로 붙는다

- **무엇인가** — 그 옵션이 줄의 어떤 요구에서 저절로 붙는가입니다. 적을 수 있는 값은 셋입니다 — `duty=Modulating` · `enclosure=Explosionproof` · `supply=option`. 저절로 붙지 않는 옵션은 `N/A`입니다.
- **사이징에서** — 줄의 Duty가 Modulating이거나, Enclosure type이 Explosionproof이거나, 줄의 전압이 그 계열의 옵션 전압(`ActuatorRanges.volts_option`)이면 그 옵션이 Product options의 기본으로 붙고 가격에 들어갑니다. 기본으로 붙은 옵션을 빼면 Problems에 "이 줄의 요구(…)가 붙이는 옵션인데 빠져 있다"가 남습니다.
- **없으면** — 저절로 붙지 않습니다 — 방폭 줄인데 방폭 옵션 값이 빠진 견적이 나올 수 있습니다.
- **물을 것** (NOAH 기술 · NOAH 영업) — 모듈레이팅 · 방폭 · 옵션 전압 사양이 각각 어느 옵션 코드로 나오는지.

#### `item_name_token` — Item name에 적는 표기

- **무엇인가** — 그 옵션을 붙였을 때 Item name의 제어 자리에 적는 글입니다(예: PCU → MODULATING).
- **사이징에서** — 판정에는 쓰지 않습니다. Item name(크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지)에서, 표기가 있는 옵션은 제어 자리에 이 글로 들어가고 표기가 없는 옵션은 그 뒤에 옵션 코드로 붙습니다.
- **없으면** — 옵션 코드로 붙고, 표기가 있는 옵션이 하나도 없으면 제어 자리에는 계열의 기본 표기(`ActuatorRanges.default_control`)가 들어갑니다.
- **물을 것** — 없습니다. 견적서 품명에 쓰는 표기를 정해 적습니다.

#### `modulating_rating` — 모듈레이팅 정격으로 다시 보는가 (Y · N)

- **무엇인가** — 그 옵션을 붙이면 액추에이터를 모듈레이팅 정격으로 골라야 하는가입니다. `Y` · `N` 가운데 하나를 적습니다.
- **사이징에서** — `Y`인 옵션을 붙였는데 줄의 Duty가 Modulating이 아니면, 모듈레이팅 정격(`ActuatorRanges.modulating_torque_pct`로 낸 값)을 모듈레이팅 요구(없으면 시팅 요구)와 비교합니다. 모자라면 Problems에 "모듈레이팅 정격(최대 토크의 …%)으로 선정한다 — … 줄의 Duty를 Modulating으로 바꿔 다시 Match한다"를 알립니다. ON-OFF로 고른 크기에 모듈레이팅 옵션을 붙여 토크가 모자라게 되는 것을 알리는 장치입니다.
- **없으면** — 다시 보지 않습니다.
- **물을 것** (NOAH 기술) — 어느 옵션이 모듈레이팅 운전용인지.

#### `condition` — 조건 글

- **무엇인가** — 그 옵션을 고를 때 알아야 하는 조건을 적은 글입니다.
- **사이징에서** — 판정에는 쓰지 않습니다. Product options에서 그 옵션 옆에 글 그대로 보입니다 — 그 조합에 쓸 수 있는지를 아는 옵션에만 보입니다.
- **없으면** — 글이 보이지 않습니다.
- **물을 것** — 없습니다. 옵션을 고르는 사람이 알아야 할 조건이 있으면 적습니다.

### Meta

가격표가 어느 것인지 적는 네 행입니다.

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`item`** | 항목: name · currency · date · basis | 키 | 키 — 비울 수 없습니다 |
| `value` | 값 — 가격표 이름 · 통화 · 날짜 · 기준(원가인가 판매가인가) | name · date · currency는 Data Admin의 "Price list: …". basis는 적어 두는 값입니다 | 그 글이 빠집니다 |

#### `value` — 가격표가 어느 것인가

- **무엇인가** — 네 행(name · currency · date · basis)의 값입니다: 가격표의 이름, 통화, 날짜, 기준(원가인가 판매가인가).
- **사이징에서** — 판정 · 가격 계산에는 쓰지 않습니다. name · date · currency가 Data Admin의 "Price list: …" 글로 보여, 지금 어느 가격표로 견적하는지 알립니다. basis는 적어 두는 값입니다.
- **없으면** — 그 글이 빠집니다. 가격은 그대로 계산합니다.
- **물을 것** (NOAH 영업) — 받은 가격표의 이름 · 날짜와, 그 가격이 원가인지 판매가인지.

### ActuatorPrices

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`size`** | 크기 — `ActuatorSizes`에 있는 이름 | 가격을 찾는 키 | 키 — 없는 크기면 경고 |
| **`motor_kw`** | 모터 출력 (kW) — 토크표(`ActuatorSpeeds`)의 kW와 같아야 합니다 | 가격을 찾는 키 | 키 — 토크표에 없는 kW면 경고 |
| `price_krw` | 가격 (원) | Rank price · 원가 · 단가 | 그 액추에이터가 든 조합의 Rank price · 단가가 미확인 |

#### `price_krw` — 액추에이터 가격 (원)

- **무엇인가** — 크기 × 모터 kW 하나의 가격입니다. 행은 토크표(`ActuatorSpeeds`)의 크기 · kW와 짝이 맞아야 합니다 — rpm은 가격을 가르지 않습니다.
- **사이징에서** — 두 곳에서 씁니다. ① 순위: Rank price = 이 값 + 기어 값(`GearboxPrices.cost_krw` × `markup`)이고, 통과한 조합을 Rank price가 낮은 차례로 세웁니다 — 옵션은 들지 않습니다. ② 견적: 원가 = 이 값 + 옵션 + 기어 값, 단가 = 원가 × 고객 배수(`Customers.multiplier`).
- **없으면** — 그 크기 · kW가 든 조합은 Rank price가 비어 가격을 아는 조합 뒤로 밀리고, 그 줄의 단가 · 금액이 미확인입니다. 가격이 빠진 조합은 값이 싸도 뒤에 서므로 순위가 실제와 달라집니다.
- **물을 것** (NOAH 영업) — 크기 × kW별 가격과 그 가격표의 날짜. 토크표에 있는 크기 · kW 가운데 가격이 없는 칸.

### OptionPrices

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`option`** | 옵션 코드 — `Options`에 있는 이름 | 가격을 찾는 키 | 키 — 없는 옵션이면 경고 |
| **`applies_to`** | 이 가격이 쓰이는 곳: 크기 · 계열 · `*`(모두) | 크기 행 → 계열 행 → `*` 행의 차례로 찾습니다 | 키 — 비울 수 없습니다 |
| `price_krw` | 가격 (원) | 원가 · 단가 | 그 옵션이 붙은 줄의 단가가 미확인 |

#### `applies_to` · `price_krw` — 옵션 가격과 그 가격이 쓰이는 곳

- **무엇인가** — `price_krw`는 옵션 하나의 가격이고, `applies_to`는 그 가격이 어디에 쓰이는가입니다: 크기 이름 · 계열 이름 · `*`(모두). 크기마다 값이 다른 옵션은 크기별로 행을 둡니다.
- **사이징에서** — 사이징 · 순위에는 쓰지 않습니다(Rank price에 옵션은 들지 않습니다). 견적의 원가에 더합니다 — 그 조합의 크기 행을 먼저 찾고, 없으면 계열 행, 없으면 `*` 행을 씁니다.
- **없으면** — 맞는 행이 없으면 "가격 행이 없다", 행은 있는데 값이 비면 가격이 미확인이고, 어느 쪽이든 그 옵션이 붙은 줄의 단가 · 금액이 미확인입니다.
- **물을 것** (NOAH 영업) — 옵션별 가격과, 크기 · 계열에 따라 값이 다른지.

### GearboxPrices

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`gearbox`** | 기어박스 품명 — `Gearboxes`에 있는 이름 | 가격을 찾는 키 | 키 — 없는 기어면 경고 |
| `cost_krw` | 원가 (원) | 기어 값 = 원가 × 배율 → Rank price · 원가 · 단가 | 그 기어가 든 조합의 Rank price · 단가가 미확인 |
| `markup` | 배율 (예: 1.2) | 기어 값 = 원가 × 배율 | 그 기어가 든 조합의 Rank price · 단가가 미확인 |

#### `cost_krw` · `markup` — 기어 원가와 배율

- **무엇인가** — `cost_krw`는 기어 한 종을 사 오는 원가이고, `markup`은 그 원가에 곱하는 배율입니다(예: 1.2). 기어 값 = 원가 × 배율.
- **사이징에서** — 기어 값이 Rank price(액추에이터 가격 + 기어 값)에 들어가 기어 조합끼리의 순위를 정하고, 견적의 원가에도 들어갑니다.
- **없으면** — 행이 없거나 둘 중 하나가 비면 "원가 · 배율 미확인"입니다 — 그 기어가 든 조합은 Rank price가 비어 순위가 뒤로 밀리고, 고르면 단가 · 금액이 미확인입니다.
- **물을 것** (NOAH 영업) — 기어 품명별 원가와, 견적에 쓰는 배율.

### Customers

| 열 | 뜻 (단위) | 쓰이는 곳 | 비어 있으면 |
|---|---|---|---|
| **`customer`** | 고객 이름. `*` = 기본 | Batch settings의 Customer와 글자가 같은 행을 씁니다. 없으면 `*` 행 | 키 — 비울 수 없습니다 |
| `multiplier` | 고객 배수 | 단가 = 원가 × 배수 | 단가 · 금액이 미확인 |

#### `multiplier` — 고객 배수

- **무엇인가** — 원가에 곱해 그 고객의 단가를 내는 수입니다. 고객 이름이 `*`인 행이 기본값입니다.
- **사이징에서** — 사이징 · 순위에는 쓰지 않습니다. 단가 = 원가 × 이 값입니다. Batch settings의 Customer와 이름이 글자 그대로 같은 행을 쓰고, 없으면 `*` 행을 씁니다. 견적서에는 단가와 금액만 실립니다 — 원가와 이 배수는 싣지 않습니다.
- **없으면** — 맞는 행도 `*` 행도 없거나 값이 비면 "고객 배수 미확인"이고 단가 · 금액이 나오지 않습니다.
- **물을 것** (NOAH 영업) — 고객별 배수와 기본 배수.

## 5. 지금 무엇을 채우면 되나

아래는 **2026-12-13의 원본** 기준입니다. 지금의 목록은 Data Admin의 경고와 Blank cells가 늘 맞습니다
(배포판으로 받은 이 문서의 끝에는 그 배포판을 만들 때의 점검 결과가 붙어 있습니다).

지금 들어 있는 것: MA 계열 1 · 크기 MA01–MA06 · 모델 7(MA01–03 · MA04 F25 · MA04 F30 · MA05 F35 · MA06 F40) · 토크표 378칸 · 삼보 기어 52종(웜 SBWG · 베벨 SB-V · SB-VH — 출력 플랜지 · 보어 · 스템까지, H형 11종 말고는 입력 플랜지 · 입력축 최대까지) · 플랜지 28(ISO 5210 F05–F60 열둘 · ISO 5211 F03–F100 열여섯) · 옵션 16(줄의 요구가 붙이는 PCU · EXP · HV600 + 2026-12-15에 받은 13).
2026-12-13에 NOAH MA 카탈로그와 삼보 카탈로그 2020으로 MA04–06 모델 행, 기어의 밸브 쪽 값을 채웠습니다 — 무엇을 어디서 옮겼고 무엇을 넣지 않았는지는 `docs/reports/2026-12-13_master_catalog_fill.md`에 있습니다. 그때 같이 넣은 베이스 최대 토크 두 열(Thrust 베이스 · Key 베이스)은 2026-12-15에 원본에서 뺐습니다 — 카탈로그 베이스 표의 "최대토크"가 옛 정보로 확인됐습니다.
같은 날 베이스의 스템 · 보어 최소에는 아래 한도가 없어 `0`을 적었습니다. 기어의 입력 쪽은 열을 카탈로그의 꼴(붙는 플랜지 목록 · 입력축 최대 지름)로 바꿔 삼보 p.20의 41종을 넣었습니다.
2026-12-15에 받은 옵션 13개(SPD · SPL-STAND · SPL-WALL · MECH-IND · LITE · BASIC · MS-X · CPT · HART · MODBUS · PROFIBUS · SIL2 · PAINT)는 `Options`에 줄만 넣었습니다 — 가격은 아직 확인되지 않아 `OptionPrices`에 행이 없습니다. 고를 수는 있고 Item name에도 붙지만, 그 옵션을 고른 줄은 Price 탭의 Cost · Price가 비고 Missing prices에 그 옵션이 나옵니다. 모두 MA 전 크기에 쓸 수 있는 것으로 적었고, 설명 칸은 NOAH MA 카탈로그에 있는 것만 적었습니다. 같이 고를 수 없는 옵션(스탠드형과 벽부착형 · LITE와 BASIC)을 막는 규칙은 없습니다.
예시(`templates\example_batch.xlsx`)의 첫 줄(직결)은 OK입니다. 둘째 · 셋째 줄(웜 · 베벨)이 Check로 나오는 까닭은 Flange rating입니다 —
요구 · 정격 토크가 플랜지의 규격 한도를 넘는다는 계산의 결과라, 빈 칸을 채워도 남습니다.

채우면 풀리는 것이 큰 차례입니다. "아는 곳"은 그 값을 물을 곳입니다.

| 차례 | 채울 것 (시트.열) | 지금 | 채우면 | 아는 곳 |
|---|---|---|---|---|
| 1 | 기어의 입력 쪽: `Gearboxes.input_flanges` · `input_shaft_max_mm` (베벨 H형 11종 — 카탈로그 p.20에 없습니다) | 그 기어 조합의 Adaption이 Check | 붙는 조합은 OK가 되고, 붙지 않는 조합은 후보에서 빠져 Matched가 짧아집니다 | 삼보 |
| 2 | 가격: 기어 14종의 `GearboxPrices` 행, 옵션 15개(PCU 말고 모두 — EXP · HV600과 2026-12-15에 받은 13개)의 `OptionPrices` 행, `Meta.value`의 basis 행 | 그 기어가 든 조합은 Rank price가 비어 순위가 뒤로 밀리고, 그 옵션이 붙은 줄은 단가가 미확인 | 순위와 단가가 나옵니다 | NOAH 영업 |
| 3 | 계열 값: `ActuatorRanges.max_starts_per_hour` · `stall_factor` · `max_turns`, `GearboxRanges.exp` (3행), `Gearboxes.max_input_rpm` (52종) | Starts · Enclosure(기어)는 Check, MAST는 1.5–2배의 띠, Limited turns · Gearbox RPM은 비교하지 않습니다 | 판정이 OK · Fail로 갈립니다 | NOAH 기술 · 삼보 |
| 4 | 무게 · 핸들: `ActuatorSizes.weight_kg` (6행) · `hw_side_ratio` (MA04–06), `Gearboxes.weight_kg` (52종) | 결과와 데이터시트의 Weight · Handwheel ratio가 빕니다. 두 카탈로그에 없는 값입니다 | 그 칸이 찹니다 | NOAH 기술 · 삼보 |
| 5 | `Flanges`의 F20 행 — F20은 ISO 5210 · ISO 5211의 표에 없는 이름이라 규격으로는 채우지 못합니다 | 베벨 3종(SB-V2M · SB-V3M · SB-V2HM)과 웜 6종(SBWG-03M · 03-1SM · 35M · 35-1SM · 04M · 04-1SM)의 출력 플랜지 F20이 `Flanges`에 없다는 경고. F20은 Flange rating도 비교하지 않고, 조합의 기본 플랜지로도 고르지 않습니다 | F20이 어떤 플랜지인지(볼트 원 · 볼트 · 한도) 알면 행을 더하고, 경고가 사라집니다 | 삼보 |
| 6 | 판정에 쓰지 않는 값: `ActuatorSpeeds.rated_torque_nm` (333칸), 핸들 지름 `ActuatorSizes.hw_side_diameter_mm` · `hw_top_diameter_mm`, `Flanges.pcd_mm` (ISO 5211의 11행) | Blank cells의 `Not read`에 따로 셉니다 | 결과는 달라지지 않습니다 — 급하지 않습니다 | NOAH 기술 · ISO 5211의 치수 표 |

Blank cells(와 `python -m sizing check`)는 빈 칸을 이 표의 순서대로 세 묶음으로 나눠 보입니다 — 지금 494칸 가운데
`Sizing`(판정에 쓰는 열 — 차례 1 · 3) 80칸 · `Display only`(결과에 보이기만 하는 열 — 차례 4와 가격표의 basis 행) 62칸 · `Not read`(지금 읽지 않는 열 — 차례 6) 352칸입니다.
차례 2 · 5의 가격 행 · 플랜지 행은 빈 칸이 아니라 없는 행이라 경고로 나옵니다.

원본에 아직 없는 것 — 값이 정해지면 행을 더합니다 (6절).

- **MS 계열** — 계열 · 크기 · 모델 · 토크표 · 가격 행이 없습니다. 최신 토크표를 받은 뒤 넣습니다.
- **핸드휠 림풀** — 비교할 열이 원본에 없어 Rim pull은 늘 Check입니다. 열을 더하는 일은 프로그램을 고치는 일이라 값을 알게 되면 알려 주세요.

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
| Blank cells (unknown) — Sizing n · Display only n · Not read n | 빈 칸(미확인)을 시트 · 열별로 센 것. 그 열을 어디에 쓰는지(Used for)로 세 묶음입니다: `Sizing`(판정 · 후보 · 가격에 씁니다) · `Display only`(결과와 데이터시트에 보이기만 합니다) · `Not read`(지금 읽지 않습니다 — 3.5절) | `Sizing`부터, 5절의 차례로 채웁니다 |

**자주 보는 오류**

| 오류 글 | 까닭 |
|---|---|
| 1행 열 키가 정의와 다르다 | 1행의 이름을 바꿨거나 열을 더했습니다 · 뺐습니다 |
| 2행은 설명 · 단위 행이다 | 값을 2행에 적었습니다 — 3행부터 적습니다 |
| 키가 비었거나 N/A다 · 키가 n행과 겹친다 | 굵은 열이 비었거나 같은 행이 둘입니다 |
| 숫자가 아니다 | 숫자 칸에 글자가 있습니다 (단위 글자 · 쉼표 …) |
| 허용값이 아니다 | 고르는 칸에 2행에 없는 값이 있습니다. 상 · 주파수 목록의 항목도 허용값(3 · 1, 50 · 60)만 됩니다 |
| '…'이 …에 없다 — 이름이 틀렸거나 그 행이 빠졌다 | 가리키는 이름이 위 시트에 없습니다 (오타 · 빠진 행) |
| 0보다 커야 한다 | 숫자 칸(rpm · kW · 토크 · 추력 · 치수 · 무게 · 기어비 · MA · 배수 …)에 0 이하가 있습니다 — 없는 값은 `N/A`, 모르는 값은 빈 칸. 주위온도와 가격만 이 검사를 받지 않습니다 |
| 0 이상이어야 한다 | 스템 · 보어 최소(`thrust_stem_min_mm` · `key_bore_min_mm`)에 음수가 있습니다 — 아래 한도가 없으면 `0` |
| 최소가 최대보다 크다 | 같은 행의 스템 · 보어 · 주위온도 최소가 최대보다 큽니다 — 두 칸을 바꿔 적었는지 봅니다 |
| 0보다 큰 숫자가 아닌 항목 | 전압 목록을 쉼표로 나눴거나 글자 · 0 이하가 있습니다 — 세로줄로 나눕니다 (`380|440`) |
| 파일을 열 수 없다 | 엑셀이 저장하는 중이거나 동기화 중입니다 — 잠시 뒤 [Reload]. 계속되면 엑셀에서 그 파일을 닫습니다 |

**자주 보는 경고**

| 경고 글 | 뜻 |
|---|---|
| Actuators 행이 없는 크기 | 그 크기는 후보가 되지 않습니다 |
| 회전 형식이 … — 이 계열의 액추에이터는 후보가 되지 않는다 | `ActuatorRanges.turn_type`이 `Multi-turn`이 아니거나 비었습니다. 프로그램은 Multi-turn 액추에이터만 다룹니다 |
| …Prices 행이 없는 액추에이터 · 기어박스 · 옵션 | 그것이 든 조합의 Rank price · 단가가 미확인입니다 |
| '…'이 Flanges.flange에 없다 | 플랜지 이름이 기준표에 없습니다 — 오타이거나 `Flanges`에 행이 없습니다 |
| … 기어에는 없는 값이다 — N/A로 적는다 | 웜기어의 추력 · 스템 칸이 빈 칸입니다 |
| MA … ≥ 비 · 최대 입력 × MA ≠ 최대 출력 · TW < KEY · 정격 > 최대 · kW가 큰데 토크 · 가격이 작다 | 값끼리 맞지 않습니다 — 옮겨 적다가 틀린 것일 수 있으니 원문서와 다시 비교합니다 |
| 기본 배수(*) 행이 없다 | `Customers`에 이름이 없는 고객의 단가가 미확인이 됩니다 |

**결과로 확인하기**

원본을 다시 읽으면 이미 Match한 줄은 Not sized로 돌아갑니다. [Match]를 다시 누릅니다.

- 예시로 보기: Home → New batch → [Import Excel]로 `templates\example_batch.xlsx`를 넣고 [Match] → 줄을 눌러 Result 탭의 Warnings를 봅니다.
  판정 글에 "미확인"이 든 줄이 원본의 빈 칸에서 온 것입니다.
- 값을 채우고 [Reload] → [Match]를 하면 그 Check가 OK(또는 Fail)로 바뀝니다. 바뀌지 않으면 다른 행 · 다른 열을 채운 것입니다 —
  판정 글에 적힌 이름(예: "MA02 F14 THRUST")이 채울 행입니다.
- 기어의 입력 플랜지 · 입력축을 채우면 Alternatives 탭의 Matched 수가 줄어듭니다. 붙지 않는 조합이 후보에서 빠진 것입니다.

고친 원본을 보낼 때는 `master\sizing.xlsx` · `master\prices.xlsx` 파일을 그대로 보냅니다. `prices.xlsx`는 내부 자료입니다.
