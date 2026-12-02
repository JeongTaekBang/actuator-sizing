# 설계 지도 — actuator-sizing

이 문서는 숲을 보는 지도다. 결정과 이유는 `docs/DESIGN.md`, 작업 규칙은 `CLAUDE.md`, SST에서 확인한 것은 `docs/sst.md`에 있다.
코드나 원본이 바뀌어 이 지도와 다르면 이 지도도 고친다. (2026-12-02 다시 짓기 P0–P5 뒤)

**한 줄로:** NOAH 전동 액추에이터 MA · MS와 삼보 기어박스(베벨 SB-V(H), 웜 SBWG)를 Rotork SST처럼 사이징하는 도구다.
배치(밸브 줄 여럿) → [Match] → 줄마다 조합 거르기 · 순위(Matching result) → Product options · 가격(Item name) → SST 양식 데이터시트.
화면은 SST 배치 한 화면이다.

---

## 1. 큰 그림 — 데이터가 흐르는 길

```mermaid
flowchart LR
    subgraph MASTER["master/ (source of truth, 사람이 채운다)"]
        M1["sizing.xlsx<br/>계열 → 크기 → 모델 · 속도<br/>기어 계열 → 웜 · 베벨"]
        M2["configuration.xlsx<br/>Product options"]
        M3["prices.xlsx (내부)"]
    end
    subgraph CORE["sizing/"]
        R["master/ 읽기 · 점검 · 불러온 기록"]
        D["domain/ 나무 · 요구 · 조합 · 규칙 · 순위 · 구성 · 가격"]
        S["service/ SizingSession (배치 · 줄)"]
        O["output/ 데이터시트"]
    end
    IN["SST Batch 엑셀 (밸브 줄)"] --> B["batch.py"] --> S
    MASTER --> R --> D --> S
    ISG["Inside Sales Guide · docs/sst.md"] -.->|"규칙의 근거 (docstring 쪽수)"| D
    S --> APP["app/ SST 배치 화면"]
    S --> O --> OUT["SST Table A–BC + Item & price 시트"]
    S <--> P["project.py 배치 JSON (자동 저장)"]
```

**층 — 바뀌는 이유가 다르면 파일도 다르다** (CLAUDE.md)

| 층 | 어디 | 하는 일 | 지키는 규칙 |
|---|---|---|---|
| ① 입력 | `sizing/batch.py`, `sizing/project.py` | SST Batch 엑셀을 읽는다(단위 칸 환산). 배치를 `%LOCALAPPDATA%\actuator-sizing\projects`에 저장한다 | 입력 엑셀은 가져오기만 한다 |
| ② 사이징 · 구성 원본 | `master/sizing.xlsx` · `master/configuration.xlsx` | 상속 층(계열 → 크기 → 모델), 기어 계열 → 웜 · 베벨, Product options | 값은 한 층에 한 번, 예외는 Overrides. 빈 칸 = 미확인, N/A = 해당 없음, 0 = 실제 0. 행마다 source + note |
| ③ 가격 | `master/prices.xlsx` | 액추에이터(크기 × kW) · 옵션 · 기어 원가 × 배율 · 고객 배수 | 가격표 이름 · 날짜를 source에 적는다 |
| ④ 판단 | `sizing/domain/` | 나무 → 요구 → 후보 조합 → 규칙 → 순위 → 구성 · 원가 | 순수 코드. 제품 이름 · 상수를 모른다(일반성 시험) |
| ⑤ 출력 | `sizing/output/` | 내용 객체(content)와 엑셀 렌더러(datasheet) | SST Table A–BC |
| ⑥ 화면 | `app/`, `main.py` | SST 배치 화면 | `sizing.service`만 부른다(시험이 막는다) |

---

## 2. 사용자가 걷는 길 — SST 배치 한 화면

```mermaid
flowchart LR
    H["Home<br/>배치 목록 · New batch"] --> BT["Batch<br/>Import Excel · Batch settings"]
    BT --> G["Batch 격자<br/>줄 입력 덮어쓰기 (굵게)"]
    G --> MT["Match<br/>(고른 줄 · 없으면 모두)"]
    MT --> L["줄 고르기<br/>Matched · Product options · 성능 패널"]
    L --> DS["Datasheet"]
    AD["Data Admin<br/>Reload · Load"] -.->|"원본이 바뀌면"| MT
```

| 화면 | 사용자가 하는 일 | 파일 (`app/`) | 서비스 (`SizingSession`) |
|---|---|---|---|
| 앱바 | "Sizing & Selection", Data ✓ · ⚠ 칩 → Data Admin | `layout.py` | `data_ready` |
| Home | 배치 목록 · New batch · Open | `home.py` | `batches` · `new_project` · `open_project` |
| Batch 머리 · 단추 | Batch reference number · Assignee · Customer · Units, [Batch settings] [Import Excel] [Datasheet] | `batch.py` | `import_batch(_path)` · `datasheet` |
| Batch settings | RQM General 기본값 · 안전율 표 · 단위 · 머리말 | `settings_dialog.py` | `settings_form` · `apply_settings_form` |
| Batch 격자 | 열 보기 여섯 · Columns, 칸 고치기(밸브 값 · 줄 입력), [+ Line] [Delete] [Reset] [Match] | `batch.py` | `grid_columns` · `batch_rows` · `edit_cell` · `add_line` · `delete_lines` · `reset` · `match`(스레드) · `match_blocked` |
| 고른 줄 | Matched(대안 → Alt.) · Product options · Output / Coupling / Actuator / Gearbox performance · Warnings · Calculation · Item & price | `batch.py` | `line_detail` · `select` · `set_options` · `set_handwheel` · `apply_options_to_all` |
| Data Admin | 원본 셋의 시트 · 지난번과 달라진 행 · 점검 경고 · 채울 빈 칸, [Reload] [Load] | `admin.py` | `master_status` · `reload_master` · `accept_master` · `blank_cells` |

줄 입력은 상속이다: 격자 칸 = 줄이 덮어쓴 값 ?? Batch settings. 줄을 고치면 그 줄만 Not sized가 되고, Batch settings · 원본이 바뀌면 모든 줄이 Not sized다.

---

## 3. 판단 엔진 — 밸브 한 줄을 고르는 법 (`sizing/domain/`)

```mermaid
flowchart TB
    Q["Requirement = 밸브 줄 + 그 줄의 설정<br/>(Batch settings + 줄 입력, SST a_*)"] --> C{"Turn type ·<br/>Requires gearbox"}
    C -->|"Multi · No/Any"| DIR["DirectDrive: 모델(요구 베이스) × 속도"]
    C -->|"Multi · Yes/Any"| BEV["GearedDrive: 모델(key 베이스) × 속도 × BevelGearbox"]
    C -->|"Part · Yes/Any"| WRM["GearedDrive: 모델(key 베이스) × 속도 × WormGearbox"]
    BEV & WRM --> SCR["미리 거르기 (짝 · 토크 · 추력 · 최소 시간 · 시간 구간, 이유별로 센다)"]
    DIR & SCR --> EV["규칙 차례(STEPS) → 판정 + 계산 근거 + 성능 값 (Evaluation)"]
    EV --> OK{"판정"}
    OK -->|"OK · Check · Input missing"| RANK["순위 (Ranking): 순위 가격 오름차순 · 동순위 =n<br/>Any면 직결 먼저 · 같은 가격은 요구 시간에 가까운 것"]
    OK -->|"Fail · Not evaluable"| REJ["Rejected (이유)"]
    RANK --> BEST["1순위 = Matching result (고르면 Alt.)"]
```

- **나무** (`catalog.py`): ActuatorRange → ActuatorSize(+ Overrides) → ActuatorModel · Speed, GearboxRange → Worm · BevelGearbox. 물려받은 값은 출처를 같이 든다.
- **조합마다 계산하는 것** (이름은 SST `Cb*`, 표에 저장하지 않는다)

  | 조합 | 정격 토크 (CbRatedTorque) | 작동시간 | 추력 · 스템 | 근거 |
  |---|---|---|---|---|
  | 직결 | min(모터 최대, 베이스 한도) | 밸브 turns ÷ rpm × 60 | 추력 ≤ thrust 베이스 최대, 스템 ≤ 베이스 보어 | ISG p.54–72 |
  | 베벨 | min(min(액추에이터, 기어 최대 입력) × MA, 기어 최대 출력) | turns × 비 ÷ rpm × 60 | 추력 ≤ 기어 최대 추력, 스템 ≤ TW(나사) 또는 KEY | ISG p.81 · 84–85 |
  | 웜 | 위와 같다 | Turns to close × 각도/90 ÷ rpm × 60, 최소 5초 | 스템 ≤ 보어 | ISG p.61 · 80–81 |
- **Warnings (RQM 이름):** Low torque · Low thrust · Resultant thrust · Stroke time · Coupling dimension · Adaption · Gearbox · Power supply · Enclosure · Starts · MAST.
- **판정:** ✅ OK · ⚠ Check(빈 칸 · 확인필요 규칙) · ❓ Input missing · ⬜ Not evaluable · ❌ Fail (`Status.text` 한 곳).
- **제품 사실은 데이터다:** 모듈레이팅 % · stall 배수 · max starts/h · 기어 방폭 · 외부 이름 · 기본 계열 · 제어 표기 · 모듈레이팅 정격 점검. 비면 Check.
- **Product options · 가격** (`configuration.py` · `pricing.py`) — 엔진은 옵션을 모른다
  - 기본 옵션 = 그 줄의 Control type 카드 + OptionRules(Modulating → PCU · Explosionproof → EXP · 옵션 전압 → HV600)
  - Item name = 크기/kW/RPM/제어 표기/옵션/기어 (예: `MA03/3.7kW/60RPM/ON-OFF/SB-V2HM`)
  - 순위 가격 = 액추에이터 + 기어 원가 × 배율. 원가 = 액추에이터 + 옵션 + 기어 — 둘 다 `PriceBook.cost(Bom)`. 견적 = 원가 × 고객 배수 × 수량

---

## 4. 데이터 지도 — 원본 엑셀 세 파일 (`sizing/master/schema.py`가 한 곳에서 정의)

| 파일 · 시트 | 행 (2026-12-02) | 무엇 |
|---|---|---|
| sizing · ActuatorRanges | 1 (MA) | 계열 사양 — 자식이 물려받는다 |
| sizing · ActuatorSizes | 3 (MA01–03) | 무게 · 핸들 |
| sizing · Actuators | 3 | 모델 = 크기 + 출력 플랜지, Thrust · Key 베이스 |
| sizing · ActuatorSpeeds | 45 | 크기 × 상 × kW × Hz × rpm → 최대 · 정격 토크 |
| sizing · GearboxRanges | 3 (SBWG · SB-V · SB-VH) | 기어 계열 사양 |
| sizing · WormGearboxes · BevelGearboxes | 3 · 5 | 기어 한 종 |
| sizing · Flanges · Overrides | 9 · 0 | ISO 5210 한도 · 예외 |
| configuration · Options · OptionRules · Exclusions | 3 · 3 · 0 | Product options |
| prices · Meta · ActuatorPrices · OptionPrices · GearboxPrices · Customers | 4 · 10 · 1 · 8 · 1 | 가격 BACK DATA 2024-02-15, 기본 배수 1.25 |

- 내용은 시험이 검증하는 예제 줄에 필요한 행뿐이다. 나머지는 사람이 채우고 쓰면서 검증한다(다시 짓기 전 값은 태그 `v2.6`).
- **무결성 점검** (`checks.py`): 부모 참조 · 짝 · Overrides(물려받는 열만, 대상 행 · 값) 오류는 [Load]를 막는다. 다른 원본 참조 · 값 규칙 · source는 경고.
  빈 칸은 채울 곳별로 센다. 지금: 오류 0 · 경고 1(F20 플랜지) · 빈 칸 NOAH 기술 20 · 삼보 36.
- **빈 원본 틀**: `tools/make_master_templates.py`가 스키마로 만든다(새 원본 · 시험 고정본 · 일반성 시험).

---

## 5. 파일 지도

```
actuatorSizing/
├─ CLAUDE.md · README.md          작업 규칙 · 시작하기
├─ main.py · run_app.bat          화면 진입점 (http://localhost:8510)
├─ docs/  MAP.md(이 지도) · DESIGN.md(지금 설계 · 정한 것 · 열린 질문) · sst.md · rqm.md
├─ master/                        ②③ 원본 엑셀 셋 (sizing · configuration · prices)
├─ sizing/
│  ├─ domain/                     ④ 판단 (순수)
│  │  ├─ values.py · status.py · units.py   N/A · 판정(Status.text) · 단위(kgf 9.8은 여기만)
│  │  ├─ catalog.py               상속 나무: Spec · Origin · ActuatorRange/Size/Model · Speed · GearboxRange · Worm/BevelGearbox
│  │  ├─ requirement.py           Settings(Batch settings) · LINE_INPUTS · line_settings · ValveLine → Requirement
│  │  ├─ combination.py           DirectDrive · GearedDrive — 정격 · 작동시간 · 한도 · 무게 · 미리 거르기
│  │  ├─ matching.py · rules.py   후보 · 규칙 차례(STEPS) · Matcher
│  │  ├─ evaluation.py · ranking.py   Evaluation · Performance(SST Cb*) · 순위
│  │  └─ configuration.py · pricing.py   Product options · Item name · 원가 줄 · 견적
│  ├─ master/                     ②③ schema · reader · checks · registry(불러온 기록) · writer
│  ├─ batch.py · project.py       ① SST Batch 양식 · 배치 JSON v2
│  ├─ service/                    SizingSession(session) · MasterData(master) · forms · views(격자 열 · 줄 · 패널)
│  └─ output/                     ⑤ content.py(값) · datasheet.py(엑셀)
├─ app/                           ⑥ layout · home · batch · settings_dialog · admin · parts
├─ tools/make_master_templates.py 스키마로 빈 원본을 만든다
└─ tests/                         시험 246개 (아래) · builders.py · fixtures/master(예제 원본)
```

---

## 6. 시험 지도 — 무엇을 지키나 (`python -m pytest`, 246개)

| 시험 | 지키는 것 |
|---|---|
| `test_examples.py` | 예제 E1–E3(직결 · 웜 · 베벨): 1순위 = NOAH 선정, 값이 식대로. E4 Product options. 세 줄을 한 배치에 줄 입력으로 |
| `test_generality.py` | 가상 계열 · 웜 · 베벨이 코드 수정 없이 끝까지 돈다. Overrides가 판정을 바꾼다. 경고는 데이터의 제조사를 부른다 |
| `test_domain.py` | 규칙마다 작은 예(빌더): 토크 · 시간 · 추력(0 = 실제 0) · 모듈레이팅 · 전원 · 웜 · 베벨 · 직결 우선 · 줄 입력 · MAST(stall) · 베이스 한도 · Included % · 나무 · 출처 |
| `test_schema.py` · `test_master_io.py` · `test_master_checks.py` | 시트 정의 · 상속 열 · 빈 칸/N/A/0 · 읽기/쓰기 왕복 · 변경 기록 · 무결성 점검 · Overrides · 채울 곳별 빈 칸 |
| `test_batch.py` · `test_project.py` | Batch 가져오기(% 서식 SF · 못 읽는 숫자 · 병합 칸 · Line ID 중복은 [Match]를 막는다) · 배치 파일(덮어쓰지 않음 · 깨진 파일 건너뜀 · 바꿔치기 재시도) |
| `test_service.py` | 배치 · 줄: 줄 입력 상속 · Match/Reset 고른 줄 · 줄 더하기/지우기/고치기 · 대안 고르기 · 고른 대안이 없어지면 알림 · Match 막힘 · 단위 · 격자 열/줄/패널 · 견적 · 자동 저장 |
| `test_app.py` | 화면(user_simulation): SST 구조 · Match → 패널 · 칸 덮어쓰기 · 열 보기 · 줄 단추 · Batch settings · Data Admin |
| `test_structure.py` | 층 규칙 · kgf 상수 한 곳 · 상대 import 없음 · 실주문 자료를 읽지 않음 · tests/ 밖에 속어 · 실주문 이름 · 견적 번호 없음 · 물려받는 열이 자식 시트에 없음 |

실주문은 `tests/`의 예제로만 쓴다 — 원본 값 · 규칙 근거로 쓰지 않고, 시험과 맞추려고 규칙을 고르지 않는다.

---

## 7. 구현된 것 · 안 된 것 · 앞으로

기호: ✅ 됨 · ◐ 일부 · ⏳ 자료 대기 · ○ 할 일 · ✗ 범위 밖

| 영역 | 기능 | 상태 | 비고 · 다음 |
|---|---|---|---|
| 원본 | 상속 구조 · 점검 · 불러온 기록 · 변경 기록 · 자동 ✓ | ✅ | 사람이 행을 더하며 채운다 |
| 원본 | 예제 밖 값(MA04–06 · MS · 다른 기어 · 옵션 · 가격) | ⏳ | 사람이 채운다 (DESIGN "열린 질문") |
| 입력 | SST Batch 가져오기 · 빈 양식 · 격자 칸 고치기 · 줄 입력 덮어쓰기 | ✅ | |
| 판단 | 직결 · 웜 · 베벨, 거르기 · 규칙 · 계산 근거 · 순위 · 직결 우선 | ✅ | |
| 판단 | 기어 짝(입력 플랜지 · 축) · Thrust 베이스 최대 토크 · MA starts · stall | ⏳ | 빈 칸이라 Check — 채우면 풀린다 |
| 판단 | 핸들 회전수 · 림풀 · stall torque 칸 | ⏳ | 핸들 지름 등 값이 없다 |
| 판단 | Linear | ✗ | 범위 밖 |
| 화면 | SST 배치 한 화면 · Batch settings · Data Admin | ✅ | 열 보기별 열은 우리가 정했다(SST 확인필요) |
| 화면 | Data Admin 카드별 엑셀 내보내기 · 가져오기 | ○ | |
| 가격 | 원가 · 고객 배수 · 제안가 · 금액 | ◐ | 원가/판매가 기준 · 빈 옵션 가격은 NOAH 영업 |
| 출력 | SST Table A–BC + Item & price | ✅ | |
| 출력 | 견적서 | ○ | 상업 조건을 확인한 뒤 |

**다음 차례 (제안)**
1. `master/`에 실제 행을 채운다(MA04–06 · 기어 · 가격). 채울 때마다 Data Admin에서 [Load]하고 빈 칸 · 경고를 본다.
2. NOAH · 삼보에 DESIGN "열린 질문"을 묻고 빈 칸을 채운다 — 예제의 Check가 OK로 바뀌는지 본다.
3. MS 최신 토크표를 받으면 MS 계열 행을 넣는다.

---

## 8. 처음 읽는 사람의 길
1. `README.md` — 실행
2. 이 지도
3. `CLAUDE.md` — 데이터 규칙(빈 칸 · N/A · 0, 상속, source)
4. `sizing/service/session.py` — 화면이 부르는 모든 동작
5. `sizing/domain/requirement.py` → `catalog.py` · `combination.py` → `matching.py` · `rules.py` → `configuration.py` — 판단의 핵심
6. `docs/DESIGN.md` — 정한 것 · 열린 질문
7. `tests/test_examples.py` · `test_generality.py` — 실제로 어떻게 도는지
