# 설계 지도 — 한 장으로 보는 actuator-sizing (2026-12-02)

> **다시 짓기 진행 중 (2026-12-02, 사용자 승인)** — 원본을 상속 구조(계열 → 크기 → 모델) + 시험으로 검증한 예제 몇 줄로 다시 짓고,
> 엔진이 제품 사실을 데이터에서 읽게 하고, 화면을 SST 배치 격자로 바꾼다. 옛 상태는 태그 `v2.6`.
> **P4까지 반영:**
> - 화면은 SST 배치 한 화면이다(P4, `docs/sst.md` "화면 구조"): `app/layout.py`(앱바 "Sizing & Selection" · Data 칩) ·
>   `home.py`(배치 목록) · `batch.py`(배치 머리 · 열 보기 여섯 · [+ Line] [Delete] [Reset] [Match] · Batch 격자 · Matched ·
>   Product options · 성능 패널 넷 · Warnings · Calculation · Item & price) · `settings_dialog.py`(Batch settings = RQM General) ·
>   `admin.py`(Data Admin). 6단계 마법사(`shell.py` · `step_*.py`)와 `service/steps.py`는 지웠다. 격자 열 · 줄 · 패널은 서비스
>   (`views.py` `GRID_COLUMNS` · `batch_row` · `performance`)가 정한다. 판정 라벨은 영어(`Status.text`: OK · Check · Input missing …).
>   데이터시트 내부 시트는 `Item & price`(영어 머리 · 배수 · 제안가 · 금액). SST 표는 A–BC 55열로 확인했다(6월 파일).
>   내장 미리보기 `actuator-sizing-demo`(8511)는 앱 홈을 `output/preview-home`에 둔다 — 실제 배치를 건드리지 않는다.
> - 서비스는 배치와 줄이다(P3): 줄은 Batch settings를 물려받고 덮어쓴 칸(줄 입력, SST `a_*` 줄 속성 — `LINE_INPUTS`)만
>   다르다. `match(line_ids)` · `reset(line_ids)`는 고른 줄에(없으면 모든 줄에) 한다. 줄을 고치면 그 줄의 결과만 지운다.
>   `select`는 그 줄의 Matched에 있는 대안만 고르고(1순위가 아니면 Alt.), 다시 Match해 고른 대안이 없어지면 1순위로 돌리고
>   알린다. [Match]는 원본을 불러오기 전 · Batch 파일 오류가 있을 때 막힌다(`match_blocked`). 프로젝트 파일 v2(줄 입력),
>   v1의 줄 Requires gearbox는 열 때 줄 입력으로 옮긴다. 옛 단계 화면이 쓰는 steps · run · choose는 P4에서 지운다.
> - 엔진이 제품 사실을 데이터에서 읽는다(P2): 모듈레이팅 비율 · stall 배수 · max starts/h · 기어 방폭 · 계열 외부 이름 ·
>   기본 선택 계열 · Item name 제어 표기(옵션 item_name_token, 계열 default_control) · 모듈레이팅 정격 점검(옵션 modulating_rating).
>   빈 칸 경고의 꼬리표는 그 물건의 제조사다. 값이 온 곳은 "계열 MA — 출처"처럼 보인다. 가상 제조사로 도는 일반성 시험이 있다.
> - 옮겨 적기 도구 · `master/sources/` · `migrations/` · `docs/requests/` · 실주문 대량 인수 시험을 지웠다(P1a).
> - 원본 v3(P1b): sizing.xlsx = ActuatorRanges → ActuatorSizes → Actuators(모델) + ActuatorSpeeds, GearboxRanges →
>   WormGearboxes · BevelGearboxes, Flanges, Overrides. 출처는 행마다 source 한 칸, Sources · Conflicts는 없다.
> - 원본 내용은 예제 E1–E3(양식-2 50번 · SJV HV-10808 · SABIYA 19번)에 필요한 행뿐이다. 시험 고정본은 `tests/fixtures/master/`.
> - 엔진 `catalog.py`는 상속 나무(Spec · Origin · Overrides)를 만든다. 출처 충돌 규칙(SourceConflict)은 없앴다.
> 아래에서 옛 시트 · 도구 · 인수 시험을 말하는 곳은 옛 설명이다. P5에서 이 지도를 다시 쓴다.

이 문서는 숲을 보는 지도다. 결정의 이유와 숫자는 `docs/DESIGN.md`, 작업 규칙은 `CLAUDE.md`, SST에서 확인한 것은 `docs/sst.md`에 있다.
코드나 원본이 바뀌어 이 지도와 다르면 이 지도도 고친다.

**한 줄로:** NOAH 전동 액추에이터 MA · MS와 삼보 기어박스(베벨 SB-V, 웜 SBWG)를 Rotork SST처럼 사이징하는 도구다.
흐름은 밸브 데이터 → 조합 거르기 · 순위(깡통 모델) → 구성 · 가격(최종 모델) → SST 양식 데이터시트다. 화면은 AX2009 RQM 순서(0–5단계)를 따른다.

---

## 1. 큰 그림 — 데이터가 흐르는 길

```mermaid
flowchart LR
    subgraph SRC["원문서 (읽기만)"]
        A1["NOAH MA 카탈로그 2025 · Rev G 토크표 · GECK"]
        A2["NOAH 견적 워크북 BACK DATA (토크 · 기어 · 가격)"]
        A3["삼보 카탈로그 2020"]
        A4["Rotork SST · Inside Sales Guide"]
    end
    subgraph TOOLS["tools/ (값 옮기기 · 대조)"]
        T1["build_ma / worm / bevel / ms_master"]
        T2["build_prices"]
    end
    subgraph MASTER["master/ (source of truth)"]
        M1["sizing.xlsx (액추에이터 · 기어박스)"]
        M4["configuration.xlsx (옵션 = 분칠)"]
        M2["prices.xlsx"]
        M3["sources/ (옮겨 적은 기록)"]
    end
    subgraph CORE["sizing/ (판단)"]
        R["master/ 읽기 · 점검 · 불러온 기록"]
        D["domain/ 요구 · 조합 · 순위 · 구성 · 가격"]
        S["service/ SizingSession 창구"]
        O["output/ 데이터시트"]
    end
    IN["SST Batch 엑셀 (밸브 줄)"] --> B["batch.py"] --> S
    A1 & A2 & A3 --> TOOLS --> MASTER
    A4 -.->|"규칙의 근거 (docstring 쪽수)"| D
    MASTER --> R --> D --> S
    S --> APP["app/ NiceGUI 0–5단계"]
    S --> O --> OUT["SST 양식 데이터시트 + 구성 · 가격 시트"]
    S <--> P["project.py 프로젝트 JSON"]
```

**층 — 바뀌는 이유가 다르면 파일도 다르다** (CLAUDE.md)

| 층 | 어디 | 하는 일 | 지키는 규칙 |
|---|---|---|---|
| ① 입력 | `sizing/batch.py`, `sizing/project.py` | SST Batch 엑셀을 읽는다(단위 칸 환산). 프로젝트를 `%LOCALAPPDATA%\actuator-sizing\projects`에 저장한다 | 입력 엑셀은 가져오기만 한다 |
| ② 사이징 · 구성 원본 | `master/sizing.xlsx` · `master/configuration.xlsx` | 사이징 = 액추에이터 모델(크기 + 플랜지) · 토크표 · 기어박스 · 플랜지 · 출처. 구성 = 옵션 · 옵션 규칙 · 배제(모델을 고른 뒤 붙이는 분칠) | 원문서 값만 넣는다. 빈 칸 = 미확인, N/A = 해당 없음. 조합 · 옵션 가능 여부는 계산하고 예외만 적는다 |
| ③ 가격 | `master/prices.xlsx` | 액추에이터 · 옵션 · 기어 원가, 고객 배수 | 가격표 이름 · 날짜 · 원본을 적는다 |
| ④ 판단 | `sizing/domain/` | 요구 → 후보 조합 → 점검 → 순위 → 구성 · 원가 | 순수 코드. 파일 · 화면 라이브러리를 import하지 않는다(시험이 막는다) |
| ⑤ 출력 | `sizing/output/` | 내용 객체(content)와 엑셀 렌더러(datasheet)를 나눈다 | SST Table 58열 |
| ⑥ 화면 | `app/`, `main.py` | NiceGUI 0–5단계 | `sizing.service`만 부른다(시험이 막는다) |

---

## 2. 사용자가 걷는 길 — 화면 6단계

```mermaid
flowchart LR
    S0["0 데이터<br/>원본 ✓"] --> S1["1 기본 설정<br/>RQM General"] --> S2["2 밸브 데이터<br/>SST Batch"] --> S3["3 계산<br/>깡통 모델"] --> S4["4 구성<br/>최종 모델 · 가격"] --> S5["5 데이터시트"]
```

앞 단계가 끝나야 다음 단계가 열린다(`SizingSession.steps`). 원본 엑셀이 바뀌면 0단계에서 [불러오기]를 누르기 전까지 잠긴다.

| 단계 | 사용자가 하는 일 | 화면 (`app/`) | 서비스 (`SizingSession`) | 상태 |
|---|---|---|---|---|
| 0 데이터 | 원본 두 엑셀의 시트별 상태 · 칸 단위 변경 기록 · 점검 경고 · 채울 곳별 빈 칸을 보고 [불러오기] | `step_data.py` | `master_status` · `reload_master` · `blank_cells` · `accept_master` | ✅ (카드 내보내기 · 가져오기는 ○) |
| 1 기본 설정 | 견적 머리말, 단위, 전원, Turn type, duty, 작동시간 허용 %, 안전율 표, 계열, Requires gearbox | `step_settings.py` | `apply_settings` · `ranges_without_values` | ✅ |
| 2 밸브 데이터 | SST Batch 엑셀 올리기(또는 경로). 줄마다 Requires gearbox 고르기 | `step_valves.py` | `import_batch` · `set_requires_gearbox` | ✅ (다른 칸 편집은 ○) |
| 3 계산 · 깡통 모델 | [계산] → 줄마다 1순위 · 판정 · 통과 조합 격자 · 점검 · 계산 근거. 다른 조합을 누르면 그것이 깡통 모델 | `step_results.py` | `run`(스레드) · `summary_rows` · `match_rows` · `detail` · `choose` | ✅ |
| 4 구성 · 최종 모델 | 옵션 켜기(가능 여부 · 막힘 이유), 핸들, 모든 줄에 적용, [구성 확정] → NOAH 품명 · 원가 · 제안가 | `step_configure.py` | `option_choices` · `set_options` · `final` · `proposal` · `mark_done` | ✅ |
| 5 데이터시트 | SST Table 58열 + 내부용 `구성·가격` 시트 내려받기 | `step_datasheet.py` | `datasheet` | ✅ (일부 칸은 빈 칸) |

`app/shell.py`가 머리줄(프로젝트 · 최근 프로젝트 · 새 프로젝트)과 단계 목록을 그린다. 세션은 앱에 하나다(`SizingSession.shared`).

---

## 3. 판단 엔진 — 밸브 한 줄을 고르는 법 (`sizing/domain/matching.py` · `combination.py` · `catalog.py`)

엔진은 원본 v2 행에서 객체를 만든다: 액추에이터 모델(크기 + 플랜지, 베이스 · 핸들 · 전원), 기어박스(웜 · 베벨 하위 클래스),
조합(직결 `DirectDrive` · 기어 `GearedDrive`). 기어 종류의 차이(입력 회전수 · 추력 · 스템 · 최소 시간)는 기어박스 객체가,
조합의 계산(정격 · 작동시간 · 한도 · 미리 거르기)은 조합 객체가 안다. 판정은 RQM Warning마다 규칙 객체(`rules.py`)가 차례로 내고,
결과는 바뀌지 않는 `Evaluation`(성능 값 `Performance` = SST Cb*)이다. 순위는 `ranking.py`가 매긴다.

```mermaid
flowchart TB
    Q["Requirement = 1단계 기본값 + 밸브 줄<br/>(SST a_* 속성)"] --> C{"Turn type ·<br/>Requires gearbox"}
    C -->|"Multi · No/Any"| DIR["DirectDrive: 모델(요구 베이스) × 속도"]
    C -->|"Multi · Yes/Any"| BEV["GearedDrive: 모델(key 베이스) × 속도 × BevelGearbox"]
    C -->|"Part · Yes/Any"| WRM["GearedDrive: 모델(key 베이스) × 속도 × WormGearbox"]
    BEV & WRM --> SCR["미리 거르기 (GearedDrive.screen)<br/>짝 · 토크 · 추력 · 최소 시간 · 시간 구간 (이유별로 센다)"]
    DIR & SCR --> EV["평가: 규칙 차례(STEPS) → 판정 + 계산 근거 + 성능 값 (Evaluation)"]
    EV --> OK{"판정"}
    OK -->|"✅ ⚠ ❓"| RANK["순위 (Ranking): 가격 오름차순(SST)<br/>Any면 직결 묶음 먼저<br/>같은 가격은 요구 시간에 가까운 것"]
    OK -->|"❌ ⬜"| REJ["탈락 목록 (이유)"]
    RANK --> BEST["1순위 = 깡통 모델"]
```

**조합마다 계산하는 것** (이름은 SST `Cb*`, 표에 저장하지 않는다)

| 조합 | 정격 토크 (CbRatedTorque) | 작동시간 | 추력 · 스템 | 근거 |
|---|---|---|---|---|
| 직결 | min(모터 최대, 베이스 한도) | 밸브 turns ÷ rpm × 60 | 추력 ≤ thrust 베이스 최대, 스템 ≤ 베이스 보어 | ISG p.54–72 |
| 베벨 | min(min(액추에이터, 기어 최대 입력) × MA, 기어 최대 출력) | turns × 비 ÷ rpm × 60 | 추력 ≤ 기어 최대 추력, 스템 ≤ TW(나사) 또는 KEY | ISG p.81 · 84–85 |
| 웜 | 위와 같다 | Turns to close × 각도/90 ÷ rpm × 60, 최소 5초 | 스템 ≤ 보어 | ISG p.61 · 80–81 |

- **점검(RQM Warnings):** Low torque · Low thrust · Resultant thrust · Stroke time · Coupling dimension · Adaption(플랜지 · 조합) · Gearbox(입력 한도) · Power supply(옵션 전원 → 필요 옵션) · Enclosure · MAST(stall 1.5–2배와 비교) · Starts · Source conflict(열린 출처 충돌).
- **판정:** ✅ 충족 · ⚠ 확인필요(빈 칸 · 출처 충돌 · 미확인 규칙) · ❓ 입력 부족 · ❌ 불가 · ⬜ 평가 불가(필수 값이 빈 칸)
- **확인필요로 두는 것:** 근거가 없는 규칙이나 빈 칸으로 낸 판정은 "충족"이 아니라 "확인필요"다. 예: 짝(기어 입력 플랜지 · 축 ↔ MA key 베이스 보어)을 계산할 값이 비어 지금은 기어 조합이 모두 ⚠다.
- **구성(분칠) · 가격** (`configuration.py` · `pricing.py`) — 엔진은 옵션을 모른다
  - 기본 옵션 = 1단계 옵션 카드 + 구성 원본 OptionRules(Modulating → PCU · Explosionproof → EXP · 옵션 전압 → HV600)
  - 계산: 옵션 가능 여부(available_for · not_for) + Exclusions → 최종 품명(`MA03/3.7kW/60RPM/ON-OFF/SB-V2HM`) → 원가 → 견적
  - 순위 가격 = 액추에이터 + 기어 × 1.2 (사이징 물건만). 최종 원가 = 액추에이터 + 옵션 + 기어 × 1.2 — 둘 다 `PriceBook.cost(Bom)`
  - 견적(Quote): 제안가 = 원가 × 고객 배수, 금액 = 제안가 × 수량

---

## 4. 데이터 지도 — 원본 엑셀 v2 세 파일 (2026-12-02)

v1(configuration.xlsx 시트 14개)에서 옮겼다 — 값 칸 5,482개를 장부로 하나씩 처분했다(DESIGN "객체지향 재구성").

| 파일 · 시트 | 행 | 무엇 | 채운 도구 | 상태 |
|---|---|---|---|---|
| sizing · ActuatorRanges | 2 | MA, MS(틀) | build_ma · build_ms | MS 값은 NOAH 회신 뒤 |
| sizing · Actuators | 7 | 모델 = 크기 + 출력 플랜지 (MA04는 F25 · F30). 베이스(thrust · key) · 핸들 · 전원 · 듀티 · 외함 · 방폭 · starts · turns | build_ma | 무게 · 핸들 지름 · 베이스 최소 치수 · starts · turns 빈 칸. "최대토크"의 뜻 확인 중 |
| sizing · ActuatorSpeeds | 378 | MA × kW × 50/60 Hz × rpm → 최대 · 정격 토크 (Rev G) | build_ma | ✅ |
| sizing · Gearboxes | 55 | 웜 SBWG 32 · 베벨 SB-V 23 (종류에만 있는 열은 다른 종류에서 N/A) | build_worm · build_bevel | 입력 플랜지 · 축 · 최대 입력 rpm · 무게 빈 칸 |
| sizing · Flanges | 12 | ISO 5210 한도 | build_ma | ✅ |
| sizing · Sources · Conflicts | 7 · 7 | 문서 목록, 문서끼리 다른 칸(3 결정 · 4 open) — 세 파일 어디든 가리킨다 | 각 도구 | ✅ |
| configuration · Options | 15 | MA 옵션, 쓸 수 있는 계열 · 크기(available_for = MA), 예외(not_for = N/A) | build_ma | ✅ |
| configuration · OptionRules | 3 | Modulating → PCU · Explosionproof → EXP · 옵션 전압 → HV600 | 옮기기 | ✅ |
| configuration · Exclusions | 0 | 함께 쓸 수 없는 옵션 | — | 문서에서 찾은 규칙 없음 |
| prices: Meta · ActuatorPrices · OptionPrices · GearboxPrices · Customers | 6 · 30 · 8 · 41 · 1 | 가격 BACK DATA(2024-02-15), 기본 배수 1.25 | build_prices | 빈 가격 18건(기어 14 · MS 4) |

- 조합(액추에이터 × 기어)은 표가 없다 — 계산한다. 짝(모델 key 베이스 ↔ 기어 입력 플랜지 · 축)은 값이 차면 계산한다(P4). 지금은 비어 기어 조합이 모두 ⚠다.

- **옮겨 적은 기록:** `master/sources/` — `ma_2025/`, `sambo_2020/`(웜 · 베벨, 두 번 읽기 + 글리프 대조), `ms/`(문서 비교와 요청 목록).
- **도구가 원본을 바꾸는 방식:** 도구 하나 = `MasterTool` 하위 클래스 하나(`tools/master_rows.py`, 삼보는 `GearboxTool`).
  - 자기 행만 바꾸고, 자기 행이 이미 있으면 `--force` 없이 건너뛰고, 손 값을 지킨다.
  - 원본을 바꾸기 전에 `master/_backup/`에 사본을 남기고, 정의에 새로 생긴 열은 `writer.sync_header`가 제자리에 끼운다.
  - `--master DIR`로 사본에 돌린다. 원본 사본에 모든 도구를 `--force`로 돌려도 바뀐 칸 0이다(시험).
- **회신 양식:** `tools/make_request_forms.py`가 원본 정의로 만든다 — 원본 시트 꼴(노란 칸 = 묻는 빈 칸) + 질문 시트.
- **무결성 점검** (`sizing/master/checks.py`, DB의 외래 키 · 값 제약에 해당)
  - 스키마 선언(참조 · 행 참조 · 덮기 · 종류별 열 · 출처가 덮는 열)에서 끌어낸다.
  - 같은 원본 안의 전체-부분 · 짝 관계가 끊기면 오류다 → [불러오기]를 막는다.
  - 기준표 찾기 · 출처 인용 · 다른 원본으로 가는 관계(가격 → 속도 · 기어), 출처 · Conflicts · 값 규칙은 경고다.
  - 빈 칸은 채울 곳별로 센다. 지금은 오류 0, 경고 5, 빈 칸 NOAH 기술 51 · 영업 4 · 삼보 252다.
- **원본 구조 옮기기:** `tools/migrate_master.py --check | --write` (v1 → v2). 0단계는 옛 승인본을 새 구조로 옮겨 칸마다 비교한다.

---

## 5. 파일 지도

```
actuatorSizing/
├─ CLAUDE.md · README.md          작업 규칙 · 시작하기
├─ main.py · run_app.bat          화면 진입점 (http://localhost:8510)
├─ docs/
│  ├─ MAP.md                      ← 이 지도
│  ├─ DESIGN.md                   설계 원문 · 단계마다 정한 것 · 리뷰 반영 · 확인할 것 26
│  ├─ sst.md · rqm.md             SST · AX2009 RQM에서 확인한 것
│  └─ requests/                   NOAH · 삼보 확인 요청 초안
├─ master/                        ②③ 원본 엑셀 세 개(sizing · configuration · prices) + sources/ 옮겨 적은 기록
├─ sizing/
│  ├─ domain/                     ④ 판단 (순수)
│  │  ├─ values.py · status.py · units.py   N/A · 판정 · 단위(kgf 9.8은 여기만)
│  │  ├─ catalog.py               원본 v2 행 → 객체: ActuatorModel(Base · Handwheel · SupplyRange) · Speed · Gearbox(Worm · Bevel) · Option
│  │  ├─ combination.py           조합 DirectDrive · GearedDrive — 정격 · 작동시간 · 한도 · 무게 · 미리 거르기
│  │  ├─ requirement.py           Settings(1단계) + ValveLine(2단계) → Requirement
│  │  ├─ matching.py              후보 · 미리 거르기 · 규칙 돌리기 (Matcher)
│  │  ├─ rules.py                 규칙 객체 — RQM Warning마다 하나, STEPS 차례 = 판정 · 계산 근거 차례
│  │  ├─ evaluation.py            Evaluation(바뀌지 않는 결과) · Performance(SST Cb*) · Check · TraceLine
│  │  ├─ ranking.py               순위 (SST 가격 순 · 동순위 "=n" · 직결 먼저)
│  │  ├─ configuration.py         옵션 · 막힘 · 최종 품명 · 원가 줄
│  │  └─ pricing.py               가격표 · 원 단위 반올림 · 고객 배수
│  ├─ master/                     ②③ schema(시트 · 열 · 관계 정의 한 곳) · reader · checks(참조 · 값 규칙 · 빈 칸) · registry(불러온 기록)
│  │                              · writer · migrations/(v1 정의 · v1 → v2 옮기기와 장부)
│  ├─ batch.py · project.py       ① SST Batch 양식 · 프로젝트 JSON
│  ├─ service/                    SizingSession 창구(session) · MasterData(master) · 1단계 폼(forms) · 3단계 줄(views) · 단계(steps). 자동 저장
│  └─ output/                     ⑤ content.py(값) · datasheet.py(엑셀)
├─ app/                           ⑥ shell.py + step_data · settings · valves · results · configure · datasheet
├─ tools/                         원본에 값 옮기기 · 인수 시험 자료 뽑기 · 회신 양식
│  ├─ build_ma_master · build_worm_master · build_bevel_master · build_ms_master · build_prices   도구 (MasterTool 하위 클래스)
│  ├─ master_rows.py · sambo.py   도구의 틀 MasterTool(자기 행 · 손 값 · --force · --master) · 삼보 틀 GearboxTool
│  ├─ extract_form2 · sjv · sabiya_fixture   인수 시험 자료 (원본은 읽기만)
│  ├─ make_master_templates · make_request_forms
│  └─ migrate_master · engine_snapshot   원본 구조 옮기기 · 엔진 출력 스냅숏(순수 구조 단계의 회귀 비교)
└─ tests/                         시험 254개 (아래) · acceptance.py(인수 시험 공용 입력) · fixtures/
```

---

## 6. 시험 지도 — 무엇을 지키나 (`python -m pytest`, 254개 통과)

| 시험 | 지키는 것 |
|---|---|
| `test_structure.py` | 층 규칙: domain은 순수, app은 service만 부른다, kgf 9.8은 units.py 한 곳, 상대 import 없음, sizing · app은 실주문 자료를 읽지 않는다, 출력 내용은 렌더러를 모른다 |
| `test_schema.py` · `test_master_io.py` | 시트 정의, 빈 칸 · N/A · 0, 키 중복, 변경 기록, 원자적 쓰기(실패해도 임시 파일 없음), 열 끼우기, 자기 행만 바꾸기 · 손 값 지키기 |
| `test_master_checks.py` | 무결성 점검: 같은 원본 안 끊긴 참조는 오류 · 불러오기 막힘(가격 파일이 깨져도), 불러오기는 셋 다 아니면 하나도 안 적음, 다른 원본 참조 · 덮기 · 종류별 열 · 값 규칙 · 출처 · Conflicts는 경고, 못 읽은 원본은 건너뜀, 채울 곳별 빈 칸 |
| `test_tools.py` | 원본 도구: 사본에 모두 --force → 바뀐 칸 0 · 순서 같음, --force 없이는 건너뜀, 읽을 수 없는 시트는 쓰지 않음, --master 밖은 안 건드림. 회신 양식: 원본 시트 꼴, 빈 칸만 노란 칸, 삼보 양식에 가격 · 내부 출처 없음 |
| `test_migration_v2.py` | 원본 v1 → v2: 값 칸 5,482개가 모두 처분됨, 합칠 값이 다르면 멈춤, 엔진이 같은 Catalog를 봄, 쓴 파일을 다시 읽으면 같음, --check 뒤 원본이 바뀌면 --write 거부 |
| `test_domain.py` | 규칙마다 작은 예(v2 꼴 원본): 토크 · 시간 · 추력(0 = 실제 0) · 모듈레이팅 · 전원(HV600) · 웜 · 베벨 · 직결 우선 · 줄별 지정 · MAST(stall) · 베이스 한도 ⚠ · PCU · Match torque only · 출처 충돌 · Included %. 객체: 짝(mates) · 기어 종류의 규칙 · 전원 목록 · 옵션 가능 여부 · 규칙 차례와 바꿔 끼우기 · 바뀌지 않는 결과 · SST 이름 |
| `test_batch.py` | Batch 가져오기: % 서식 SF, 못 읽는 숫자 · 병합 칸 · Line ID 중복은 2단계를 막는다 |
| `test_project.py` | 프로젝트 파일: 같은 이름도 덮어쓰지 않음, 연 파일에 다시 씀, 깨진 파일은 건너뛰고 알림 |
| `test_service.py` | 0→5단계 끝까지: 게이트(직결) · 웜 · 베벨 · 데이터시트 칸 · 순위 가격은 사이징 물건만 · 견적(배수 · 수량) · 계산 중 변경 · 자동 저장 · 1단계 폼 · 다시 열기 |
| `test_app.py` | 화면(NiceGUI user_simulation), run_app은 서버가 뜨면 브라우저를 연다(내장 미리보기만 `--no-browser`) |
| `test_form2.py` | 인수: NOAH 견적서 양식-2 72대 → 63대 같음, 다른 9대는 이유와 함께 고정 |
| `test_sjv.py` | 인수: 에스제이브이 버터플라이 15대(웜) → 3대 같음, 나머지 이유 고정 |
| `test_sabiya.py` | 인수: 삼신 SABIYA2 46줄(베벨 5) → 20줄 같음, 33줄 같은 가격, 13줄 이유 고정 |

인수 시험은 NOAH의 실제 선정과 비교한다. 같지 않은 줄은 이유를 적어 고정한다. 규칙이나 원본이 바뀌어 숫자가 바뀌면 이유를 확인하고 시험과 DESIGN을 같이 고친다.
실주문은 시험에만 쓴다 — 사이징 입력 · 원본 값 · 규칙 근거로 쓰지 않고, 시험과 맞추려고 규칙을 고르지 않는다.

---

## 7. 진행 — 단계 (설계 원문 `docs/DESIGN.md` "단계")

```mermaid
flowchart LR
    G0["0 정리 · 뼈대<br/>✅ 12-01"] --> G1["1 SST · RQM 읽기 · 원본 틀<br/>✅ 12-01"] --> G2["2 MA 직결<br/>✅ 12-01"] --> G3["3 웜 + MA (part-turn)<br/>✅ 12-01"] --> G4["4 베벨 + MA (multi-turn)<br/>✅ 12-02"] --> G5["5 MS<br/>◐ 틀만 · NOAH 자료 대기"] --> G6["6 견적서<br/>○ 상업 조건 뒤"]
```

| 단계 | 커밋 | 핵심 |
|---|---|---|
| 0 | `e884c74` | 2.5단계를 태그 `v2.5`로 남기고 새로 시작, NiceGUI |
| 1 | `fa8f486` | SST 요구 속성 · Cb 값 · Batch 양식, RQM 화면, 원본 엑셀 스키마 |
| 2 | `016d608` · `d68bd1e` | MA 값(Rev G), 원본 읽기 · 변경 기록, 0–5단계 화면, 데이터시트, 양식-2 인수 |
| 3 | `f973f88` | 삼보 웜 32종, part-turn 엔진, SJV 인수 |
| 4 | `abafb46` | 삼보 베벨 23종, multi-turn 베벨, 직결 우선 + 줄별 Requires gearbox, SABIYA 인수 |
| 5 | `e05ffa1` | MS 계열 틀(값은 NOAH 회신 뒤), 원본 도구 정리 |
| — | `738a6db` | NOAH 기술 · 영업 · 삼보 확인 요청 초안과 회신 양식 |

**사용자가 정한 것 (요약)**
- 2026-12-01
  - 원본 엑셀은 구성 모델 1 + 가격 1로 두고, 화면은 NiceGUI로 만든다.
  - MA 값은 현행 문서(카탈로그 2025 · Rev G)를 쓴다.
  - 순위는 SST처럼 가격이 먼저다.
- 2026-12-02
  - Requires gearbox = Any면 직결을 먼저 세우고, 줄마다 따로 정할 수 있다.
  - MS 값은 NOAH 최신 표를 받은 뒤 넣는다. 기본 계열은 MA만이다.

---

## 8. 구현된 것 · 안 된 것 · 앞으로

기호: ✅ 됨 · ◐ 일부 · ⏳ 자료 대기 · ○ 할 일 · ✗ 범위 밖

| 영역 | 기능 | 상태 | 비고 · 다음 |
|---|---|---|---|
| 원본 | 읽기 · 점검 · 불러온 기록 · 칸 단위 변경 기록 · 자동 ✓ | ✅ | `sizing/master/` |
| 구조 | 객체지향 재구성 (P0–P10, 2026-12-02~) | ◐ | P6까지: 원본 v2 세 파일 · 스키마에서 끌어낸 점검 · 도구 v2(MasterTool) · 회신 양식을 스키마에서 · 도메인 객체 · 규칙 객체 · 바뀌지 않는 평가 결과 · 순위 · 구성 층(옵션은 엔진 밖) · 가격 조립 한 곳 · 서비스 패키지 · 자동 저장. 다음 P7 근거 · 확인필요 |
| 원본 | 원문서 → 원본 옮기기 도구 (MA · 웜 · 베벨 · MS 틀 · 가격) | ✅ | MasterTool 하위 클래스. 자기 행만 바꾸고 손 값을 지킨다. 사본에 다시 돌려도 바뀐 칸 0 (2026-12-02) |
| 원본 | 무결성 점검 (시트 사이 참조 · 값 규칙 · 채울 곳별 빈 칸) | ✅ | 2026-12-02. 끊긴 참조는 불러오기를 막는다 |
| 원본 | 0단계 카드별 엑셀 내보내기 · 가져오기 (SST Data Admin) | ○ | 설계만 있다. NOAH · 삼보 회신을 넣을 때 쓰면 좋다 |
| 입력 | SST Batch 가져오기(단위 칸) · 빈 양식 | ✅ | |
| 입력 | 2단계 줄 편집 | ◐ | 지금은 Requires gearbox만 고친다 |
| 판단 | MA 직결 · MA + 웜 · MA + 베벨, 거르기 · 점검 · 계산 근거 · 순위 | ✅ | |
| 판단 | 직결 우선 + 줄별 Requires gearbox | ✅ | 2026-12-02 결정 |
| 판단 | 기어 조합 짝 (계산: 기어 입력 플랜지 · 축 ↔ MA key 베이스) | ⏳ | 계산은 된다(P4). 삼보 입력 값 · NOAH key 보어 최소가 오면 기어 조합의 ⚠가 풀린다 |
| 판단 | 베이스 토크 한도의 뜻 (MA01 138 N·m 등) | ⏳ | NOAH(A-1). 이전 판 최대 토크일 가능성이 크다. 그때까지 이 한도로만 모자라면 ⚠ |
| 판단 | MAST (stall과 비교) | ◐ | MA stall 배수 대기(DESIGN 26번). 2배로도 MAST 안이면 ✅, 아니면 ⚠ |
| 판단 | 리뷰 반영 1 · 2순위 16건 (2026-12-02) | ✅ | 작은 버그 · 놓친 것은 ○ — DESIGN "리뷰 반영" |
| 판단 | starts/hour · Limited turns · Output speed · Stroke length | ⏳ / ○ | MA starts 값이 없어 ⚠만 낸다 |
| 판단 | 핸들 회전수 · 림풀 · stall torque | ⏳ | 핸들 지름 등 값이 없다. 데이터시트 칸이 비어 있다 |
| 판단 | MS 계열 | ⏳ | 틀만 있다. NOAH 토크표(E-1 · E-2)를 받으면 값을 넣고 인수 시험을 한다 |
| 판단 | Linear (MA Linear kit) | ✗ | 지금 범위 밖 |
| 판단 | 계산 속도 | ◐ | 줄당 0.03–0.2초. 근거 문구를 필요할 때만 만들면 빨라진다 |
| 구성 | 옵션 가능 여부 · 막힘 이유 · 핸들 · 모든 줄에 · 최종 품명 · 원가 · 제안가 | ✅ | Exclusions 표는 비어 있다 |
| 가격 | 가격 BACK DATA(2024-02-15), 기어 × 1.2, 고객 배수 1.25, 순위 가격에 필요 옵션 | ◐ | 원가 / 판매가 기준과 빈 가격 18건은 NOAH 영업에 물었다. EXP · HV600 가격 없음(DESIGN 25번) |
| 출력 | SST Table 58열 + 내부 구성 · 가격 시트 | ✅ | |
| 출력 | 견적서 (6단계) | ○ | 상업 조건을 확인한 뒤 |
| 그 밖 | 명령줄 `size.py batch.xlsx --out …` | ○ | DESIGN "검증" 절에만 있다 |
| 범위 | NOAH 다른 제품(NA · SR 등) | ✗ | SST가 한다 |

**다음 차례 (제안)**
1. NOAH 기술 · 영업 · 삼보 회신을 받는다(`docs/requests/2026-12-02_확인요청.md`). 원본에 넣고 Conflicts · "확인할 것"을 닫은 뒤 인수 시험 숫자를 다시 본다.
2. 회신 엑셀을 바로 넣을 수 있게 0단계 카드 가져오기를 만든다.
3. MS 값을 넣고 MS 인수 시험을 한다(실주문 단서: MS01 0.4 kW + SBWG-01-1SM 등).
4. 6단계 견적서.

---

## 9. 처음 읽는 사람의 길

1. `README.md` — 실행 · 진행표
2. 이 지도 (`docs/MAP.md`)
3. `CLAUDE.md` — 데이터 규칙(빈 칸 · N/A · 0, 출처, 두 번 옮겨 적기)
4. `sizing/service/session.py` — 화면이 부르는 모든 동작
5. `sizing/domain/requirement.py` → `catalog.py` · `combination.py` → `matching.py` → `configuration.py` — 판단의 핵심
6. `docs/DESIGN.md` — 단계마다 정한 것과 그 이유, 확인할 것
7. `tests/test_service.py` · 인수 시험 3개 — 실제로 어떻게 도는지
