# 설계 지도 — actuator-sizing

이 문서는 숲을 보는 지도다. 결정과 이유는 `docs/DESIGN.md`, 작업 규칙은 `CLAUDE.md`, SST에서 확인한 것은 `docs/sst.md`에 있다.
사이징을 이해하려고 묻고 답한 것은 `docs/learn.md`(배움 노트)에 모은다.
코드나 원본이 바뀌어 이 지도와 다르면 이 지도도 고친다. (2026-12-04 정리 P0–P7 뒤, 2026-12-05 BACK DATA 행을 넣은 뒤, 2026-12-13 카탈로그로 원본을 채운 뒤, 2026-12-29 삼보 2026년판으로 고친 뒤)

**한 줄로:** NOAH 전동 액추에이터 MA · MS와 삼보 기어박스(베벨 SB-V(H), 웜 SBWG)를 Rotork SST처럼 사이징하는 도구다.
배치(밸브 줄 여럿) → [Match] → 줄마다 조합 판정 · 순위(Matching result) → Product options · 가격(Item name) → SST 양식 데이터시트.
입력은 엑셀 한 파일(명령줄 · 화면 Import) 또는 화면 직접 입력이고, 엔진 · 검증은 하나다.

---

## 1. 큰 그림 — 데이터가 흐르는 길

```mermaid
flowchart LR
    subgraph MASTER["master/ (원본, 사람이 채운다)"]
        M1["sizing.xlsx (시트 8)<br/>계열 → 크기 → 모델 · 토크표<br/>기어 계열 → 기어 · 플랜지 · 옵션"]
        M3["prices.xlsx (시트 5, 내부)"]
    end
    subgraph CORE["sizing/"]
        R["master/ 정의 · 읽기 · 점검"]
        D["domain/ 나무 · 요구 · 조합 · 규칙 · 순위 · 구성 · 가격"]
        S["service/ SizingSession (배치 · 줄)"]
        O["output/ 데이터시트 · 견적서"]
    end
    IN["입력 엑셀<br/>Valves 시트(밸브 값 16칸 · 머리 이름으로 읽는다)<br/>Settings 시트"] --> B["batch.py"] --> S
    MASTER --> R --> D --> S
    ISG["Inside Sales Guide · docs/sst.md"] -.->|"규칙의 근거 (docstring 쪽수)"| D
    S --> APP["app/ 화면 · 줄 격자 + 탭 + 선정 검토"]
    S --> CLI["cli.py: run · template · check"]
    S --> O --> OUT["SST Table A–BC + Item & price 시트"]
    FORM["templates/quotation.xlsx<br/>견적서 양식 (엑셀에서 고친다)"] --> O --> QUOTE["견적서<br/>Quotation 1쪽 + Detail"]
    S <--> P["project.py 배치 JSON (자동 저장, 화면만)"]
```

**층 — 바뀌는 이유가 다르면 파일도 다르다** (CLAUDE.md)

| 층 | 어디 | 하는 일 | 지키는 규칙 |
|---|---|---|---|
| ① 입력 | `sizing/batch.py`, `sizing/project.py`, `templates/` | 입력 엑셀을 읽는다(시트 Valves의 머리 이름 · 머리 글의 단위 · 더한 열 · Settings 시트 — SST Batch 표 꼴도), 빈 양식을 만든다. 배치를 `%LOCALAPPDATA%\actuator-sizing\projects`에 저장한다 | 입력 엑셀은 가져오기만 한다. 틀린 값은 칸 주소와 함께 막는다. domain만 import한다 |
| ② 사이징 · 구성 원본 | `master/sizing.xlsx` | 계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어, 플랜지, 옵션 | 값은 그 값이 달린 대상의 표에 한 번. 예외 표 · 출처 열 없음. 빈 칸 = 미확인, N/A = 해당 없음, 0 = 실제 0 |
| ③ 가격 | `master/prices.xlsx` | 액추에이터(크기 × kW) · 옵션 · 기어 원가 × 배율 · 고객 배수 | 가격표 이름 · 날짜 · 통화는 `Meta`에 한 번 |
| ④ 판단 | `sizing/domain/` | 나무 → 요구 → 후보 조합 → 규칙 → 순위 → 구성 · 원가 | 순수 코드. 제품 이름 · 상수를 모른다(일반성 시험) |
| ⑤ 출력 | `sizing/output/`, `templates/quotation.xlsx` | 내용 객체(content)와 엑셀 렌더러(datasheet · quotation · xlsx_template · grid_sheet). 견적서는 양식에 값을 채운다 | SST Table A–BC. 견적서 양식은 사람이 엑셀로 고친다 — 값 칸은 `{{이름}}`, 코드로 다시 만들지 않는다 |
| ⑥ 화면 · 명령줄 | `app/`, `main.py`, `sizing/cli.py` | 줄 격자 + 탭 한 화면, `python -m sizing` | `sizing.service`만 부른다(시험이 막는다) |

---

## 2. 사용자가 걷는 길

```mermaid
flowchart LR
    X["입력 엑셀<br/>templates/valve_input.xlsx"] -->|"run_sizing.bat에 끌어다 놓기"| RUN["python -m sizing run"] --> DS["데이터시트<br/>(--quotation이면 견적서도)"]
    X -->|"Import Excel"| G
    H["Home<br/>배치 목록 · New batch"] --> E["빈 배치<br/>Import Excel · Enter lines here"]
    E -->|"+ Line"| G["줄 격자 + Input 탭<br/>(Batch 단위로 넣는다)"]
    G --> MT["Match<br/>(체크한 줄 · 없으면 모두)"]
    MT --> L["줄을 누른다<br/>Result · Alternatives · Configuration · Price"]
    MT --> V["선정 검토<br/>경고별 줄 찾기 · 대안 비교"]
    V -->|"선정 적용 · 실행 취소"| L
    L --> DS
    AD["Data Admin<br/>Reload"] -.->|"원본 오류 · 파일이 바뀜"| MT
```

**명령줄** (`sizing/cli.py`)

| 명령 | 하는 일 |
|---|---|
| `run 입력.xlsx [-o 출력.xlsx] [--quotation [견적서.xlsx]] [--master 폴더] [--force]` | 읽기 → Match → 데이터시트(`--quotation`이면 견적서도 — 둘 다 임시 이름으로 쓴다. 견적서 교체 실패 시 데이터시트를 복구하고, 복구 실패 시 백업 위치를 알린다). 줄마다 Status · Matching result · Warnings를 찍는다. 입력 파일은 고치지 않는다. 입력 · 원본 오류는 종료 코드 1 |
| `template [-o 경로] [--force]` | 빈 입력 양식을 쓴다(이미 있으면 `--force`가 있어야 덮는다) |
| `check [--master 폴더]` | 원본 오류 · 경고 · 빈 칸(시트 · 열별)을 찍는다 |

**화면**

여러 창이 한 세션을 공유한다. 격자와 대화창은 동작 직전에 `batch_revision`을 확인해 다른 창에서 바꾼 배치나 단위에 이전 입력이 적용되지 않게 한다.
가격표 등 원본 파일이 바뀌면 [Reload]와 [Match]를 다시 실행한 뒤 견적서를 만든다.

| 화면 | 사용자가 하는 일 | 파일 (`app/`) | 서비스 (`SizingSession`) |
|---|---|---|---|
| 앱바 | "Sizing & Selection", Data ✓ · ⚠ · ✗ 칩 → Data Admin | `layout.py` | `data_state` |
| Home | 배치 목록 · New batch · Open · Delete(확인 뒤 파일을 `_deleted`로 옮긴다) | `home.py` | `batches` · `new_project` · `open_project` · `delete_batch` |
| 도구 줄 | 왼쪽 [Import Excel] [+ Line] [Duplicate] [Delete] [Reset] · 오른쪽 [Match] [선정 검토] [Datasheet] [Quotation]. 막힌 이유는 한 줄 띠(앱바 Data 칩과 같이 바뀐다). 세션 알림은 열자마자 보인다 | `batch.py` | `import_batch(_path)` · `add_line` · `duplicate_line` · `delete_lines` · `reset` · `match`(스레드, 한 번에 하나) · `matching` · `match_blocked` · `datasheet` · `quotation_blocked` · `quotation` · `quotation_notes` |
| 선정 검토 | 상태 · 경고별로 줄 찾기, 전체 후보 검색, 적용 전 옵션 확인, 변경과 취소, 견적 전 점검 | `review.py` · `review.css` | `session_review.py`의 `review_lines` · `review_line` · `review_candidates` · `selection_preview` · `apply_selection` · `undo_selection` |
| Batch defaults | 한 줄 요약 + [Edit] → Batch settings(RQM General 기본값 · 안전율 표 · 단위 · 머리말) | `batch.py` · `settings_dialog.py` | `defaults_summary` · `settings_choices` · `settings_form` · `apply_settings_form` |
| 상태 칩 · 열 보기 | Lines · OK · Check · No match · Not sized, 보기 Input · Result · Warnings · All, [Columns] [Export] [Expand]. Warnings · All 보기에서는 경고 이름별 줄 수("Lines with  MAST 2") | `batch.py` | `status_counts` · `grid_columns` · `warning_counts` |
| 줄 격자 | 칸을 한 번 눌러 바로 고친다(밸브 값 · 줄 입력, Batch 단위). 덮어쓴 칸 굵게. 격자 아래 경계를 끌어 높이를 바꾼다(끌기 전에는 줄 수로 정한다) | `batch.py` | `batch_rows` · `edit_cell` |
| 줄 격자 — Warnings 보기 | 전체 줄 × 경고 이름(`Input` + 17개)을 한 표로 본다 — 줄마다 누르지 않는다. 칸 = ✅ · ⚠ · ❓(충족이 아니면 노란 칸) · 빈 칸 = 비교하지 않았다. 마우스를 올리면 사유 글, 열 머리를 누르면 그 경고가 있는 줄이 위로 | `batch.py` | `grid_columns("Warnings")` · `batch_rows`(`w_…` · `_why` · `_warned`) |
| 줄 격자 — Expand | 줄이 많을 때 [Expand] → 칩 줄 + 격자가 창 전체를 덮는다. [Collapse] · Esc로 접는다. 스크롤 · 체크한 줄 · 정렬은 그대로(격자를 새로 만들지 않는다) | `batch.py` · `layout.py`(CSS `.grid-expanded`) | — (화면만) |
| 줄 격자 — Export | [Export] → 지금 보는 표를 엑셀로 받는다(`<배치>_<보기>.xlsx`): 보이는 열 × 모든 줄. 경고 열이 실리면 사유 글이 시트 `Warning reasons`에 | `batch.py` | `grid_export(view, hidden)` → `output/grid_sheet.py` |
| 고른 줄 — Input | 묶음별 입력 폼. 물려받은 값은 흐리게, 지우면 다시 물려받는다. 숫자 칸도 글자 칸(친 글자를 서비스가 읽는다) | `line_panel.py` | `input_form` · `edit_cell` |
| 고른 줄 — Result | 성능 패널 넷 · Warnings · Calculation(펼친 채 — 접을 수 있다) | `line_panel.py` | `line_detail` |
| 고른 줄 — Alternatives | Matched를 누르면 후보 비교, [선정 적용] 뒤 결과 반영 · Rejected와 이유 | `line_panel.py` · `review.py` | `line_detail` · `review_line` · `apply_selection` |
| 고른 줄 — Configuration | 무엇을 만드는가: Item name(+ 구성 문제) · Product options(핸들 · 기어의 출력 플랜지 · 커플링 · 전원) · Options(원본의 옵션 — 묶음 머리 아래 체크) | `line_panel.py` | `set_options` · `set_handwheel` · `set_flange` · `apply_options_to_all` |
| 고른 줄 — Price | 얼마인가(내부용): 원가 줄 표 · Cost · Missing prices · Multiplier · Price · Quantity · Amount | `line_panel.py` | `line_detail`의 `item`(`proposal`) |
| Data Admin | 원본 둘의 시트 · 행 수 · 오류 · 경고 · 빈 칸, [Reload] | `admin.py` | `master_status` · `reload_master` · `blank_cells` |

줄 입력은 물려받는다: 격자 칸 = 줄이 덮어쓴 값 ?? Batch settings. 줄을 고치면 그 줄만 Not sized가 되고, Batch settings · 원본이 바뀌면 모든 줄이 Not sized다.
입력 엑셀에서도 같다: `Valves` 시트의 Turn type 칸과 더한 줄 설정 열(`Voltage [V]` …)의 빈 칸 = `Settings` 시트 값, `Settings`의 빈 칸 = 기본값(앱에서는 지금의 Batch defaults).
스템 칸(`Valves`의 Stem pitch · Stem starts, 화면의 Stem 묶음)은 밸브 값이라 물려받지 않는다.

---

## 3. 판단 엔진 — 밸브 한 줄을 고르는 법 (`sizing/domain/`)

```mermaid
flowchart TB
    Q["Requirement = 밸브 줄 + 그 줄의 설정<br/>(Batch settings + 줄 입력, SST a_*)"] --> C{"Turn type ·<br/>Requires gearbox"}
    C -->|"Multi · No/Any"| DIR["DirectDrive: 모델(요구 베이스) × 속도"]
    C -->|"Multi · Yes/Any"| BEV["GearedDrive: 모델(key 베이스) × 속도 × BevelGearbox"]
    C -->|"Part · Yes/Any"| WRM["GearedDrive: 모델(key 베이스) × 속도 × WormGearbox"]
    BEV & WRM --> SCR["미리 제외 (짝 · 토크 · 추력 · 최소 시간 · 시간 구간, 이유별로 센다)"]
    DIR & SCR --> EV["규칙 차례(STEPS) → 판정 + 계산 근거 + 성능 값 (Evaluation)"]
    EV --> OK{"판정"}
    OK -->|"OK · Check · Input missing"| RANK["순위 (Ranking): 순위 가격 오름차순 · 동순위 =n<br/>Any면 직결 먼저 · 같은 가격은 요구 토크를 채운 것 → 요구 시간에 가까운 것"]
    OK -->|"Fail · Not evaluable"| REJ["Rejected (이유)"]
    RANK --> BEST["1순위 = Matching result (고르면 Alt.)"]
```

- **나무** (`catalog.py`): ActuatorRange → ActuatorSize → ActuatorModel · Speed, GearboxRange → Worm · BevelGearbox(계열의 `gear_type`이 정한다). Flange(규격 + 이름 → 한도)는 나무 밖의 표다.
  자식은 부모 객체의 값을 그대로 읽는다.
- **조합마다 계산하는 것** (이름은 SST `Cb*`, 표에 저장하지 않는다)

  | 조합 | 정격 토크 (CbRatedTorque) | 작동시간 | 추력 · 스템 | 근거 |
  |---|---|---|---|---|
  | 직결 | 모터 최대 토크(토크표의 값) | 밸브 turns ÷ rpm × 60 | 추력 ≤ thrust 베이스 최대 추력(플랜지의 ISO 5210 추력을 넘으면 Flange rating Check), 스템 ≤ 베이스 보어 | ISG p.54–72 · p.84 · p.88 |
  | 베벨 | min(min(액추에이터, 기어 최대 입력) × MA, 기어 최대 출력) | turns × 비 ÷ rpm × 60 | 추력 ≤ 기어 최대 추력, 스템 ≤ TW(나사) 또는 KEY | ISG p.81 · 84–85 |
  | 웜 | 위와 같다 | 비 × 각도/360(90°면 비 ÷ 4) ÷ rpm × 60, 최소 5초 | 축 ≤ 일반 부시 보어(연장형 부시 보어를 넘으면 Check) | ISG p.61 · 80 · 86 · 삼보 공지 2026-12-23 |
- **Turns**: 적은 값이 먼저다. 비면 Stroke length ÷ 리드, 리드 = Stem pitch × Stem starts(ISG p.70–71) — 셋 중 하나라도 없으면 Turns가 없는 줄이다.
  화면의 Turns 칸은 계산값을 흐리게 보이고, Calculation · 데이터시트 O열 · 견적서에는 사이징에 쓴 Turns가 나온다.
- **Stroke time**: 적은 값이 먼저다. 비면 밸브 크기 1인치(25 mm)당 5초(ISG p.60) — Size를 단위와 함께 적은 줄만(`DN100` · `4"`), 글로브 · 초크는 뺀다(ISG p.72).
  그 시간도 없으면 작동시간을 비교하지 않는다(Input missing). 화면의 Stroke time 칸은 기본 시간을 흐리게 보이고, 데이터시트 Q열 · 견적서에는 사이징에 쓴 시간이 나온다.
- **안전율**: 줄에 적은 값이 먼저다(0도 값이다). 비면 Batch settings 안전율 표에서 그 줄의 Turn type · Duty 줄의 값이고, 그것도 비면 0 %다.
  화면의 안전율 칸은 표에서 온 값을 흐리게 보이고, 데이터시트 S–V열에는 사이징에 쓴 Seating · Modulating 안전율이 나온다.
  Included %를 쓴 데이터시트에는 `Settings` 시트도 있다. 다시 읽을 때 Line ID로 줄별 Turn type · Duty를 찾아 같은 안전율을 적용한다.
- **Linear speed** (SST Batch 표 AR열, mm/sec) = Stroke length ÷ 작동시간 — Stroke length가 있는 Multi-turn 줄만. 카드 · Calculation · 데이터시트에 나온다.
- **완충 베이스(TCB)**: 직결 thrust 베이스 줄의 스템 속도(Linear speed × 60)가 계열의 추천 속도(`ActuatorRanges.tcb_gate_mm_min` · `tcb_globe_mm_min` — MA 600 · 300 mm/min)
  이상이면 `Thrust compensation base` Check. 떨어뜨리지 않고, 미만이면 판정 줄이 없다. 비교한 값(스템 속도 · 추천 속도)은 이상이든 미만이든 판정 없이 Coupling 카드의 `Thrust compensation base` 칸과 Calculation 한 줄에 나온다. 밸브 종류는 Type 글(gate · globe)에서 읽는다(방향은 확인필요 — DESIGN 정한 것 2026-12-07).
- **토크 스위치 설정** (표시 값 — 판정 · 순위에 쓰지 않는다): 필요 = 요구 토크 ÷ MA, 상한 = 정격 토크 ÷ MA(직결은 ÷ MA 없이), % = ÷ 모터 최대 토크.
  Output performance 카드 · Calculation · 견적서 이름 `setting_torque…`에 나온다 (ISG p.56 · 80–81 — MA의 눈금 기준 · 설정 범위는 확인필요).
- **Warnings (RQM · SST 이름):** Low torque · Low thrust · Resultant thrust · Stroke time · Limited turns · Coupling type · Coupling dimension · Adaption · Flange rating(플랜지의 규격 한도 — RQM · SST에는 없다) · Gearbox · Gearbox RPM · Power supply · Enclosure · Starts · MAST · Rim pull · Thrust compensation base(NOAH 옵션 이름 — RQM · SST에는 없다).
  이 차례는 `sizing/domain/evaluation.py`의 `WARNING_NAMES` 한 곳에 있다 — 격자 Warnings 보기의 열 차례다(새 판정 이름을 더하면 여기에도 더한다, 시험이 잡는다).
  요구 값 = 밸브 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %) (SST 식). 비교할 값이 원본에 없으면 떨어뜨리지 않고 Check다.
- **판정:** ✅ OK · ⚠ Check(빈 칸 · 확인필요 규칙) · ❓ Input missing · ⬜ Not evaluable · ❌ Fail (`Status.text` 한 곳).
- **NOAH 관행은 고르기로:** 규칙은 Inside Sales Guide · SST대로 둔다(사용자 결정 2026-12-06). 1순위는 규칙이 낸 답이고, NOAH가 다르게 고르는 줄
  (속도 · 한 단계 큰 모터 · 기어의 크기와 형)은 사용자가 Alternatives의 Matched에서 고른다(Alt.). 떨어진 조합(Rejected)은 고를 수 없다 —
  그 줄의 입력(작동시간 허용 % · 안전율)을 고쳐 다시 Match한다. 고르기는 화면에만 있고, 명령줄은 늘 1순위를 낸다.
- **출력 플랜지는 조합마다 하나:** 기어는 낼 수 있는 출력 플랜지가 둘 이상이다. 엔진이 기본을 하나 정하고(규격 한도 안의 가장 작은 것 → 요구가 한도 안인
  가장 작은 것 → 가장 큰 것, ISG p.66–67), 다른 플랜지는 Configuration의 Flange에서 고른다(`set_flange` — 배치 파일의 `flanges`). 기본을 정하지 못하면 미선택 상태에서 직접 고른다.
  `Flange rating`은 실제 출력과 밸브 쪽 한도를 한 줄로 비교한다. 줄과 기어 출력에 이름이 모두 없으면 Check다. 보이는 이름(`Evaluation.name`)과 품명에는 플랜지가 붙고(`MA03 F16 3.7kW 56rpm / SB-V55M F40`),
  고른 대안을 찾는 키(`Combination.label`)에는 붙지 않는다.
- **사유 글:** 무엇이 비었는지 · 무엇이 모자란지만 말한다. 출처 · 문서 이름 · 제조사 꼬리표가 없고, 숫자는 그 줄의 Batch 단위다.
- **제품 사실은 데이터다:** 모듈레이팅 % · stall 배수 · max starts/h · 기어 방폭 · 외부 이름 · 기본 계열 · 제어 표기 · 모듈레이팅 정격 점검 · 옵션이 붙는 조건. 비면 Check.
- **Product options · 가격** (`configuration.py` · `pricing.py`) — 엔진은 옵션을 모른다
  - 기본 옵션 = 그 줄의 Control type 카드 + `Options.added_when`(Modulating → PCU · Explosionproof → EXP · 옵션 전압 → HV600)
  - Item name = 크기/플랜지/kW/RPM/제어 표기/옵션/기어/출력 플랜지 (예: `MA03/F16/3.7kW/60RPM/ON-OFF/SB-V2HM/F25`)
  - 순위 가격 = 액추에이터 + 기어 원가 × 배율. 원가 = 액추에이터 + 옵션 + 기어 — 둘 다 `PriceBook.cost(Bom)`. 견적 = 원가 × 고객 배수 × 수량

---

## 4. 데이터 지도 — 원본 엑셀 두 파일 · 시트 13 (`sizing/master/schema.py`가 한 곳에서 정의)

```mermaid
flowchart LR
    AR["ActuatorRanges<br/>(range)"] --> AS["ActuatorSizes<br/>(size)"]
    AS --> AC["Actuators<br/>(size, flange)"]
    AS --> SP["ActuatorSpeeds<br/>(size, phase, kW, Hz, rpm)"]
    GR["GearboxRanges<br/>(series)"] --> GB["Gearboxes<br/>(gearbox)"]
    FL["Flanges<br/>(standard, flange)"] -.-> AC & GB
    OP["Options<br/>(option)"] -.-> AR & AS
    AP["ActuatorPrices"] -.-> AS
    OPR["OptionPrices"] -.-> OP
    GP["GearboxPrices"] -.-> GB
```

실선 = 부모 행(없으면 오류), 점선 = 다른 표의 값(없으면 경고).

| 파일 · 시트 (키) | 행 (2026-12-13) | 무엇 |
|---|---|---|
| sizing · ActuatorRanges (range) | 1 (MA) | 계열 사양 — 전원 · IP · 방폭 · 듀티 · 모듈레이팅 % · stall 배수 |
| sizing · ActuatorSizes (size) | 6 (MA01–06) | 무게 · 핸들 |
| sizing · Actuators (size, flange) | 7 (MA01–03 · MA04 F25 · F30 · MA05 F35 · MA06 F40) | 모델 = 크기 + 출력 플랜지, Thrust · Key 베이스. MA04–06 행은 2026-12-13에 MA 카탈로그(영문 Base 표)로 넣었다 |
| sizing · ActuatorSpeeds (size, phase, kW, Hz, rpm) | 378 (MA01–06, 50/60 Hz) | 토크표 한 칸 → 최대 · 정격 토크 |
| sizing · GearboxRanges (series) | 3 (SBWG · SB-V · SB-VH) | 기어 계열 — 제조사 · 종류 · IP · 방폭 |
| sizing · Gearboxes (gearbox) | 52 (웜 29 · 베벨 23) | 기어 한 종 — 종류에 없는 칸은 N/A |
| sizing · Flanges (standard, flange) | 28 (2026-12-10: ISO 5210 열둘 · ISO 5211 열여섯) | 플랜지 이름 · 규격 한도(Flange rating이 읽는다) · 볼트 원 · 볼트 |
| sizing · Options (option) | 16 | Configuration의 Options — 묶음 · 대상 · 붙는 조건(`added_when`) · Item name 표기 |
| prices · Meta (item) | 4 | 가격표 이름 · 날짜 · 통화 · 기준 |
| prices · ActuatorPrices · OptionPrices · GearboxPrices · Customers | 22 · 1 · 38 · 1 | 가격 BACK DATA 2024-02-15, 기본 배수 1.25 |

- 2026-12-05에 NOAH BACK DATA(2024-02-15)의 MA01–06 토크표 · 삼보 기어 52종 · 가격을 넣었다. 토크표는 카탈로그 토크표와 칸마다 같다.
  BACK DATA에 없는 값(새 속도 행의 정격 토크, 새 기어의 플랜지 · 보어 · 스템 · 무게)은 빈 칸이다. 나머지는 사람이 채우고 쓰면서 검증한다.
- 2026-12-13에 카탈로그로 채웠다: MA04–06 모델 행 4(NOAH MA 카탈로그), 기어 52종의 출력 플랜지 · 보어 · 스템(삼보 카탈로그 2020 Technical Data) · 웜 계열 IP67.
  이미 있던 값은 카탈로그와 비교해 다른 칸이 없었다. 기어 입력은 열을 카탈로그 꼴(붙는 플랜지 목록 · 입력축 최대 지름)로 바꿔 41종을 넣었다(H형 11종은 p.20에 없다).
  기어 무게 · 최대 입력 rpm은 넣지 않았다 — 보고서 `docs/reports/2026-12-13_master_catalog_fill.md`.
- 2026-12-29에 삼보 자료를 반영했다: 웜에 연장형 부시의 보어 한도 열(20종 값 · 7종 빈 칸), 베벨 23종은 삼보 카탈로그 2026년판의 값(추력 · 스템 · 보어 · MA · 최대 입력 70칸) — 보고서 `docs/reports/2026-12-29_sambo_2026_catalog.md`.
- **점검** (`checks.py`, 읽을 때마다): 읽기 오류 · 부모 행이 없는(부모 칸이 빈) 자식 · 2행에 적힌 값 · 열 정의의 범위를 벗어난 숫자
  (0 이하의 rpm/토크/치수/무게/비/배수 · 최소 > 최대) · 숫자가 아닌 전압 · 허용값이 아닌 상/주파수는 오류(Match를 막는다) — 범위 · 목록 항목은
  스키마의 열 정의에 있다. 다른 표에 없는 값 · 모델 행이 없는 크기 · 가격 행이 없는 토크표/기어/옵션 · 값 규칙 · 종류에 없는 기어 칸 ·
  Multi-turn이 아닌 액추에이터 계열(후보가 되지 않는다)은 경고. 빈 칸은 시트 · 열별로 세고 열의 쓰임(`Column.use`)대로 세 묶음으로 나눈다.
  지금(2026-12-29): 오류 0 · 경고 3(F20 플랜지 — 베벨 3 · 웜 6 · 가격 행이 없는 기어 14종 · 가격 행이 없는 옵션 15개 — PCU를 뺀 전부) · 빈 칸 501
  (판정에 쓰는 열 87 · 결과에 표시만 하는 열 62 · 현재 읽지 않는 열 352).
- **빈 원본 틀**: `tools/make_master_templates.py`가 스키마로 만든다(새 원본 · 시험 고정본 · 일반성 시험). README 시트에 규칙 다섯 줄과 시트 · 키 목록이 있다.
- **걷어낸 것** (2026-12-04): `Overrides` · `Exclusions` · `OptionRules` · `WormGearboxes`/`BevelGearboxes` 분리 · `configuration.xlsx` · 모든 `source` · `note` 열 ·
  불러온 기록(state.json · 스냅샷) · [Load] 단추. 옛 파일은 태그 `v2.7`에 있다.

---

## 5. 파일 지도

```
actuatorSizing/
├─ CLAUDE.md · README.md          작업 규칙 · 시작하기
├─ main.py · run_app.bat          화면 진입점 (http://localhost:8510)
├─ run_sizing.bat                 입력 엑셀(여러 파일도)을 끌어다 놓으면 파일마다 데이터시트 (python -m sizing run)
├─ docs/  MAP.md(이 지도) · DESIGN.md(지금 설계 · 정한 것 · 열린 질문) · sst.md · rqm.md · learn.md(배움 노트 — 묻고 답한 것) ·
│         MASTER_GUIDE.md(마스터 데이터 안내 — 원본을 채우는 사람이 읽는다: 열마다 쓰이는 곳 · 비면 어떻게 되나 · 결과가 읽는 열의 설명(왜 필요한가 · 무엇을 문의하면 되나) · 지금 채울 항목) ·
│         MASTER_GUIDE.html(그 안내를 그림으로 — 시트 간 관계 · 결과 ↔ 열 대응표 · 지금 빈 칸. `tools/make_guide.py`가 만든다)
│         MULTITURN_SIZING.html(멀티턴 사이징 한 페이지 — 탭 둘(직결 · Gearbox), 탭마다 상자 셋: Input → Sizing(master + 계산식 + 판정) → Result. 미팅 전에 읽는 자료. `tools/make_sizing_page.py`가 만든다)
│         reports/(한 번 한 일의 보고서 — 2026-12-13 카탈로그로 원본 채우기 · 2026-12-19 사이징 검토 · 2026-12-29 삼보 연장형 부시와 2026년판: 옮긴 값의 쪽수 · 비교한 값 · 넣지 않은 값 · 물을 것)
├─ templates/                     ① valve_input.xlsx(빈 입력 양식 — 밸브 값 16칸) · example_batch.xlsx(지어낸 예시 세 줄) · ⑤ quotation.xlsx(견적서 양식)
├─ master/                        ②③ 원본 엑셀 둘 (sizing · prices)
├─ sizing/
│  ├─ domain/                     ④ 판단 (순수)
│  │  ├─ values.py · status.py · units.py   N/A · 판정(Status.text) · 단위(kgf 9.8은 여기만, Quantity)
│  │  ├─ catalog.py               나무: ActuatorRange/Size/Model · Speed · GearboxRange · Worm/BevelGearbox · Flange · Catalog
│  │  ├─ requirement.py           Settings(Batch settings) · Units · LINE_INPUTS · line_settings · ValveLine → Requirement
│  │  ├─ combination.py           DirectDrive · GearedDrive — 정격 · 작동시간 · 한도 · 무게 · 미리 제외
│  │  ├─ matching.py · rules.py   후보 · 규칙 차례(STEPS) · Matcher
│  │  ├─ evaluation.py · ranking.py   Evaluation · Performance(SST Cb*) · 순위
│  │  └─ configuration.py · pricing.py   Product options · Item name · 원가 줄 · 견적
│  ├─ master/                     ②③ schema(정의) · reader(읽기) · checks(점검)
│  ├─ batch.py · project.py       ① 입력 엑셀(Valves + Settings · SST 표 꼴도 읽는다) · 배치 JSON v5
│  ├─ service/                    SizingSession(session) · MasterData(master) · forms · views(격자 열 · 줄 · 폼 · 패널)
│  │  └─ session_*.py             SizingSession의 조각 — 아래에서 위로: state(상태 · 원본) → inputs(Batch settings · 줄) → import(입력 엑셀)
│  │                              → match(Match · 대안) → product(옵션 · 가격) → documents(데이터시트 · 견적서) → screen(화면 내용)
│  ├─ output/                     ⑤ content.py(값) · datasheet.py(데이터시트) · quotation.py(견적서) · xlsx_template.py(양식 채우기)
│  │                              · grid_sheet.py(화면의 격자를 엑셀로 — [Export])
│  └─ cli.py · __main__.py        ⑥ 명령줄 (run · template · check)
├─ app/                           ⑥ layout · home · batch(격자) · line_panel(탭 다섯) · settings_dialog · admin · parts
├─ tools/                         make_master_templates.py(빈 원본) · make_templates.py(입력 양식 · 예시) ·
│                                 make_dist.py(배포판 zip — 다른 PC용, Python 내장 · 마스터 데이터 안내 페이지) ·
│                                 make_guide.py(마스터 데이터 안내를 그림으로 → docs/MASTER_GUIDE.html · 틀은 guide_page.html) ·
│                                 make_sizing_page.py(멀티턴 사이징 한 페이지 → docs/MULTITURN_SIZING.html · 틀은 sizing_page.html) · dist_readme.txt(받는 사람 안내)
├─ dist/                          배포판 zip · 받은 Python zip(cache) — 커밋하지 않는다(가격표가 들어 있다)
└─ tests/                         시험(`python -m pytest`) + 실견적 세기(`-m quotes`) (아래) · builders.py · fixtures/master(예제 원본) ·
                                  fixtures/master_backdata(BACK DATA를 넣은 고정본) · fixtures/quotes/lines.csv(실견적에서 뽑은 줄)
```

---

## 6. 시험 지도 — 무엇을 지키나 (`python -m pytest` · 실견적 전부 세기는 `-m quotes` · 시험 수는 `python -m pytest --collect-only -q`의 끝 줄)

| 시험 | 지키는 것 |
|---|---|
| `test_examples.py` | 예제 E1–E3(직결 · 웜 · 베벨): 1순위 = NOAH 선정, 값이 식대로. E4 Product options. 세 줄을 한 배치에 줄 입력으로 |
| `test_quote_lines.py` | 실견적 한 건(버터플라이 15줄 · MA + 웜)을 BACK DATA 고정본으로: 실제 선정이 Matched 안에 15 / 15, 엔진 1순위 = 실제 선정 3 / 15. 바뀐 시간 구간에서는 작은 세 줄의 실제 선정이 구간 밖 |
| `audit_master.py` | [현재 마스터 검토](reports/2026-12-19_sizing_review.md). `python -X utf8 -m tests.audit_master`로 조건 A를 현재 `master/`에 적용한다. 통과 후보의 토크 · 추력 · 작동시간과 과거 조합 탈락 사유를 엑셀 숫자로 검산하고 명목 MA의 영향을 집계한다. |
| `test_quote_count.py` | 실견적 9건 · 510줄(서로 다른 줄 186)을 BACK DATA 고정본으로 센다 — `quote_extract.py`가 원문에서 줄을 뽑고(가격 · 담당자 이름은 뽑지 않는다) `quote_lines_all.py`가 넣고 나눈다. 기본 실행: 뽑은 줄의 모양, 문서의 Turns · 정격 토크가 식 · 토크표와 맞는지, 실제 선정이 지키는 것(설정 90 % · 추력 한도 …), 예제 E1 · E3과 같은 결과. `-m quotes`(1분쯤): 조건 넷(문서 그대로 · 토크 ÷ 0.9 · 시간 90 % · 기어 지정)의 일치 수와 갈리는 까닭 |
| `test_xlsx_template.py` | 양식 채우기 규칙(작은 양식으로): `{{이름}}` 칸 = 값 · 글 안 = 글자, 줄 틀 되풀이(서식 · 병합 · 행 높이), 아래 줄 내려가기, 수식(줄 안 · `SUM` 범위 · 다른 시트의 참조), 인쇄 영역, 여러 행 = 자리(차례로 · 남는 행 빈 칸 · 모자라면 거절 · 칸이 다르면 거절), 모르는 이름 · 세로 병합 거절, 병합 칸 테두리 그대로, 결과에 양식 작성자 이름 · 사용자 정의 속성 없음, 열 때 다시 계산, 양식의 그림 부분(묶은 그림 포함)이 그대로, 줄 틀 둘레의 것(자동 필터 · 인쇄 제목 · 틀 고정 · 쪽 나눔 · 조건부 서식 · 데이터 유효성 · 이름 정의 · 링크)이 줄을 따라감, 옮기지 못하는 것(배열 수식 · 열 전체 인쇄 영역 · 줄 틀 아래 그림 · 엑셀 표 · 줄 틀이나 그 아래를 가리키는 차트 · 글 상자 · 그림 링크 — 열 전체 · 줄 틀 위는 된다) · 값 칸 밖의 이름(글 상자 포함) · 잘못 적은 이름(`{{quote-number}}` · `{{customer}`) 거절, 행 전체 참조(`SUM(4:4)`)도 줄을 따라감, 한 행 인쇄 제목, 줄 틀에만 건 조건부 서식 · 데이터 유효성은 제 행 그대로, 줄 틀의 "="로 시작하는 글 칸은 글, 쉼표가 든 시트 이름의 인쇄 영역 · 값 칸 밖의 이름은 자리마다 멈춘다(시트 이름 · 이름 정의 · 하이퍼링크 · 표시 형식 · 데이터 유효성 · 조건부 서식 · 표 머리글 · 대체 텍스트 · 차트 · SmartArt — 칸을 가리키는 차트 글 · 채운 칸의 링크는 그대로) |
| `test_quotation.py` | 견적서 실제 양식의 이미지 보존 · 고객용 정보만 출력 · A4 요약과 A3 상세의 인쇄 영역, 반복 머리, 필터와 틀 고정 · 직결과 기어의 공통 출력 열 · 작동시간은 화면과 같은 소수 첫째 자리(데이터시트는 셋째 자리) · 기술 확인 건수(엔진 판정 그대로 — 한도를 모르는 F20은 Review) · 옵션 별도 집계 · 가격 누락, 미선정과 합계 수식 · Batch 단위 · 편집한 양식 적용 |
| `test_cli.py` | 엑셀 한 파일 → `run` → 1순위 = NOAH 선정 · 데이터시트. `--quotation`(견적서도 쓴다 · 못 만들면 아무것도 쓰지 않는다 · 입력을 뒤에 적어도 된다 · 한 파일을 쓸 수 없으면 둘 다 안 쓴다 · 새 파일을 만들 수 없어도 데이터시트 · 임시 파일 · 새 폴더가 남지 않는다). `run_sizing.bat`(다른 폴더 · 여러 파일). 덮어쓰기 거절 · 입력/원본 오류 · 밸브 줄이 없는 파일은 종료 코드 1 · 맞는 것 없음은 결과 · `template` · `check` · 예시 파일 · `run_sizing.bat`의 종료 코드(실패한 파일이 있으면 1) |
| `test_generality.py` | 가상 계열 · 웜 · 베벨이 코드 수정 없이 끝까지 돈다. 계열 값은 모든 크기에 통한다. 사유 글에 박힌 이름 · 꼬리표가 없다 |
| `test_domain.py` | 규칙마다 작은 예(빌더): 토크 · 시간 · 추력(0 = 실제 0) · 모듈레이팅 · 전원 · 웜(입력 회전 = 비 ÷ 4) · 베벨 · 직결 우선 · 줄 입력 · MAST(stall) · 직결의 추력 한도(thrust 베이스 정격 — 플랜지의 ISO 5210 추력은 Flange rating Check) · Included %(SST 식) · 모듈레이팅 추력 · Gearbox RPM · Limited turns · Rim pull · Coupling type · 떨어진 조합의 차례 · 나무 · 옵션 조건 · 단위 · 빈 칸은 Check(기어 출력 플랜지 · 베이스 최소 치수) · 딱 맞는 값은 맞는 값 · 사유 글의 자릿수 · 기어 짝 사유의 비교한 값 · 토크 스위치 설정(표시 값) · 스템 값으로 낸 Turns · Linear speed · 완충 베이스(TCB) 확인 · 플랜지의 규격 한도(Flange rating — 규격 · 플랜지마다 한 줄 · 한도를 모르면 Check: 행이 없는 이름 · 빈 칸 — `N/A`는 해당 없음) · 값 × 배수는 십진수로 곱해 반올림(1원 내려가지 않는다) · 다른 단위로 넣은 값의 사유 글에 float 꼬리 없음 · 한도 칸의 N/A = 없음(베이스 · 기어 출력 · 모듈레이팅 정격은 Fail, 빈 칸은 Check 그대로) · 딱 맞는 값은 다른 단위에서도 같은 수로 읽힌다 |
| `test_schema.py` · `test_master_io.py` · `test_master_checks.py` | 파일 2 · 시트 13 · 출처 열 없음 · 관계가 키 열을 가리킨다 · 값은 한 표에 · 열 ↔ 엔진 객체의 칸(한쪽만 더하면 어느 열 · 어느 클래스인지 알린다, 빈 목록도 잡는다) · 부모 행에서 넘겨받는 이름을 제 칸이 가리지 않는다 · 빈 칸/N/A/0 · 열 머리 · 파일 바뀜 · 오류/경고 · 시트 · 열별 빈 칸(열의 쓰임대로 세 묶음) · 요구와 같이 쓰는 허용값은 한 곳 · 숫자 열마다 범위(없는 것은 주위온도 · 가격뿐) · 최소 ≤ 최대 · 읽지 않는다고 적은 열을 코드가 읽으면 알린다 · Multi-turn이 아닌 계열은 경고 · 숫자 칸의 글자 `inf` · `nan`은 숫자 아님 · 계산값이 없는 수식은 오류(계산된 값 · 빈 글자로 계산된 수식은 그대로) · 방폭 `exp`의 N/A는 오류(다른 고르는 칸은 받는다) |
| `test_batch.py` · `test_project.py` | 입력 엑셀(% 서식 SF · % 칸의 글자 · 계산값이 없는 수식 · 못 읽는 숫자 · 병합 칸 · Line ID 중복 · 줄 설정 열 · 스템 열(BX · BY — 길이 단위 · 틀린 값 · 머리 없는 열) · Settings 시트 · SST 원래 양식 · 커밋된 양식 = `template_bytes()` · 입력 양식(시트 Valves): 빈 양식 16칸(MAST 두 칸 포함) · SST 표와 같은 값은 같게 읽힌다 · 열을 옮기고 지워도 읽힌다 · 더한 열 · 모르는 머리/머리 없는 값/같은 머리 둘은 오류 · 머리 글의 단위(값이 없는 열의 단위는 따지지 않는다) · 틀린 값의 칸 주소 · 병합 칸 · 수식 · Settings 시트의 견적 머리말) · 배치 파일(덮어쓰지 않음 · 깨진 파일 건너뜀 · 바꿔치기 재시도 · 제 임시 파일 · 목록은 전부 + 읽을 수 없는 파일의 까닭 · 고객은 머리말 한 곳(v3 파일의 `customer`는 옮긴다) · 지운 배치는 `_deleted`로 · 줄에 딸린 저장 비우기는 한 곳 · 모르는 단위가 적힌 파일은 읽을 수 없음) · Settings 시트에서 버려질 값(이름 없는 행의 값 · 세로 병합 · 두 번 적은 이름)은 오류 · `""`로 계산된 수식은 빈 칸 · 글 칸의 수식 오류 값 · 날짜는 오류(Created만 날짜) · Stroke time · Turns · Stroke length의 0은 오류 · 긴 배치 이름은 파일 이름만 줄인다 |
| `test_service.py` | 배치 · 줄: 한도를 모르는 플랜지(F20)의 ⚠와 Flange rating Check · 입력 양식의 MAST 칸 → Warnings · Calculation · 데이터시트 G · H열 · 줄 입력 상속 · Match/Reset 고른 줄 · 줄 더하기/베끼기/지우기/고치기 · 대안 고르기 · Match 막힘(오류 · 파일 바뀜) · Batch 단위 · 격자 열/줄/폼/패널 · 열 보기 넷 · Warnings 보기(줄 × 경고 이름: 아이콘 · 사유 글 · 빈 칸 = 비교하지 않음 · 경고 이름별 줄 수) · 격자 내보내기(보이는 열 × 모든 줄 · 숨긴 열 · 머리 행과 묶음 합침 · 틀 고정 · 필터 · 노란 칸 · 사유 시트 · "="로 시작하는 태그는 글 · 덮어쓴 칸 굵게) · 견적 · 자동 저장 · 저장된 핸들은 다른 모델에 실리지 않는다 · 사라진 Control type 카드 · 바뀐 것이 없는 [Apply] · 다시 계산이 깨져도 열린다 · Match는 한 번에 하나 · 림풀 단위 · Match가 도는 중에 연 배치는 기다렸다 계산 · 줄을 다 지우면 가져오기 오류도 지워진다 |
| `test_app.py` | 화면(user_simulation): Home 배치 전부 + 읽을 수 없는 파일 · 배치 지우기 · Match 두 번 눌러도 한 번 · 처리기가 잡지 못한 오류 알림 · 대화창 하나 · 빈 화면 카드 · 도구 줄 · Match → 탭 다섯 · Configuration의 묶음별 옵션과 Price의 여섯 값 · Item name 아래의 구성 문제 · Input 폼에서 고치기 · 물려받은 칸 · Duplicate · 열 보기 · Warnings 보기(경고 이름 열 · 노란 칸 규칙 · 사유 글 툴팁 · Match 뒤의 개수 칩) · Export 내려받기(파일 이름 · 지금 보기 · 숨긴 열) · Expand · Collapse(격자는 그대로 · Esc · 다시 그려도 펼친 채) · Batch settings(목록에 없는 저장 값 · 림풀 단위) · Data Admin · Datasheet · Quotation 내려받기 · 숫자 칸은 친 글자를 넘긴다 · Match 도는 중에 떠나기 · 돌아오기 · 열자마자 세션 알림 · 알림 묶기 · 막힌 띠와 Data 칩 · 다른 창이 다른 배치를 열면 그 배치를 다시 그리고 알린다 · [Open]은 한 번만 돌고 세션에 묻는다 · [Open]을 누르면 여는 동안 도는 표시 · 선정 검토: 비교표 · 확인창 · 전체 후보 찾기의 결과 이름은 SST 용어 · 저장에 실패해도 다른 창의 변경으로 알리지 않고 같은 확인창에서 다시 적용 |
| `test_review.py` | 선정 검토(세션): 비교 · 검색 · 필터는 선택과 순위를 바꾸지 않는다 · 적용 전 옵션 재확인 · 적용과 취소(줄마다 마지막 변경) · 바뀐 줄 · 없는 후보는 적용 불가 · 저장에 실패하면 값과 변경 번호를 되돌리고 다시 적용 · 취소할 수 있다 |
| `test_dist.py` | 배포판에 담는 패키지: `requirements.txt`의 `# dev` 아래(시험용)는 빠진다 · extra로 오는 의존(`uvicorn[standard]`의 httptools · websockets)은 든다 · `app` · `sizing` · `main.py`가 import하는 바깥 패키지는 모두 담긴다. 배포판 자체는 `make_dist.py`가 만들 때마다 담은 Python으로 돌려 본다 · README.txt는 HEAD의 안내문 |
| `test_master_guide.py` | 마스터 데이터 안내(`docs/MASTER_GUIDE.md`)가 정의와 어긋나지 않는다: 4절의 시트 · 열 = `schema.py`(차례 · 키까지) · 3.3절에 경고 이름 17개가 화면 차례로 · 글 속의 `시트.열` · 열 이름이 모두 있는 이름 · 3절의 결과가 읽는 열마다 4절에 열 설명이 있다(그 시트의 열 · 한 열에 하나 · 네 항목 — 페이지에서는 라벨이 글 위의 작은 제목이다). 그림으로 만든 페이지(`docs/MASTER_GUIDE.html`): 대응표의 결과가 가리키는 열이 정의에 있다 · 지금의 안내 글로 만든 것과 같다(고치고 다시 만들지 않으면 걸린다) · 1절의 글 나무가 정의의 "없으면 오류"인 관계와 같고 페이지에서는 상자와 선으로 나온다 · 바깥 파일을 부르지 않는다 · 배포판의 페이지는 끝에 점검 결과가 붙는다(임시 폴더 경로는 싣지 않는다) · 5절 카드의 "모두 채워졌습니다"는 열만 가리키는 항목에만 |
| `test_sizing_page.py` | 멀티턴 사이징 한 페이지(`docs/MULTITURN_SIZING.html`): 고정 원본으로 만들어 보면 탭 둘이고(직결 · Gearbox — 결과가 직결 · 기어 조합) 탭마다 상자 셋이다(Input · Sizing — 그 안에 master · 계산식 · 판정 · Result) · Input에 입력 16칸 · 그 줄이 더 적은 열 · Batch settings가 다 있다 · 탭마다 예시 줄의 계산 근거가 하나도 빠지지 않고 그 이름의 식 줄에 값으로 실리고 Result는 엔진의 값이다 · 경고 이름 17개마다 판정 줄과 뜻이 있고, 엔진이 낸 판정 줄(결과 + 사유 글)이 하나도 빠지지 않고 그 이름의 줄에 있다 · 판정 줄에 비교하는 값을 낸 수식이 엔진이 숫자를 넣은 식 · 결과 · 수식의 뜻과 함께 있다 · 엔진이 계산 근거에 붙이는 이름마다 식이 있다(규칙에 계산이 생기면 걸린다) · 식 · 판정의 틀린 이름 · 빠진 경고 이름 · 빈 뜻 · 없는 수식 · 빠진 탭은 만들기를 멈춘다 · 가격 금액 · 출처가 없고 바깥 파일을 부르지 않는다 · `docs/`의 페이지는 지금의 틀 · 식으로 만든 것과 같다 · 끈 설정은 No로 보인다(빈 칸이 아니다) · Stroke time을 비운 줄의 허용 작동시간 식에는 사이징에 쓴 시간 |
| `test_structure.py` | 층 규칙(domain 순수 · app/cli는 service만 · batch는 domain만) · 세션 조각은 아래 조각만 부르고 아래 조각 파일만 import한다(상태는 맨 아래 한 곳 · 이름은 한 조각에) · kgf 상수 한 곳 · 경고 이름 차례(`WARNING_NAMES`)가 판정 이름 전부를 한 번씩 담는다 · 상대 import 없음 · 실주문 자료를 읽지 않음 · tests/ 밖(양식 포함) · 데이터시트 · 견적서에 속어 · 실주문 이름 · 견적 번호 없음 · 화면 · 결과에 출처 없음 |

실주문은 `tests/`의 예제로만 쓴다 — 원본 값 · 규칙 근거로 쓰지 않고, 시험과 맞추려고 규칙을 고르지 않는다.

---

## 7. 구현된 것 · 안 된 것 · 앞으로

기호: ✅ 됨 · ◐ 일부 · ⏳ 자료 대기 · ○ 할 일 · ✗ 범위 밖

| 영역 | 기능 | 상태 | 비고 · 다음 |
|---|---|---|---|
| 원본 | 평범한 표(파일 2 · 시트 13) · 읽을 때마다 점검 · 시트 · 열별 빈 칸 | ✅ | 사람이 행을 더하며 채운다 |
| 원본 | BACK DATA(MA01–06 토크표 · 기어 52종 · 가격) | ✅ | 2026-12-05. 카탈로그 토크표와 칸마다 대조 |
| 원본 | 카탈로그로 채움 — MA04–06 모델 행(플랜지 · 베이스) · 기어 52종의 출력 플랜지 · 보어 · 스템 | ✅ | 2026-12-13. 이미 있던 값과 대조(다른 칸 0) · 보고서 `docs/reports/` |
| 원본 | 삼보 연장형 부시 · 2026년판 — 웜 20종의 연장형 부시 보어, 베벨 23종의 추력 · 스템 · 보어 · MA · 최대 입력 | ✅ | 2026-12-29. 남은 물음은 DESIGN "열린 질문" 27 · 보고서 `docs/reports/` |
| 원본 | MS · 옵션 · 새 행의 빈 칸 | ⏳ | 사람이 채운다 (DESIGN "열린 질문" 9 · 11–14) |
| 입력 | 입력 엑셀 한 파일(밸브 값 16칸의 `Valves` 시트 · 더한 열 · Settings 시트) · SST Batch 표 꼴 · 화면 직접 입력(격자 · Input 폼 · Duplicate) | ✅ | |
| 입력 | 명령줄 `run` · `template` · `check`, `run_sizing.bat` | ✅ | |
| 배포 | 배포판 zip(`tools/make_dist.py`) — 다른 PC에서 풀고 `run_app.bat`만 누른다(Python · 패키지 내장, 설치 없음) | ✅ | 2026-12-08. 커밋 하나를 담는다 · 만들 때 스스로 점검. 다른 PC에서의 첫 실행은 받는 사람이 본다 |
| 문서 | 마스터 데이터 안내(`docs/MASTER_GUIDE.md`) — 열마다 쓰이는 결과 · 경고, 비면 어떻게 되나, 결과가 읽는 열의 설명(의미 · 사이징에서 · 비어 있으면 · 문의할 것), 지금 채울 항목과 문의처. 그것을 그림으로 만든 페이지(`docs/MASTER_GUIDE.html`, 배포판에도 담긴다) — 시트 간 관계 · 결과 ↔ 열 대응표 · 지금 빈 칸 | ✅ | 2026-12-09. 2026-12-15에 말과 배치를 다듬었다(안내서와 페이지에서만 원본을 "마스터 데이터"라고 쓴다). 열 · 경고 이름을 바꾸면 시험이 알린다. 5절(지금 채울 것)은 사람이 고친다. 안내를 고치면 페이지를 다시 만든다(`tools/make_guide.py`) — 페이지의 숫자는 만든 날의 원본이다 |
| 문서 | 멀티턴 사이징 한 페이지(`docs/MULTITURN_SIZING.html`) — 시연 미팅 전에 읽는 자료. 탭 둘(직결 · Gearbox)이고 탭마다 상자 셋: 위에 Input(밸브 한 줄 + Batch settings), 가운데 Sizing(master의 표 + 계산식 19줄 + 판정 17줄 — 식의 이름은 Input에서 온 것 · master에서 온 것 두 색, 판정마다 비교하는 식 · 그 값을 낸 수식(식 · 숫자를 넣은 식 · 수식의 뜻) · 엔진이 낸 결과 줄 · 판정의 뜻), 아래에 Result. master만 잘 갖춰져 있으면 계산식이 사이징을 한다는 한 가지를 전한다. 예시는 탭마다 한 줄(직결 · 베벨기어) · 가격 금액은 싣지 않는다 | ✅ | 2026-12-10. 숫자는 엔진이 낸 값이고 만든 날의 원본 것이다 — 원본 · 규칙 · 틀을 고치면 다시 만든다(`tools/make_sizing_page.py`). 규칙에 계산 · 경고가 생기면 도구의 식 · 판정 표에 한 줄을 더한다(판정에는 뜻도 — 시험이 알린다). 배포판에는 담지 않는다 |
| 판단 | 직결 · 웜 · 베벨, 미리 제외 · 규칙 · 계산 근거 · 순위 · 직결 우선 | ✅ | |
| 판단 | 기어 짝(H형 입력 · 보어보다 굵은 입력축) · MA starts · stall | ⏳ | 빈 칸 · 확인필요라 Check — 기어 입력은 41종을 넣었다. H형 11종의 입력과 삼보가 가는 축을 내 주는지가 남았다(DESIGN 열린 질문 2) |
| 판단 | 핸들 회전수 · 림풀 · stall torque 칸 | ⏳ | 핸들 지름 등 값이 없다 |
| 판단 | Linear | ✗ | 범위 밖 |
| 판단 | NOAH 관행(속도 · 한 단계 큰 모터 · 기어 고르기 · 직결과 기어 · 요구 시간의 아래쪽) | ✗ | 규칙에 넣지 않는다 — 사용자가 Alternatives에서 고른다 (2026-12-06) |
| 화면 | 줄 격자 + 탭 다섯 · Batch defaults · 상태 칩 · Batch 단위 · Data Admin | ✅ | |
| 가격 | 원가 · 고객 배수 · 제안가 · 금액 | ◐ | 원가/판매가 기준 · 빈 옵션 가격은 NOAH 영업 |
| 출력 | SST Table A–BC + Item & price | ✅ | |
| 출력 | 견적서(1쪽 견적서 + 상세) — 양식 `templates/quotation.xlsx`, [Quotation] · `run --quotation` | ✅ | 2026-12-19. A4 공급 범위 · 옵션 · 거래 조건, A3 밸브별 요구와 선정 결과 · 가격 · 기술 확인. 물건 값에는 액추에이터와 기어가 들고, 옵션은 1쪽에서 더한다. 단가 미확인 또는 미선정 시 견적 합계는 PENDING |
| 출력 | 견적서의 가산 항목(도장비 · PLUG · ADAPTOR · warranty · 방폭 …) · 올림 | ○ | NOAH 영업의 규칙 · 값이 먼저다 (DESIGN "열린 질문" 15). 지금은 견적서에서 손으로 더한다 |

**다음 차례 — 실 데이터로 완전성**
1. (했다 2026-12-13) MA04–06 모델 행(`Actuators`: 출력 플랜지 · 베이스)을 영문 카탈로그대로 넣었다 — 국문 · 영문의 플랜지가 다르던 것은 "MA04만 베이스가 둘(F25 · F30)"이라는 답으로 확인됐다(DESIGN "열린 질문" 11).
2. NOAH · 삼보 회신으로 빈 칸을 채운다(DESIGN "열린 질문" — 원본에 적을 사실만 묻는다. 고르는 관행은 묻지 않는다) → 예제의 Check가 OK로 바뀌는지 `run`으로 본다.
3. 실견적을 `tests/`의 예제로 더해 실제 선정이 Matched에 있는지 확인한다. DESIGN 9절과 `python -m pytest -m quotes`는 회귀 시험용 고정본 기준이다. 현재 마스터의 MA04–06 모델과 새 기어 자료를 반영한 검산은 `python -X utf8 -m tests.audit_master`로 실행한다. 두 결과의 대상과 조건은 [검토 보고서](reports/2026-12-19_sizing_review.md)에 적었다.
4. MS 최신 토크표를 받으면 MS 계열 행을 넣는다.
5. 견적서의 가산 항목 · 올림 규칙이 정해지면 가격 층에 넣고 양식에 칸을 더한다.

---

## 8. 처음 읽는 사람의 길
1. `README.md` — 쓰는 법(엑셀 한 파일 · 화면) · 명령줄
2. 이 지도
3. `CLAUDE.md` — 데이터 규칙(빈 칸 · N/A · 0, 값은 한 표에, 출처 열 없음, Batch 단위)
4. `python -m sizing run templates/example_batch.xlsx` — 실제로 어떻게 도는지
5. `sizing/service/session.py` — 화면과 명령줄이 부르는 창구. 머리 글에 조각 파일(`session_*.py`)의 차례와 맡은 일이 있다 — 찾는 동작의 조각을 연다
6. `sizing/domain/requirement.py` → `catalog.py` · `combination.py` → `matching.py` · `rules.py` → `configuration.py` — 판단의 핵심
7. `docs/DESIGN.md` — 정한 것 · 열린 질문
8. `tests/test_examples.py` · `test_cli.py` · `test_generality.py` — 지키는 결과
