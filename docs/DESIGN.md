# actuator-sizing — 지금 설계

> 2026-12-02 다시 짓기(P0–P5, 사용자 승인) 뒤의 설계다. 구현이 이 문서와 달라지면 이 문서를 같이 고친다.
> 작업 규칙은 루트 `CLAUDE.md`, 숲 지도는 `docs/MAP.md`, SST에서 확인한 것은 `docs/sst.md`, RQM 화면 항목은 `docs/rqm.md`다.
> 옛 설계 · 단계 기록 · 옮겨 적기 기록은 git에 있다(다시 짓기 전 상태는 태그 `v2.6`).

## 1. 무엇을 하나
- NOAH multi-turn 전동 액추에이터(MA · MS)와 삼보 기어박스(베벨 SB-V · SB-VH, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
  같은 방식으로 사이징 · 구성하고, SST Batch 양식 데이터시트를 낸다. NOAH의 다른 제품(NA · SR)은 SST가 한다.
- 화면은 SST 배치 한 화면이다(Home → Batch). 기본값은 AX2009 RQM General 탭과 같은 Batch settings다.
- "하나를 알면 열을 안다": 엔진은 제품 이름 · 상수를 모른다. 계열 · 크기 · 모델 · 기어 행을 더하면 코드 수정 없이 돈다
  (가상 제조사로 끝까지 도는 일반성 시험이 증거다).

## 2. 정한 것 (사용자 결정)
| 날짜 | 정한 것 |
|---|---|
| 2026-12-01 | 대상은 MA · MS + 삼보 기어박스뿐이다. 참조는 SST · AX2009 RQM(ISG Appendix 4) · 볼트 노트 · NOAH · 삼보 원문서다. v2.5 코드 · 표와 옛 Excel · VBA는 참조하지 않는다 |
| 2026-12-01 | 밸브 입력과 데이터시트는 SST Batch 양식이다. 화면은 NiceGUI다 |
| 2026-12-02 | SST는 구조 · 이름 · 양식과 `docs/sst.md`에서 확인한 공식까지만 따른다. 더 역설계하지 않는다 |
| 2026-12-02 | SST에 없는 판단 규칙은 업계 best practice(Inside Sales Guide)에서 근거를 찾는다. 근거가 없는 규칙의 판정은 Check(확인필요)다 |
| 2026-12-02 | Included % = 밸브 토크 · 추력에 이미 들어 있는 SF다. 요구 = max(값, 값 ÷ (1 + Included %) × (1 + Required %)) (ISG p.55) |
| 2026-12-02 | Requires gearbox Any = 직결이 통과하면 직결이 먼저, 기어 조합은 그 뒤 대안(ISG p.84). Yes = 기어 조합만, No = 직결만 |
| 2026-12-02 | 사이징 엔진은 옵션을 모른다. 순위 가격 = 액추에이터(크기 × kW) + 기어(원가 × 배율). 옵션은 Product options에서 붙는다 |
| 2026-12-02 | 원본은 엑셀 파일 셋(사이징 · Product options · 가격)이다. SQLite는 쓰지 않는다. Actuators 한 행 = 모델 = 크기 + 출력 플랜지 |
| 2026-12-02 | 원본은 상속 구조(계열 → 크기 → 모델)로 짓고, 시험으로 검증한 예제 몇 줄로 시작한다. 나머지는 사람이 채우고 쓰면서 검증한다 |
| 2026-12-02 | 출처는 행마다 `source` 한 칸 + `note`다. 문서끼리 다르면 채우는 사람이 정하고 note에 적는다 |
| 2026-12-02 | 실주문 · 실견적은 `tests/`의 예제로만 쓴다. 원본 · 코드 · 화면 · 문서에 넣지 않는다 |
| 2026-12-02 | 화면은 SST처럼 배치 한 화면, 기본값은 Batch settings 창, 원본은 별도 Data Admin이다 |
| 2026-12-02 | 라벨 · 격자 머리 · 단추 · Warnings 이름은 SST/RQM 영어다. 판정 사유 · 계산 근거 문장만 한국어다 |
| 2026-12-02 | 같은 순위 가격 안에서는 요구 작동시간에 가장 가까운 속도가 먼저다(ISG p.70: 이상 rpm = turns ÷ 요구 시간) |
| 2026-12-02 | MS 값은 NOAH 최신 MS 토크표를 받은 뒤 넣는다. 기본 선택 계열은 MA다(MS가 싸서 기본에 넣으면 작은 밸브 선정이 바뀐다) |

## 3. 데이터 — 상속 구조 (`master/`, 정의는 `sizing/master/schema.py` 한 곳)
**규칙**
- 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0. 셋을 섞지 않는다.
- 값은 한 층에 한 번 둔다(계열 → 크기 → 모델). 자식 시트에는 물려받는 열이 없다(구조 시험이 막는다).
- 자식이 다르면 `Overrides`에 예외 한 줄(sheet · key · column · value · source)을 적는다. 그래서 빈 칸은 어느 층에서든 "미확인"이다.
  Overrides는 그 시트가 물려받는 열만 덮을 수 있고, 값은 대상 열의 형으로 읽는다. 대상이 없거나 값이 비면 오류, 부모와 같으면 경고다.
- 1행 열 키, 2행 짧은 설명과 단위, 3행부터 값. 맨 끝 두 열은 `source` · `note`다. source는 경로 없이 읽히게 쓴다(예: "MA 카탈로그 2025 p.9").

**시트**
| 파일 | 시트 (층) | 한 행 | 그 층에 적는 값 |
|---|---|---|---|
| `sizing.xlsx` | ActuatorRanges | 계열 (MA) | 제조사 · 외부 이름 · turn type · 기본 선택 · 상 · Hz · 표준/옵션 전압 · 듀티 정격 · IP · 주위온도 · Ex d · max starts/h · max turns · 모듈레이팅 토크 % · stall 배수 · 표준 핸들 · 기본 제어 표기 |
| | └ ActuatorSizes | 크기 (MA01) | 무게 · 사이드/탑 핸들 비 · 지름 (없는 핸들은 N/A) |
| | &nbsp;&nbsp;├ Actuators | 모델 (MA01 F10) | 출력 플랜지 · Thrust 베이스(최대 추력 · 스템 최대/최소 · 최대 토크) · Key 베이스(보어 최대/최소 · 최대 토크) |
| | &nbsp;&nbsp;└ ActuatorSpeeds | 크기 × 상 × kW × Hz × rpm | 최대 · 정격 토크 |
| | GearboxRanges | 기어 계열 (SBWG · SB-V · SB-VH) | 제조사 · 종류(worm/bevel) · 입력(M · O · V) · IP · Ex d |
| | ├ WormGearboxes | 웜 한 종 | 비 · MA · 최대 입력/출력 · Turns to close · 최대 입력 rpm · 입력 플랜지 · 축 · 출력 플랜지 · 보어 · 무게 |
| | └ BevelGearboxes | 베벨 한 종 | 비 · MA · 최대 입력/출력 · 최대 추력 · 최대 입력 rpm · 입력 플랜지 · 축 · 출력 플랜지 · KEY 보어 · TW 스템 · 무게 |
| | Flanges · Overrides | ISO 5210 한도 · 예외 | |
| `configuration.xlsx` | Options · OptionRules · Exclusions | Product options | 쓸 수 있는 계열 · 크기 / 예외 크기 · Item name 표기 · 모듈레이팅 정격 점검 · 붙이는 규칙 · 함께 못 쓰는 옵션 |
| `prices.xlsx` | Meta · ActuatorPrices · OptionPrices · GearboxPrices · Customers | 가격 (내부) | 크기 × kW · 옵션(* · 계열 · 크기, 가장 구체적인 것) · 기어 원가 × 배율 · 고객 배수 |

- 커플링(thrust · key)과 핸들(side · top)은 짝이 정해져 있어 열 묶음이다. 기어는 클래스 하나에 시트 하나다.
- 조합(액추에이터 × 기어)과 옵션 가능 여부는 계산하고 예외만 적는다. 기어 짝은 입력 플랜지 = 모델 출력 플랜지, 입력축이 key 보어 안이면 맞다.

**지금 내용 (2026-12-02)**
- 시험이 검증하는 예제 줄(E1–E3)에 필요한 행과 고를 의미가 있게 가까운 경쟁 행뿐이다: 계열 1 · 크기 3 · 모델 3 · 속도 45 · 기어 계열 3 ·
  웜 3 · 베벨 5 · 플랜지 9 · Overrides 0 / 옵션 3 · 규칙 3 / 액추에이터 가격 10 · 옵션 가격 1 · 기어 가격 8 · 고객 1.
- `master/`와 시험 고정본 `tests/fixtures/master/`는 같은 내용으로 시작했다. 사람이 `master/`에 행을 더해도 시험은 깨지지 않는다.
- 점검: 오류 0, 경고 1(베벨 출력 플랜지 F20이 Flanges에 없다). 빈 칸(미확인): NOAH 기술 20 · 삼보 36.
- 예제의 판정이 OK가 아니라 Check인 이유는 빈 칸이다(Thrust 베이스 최대 토크, 기어 입력 플랜지 · 축, MA starts). 사람이 채우면 풀린다.
- 나머지(MA04–06 · MS · 다른 속도 · 기어 · 옵션 · 가격)는 사람이 채운다. 다시 짓기 전 값은 태그 `v2.6`에 있다.

**채우는 길**: 엑셀에 행을 더한다 → Data Admin [Reload] → 바뀐 칸 · 점검 경고 · 빈 칸을 본다 → [Load]. 바뀐 원본을 불러오기 전에는 [Match]가 막힌다.

## 4. 엔진 (`sizing/domain/`, 순수 코드)
- **나무** (`catalog.py`): ActuatorRange → ActuatorSize(계열 사양 + Overrides) → ActuatorModel · Speed, GearboxRange → WormGearbox · BevelGearbox
  (하위 클래스는 시트가 정한다). 물려받은 값은 출처(`Origin`: 층 · 행 source · Overrides)를 같이 든다 — 계산 근거에 "계열 MA — 출처"로 보인다.
- **요구** (`requirement.py`): `Requirement` = 밸브 줄(SST Batch 표 A–V) + 그 줄의 설정. 줄의 설정 = Batch settings + 줄이 덮어쓴 칸
  (`line_settings`, `LINE_INPUTS` — SST `a_*` 줄 속성). 밸브 SF · 커플링(Batch 표 열)도 같은 규칙(줄 값 ?? Batch settings)이다.
- **조합** (`combination.py`): DirectDrive(multi-turn 직결) · GearedDrive(베벨 = multi-turn, 웜 = part-turn). 확실히 안 되는 기어 조합은 평가 전에 거르고 이유별로 센다.
- **규칙** (`rules.py`): RQM Warning마다 규칙 객체 하나, `STEPS` 차례 = 판정 · 계산 근거 차례. 근거:
  | 규칙 | 근거 |
  |---|---|
  | 요구 토크 · 추력 = 값 × (1 + SF), Included % | ISG p.54–55 |
  | MAST는 stall과 비교 (stall = 모터 최대 토크 × 기어 MA × 계열 stall 배수, 비면 ISG 1.5–2배 띠로 보고 Check) | ISG p.56–57 |
  | 기어 조합 최소 작동시간 5 s | ISG p.61 |
  | 작동시간 구간 = 요구 × (1 − Tol−) … × (1 + Tol+), % of Seating, Resultant thrust | `docs/sst.md` (SST 확인) |
  | Requires gearbox Any → 직결 먼저 | ISG p.84 |
  | 같은 순위 가격 → 요구 시간에 가까운 속도 | ISG p.70 |
  | 모듈레이팅 정격 = 최대 토크 × 계열 모듈레이팅 % (비면 Check) | 계열 행 source |
- **제품 사실은 데이터다**: 모듈레이팅 % · stall 배수 · max starts/h · 기어 방폭 · 계열 외부 이름 · 기본 선택 계열 · 기본 제어 표기 ·
  옵션 Item name 표기 · 모듈레이팅 정격 점검. 빈 칸이면 조용히 기본값을 쓰지 않고 Check다. 빈 칸 경고는 그 물건의 제조사 이름을 부른다.
- **평가 · 순위**: `Evaluation`은 바뀌지 않는다(판정 · 계산 근거 · `Performance` → SST `Cb*` 이름). `Ranking` = 순위 가격 오름차순, 같으면 동순위 "=n",
  Requires gearbox가 Any이고 multi-turn이면 통과한 직결 묶음이 먼저.
- **판정**: OK · Check · Input missing(통과, 고를 수 있다) · Not evaluable · Fail(고를 수 없다). 라벨은 `Status.text` 한 곳이다.
- **구성 · 가격** (`configuration.py` · `pricing.py`): 기본 옵션 = 그 줄의 Control type 카드 + OptionRules. Item name = 크기/kW/RPM/제어 표기/옵션/기어.
  `PriceBook.cost(Bom)` 한 곳이 원가 줄(액추에이터 → 옵션 → 기어)을 내고, 견적 = 원가 × 고객 배수(원 단위) × 수량이다.

## 5. 서비스 (`sizing/service/`) — 화면과 명령줄이 부르는 한 곳
- `SizingSession` = 배치 하나. 원본(`MasterData`) · 엔진 · 구성 · 가격 · 폼(`forms.py`) · 격자 내용(`views.py`)에 일을 넘긴다.
- 줄: `add_line` · `delete_lines` · `update_line`(밸브 값, 숫자 칸은 숫자만) · `set_input`(줄 입력, Batch settings와 같으면 덮어쓰지 않는다,
  원본에 없는 계열 · 옵션 이름은 받지 않는다) · `edit_cell`(격자 칸 → 둘 중 하나) · `reset(line_ids)`.
- `match(line_ids)`: 고른 줄을(없으면 모든 줄을) 사이징한다. 계산하는 사이 무엇이든 바뀌면 섞인 결과를 들여놓지 않는다(세대).
  줄을 고치면 그 줄의 결과만, Batch settings · 원본이 바뀌면 모든 줄의 결과를 지운다(Not sized). `match_blocked`: 원본을 불러오기 전 ·
  Batch 파일 오류가 있으면 막는다.
- `select(line, label)`: 그 줄의 Matched에 있는 대안만 고른다(1순위가 아니면 Alt.). 다시 Match해 고른 대안이 없어지면 1순위로 돌리고 알린다.
- 격자 · 패널: `grid_columns(view)` · `batch_rows()` · `line_detail(line)`(Matched · Product options · 성능 패널 넷 · Warnings · 계산 근거 · Item & price).
- 프로젝트(배치) 파일 JSON v2(`%LOCALAPPDATA%\actuator-sizing\projects`): 바뀔 때마다 저장한다(내용이 같으면 쓰지 않는다, Windows가
  잠깐 잡으면 바꿔치기를 다시 한다). v1 파일의 줄 Requires gearbox는 열 때 줄 입력으로 옮긴다.

## 6. 화면 (`app/`, NiceGUI) — SST 배치 화면 구조(`docs/sst.md` "화면 구조")
- `layout.py`: 앱바 가운데 "Sizing & Selection", 오른쪽 Data 칩(✓ · ⚠ → Data Admin), 경로 "Home / Batch".
- `home.py`: 배치 목록(Batch · Batch reference number · Customer · Lines · Last modified) · New batch · Open.
- `batch.py`: 배치 머리(Batch reference number · Assignee · Customer · Units) → [Batch settings] [Import Excel] [Datasheet] → 열 보기 여섯
  (Valve · Actuator · Actuator options · Safety factor · Sizing data · Result details) · [Columns] · [+ Line] [Delete] [Reset] [Match] →
  Batch 격자(겹친 머리, 결과 열 회색, 덮어쓴 칸 굵게, 칸을 두 번 눌러 고친다) → 고른 줄의 Matched · Product options(Actuator handwheel ·
  Coupling · Power supply · 옵션) · Output / Coupling / Actuator / Gearbox performance, 그리고 우리가 더한 Warnings · Calculation · Item & price.
- `settings_dialog.py`: Batch settings(RQM General + 안전율 표 + 단위 + 머리말). `admin.py`: Data Admin(원본 셋의 시트 · 지난번과 달라진 행 ·
  점검 경고 · 채울 빈 칸, [Reload] [Load]).
- 화면은 `sizing.service`만 부르고 계산 · 바꾸기를 하지 않는다. 열 보기마다 어느 열을 보이는지는 HAR에 없어 우리가 정했다(`views.GRID_COLUMNS`).
- 값은 안쪽 단위(N·m · kN · mm · kg)로 보인다. 데이터시트만 Batch settings 단위로 쓴다.

## 7. 출력 (`sizing/output/`)
- 데이터시트 = SST Batch 표(시트 `Table`, A–BC 55열: Input A–V + Output W–BC) + 내부 시트 `Item & price`(Line ID · Status · Matching result ·
  Item name · Options · Cost · Missing prices · Multiplier · Price · Quantity · Amount · Problems, 맨 위에 고객에게 보내지 않는다고 적는다).
- 내용 객체(`content.py`)와 엑셀 렌더러(`datasheet.py`)를 나눈다.

## 8. 검증
- `python -m pytest` — 모두 통과해야 한다.
- 예제 시험(`tests/test_examples.py`): 실주문 세 줄을 엔진의 세 길에서 하나씩 — 직결 multi-turn · 웜 part-turn · 베벨 multi-turn — 고른다.
  엔진 1순위 = NOAH 선정, 정격 토크 · 작동시간 · % of Seating · 순위 가격이 식대로다. E4는 Product options(Item name · 원가 · × 고객 배수 ·
  모듈레이팅 정격 점검). 세 줄을 한 배치에 넣고 줄 입력으로 조건을 덮어써도 같은 결과다.
- 일반성 시험(`tests/test_generality.py`): 가상 계열 · 웜 · 베벨이 코드 수정 없이 사이징 · 순위 · 구성 · 데이터시트까지 돈다. Overrides 한 줄이 판정을 바꾼다.
- 규칙 시험(`tests/test_domain.py`, 빌더 `tests/builders.py`) · 원본 시험(스키마 · 읽기 · 점검 · 왕복) · 서비스 · 화면(user_simulation) 시험.
- 구조 시험(`tests/test_structure.py`): 층 규칙, tests/ 밖에 속어 · 실주문 이름 · 견적 번호가 없다, 물려받는 열이 자식 시트에 없다.
- 화면 확인: 내장 미리보기 `actuator-sizing-demo`(8511, 앱 홈 `output/preview-home`)로 실제 배치를 건드리지 않고 연다.

## 9. 열린 질문 — 사람이 채울 것 · 물을 것
1. (NOAH 기술) Thrust 베이스 표의 "최대 토크"가 베이스 한도인가, 액추에이터 최대 토크인가. 지금 예제 행은 빈 칸이다(Check).
2. (삼보) 기어 입력 플랜지 · 입력축 — MA와의 짝(어댑터 · 플레이트 예외 포함). 지금 빈 칸이라 모든 기어 조합이 Check다.
3. (NOAH 기술) MA max starts/h(ON-OFF · MODULATING이 다른가) · stall 배수(ISG는 IQ · CKc 1.5배, 비지능형 2배) · 무게 · 핸들 지름.
4. (NOAH 기술) MODULATING 정격에 카탈로그의 최대 토크 % 규칙을 쓰는가.
5. (NOAH 기술) "직결이 되면 직결"이 NOAH 관행과 같은가 — 직결이 큰 크기로 올라가 값이 크게 뛰면 기어를 먼저 보는가.
6. (NOAH 기술) 여유가 작을 때 한 단계 큰 모터를 고르는 규칙, 베이스 추력 한도를 조금 넘는 조합을 받아 주는 범위가 있는가.
7. (NOAH 영업) 가격 BACK DATA가 원가인가 판매가인가. EXP · HV600 등 가격이 없는 옵션(그 옵션이 붙는 줄은 원가 · 견적이 미확인이다).
8. (삼보) 베벨 출력 플랜지 F20의 한도(Flanges 행이 없다), 최대 출력에 들어 있는 안전율, M · O · V 입력의 무게 · IP · 방폭.
9. (NOAH 기술) MS 최신 토크표(MS01–04 × 상 × kW × 50/60 Hz → 최대 · 정격 토크, BLDC 포함)와 베이스 · 핸들 · 무게 · 가격.
10. (SST) 열 보기마다 보이는 열, 묶음 아래 열의 머리 글, 드롭다운 목록 전체 — HAR에 없었다(`docs/sst.md` 확인필요).
