> 이 문서는 2026-11-24 볼트 세션에서 사용자와 함께 확정한 설계 계획 원문이다. 구현이 계획과 달라지면 이 문서를 같이 고친다.

# NOAH 전동 액추에이터 사이징 도구 — Python 재작성 계획 (검토 반영판)

`<NOAH>` = `C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION`, `<볼트>` = `C:\rotork-work`

## Context

밸브 요구조건을 넣으면 NOAH 전동 액추에이터를 고르고, 선정이 맞는지 검증하고, 국내 견적서(xlsx·PDF)를 만드는 도구다. 대상은 part-turn NA·SA·SR, multi-turn MA·MS + 삼보 기어박스다.

기존 Excel·VBA v3.0(`<NOAH>\actuatorSizing\`, GitHub `JeongTaekBang/actuator-sizing`)은 이대로 쓸 수 없다.
- 가격이 가짜다.
- part-turn 밸브에 NA·SA + 기어박스를 붙이는 물리 오류가 있다(`modSizing.bas:486`).
- 기어박스 종류를 구분하지 않고, 플랜지 값은 지어낸 것이다.
- MA 데이터 일부가 빠졌다.
- 입력·사양·가격·판단이 엑셀 하나에 섞여 있다.

**사용자와 정한 것**
- Python으로 새로 짠다. 기존 repo를 쓰고 VBA는 `legacy/`로 옮긴다. 기어박스는 삼보다.
- 국내 공식 견적(KRW, 국문). 양식은 `<NOAH>\Archived\3PST\노아 견적서 양식\견적서 양식-2.xlsm`이고 발행 명의는 Rotork Controls Korea다.
- 단가: ICO 원가, 과거 판매가, ICO × 고객별 배수(기본 1.25) 제안가를 보여 주고, 최종 단가는 사용자가 정한다.
- 화면은 브라우저(Streamlit 로컬 웹앱)다. 당분간 혼자 쓴다.
- 이번 범위의 출력은 견적서뿐이다. 데이터시트(엑셀 양식)는 나중에 한다.
- 데이터 입력, 모델 정보 테이블, 가격 테이블을 확실히 나누고 객체지향으로 설계한다. 사이징 근거는 볼트 문서에 둔다.
- 카탈로그로 확보되는 값은 채우고, 확인되지 않는 값은 표만 만들어 비워 둔다.
- 다른 부서와 협업해 채울 칸은 색으로 표시한다.
- 입력 칸은 견적서 양식-2를 따른다.
- 사이징이 맞았는지 검증까지 한다.

## 작업 위치 — 구현은 actuatorSizing 폴더에서 연 별도 세션에서 한다

- 볼트 `CLAUDE.md` 8·10절은 NOAH ACTUATION 폴더를 고치지 말라고 한다.
- 별도 세션을 열려 했으나 자동 권한 점검에 막혔다. 사용자가 2026-11-24에 "이 세션에서 진행"을 골랐다. 그래서 **actuatorSizing 폴더에 한해** 쓰기를 허락받고 볼트 세션에서 구현한다.
- 이 폴더 밖(볼트, NOAH ACTUATION의 다른 폴더, DB, 카탈로그)은 계속 읽기만 한다.
- 이 저장소의 작업 규칙은 루트 `CLAUDE.md`에 있다.
- 볼트 노트 갱신 제안(도구 경로, 새로 알게 된 NOAH 관행)은 볼트 저장 규칙대로 한다.

## 설계 원칙

볼트의 객체 모델(`<볼트>\CLAUDE.md` 2절)을 코드로 옮긴다. 단, **행동이 다른 곳에만 클래스를 둔다.** 차이가 데이터뿐이면 표의 행으로 처리한다.

| 볼트 원칙 | 코드 |
|---|---|
| 추상화: 점검표 = 인터페이스 | 볼트 `Templates/T-제품.md`의 사양 점검표 20행(구분·항목)을 `ChecklistRow` 라벨로 쓴다. 요구와 판정 결과가 같은 행 이름을 쓰므로 `사양 검토.md`·`spec-analysis`와 같은 말로 결과가 나온다 |
| 상속 | `Actuator` → `PartTurnActuator` / `MultiTurnActuator`. 계열 클래스는 규칙이 다른 NA·SA·SR에만 둔다. MA·MS는 차이가 표의 키(kW, 상, rpm)뿐이라 클래스를 따로 두지 않는다 |
| 다형성 | `Drive` 인터페이스를 `DirectDrive`와 `GearedDrive`가 다르게 구현한다. 기어박스는 `WormGearbox`(입력 회전 = 기어비 ÷ 4)와 `MultiTurnGearbox`(turns × 기어비, 추력 정격) |
| 캡슐화 | 단위 변환은 값 객체 안에 두고, 파일 형식은 저장소 어댑터 안에만 둔다 |
| 신뢰도 | 카탈로그 값만 채우고 칸 단위로 출처를 남긴다. 빈 칸이나 확인필요 근거로 낸 판정은 "충족"으로 쓰지 않는다 |

## 층 분리

| 층 | 무엇 | 위치 | 언제 바뀌나 |
|---|---|---|---|
| ① 입력 | 밸브 데이터 엑셀(Part-turn·Multi-turn 시트, 가져오기만 한다) + 앱 프로젝트 파일(JSON: 일반 설정·줄 편집·고른 모델·최종 단가) | 엑셀은 사용자가 둔 곳(빈 양식 `templates/valve_input.xlsx`), 프로젝트는 `%LOCALAPPDATA%\actuator-sizing\projects\` | 건마다 |
| ② 모델 정보 테이블 | NOAH·삼보 제품 사양. 고객·가격과 무관 | `data/catalog/*.csv` | 카탈로그가 바뀌거나 회신으로 빈 칸이 찰 때 |
| ③ 가격 테이블 | ICO 스냅샷, 보충 단가, 고객 배수. 과거가는 DB 읽기 | `data/pricing/` | 가격표 개정, 회신, 고객 조건이 바뀔 때 |
| ④ 판단 | 사이징 공식, 점검, 순위, 검증 | `sizing/domain/`, `sizing/engine.py` | 규칙이나 볼트 근거가 바뀔 때 |
| ⑤ 출력 | 결과 워크북(새 파일), 산출 근거, (다음) 데이터시트·견적서 | `sizing/output/`, `templates/` | 양식이 바뀔 때 |
| ⑥ 화면 | Streamlit | `app/` | 쓰는 방식이 바뀔 때 |

- 화면과 명령줄은 `SizingSession` 하나만 부른다. 판단·가격 계산을 화면 코드에 넣지 않는다.
- PDF만 Excel COM을 쓰는 별도 프로세스(`quote.py`)로 부른다.
- 테스트로 지킨다: `sizing/domain`은 openpyxl·xlwings·sqlite3·pandas를 import하지 않는다.

## 객체 모델 (약 12개 모듈)

```
sizing/domain/quantity.py   Torque(nm) · Thrust(kn) · Duration(s)
                            kgf 환산은 NOAH 양식과 같은 9.8을 쓴다(양식-2 Z열 55.10 = 540 ÷ 9.8)
sizing/domain/status.py     Status 한 곳에 정의: 이름 · 순서 · 아이콘 (아래 "판정 상태")
sizing/domain/project.py    Project(고객·ATTN·제목·견적번호, policy, 공통 사양, tags) · ValveTag(tag, qty, valve, req, decision)
                            Valve(kind, motion, size, class, flange, stem(형태, 크기), lift·pitch·start 또는 turns)
                            Requirement(torque·thrust 원값, op_time 표기, duty, power, ip, ex, ambient, control, fail_action,
                                        mast(선택), 그 밖 점검표 행은 텍스트)
                            SizingPolicy(sf, torque_margin, setting_step, op_time_margin, min_design_kgm,
                                         shortfall_tol) — 아래 "사이징 상수"
sizing/domain/actuator.py   Actuator(abstract: code, family, flanges, weight, provenance)
                             ├ PartTurnActuator(torque, op_time(hz), stem_max key·square)
                             │   ├ NA  modulating은 최대 토크의 50%로 본다(확인필요), V1·V2 방폭 차이
                             │   ├ SA  방폭은 X 모델, SCP는 L 모델, 24V AC·DC 겸용, 1상만
                             │   └ SR  F/C·F/O가 없으면 Clarification
                             └ MultiTurnActuator(kw, phase, hz, rpm, max_torque, rated_torque, max_thrust, stem_bore_max)
sizing/domain/gearbox.py    WormGearbox (삼보 SBWG: 기어비 · MA · 최대 입력 · 최대 출력 · Turns to close · 스템 보어 · 플랜지).
                            MultiTurnGearbox(베벨: turns × 기어비, 추력 정격)는 4단계
sizing/domain/drive.py      Drive(abstract): capacity · operating_time · output_flanges · stem_limit · max_thrust · parts
                             ├ DirectDrive
                             └ GearedDrive(MultiTurnActuator, WormGearbox) — MA + 웜기어를 part-turn 밸브에 쓴다.
                               출력 = min(액추에이터 최대 토크 × (MODULATING 0.5), 기어 최대 입력) × MA, 기어 최대 출력 이하
                               (무엇이 묶는지 binding에 적는다). 작동시간 = Turns to close × 회전각/90 ÷ rpm × 60.
                               플랜지·스템 한도 = 기어 출력. 점검과 엔진 거르기가 같은 식(geared_numbers)을 쓴다
sizing/domain/checks.py     선정에 영향을 주는 9개 점검: Motion · TorqueThrust · OpTime · Mounting · Gearbox(기어 조합만) ·
                            Power · Enclosure(IP·방폭·주위온도) · Control(Duty·제어 옵션) · FailSafe.
                            나머지 점검표 행(결선·도장·문서·상업)은 사이징과 무관해 판정하지 않는다
sizing/domain/ranking.py    RankingPolicy — 이름 붙은 순위 값(components)과 그 키 (아래)
sizing/domain/trace.py      TraceVar(입력·설정·모델 값, 단위, 출처, 표시) · TraceLine(단계 열쇠, 변수, 식, 결과)
sizing/domain/verifier.py   SizingVerifier — 하드 제약만 엔진과 다른 코드로 다시 계산한다. 직결 5개(토크·추력·작동시간·
                            플랜지·스템), 기어 조합 7개(+ 기어 입력 한도·설정 출력). 견적에 적힌 설정 %도 받는다
sizing/domain/pricing.py    CostBreakdown(본품 + 옵션 + 기어박스) · CustomerTerms · PastSale · SalesHistory · PriceProposal ·
                            PriceSummary (PriceBook은 actuator.py에 있다)
sizing/engine.py            SizingEngine.select(tag, project) → Selection(best, alternatives, rejected, not_evaluable, screened).
                            후보 = 고른 Part-turn 계열(NA·SA 직결, MA + 웜기어). 기어 조합은 확실히 안 되는 것만 평가 전에
                            거르고 이유별로 센다. 거른 조합도 이름으로 고를 수 있다(drive_for_label)
sizing/project_parse.py     일반 설정 + 밸브 줄 기록 + 결정 → Project (순수, 줄마다 오류·확인)
sizing/repository.py        CatalogRepository · PriceRepository · ValveWorkbook(밸브 엑셀 읽기만) · ProjectStore(프로젝트 JSON)
                            · HistoryRepository
sizing/service.py           SizingSession: new_project · import_excel · open_project · set_settings · apply_line_edits · run ·
                            detail · choose · set_price · export_results_bytes
sizing/output/              content.py(시트·화면이 같이 쓰는 내용) · explain.py(산출 근거: 용어집 VARS·STEPS + build_explanation)
                            · result_sheets.py(openpyxl) · catalog_status.py(빈 칸 상태)
                            · (다음) 데이터시트 · quotation.py(QuotationContent + xlwings 렌더러) · excel_com.py
```

**판정 상태 (`status.py` 한 곳)**

| 상태 | 아이콘 | 뜻 |
|---|---|---|
| 충족 | ✅ | 모든 근거가 확인된 값으로 통과 |
| 확인필요 | ⚠ | 통과했지만 근거에 빈 칸이나 확인필요 규칙이 있다 |
| Clarification | ❓ | 입력(요구)이 빠져 판정할 수 없다 |
| Deviation | △ | 요구를 다 맞추지 못하지만 예외로 낼 수 있다 |
| 불가 | ❌ | 물리적·상업적으로 안 된다 |
| 평가 불가 | ⬜ | 계산에 꼭 필요한 모델 값이 비었다 |

- 최적안의 순서: 충족 > 확인필요 > Clarification > Deviation. 불가·평가 불가는 최적안이 될 수 없다.
- 견적서는 불가가 하나라도 있으면 만들지 않는다.
- ⚠·❓·△가 있으면 목록을 보여 준다. 화면에서는 "확인하고 진행" 체크, 명령줄에서는 `--accept-unverified`를 거쳐야 만든다.

**빈 칸과 해당 없음**
- 계산 필수 값(토크, rpm, 기어비, MA, rising stem의 최대 추력)이 비면 → 평가 불가. 어느 표, 키, 열이 비었는지 적는다.
- 점검용 값이 비면 → 확인필요.
- `N/A`(해당 없음, 불가)와 빈 칸(미확인)과 0은 다른 상태다.

**순위 (`RankingPolicy`) — 가설로 시작해 벤치마크로 맞춘다**
- 판정 수준이 언제나 먼저다(충족 > 확인필요 > Clarification > Deviation). 판정은 순위용 상태(`rank_status`)를 쓴다. part-turn 스템 Deviation은 순위에 쓰지 않는다. 스템 때문에 액추에이터를 키우지 않기 때문이다(bracket·coupling은 조립 쪽 scope, 볼트 견적.md).
- 그다음 직결이 기어 조합보다 먼저다.
- part-turn 직결: ICO 원가가 낮은 쪽 → 토크가 작은 쪽 → 필요 없는 기능(PCU·SCP·방폭형)이 적은 쪽.
- part-turn 기어 조합(MA + 웜기어): 필요 없는 기능 → 기어 최대 출력이 작은 쪽 → 작은 모델 → 작은 kW → 느린 rpm → 긴 작동시간 → 이름. 볼트 `기어박스.md`의 순서(밸브 토크로 기어 크기 → 입력 토크로 액추에이터 → 작동시간으로 rpm)를 따른다. 같은 크기의 기본형(M)과 -1SM은 최대 출력이 같아 액추에이터·rpm이 가른다. 에스제이브이 15대로 고정한 가설이다(`tests/test_sjv.py`).
- multi-turn: 필요 없는 기능 → 작은 모델 → 작은 kW → 느린 rpm. "느린 rpm"은 작동시간 여유를 둔 허용 구간 안에서 고른다.
- 순위 값은 이름을 붙여 내놓는다(`components`). 화면의 "왜 이 모델인가"가 1·2순위가 처음 갈린 값을 같은 이름으로 읽는다.
- NOAH는 같은 MA01 0.2 kW에서도 43 rpm(26개)과 24.5 rpm(11개)을 나눠 골랐다. 72개 태그로 맞춰 보니 "작동시간 ≤ 상한 × 0.9 가운데 가장 느린 것"이었다. 작동시간 ÷ 상한은 NOAH가 고른 rpm에서 최대 87.9%(행 57–62)였다. 같은 모델·kW에서 토크가 맞는 더 느린 rpm(NOAH가 버린 쪽)에서는 최소 92.6%였다(2026-11-30 재계산).
- MA·MS·기어박스 ICO는 비어 있어 가격만으로 순위를 정할 수 없다. ICO의 MA03 행(0원, 비고 Temporary)은 가격으로 보지 않는다.

## 사이징 상수 (`SizingPolicy`)

- **기본값은 "미지정"이다.** 전동 가이드 p.55는 SF를 지정될 때만 더하라고 하고, 볼트 `토크.md`도 SF 이중 적용을 경고한다.
- 화면 탭 1 일반 설정의 사이징 상수 표(Part-turn·Multi-turn 줄)에서 직접 넣거나 프리셋을 고른다. 명령줄은 `--settings 설정.json`이다. 옛 워크북의 Project 시트는 가져올 때 처음 값으로만 읽는다:
  - **NOAH MOV 관행** (multi-turn): SF 1.5, 토크 마진 10%(÷0.9), 출력 설정 토크 5% 단위 올림, 작동시간 여유 10%('< N'을 N × 0.9로 본다), 설계 토크 최소 2 kg·m. 뒤의 둘은 1단계에서 72개 태그로 새로 찾았다. 14줄이 2 kg·m로 손 덮어쓰기였다.
- 규칙:
  - 선정 조건: `최대 토크 ≥ 요구 토크 × SF ÷ (1 − 마진)`.
  - 추력은 `요구 추력 × SF ≤ 최대 추력`이고 마진은 넣지 않는다. 양식-2에는 Thrust ×1.5 열만 있고 마진 열이 없기 때문이다. 확인필요로 시작한다.
- **부족 허용오차** (`shortfall_tol`, 2026-11-30 사용자 결정):
  - 기본은 0%(엄격)다. 일반 설정의 Multi-turn·Part-turn `부족 허용오차 (%)` 칸으로 건마다 켠다. 범위는 0~5%다.
  - 켜면 출력이 기준보다 그 비율 안으로 모자라거나 추력이 그만큼 넘쳐도 불가가 아니라 확인필요가 된다. 독립 검증기도 같은 값을 쓴다.
  - 근거: NOAH는 1% 안쪽 부족을 받아 준 적이 있다(볼트 Flomatic 견적: NA028 실제 SF 1.29, NA350 1.298을 SF 1.3으로). 같은 NOAH가 MOV에서는 0.08% 부족한 MA02 0.75 kW를 버리고 1.5 kW를 골랐다(행 14). 그래서 기본값으로 켜지 않는다.
  - 불가 사유에는 몇 % 모자란지를 적는다. 맞는 모델이 없으면 가장 가까운 후보도 적는다. 허용오차를 켤지 사람이 정하게 하기 위해서다.
- 출력 설정 토크 %는 MA·MS 토크 스위치가 있는 조합(multi-turn 직결, MA + 웜기어)에 계산한다. 눈금은 액추에이터 카탈로그 최대 토크다. MODULATING이어도 50%로 줄인 토크를 눈금으로 쓰지 않는다(2026-12-01에 고쳤다 — 전에는 MODULATING MA 직결의 설정 %가 두 배로 나왔다).
  - multi-turn: `올림(요구 × SF ÷ 최대 토크, 단위)`. 기어 조합: `올림(밸브 토크 × SF ÷ MA ÷ 최대 토크, 단위)`. 토크 마진은 선정 조건에만 넣고 설정에는 넣지 않는다(양식-2 71/72, SJV 원 견적과 같다).
  - 단위가 비면 올림 없이 계산하고 그렇게 적는다.
- 근거: 양식-2 72개 태그 재계산(2026-11-24).
  - 72개 모두 선정 조건을 만족한다.
  - 설정 %는 `올림(요구 × SF ÷ 최대 토크, 5%)`과 71개가 맞는다.
  - 예외 1건은 MA02 1.5 kW 19 rpm으로, 65.06%를 65%로 적었다. 0.1%p 안쪽을 내림한 것으로 보이지만 추정이다. 벤치마크에서 허용오차로 다루고 NOAH에 확인한다.
- part-turn 프리셋은 NOAH 관행을 확인하기 전까지 두지 않는다. SJV 견적의 'Torque X1'·'10% 토크 마진'은 '직접 입력'(SF 1.0, 마진 10%, 단위 5%)으로 넣었다.
- MAST(선택 입력)가 있으면 상한도 본다: 설정 토크·기어 출력 ≤ MAST (전동 가이드 p.56–57).
- 이 관행은 볼트에 없는 새 사실이라 1단계를 마칠 때 볼트 저장을 제안한다.

## 데이터 입력 — 밸브 데이터 엑셀 + 프로젝트 파일 (2026-12-01 사용자 결정)

- **밸브 데이터 엑셀** (가져오기만 한다. 도구는 이 엑셀에 다시 쓰지 않는다). 빈 양식은 `templates/valve_input.xlsx`(`tools/make_input_template.py`, 열 정의는 `sizing/workbook_schema.py`).
  - **시트가 분류한다**: `Part-turn`·`Multi-turn`. Type이 시트와 어긋나면 확인 메시지만 남기고 그 시트대로 계산한다.
  - 빈 양식 열 (필수 = Tag No + 토크)
    - Part-turn: Tag No · Q'ty · Type · Size (DN) · Torque (N.m) · Required Operating time (sec) · MODE · Fail Action · Valve Flange (ISO 5211) · Stem Type · Stem Size (mm) · Remark
    - Multi-turn: Tag No · Q'ty · Type · Size (DN) · Torque (kg.m) · Thrust (kgf) · Lift (mm) · Stem Dia (mm) · PITCH (mm) · Start · Rising/Rotating · Required Operating time (sec) · MODE · Valve Flange (ISO 5210) · Remark. 양식-2 Quotation 시트 11~12행의 이름·단위를 따른다.
  - 그 밖의 열은 머리글이 있으면 읽는다: Ser. No., Class, Pattern, Diff. Press., Temp, Threads, Turns, Angle, MAST, PT Torque (kg.m), **구성 열**(줄마다 일반 설정과 다른 전원·방폭·IP·제어 옵션·Fail Action — AX Actuator details).
  - 옛 프로젝트 워크북(Project 시트가 있는 것, fixture `ma72_project.xlsx`)은 가져올 때 Project 시트 값을 일반 설정의 처음 값으로 읽는다.
- **프로젝트 파일** (`%LOCALAPPDATA%\actuator-sizing\projects\*.json`, 형식 이름 `actuator-sizing project`, 버전 1)
  - 일반 설정, 밸브 줄(가져온 값 + 화면에서 고친 값), 줄마다 고른 모델·최종 단가, 가져온 엑셀 이름·sha256.
  - 바뀔 때마다 자동 저장한다(같은 폴더 임시 파일 → 바꿔치기). OneDrive 밖이라 동기화 잠금을 피한다. 화면에서 열기·올리기·내려받기를 한다.
  - 결과는 저장하지 않고 열 때 다시 돈다(같은 입력 → 같은 결과).
  - 환경 변수 `ACTUATOR_SIZING_HOME`이 앱 폴더를 바꾼다(시험).
- **일반 설정** (AX General 탭 자리): 견적 머리말(고객·ATTN·제목·견적번호), 새 줄 기본값(전원·주파수·IP·방폭·주위온도), Part-turn 계열(NA 직결 · SA 직결 · MA + 웜기어(삼보 SBWG) — 기본 NA·SA), Multi-turn 계열(MA 직결), 사이징 상수 표(위 "사이징 상수").
- **결과 워크북** (도구가 새 파일로 쓴다): `선정`·`검증`(산출 근거)·`대안`·`빈 칸`·`가격`. 화면 [결과 워크북 받기], 명령줄 `size.py … --out`.
  - ICO와 배수가 들어가므로 "내부용 — 고객 송부 금지"를 적는다. 파일이 엑셀에 열려 있으면 덮어쓰지 않고 알린다.
- 2026-11-24 계획의 "프로젝트 워크북 하나(입력 시트 + 결정 열 + 결과 시트)"와 2단계의 "사본에서 작업 · [원래 파일에 저장]"은 이 구조로 바뀌었다(아래 "2.5단계에서 계획과 달라진 점").

## 모델 정보 테이블 (② `data/catalog/`)

**읽기·쓰기 규칙**
- CSV, UTF-8 BOM. 읽을 때는 `dtype=str, keep_default_na=False, na_values=[""]`로 읽고 `_schema.csv`로 형을 바꾼다. 이렇게 해야 `NA`(NOAH NA 계열 코드)와 `N/A`가 빈 칸이 되지 않는다.
- UTF-8이 아니면(한국어 엑셀의 "CSV" 저장은 CP949) 읽지 않고 오류를 낸다.
- 값은 원래 단위(N·m, kN, mm)로 저장한다. 기어비는 숫자로 적는다.
- `_schema.csv`: 표, 열, 설명, 자료형·단위·허용값, 용도(계산 필수 / 점검 / 견적서 표시), 제공 부서.
- **출처는 칸 단위다.** 열 묶음마다 `*_source` 열을 둔다(예: MA의 `torque_source`는 Rev G, `mech_source`는 GECK p.7).
- 문서끼리 값이 다르면 `conflicts.csv`(표, 키, 열, 값·출처 둘, 결정할 부서)에 적는다.
- 모델 코드 표기가 섞여 있으므로(MA02·MA002·MA03, SA009·SA009S·SA09) `aliases.csv`로 대표 코드에 맞춘다.
- 카탈로그·제조사 문서 값만 채운다. 주문 실적에서 얻은 단서는 `note`에만 적는다.
- 값 고치기는 색칠 워크북을 채워 `gaps.py --import`로 합치는 길 하나다(5단계). 그 전까지는 개발 중에 CSV를 직접 고친다.

**표**

| 표 | 한 행 | 채울 출처 | 만들 단계 |
|---|---|---|---|
| `actuator_na`, `actuator_sa` | 판매 모델 코드(ICO 키) | NOAH 브로셔(볼트 노트가 인용한 rotork.com PUB), GECK 종합 카탈로그(`<NOAH>\Archived\3PST\야탑 미팅-20251216\111\참고\GECK-Ver.A_종합 카탈로그 (국).pdf`) | 1 |
| `actuator_ma` | 모델 × kW × 상 × Hz × rpm | Rev G 토크표(`…\111\24.08.19_MA Series 토크상향 테이블(제출용).xlsx`), GECK p.7(플랜지·추력·스템 보어) | 1 |
| `actuator_sr`, `actuator_ms` | 위와 같은 형태 | 브로셔, GECK p.11(MS01). MS02 이상은 행만 둔다 | 4 |
| `electrical` | 모델 × 전원 | 브로셔 사양표, 정격전류. 기동전류·역률은 빈 칸 | 1(NA·SA), 4 |
| `options` | 모델 × 옵션(Y / N / FREE) | ICO의 N/A·FREE, 볼트 제약 | 1 |
| `flanges` | ISO 5211·5210 코드 | 볼트 `ISO 5211.md`, `ISO 5210.md` | 1 |
| `gearbox_worm`, `gearbox_multiturn` | 모델 × 형식 | `삼보산업 카다로그 2020.pdf`(스캔본). p.20 M·O·V 선정표에 입력 플랜지 종류와 입력축 최대 보어가 있다. 성능표는 해당 절에서 찾는다. 기존 `Sambo_Gearbox_Specifications.md`와 대조한다. **주문 실적이 있는 크기(SBWG-00~07·35·55 등)만 옮긴다** | 4 |

**스캔본·깨진 PDF 옮겨 적기**
- pymupdf(env `rotork-work`)로 쪽 이미지를 만들어 읽는다.
- 서브에이전트가 따로 한 번 더 옮겨 적고 두 결과를 비교한다. 다른 칸은 이미지로 정한다.
- 원본 PDF는 읽기만 한다.

**협업 표시 — 빈 칸을 제공 부서 색으로**

| 상태 | 색 |
|---|---|
| 채움(출처 있음) | 흰색 |
| NOAH 기술 요청 (토크·추력·플랜지·전기) | 노랑 |
| NOAH 영업 요청 (ICO, 판매 가능 여부) | 주황 |
| 삼보 요청 (기어박스 사양) | 하늘 |
| RCK 내부 (고객 배수 등) | 회색 |
| 출처 충돌 (`conflicts.csv`) | 빨강 |
| 계산 필수 빈 칸 | 굵은 테두리 |

- 색은 `sizing/palette.py` 한 곳에 정의한다.
- `gaps.py`가 색칠된 모델 정보 워크북을 만든다. 표마다 시트, 범례 시트, 부서별 요청 시트가 들어간다. 요청 시트는 상대 부서에 그대로 보낼 수 있다.
- 같은 색이 화면의 모델 테이블 탭에도 나온다.
- 사이징 결과의 ⚠ 메시지에는 부서를 붙인다. 예: "NOAH 기술 확인 필요: MA02 최대 추력".

## 가격 테이블 (③ `data/pricing/`)

- **ICO 스냅샷** (계획보다 앞당겨 1단계에 넣었다. part-turn 순위가 "조건을 맞춘 후보 가운데 ICO 원가가 낮은 쪽"을 쓰기 때문이다)
  - `tools/import_ico_prices.py`가 `<NOAH>\NOAH_SO_PO_DN.xlsx` ICO 시트를 `ico_2026.csv`로 뽑는다. 원본 그대로 옮기고, 해석(모델 기본가 0원 = 미확인 등)은 `sizing/domain/pricing.py`에서 한다.
  - 원본 경로, sha256, 가져온 날, 유효기간을 메타 파일에 남긴다.
  - 견적에는 쓴 가격표 버전을 기록한다. 2027 가격표가 나와도 옛 견적을 다시 만들 수 있다.
- `ico_supplement.csv`: MA·MS·기어박스의 키만 두고 가격은 비워 둔다(NOAH 영업 요청).
  - MA는 모델 × kW 22행(`MA01 0.2kW`, 2026-11-30 사용자 결정), MS는 모델 행(MS01·MS02, MS 표는 4단계), 기어박스는 po_domestic 주문 실적의 삼보 표기 그대로 18행.
  - `tools/make_ico_supplement.py`가 키를 만든다. 채운 행은 그대로 두고 없는 키만 더한다.
  - 가격 빈 칸은 빈 칸 보고서의 "NOAH 영업 요청" 시트에 들어간다. 회신이 오면 `price_krw`·`source`를 채운다.
- `customer_terms.csv`: 고객별 배수. 기본(`*` 행) 1.25. 1.25는 이 파일에만 둔다(코드에 두지 않는다, 시험이 막는다). 회사명은 (주)·주식회사·㈜·공백을 빼고 맞춘다.
- 제안가 = ICO 원가 × 배수를 소수점 첫째 자리에서 반올림한 원 단위다(.5는 올림, 2026-11-30 사용자 결정). 최종 단가는 사용자가 정한다.
- 과거 판매가: `noah_data.db` so_domestic을 읽기 전용으로 연다.
  - 부를 때마다 열고, 한 번에 읽고, 바로 닫는다. 연결을 오래 잡으면 OneDrive가 충돌된 사본을 만든다(noahAutomation `dashboard.py`).
  - KRW·Product Sales만 읽고 Cancelled·Hold(noahAutomation과 같다)와 스페어·서비스 제품군(OS name)은 뺀다.
  - 품명이 자유 표기라 모델 키(MA는 모델 × kW)로 맞추고, 같은 구성만 요약한다(2026-11-30 사용자 결정 "옵션까지 맞추기").
    - 구성 = 그 모델에서 값이 붙는 ICO 옵션(status PRICE). 선정은 원가에 값으로 붙은 옵션(SA L 모델의 PCU·SCP 타입 옵션 포함), 판매는 품명의 낱말(PCU·비례 → PCU+PIU, LCU, ALS, EXP·방폭, EXT, INT·INTEGRAL, SCP, CPT, PIU, BLDC, DC24V …)로 읽는다. 값이 붙지 않는 옵션(예: SA005의 ALS = FREE)과 부싱은 비교하지 않는다. '4-20mA'는 PCU인지 CPT인지 갈리지 않아 읽지 않는다.
    - 모델 코드 뒤에 뜻을 모르는 접미가 붙은 판매(SA09X-DF, NA015-MA, NA028_SMI, SA009-IO)는 구성 모름이다. 볼트 Noah SA.md도 SA09X-MA 같은 코드의 뜻을 확인하지 않았다고 적었다.
    - 기어·밸브·부속·가공이 든 줄은 요약에서 뺀다. 같은 구성 판매가 없으면 "같은 구성의 과거 판매 없음"을 적는다. 품명 원문과 줄마다의 구성은 태그별 과거 판매 목록에 그대로 보인다.
  - 환경 변수 `ACTUATOR_SIZING_DB`로 다른 DB를 가리킨다(시험). DB를 못 읽어도 사이징은 끝까지 가고 "과거가 없음"을 적는다.
- 정합성 검사: "가격이 있는 옵션은 ②에서 가능이어야 한다"만 오류로 둔다. 반대 방향은 경고로 둔다. `options.csv`를 처음에 ICO로 만들기 때문이다.
- **저장소 공개 여부**: `actuator-sizing`은 처음에 public이었다. 사용자가 2026-11-24에 private으로 바꿨고, 로그인 없이 조회하면 404가 나와 비공개임을 확인했다.
  - 그래서 가격·고객 배수·벤치마크 fixture(실제 견적 데이터)를 커밋한다. 볼트 저장소 정책(2026-10-15)과 같다.
  - 첫 커밋 전에 한 번 더 확인한다(로그인 없는 조회가 404인지).

## 사이징 검증

1. **산출 근거** (화면 탭 3 상세, 결과 워크북 `검증` 시트). 사이징하는 사람이 변수마다 무슨 역할을 했는지 읽게 한다.
   - 변수: 입력(밸브 입력 탭 어느 줄·열) / 설정(일반 설정 어느 칸) / 모델 값(표·키·열 + `*_source`, 출처 충돌·빈 칸이면 ⚠) — 이름·값·어디서·역할
   - 계산 단계: 단계·식·대입·결과·판정·역할. 숫자는 도메인이 낸 값(`TraceLine`)만 쓴다. 이름·식·역할 글은 `sizing/output/explain.py` 용어집(`VARS`·`STEPS`) 한 곳에 둔다. 모든 단계 열쇠에 용어집 항목이 있는지 시험이 본다.
   - 본품 + 구성: 본품(NA028 / MA01 0.4kW 19rpm), 기어(SBWG-35-1SM), 필요 옵션과 그 이유, ICO 원가 줄
   - 왜 이 모델인가: 1·2순위가 처음 갈린 순위 값, 가까운 탈락(기어·모델별로 묶어), 평가 전에 거른 조합 수(이유별)
   - 계산 근거 원문(점검이 적은 줄 그대로)도 펼쳐 볼 수 있다. 예:
      - 토크 23.9 × 1.5 = 35.85 kg·m
      - ÷ 0.9 = 39.83 ≤ MA02 1.5 kW 19 rpm 최대 55.10 (Rev G)
      - turns = 35.6 ÷ (6 × 1) = 5.93
      - 작동시간 = 5.93 ÷ 19 × 60 = 18.7초 (요구 < 30)
      - 설정 35.85 ÷ 55.10 = 65.06% → 올림 규칙으로는 70%, NOAH 실선정은 65% (예외 표시)
      - 탈락 후보는 이유를 한 줄씩 적는다.
2. **독립 검증기**: 최종 선택(사용자가 바꾼 것 포함)을 하드 제약으로 엔진과 다른 코드로 다시 계산한다. 원본 표 행(`raw_tables`)을 직접 읽고 `quantity`만 import한다(구조 시험). 견적서를 만들기 전에 반드시 통과해야 한다.
   - 직결 5개: 토크, 추력, 작동시간, 플랜지, 스템. 스템은 multi-turn만 본다. part-turn 스템 초과는 bracket으로 풀 수 있어 Deviation이다.
   - 기어 조합 7개: 위 5개(밸브 쪽 출력, 기어 출력 플랜지, 기어 스템 보어) + 기어 입력 한도(설정 토크 ≤ 기어 최대 입력) + 설정 출력(설정에서의 밸브 쪽 출력 ≤ 기어 최대 출력).
   - 견적에 적힌 설정 %(`setting_pct`)를 넘기면 그 값으로 검증하고, 설정 출력이 설계 토크보다 작은지도 본다(토크 스위치가 밸브 토크 전에 끊긴다). SJV NOAH 최종은 15대 모두 여기서 걸린다.
   - 플랜지 불일치는 엔진에서도 불가다(볼트 MRC Global (UK) 견적: 토크가 맞아도 플랜지로 NA019를 뺐다).
3. **모델 테이블 점검** (옮겨 적기 오류는 검증기로는 잡히지 않는다): 인코딩, 열 집합, 자료형, 키 중복, 크기가 커질수록 토크도 커지는지, 같은 모델에서 rpm이 올라갈수록 토크가 줄거나 같은지.
4. **벤치마크** (`tests/benchmark/`, 입력과 정답은 `tests/fixtures/`에 CSV 스냅샷으로 둔다)
   - **MA 직결 72개 태그**(양식-2, NOAH 25-2633): 이 벤치마크가 검증하는 범위는 MA 직결뿐이다.
     - ① 도구의 선정이 NOAH 규칙을 모두 만족하는지
     - ② 모델·kW·rpm이 NOAH 선택과 같은지
     - ③ 설정 %가 같은지
     - 일치율과 다른 줄의 이유를 보고서로 낸다.
   - **part-turn 정답 CSV**: 국내 수량이 가장 많은 SA·NA의 실선정 사례다(2026 국내 SO: SA 4,874대, NA 2,556, MA 526, MS 86, SR 17). 입력, 기대 모델, 출처를 적는다. 출처는 볼트 케이스(Flomatic BFV, Proval NA028 등)와 양식-3(에스솔루션 SR50)이다.
   - **기어 조합 — 에스제이브이 수원 EPC** (버터플라이 15대, MA + 삼보 웜기어, `tests/test_sjv.py`, 보고서 3절): 도구 선정·설정 %를 고정하고, NOAH 최종(발주 정리 1125)과 다른 줄은 이유를 단정한다. NOAH 조합은 도구 점검으로 평가하고 견적에 적힌 설정 %까지 독립 검증한다. 입력은 `tools/extract_sjv_fixture.py`가 볼트의 견적 파일에서 만든다(읽기만 한다). MS·MA + 베벨 실주문은 4단계.

## 화면 (⑥ Streamlit)

- `run_app.bat` → `http://localhost:8510`. 회사 PC 안에서만 돈다(`.streamlit/config.toml`: localhost). 8501은 이 PC에서 Windows(System, http.sys)가 잡고 있다.
- 흐름은 AX(RQM) 전동 사이징 툴과 같다(볼트 Inside Sales Guide 노트 Appendix 4, 가이드 p.97–104): 일반 설정 → 엑셀 가져오기 → 줄 편집 → 실행 → 결과·대안 → (다음) 데이터시트·견적서.
- **사이드바**: 프로젝트(새로·최근 열기·올리기·내려받기, 자동 저장 시각), [사이징 실행], [결과 워크북 받기], 자료 상태(빈 칸 수를 부서별로, ICO 버전, DB 동기화일)
- **탭**
  1. 일반 설정: 폼 단위 [적용]. 지금 설정을 말로 한 줄 보여 준다(예: "Part-turn 계열: MA + 웜기어 (삼보 SBWG) — 직접 입력 (SF 1 · 토크 마진 10% · 설정 단위 5%) → 기준 = 토크 × 1 ÷ 0.9").
  2. 밸브 입력: 엑셀 가져오기·빈 양식 받기, Part-turn / Multi-turn 편집기(밸브 열 + 구성 열). 줄마다 오류·확인을 표시한다.
  3. 사이징 결과: 판정 개수, 태그 표(행을 누르면 상세). 상세 = 요약 → 후보 고르기(목록 + 이름 직접 입력 — 거른 기어 조합도) → 산출 근거 → 점검표 행 → 계산 근거 원문 → 독립 검증 → 가까운 탈락. 고르면 그 태그만 다시 고르고 독립 검증을 다시 돌린다.
  4. 가격: ICO, 과거가, 제안가, 최종 단가 편집, 합계·마진
  5. 모델 테이블: 색칠된 표 보기, 부서별 거르기, 요청 워크북 받기
  - (다음) 검증·출력: 검증 결과 → "확인하고 진행" → [데이터시트]·[견적서 만들기]
- PDF는 `quote.py`를 별도 프로세스로 부른다. `sys.executable`로 실행하고 timeout을 두고, 남은 EXCEL.EXE를 정리한다. noahAutomation `noah_gui.py` 방식과 같다.

## 견적서

- **3단계를 시작하기 전에 사용자에게 확인받는다**: VAT 별도 표기, 유효기간, 납기, 결제·인도 조건, 견적번호 규칙, RCK 머리말(회사명, 주소, 연락처, 직인). 볼트 `견적.md`에 국내 견적 절차가 없다.
- 양식: 양식-2를 RCK 명의로 바꿔 `templates/quotation_rck.xlsx`로 저장한다(xlsx. `prepare_template`이 xlsx로 복사하기 때문이다).
  - 로고·직인은 `<NOAH>\noahAutomation\templates\logo_rotork.png`, `sign_rotork.png`를 쓴다.
  - 1쪽은 요약이고, 2쪽부터 선정표(입력 열 + 결과 열)다. 양식-2의 숨은 원가 열(AJ~BN)은 옮기지 않는다.
  - **양식 초안을 먼저 보여 드리고 확정한다.**
- 렌더링은 noahAutomation 방식이다: 양식을 %TEMP%에 복사 → xlwings로 값 쓰기 → `to_pdf`. `coo_generator.py`처럼 순수 내용과 COM 쓰기를 나눈다.

## 단계 — 작게 끝까지 도는 조각부터

**0단계 — 준비**
- 기존 미커밋 변경 7개 파일을 그대로 커밋한다. 비워진 `CLAUDE.md`는 이 커밋에서 뺀다. 옛 내용은 git 이력에 있다.
- `legacy/`로 옮긴다. 새 `CLAUDE.md`, `README.md`, `docs/DESIGN.md`(이 계획)를 쓴다.
- `.gitignore`에 `!templates/*.xlsx`, `!tests/fixtures/*.xlsx` 예외를 더한다.
- env `actuator-sizing`(Python 3.13, pandas 3.0.1, pytest 9가 이미 있다)에 **xlwings·streamlit을 설치한다(이 계획 승인 = 설치 승인).**
  - 짧은 시험을 돌린다: `st.data_editor` + pandas 3, xlwings `to_pdf`, 한글 경로.
  - 통과한 버전을 `requirements.txt`에 고정한다. 안 되면 Python 3.11 env를 새로 만들지 묻는다.
- 저장소가 private인지 다시 확인한다(로그인 없는 조회가 404). 2026-11-24에 private으로 바꾼 것을 확인했다.
- COM 테스트는 `@pytest.mark.excel`로 표시하고 기본 실행에서는 건너뛴다.

**1단계 — 첫 세로 조각 (명령줄): NA·SA·MA 직결로 입력 → 선정 → 검증 → 결과 시트**
- 표: `actuator_na`, `actuator_sa`, `actuator_ma`, `electrical`(NA·SA), `options`, `flanges`, `_schema`, `aliases`, `conflicts`
- 코드: 도메인 핵심(quantity, status, project, actuator, drive의 DirectDrive, checks, ranking, trace, verifier), `CatalogRepository`, `ProjectWorkbook`, `engine`, `result_sheets`, `size.py`
- `gaps.py`로 1단계 표의 색칠 워크북과 부서별 요청 시트를 낸다(NOAH 요청을 일찍 보낼 수 있다).
- 벤치마크: MA 72개 태그, part-turn 정답 CSV
- **멈춤 지점**: 벤치마크 보고서와 요청 워크북을 보여 드리고, NOAH 선정과 다른 줄을 함께 검토한다. `RankingPolicy`를 맞춘다.
- **끝 (2026-11-30)**: 시험 264개, part-turn 시험 워크북, 결과 시트 확인. NOAH와 다른 줄은 도구 규칙을 그대로 두고 NOAH에 묻기로 했다(docs/PROGRESS.md).

**2단계 — 가격과 화면**
- `price_import.py`, `PriceRepository`, `ico_supplement`, `customer_terms`, `HistoryRepository`, `PriceProposal`
- `SizingSession`, Streamlit 탭 1·2·3·5
- **멈춤 지점**: 화면을 같이 클릭해 본다.
- **끝 (2026-11-30)**: 시험 412개. 내장 브라우저에서 part-turn·ma72 워크북으로 끝까지 돌렸고, 사용자와 화면을 같이 보며 과거가를 옵션까지 맞추기로 정했다(docs/PROGRESS.md).

**2.5단계 — 앱 중심 구조 · 웜기어 조합 · 산출 근거 (2026-12-01)**
- 사용자 방향(2026-12-01): 엑셀은 밸브 데이터를 넣는 데만 쓴다. Streamlit이 사이징 전부를 하고 (다음에) 견적서·데이터시트까지 낸다. 엔진은 액추에이터·기어박스·가격 표를 DB로 읽는다(CSV 유지 + 화면·엑셀 보기). 액추에이터는 AX 사이징 툴처럼 본품 + 구성으로 나온다. 프로젝트는 앱 프로젝트 파일(JSON)이다.
- 커밋: 앱 중심 구조 → 산출 근거 → 삼보 웜기어 표 → 웜기어 조합 → 기어 조합 결과·가격 → SJV 예제 → 문서
- **끝 (2026-12-01)**: 시험 519개. 에스제이브이 견적 15대로 검증하고 내장 브라우저로 끝까지 돌렸다(docs/PROGRESS.md). 벤치마크 1·2의 숫자는 그대로다.

**3단계 — 데이터시트·견적서**
- 상업 조건 확인 → 양식 초안 확정 → `QuotationContent`·데이터시트 내용 객체·렌더러·`quote.py` → 검증·출력 탭 → 실제 PDF 확인

**4단계 — 나머지 표와 기어 조합**
- 표: `actuator_sr`, `actuator_ms`, 전기(SR·MA·MS), 삼보 다회전(베벨, 주문 실적 크기만, 두 번 옮겨 적기). 웜기어 표(`gearbox_worm` 30행)는 2.5단계에 넣었다.
- 코드: `MultiTurnGearbox`(MS·MA + 베벨 → multi-turn 밸브). `WormGearbox`·`GearedDrive`(MA + 웜)는 2.5단계에 넣었다.
- 기어 조합 벤치마크: 웜은 SJV로 넣었다. 베벨은 실주문으로 넣는다.

**5단계 — 빈 칸 채우기 (계속)**
- `gaps.py --import`: 회신 워크북의 빈 칸만 채운다. 바뀔 칸을 보여 주고 확인받는다. 값이 다르면 `conflicts.csv`로 보낸다.
- 표가 바뀔 때마다 벤치마크를 다시 돌린다. 코드는 바꾸지 않는다.

**나중에**: 데이터시트(엑셀 양식, `QuotationContent`와 같은 구조), NL, 포터블 zip 배포(noahAutomation `dashboard_dist/build_portable_dashboard.py` 선례), 고객(EPC) 양식 매핑.

**볼트 연결 (각 단계를 마칠 때 이 볼트 세션에서 제안)**: 제품 노트 "관련 자료"에 도구 경로를 적는다. 새로 알게 된 사실(NOAH MOV 관행, 표의 빈 칸, 출처 충돌)은 볼트 저장 규칙대로 제안한다.

## 사이징 로직의 볼트 근거

| 코드 | 근거 |
|---|---|
| 점검표 라벨, 점검 목록 | `Templates/T-제품.md` 속성 표, `2_Areas/업무프로세스/사양 검토.md` 자주 걸리는 요구 |
| SF·실제 SF, MAST | 전동 가이드 p.55–57, `견적.md` 절차 2·주의사항, `3_Resources/기술개념/토크.md` |
| 작동시간(기본 12"/분, 5초) | 전동 가이드 p.60–61, `전동 액추에이터.md` |
| turns = lift ÷ (pitch × start) | 전동 가이드 p.70–71, 양식-2 X열 |
| part-turn 직결 한도 | 계열별 카탈로그 최대값(NA350 V2는 3,500 Nm 직결). 전동 가이드 p.77의 3,000 Nm은 IQT 기준이라 쓰지 않는다 |
| 기어박스(MA, 입력 회전, 입력 한도, 순서) | `3_Resources/제품/기어박스.md`, 전동 가이드 p.80–86, IW Mk2 p.7. 웜기어 값은 삼보산업 카다로그 2020 p.194–201 |
| MODULATING 50% | GECK-Ver.A p.6 토크 테이블 주석 (MA·NA, 기어 조합은 액추에이터 쪽에 적용) |
| 플랜지·스템 | `ISO 5211.md`, `ISO 5210.md`, `스템.md`, `Noah NA.md` 플랜지·스템 최대치, `견적.md` 점검표. multi-turn은 thrust base 보어 기준 |
| NA·SA·SR 규칙 | 각 `Noah ….md`의 상위와 다른 점, 선정 포인트·제약. modulating 50%, EXT 작동시간 같은 규칙은 확인필요로 둔다 |
| 가격 쌓기 | `Noah ICO 가격표와 옵션.md` |
| 견적서 구성 | 전동 가이드 p.51 |

## 다시 쓰는 것
- noahAutomation `po_generator/excel_helpers.py`의 `prepare_template`, `xlwings_app_context`, `cleanup_temp_file`, `insert_copied_rows`, `delete_rows_range`, `batch_write_rows`. config 의존을 빼고 `excel_com.py`로 옮기며 출처를 주석으로 단다.
- `mailer.py`의 `export_pdf`, `coo_generator.py`의 구조, `services/result.py`의 결과 객체 패턴
- legacy VBA는 입력 열과 실패 메시지의 참고로만 본다.

## 1단계에서 계획과 달라진 점 (2026-11-30)
- ICO 스냅샷을 2단계에서 1단계로 당겼다(part-turn 순위에 원가를 쓴다).
- SizingPolicy에 세 값이 늘었다.
  - 작동시간 여유: NOAH MOV 10%
  - 설계 토크 최솟값: NOAH MOV 2 kg·m
  - 부족 허용오차: 기본 0%, Project 칸
- 점검은 7개가 아니라 8개다. Control(Duty·제어 옵션)이 늘었다.
- 판정
  - 플랜지 불일치는 불가다.
  - part-turn 스템 초과는 Deviation이고 순위에는 쓰지 않는다.
  - multi-turn 스템이 베이스 보어를 넘으면 불가다.
- 검증기 하드 제약 5개에서 기어 입력 한도를 빼고 4단계로 미뤘다. 대신 토크와 추력을 따로 센다.
- 결과 시트는 `선정`·`검증`·`대안`·`빈 칸`이다. `가격` 시트는 2단계에 더한다.
- 양식-2의 Rising/Rotating 칸은 한 칸에 `Y / N`(rising) 또는 `N / Y`(rotating)으로 적는다. 저장소가 이 표기를 읽는다.
- 정답 CSV에 SA 실선정 사례가 아직 없다. SA 규칙은 단위 시험(`tests/test_checks.py`)으로만 덮는다.

## 2단계에서 계획과 달라진 점 (2026-11-30)
- **사용자가 정한 것** (2단계 계획 때)
  - 보충표 MA 키는 모델 × kW다. MS는 표가 생길 때(4단계)까지 모델 행만 둔다.
  - 제안가는 소수점 첫째 자리에서 반올림한 원 단위다(.5 올림). Python `round`는 은행가 반올림이라 쓰지 않는다.
  - 화면은 사본에서 작업한다. 원본은 [원래 파일에 저장]에서만 바뀐다.
- `price_import.py`는 따로 두지 않았다. ICO 가져오기는 1단계 `tools/import_ico_prices.py`로 끝났고, 보충표 키는 `tools/make_ico_supplement.py`가 만든다.
- 가격 표 두 개도 `data/catalog/_schema.csv`에 적고 같은 Schema로 형을 바꾼다. 용도(use)에 `price`를 새로 뒀다. `calc`로 두면 빈 칸 보고서가 "비면 사이징할 수 없다"는 굵은 테두리를 그리기 때문이다.
- 가격 키: `Actuator.price_key`(part-turn은 코드, MA는 `MA01 0.2kW`). 기본가는 price_key → 모델 코드 순으로 찾는다. ICO 모델 단위 MA03 0원 행은 계속 미확인이다.
- **세션 = 연 순간의 원본 바이트 + 입력 칸 격자 + 바뀐 칸(patch)**
  - openpyxl로 다시 저장하면 수식 칸의 계산값이 사라진다. 그래서 세션은 자기가 쓴 파일을 다시 읽어 값을 얻지 않는다. 편집은 격자를 고치고 다시 해석한다.
  - 쓰기(`WorkbookWriter`)는 원본 바이트에 바뀐 칸만 쓰고 결과 시트를 새로 쓴다. 같은 폴더 임시 파일 → 바꿔치기라 실패해도 원본이 남는다.
  - `ProjectWorkbook.load()`는 `read_grid` + `parse`로 나뉘었다. API와 오류 문구는 같다.
  - 명령줄은 바뀐 칸이 0개라 입력 시트를 건드리지 않는다(1단계 시험 그대로 통과).
- 출력 내용과 렌더러를 나눴다: `sizing/output/content.py`(선정 행·문제 목록·가까운 탈락 후보·가격 행)를 결과 시트와 화면이 같이 쓴다. `gaps.build`는 `sizing/output/catalog_status.py`로 옮겼고 `gaps.py`는 명령줄만 남았다. 탭 5가 같은 칸 상태를 쓴다.
- 결과 시트는 `선정`·`검증`·`대안`·`빈 칸`·`가격` 다섯이다. `가격` 시트 맨 위에 "내부용 — ICO 원가·고객 배수·과거 판매가"를 적는다.
- 결정 열 찾기: 전체 라벨이 먼저다. 코드만 적으면(`SA005L`, `MA02`) 표 순서의 첫 행이 아니라 그 코드 후보 가운데 순위가 가장 높은 것을 고른다(1단계는 표 순서였다).
- 화면 포트는 8510이다(8501은 이 PC에서 Windows가 잡고 있다).
- 과거가는 계획(같은 모델로만 맞추고 품명을 보인다)에서 같은 구성만 요약하는 것으로 바꿨다(사용자가 화면을 같이 보며 정했다). 실데이터에서 NA015 기본형 판매 113건의 중앙값은 480,000원이다(같은 모델 전체로 보면 681,000원). PCU+LCU는 1,100,000원으로 모두 같다.
- 커밋은 계획의 넷 대신 셋이다. 가격·이력과 세션이 같은 파일(`repository.py`·`service.py`)을 고쳐 따로 나누면 중간 커밋이 깨진다.

## 2.5단계에서 계획과 달라진 점 (2026-12-01)
- **입력 엑셀에 쓰지 않는다.** Project 시트·결정 열·결과 시트를 입력 워크북에 쓰던 것과 작업 사본·patch·[원래 파일에 저장]·원본 바뀜 검사(`WorkbookWriter`의 patch 경로, `InputGrid`, `SourceChanged`)를 없앴다. 일반 설정·줄 편집·고른 모델·최종 단가는 프로젝트 파일에 있고, 결과 워크북은 새 파일로 낸다. 옛 워크북은 가져올 때 Project 시트를 일반 설정의 처음 값으로 읽는다 → 벤치마크 숫자가 그대로다.
- **빈 양식**은 `templates/valve_input.xlsx`다(옛 `project_input.xlsx`는 지웠다). 시트가 분류하고, 필수는 Tag No와 토크뿐이다.
- **Part-turn 계열**을 일반 설정에서 고른다: NA 직결 · SA 직결 · MA + 웜기어(삼보 SBWG). 기본은 NA·SA라 예전 결과가 그대로다.
- **웜기어 판정** (`GearboxCheck`, 점검표 "기계: 기어박스·연장축·분리설치" 행, 볼트 `기어박스.md`·전동 가이드 p.80–81·86·IW Mk2 p.7)
  - 입력 한도 3단계: 액추에이터 카탈로그 최대 토크 ≤ 기어 최대 입력 → ✅ / 넘지만 설정 토크 ≤ 최대 입력 → ⚠ 확인필요(토크 스위치로 보호, NOAH 관행 — NOAH 확인) / 설정 토크 > 최대 입력 → ❌.
  - 설정에서의 밸브 쪽 출력 > 기어 최대 출력 → ❌. 작동시간 < 5초 → ⚠(전동 p.61). 회전각 90° ± 5° 밖 → ⚠. 요구 IP·방폭이 있는데 기어 값이 비면 → ⚠(삼보 요청, 순위에는 쓰지 않는다).
  - 액추에이터 ↔ 기어 입력 플랜지·축은 판정하지 않는다(삼보 p.20 M·O·V 형식은 note). "MA ±10%", "최대 출력에 안전율 포함"은 설명에만 적는다.
- **엔진 거르기**: MA + 웜기어는 태그마다 약 5,700 조합이다(후보 하나 약 78 µs). 확실히 안 되는 조합(기어 최대 출력 부족, 액추에이터 토크 부족, 작동시간 구간 밖, 기어 입력 한도 초과, 설정 출력이 기어 최대 출력 초과)과 순위 뒤쪽 통과 조합(앞 40개 + 입력 한도 충족 앞 15개만 평가)을 평가 전에 거르고 이유별로 센다. 가까운 탈락은 평가해 남긴다. `SizingEngine(screen=False)`는 다 평가한다 — 시험이 1순위·대안 앞 10개가 같은지 본다(합성 태그 8종, SJV 3종). SJV 15대는 1.3초다.
- **결과 열**: 선정 시트·화면 표에 `Gear Box`, `설정 시 밸브 쪽 출력 (N·m)`을 더했다(22열). 기어 조합의 Model = 액추에이터, Torque = 밸브 쪽 출력, OUTPUT SETTING TORQUE = 액추에이터 토크 스위치, Number of Turn = 기어 입력 회전수.
- **원가·과거가**: 원가에 기어박스 줄을 더한다(보충표 SBWG 값이 비어 합계 미확인). 기어 조합의 과거가는 같은 기어박스가 품명에 든 판매를 비교한다.
- **화면 후보 목록**은 최적안 + 대안 20 + 가까운 탈락 5 + 평가 불가 5다. 그 밖(거른 기어 조합 포함)은 이름을 적어 고른다.
- SJV fixture(실견적)는 시험과 같은 커밋에 넣었다(계획의 ②·⑦을 하나로). 커밋 전에 저장소가 비공개인지 다시 확인했다(로그인 없는 조회 404, 2026-12-01).

## 검증 (테스트와 확인)
- **도메인 단위 시험**: 환산(9.8), turns, 작동시간 세 가지 표기, `SizingPolicy`(72개 재현), Drive, 점검마다 상태별 예, `CostBreakdown`. 예상값에는 볼트 노트·쪽수를 단다.
- **구조 시험**: domain의 import 금지, `NA`·`N/A`·빈 칸·0을 구분해 읽는지, 스키마 점검, ②·③ 정합성(한 방향은 오류, 반대 방향은 경고)
- **검증기 시험**: 일부러 틀린 선택(토크 부족, 시간 초과, 플랜지 불일치, 스템 초과, 기어 입력 초과)을 모두 잡는다. 엔진이 고른 결과는 모두 통과한다.
- **벤치마크**: MA 72개, part-turn 정답, 기어 조합(SJV 15대). 일치율과 차이 목록
- **협업 표시 시험**: 모든 열에 제공 부서가 있다. 빈 칸 색이 맞다. 요청 시트 줄 수와 빈 칸 수가 같다. import는 빈 칸만 채운다.
- **양식 시험**: openpyxl로 견적 양식의 머리말, 합계 행, 인쇄 영역을 확인한다(`@pytest.mark.excel` 제외 부분)
- **끝까지 돌려 보기 (2·3단계)**
  - 내장 브라우저 창에서 화면을 띄운다.
  - 72개 태그 일부와 NA·SA 10줄을 불러온다.
  - 분류·오류 표시 → 실행 → 대안에서 부족한 모델 고르기 → 견적 버튼이 꺼지는지 본다.
  - 되돌려 최종 단가를 넣고 견적서를 만든다. **실제 PDF를 열어** 쪽 나눔, 잘린 글자, 합계를 본다.
  - 같은 입력으로 명령줄 결과가 같은지 본다.
- 커밋은 단계마다 한다. push는 사용자가 한다.
