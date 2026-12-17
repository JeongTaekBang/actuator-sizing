# CLAUDE.md — actuator-sizing

NOAH multi-turn 전동 액추에이터(MA·MS)와 삼보 기어박스(베벨 SB-V, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
같은 방식으로 사이징·구성하고 SST 양식 데이터시트와 견적서(1쪽 견적서 + 상세)를 내는 Python 도구다. NOAH의 다른 제품(NA·SR 등)은 SST를 쓴다.
화면은 SST 용어 · 열을 쓰는 한 화면(줄 격자 + 고른 줄의 탭)이고, 화면 없이 명령줄(`python -m sizing run 입력.xlsx`)로도 돈다.
기본값은 RQM General(Batch settings, Inside Sales Guide Appendix 4)이다. 설계 원문은 `docs/DESIGN.md`이고,
구현이 달라지면 그 문서도 같이 고친다. 숲을 보는 지도는 `docs/MAP.md`다 — 단계를 마치거나 구조가 바뀌면 지도도 같이 고친다.
사용자가 사이징을 이해하려고 묻고 답한 것은 `docs/learn.md`(배움 노트)에 모은다 — 그런 물음에 답하면 그 문서에도 적는다.
원본을 채우는 사람이 읽는 안내는 `docs/MASTER_GUIDE.md`다 — 원본의 열 · 경고 이름 · 빈 칸일 때의 동작이 바뀌면 그 문서도 같이 고친다
(4절의 열 설명은 판정 규칙을 글로 옮긴 것이다 — 규칙이 무엇과 비교하는지 · 넘으면 어떻게 되는지가 바뀌면 그 설명도 고친다).
그 안내서 · 페이지와 화면 메시지에서는 원본을 "마스터 데이터"라고 쓴다(사용자 결정 2026-12-15) — 코드 주석 · 다른 문서의 "원본"은 그대로 두고, 안내서는 화면 메시지를 글자 그대로 인용한다.
화면 메시지(판정 사유 · 오류 · 경고 · 알림 · 명령줄 글)는 짧은 명사형으로 쓴다(사용자 결정 2026-12-15) — 상태는 명사(없음 · 빈 칸 · 초과 · 불가), 프로그램이 한 처리는 "~함"(비교하지 않음 · 후보에서 제외),
사용자가 할 일은 "~ 필요"나 동작 이름(확인 필요 · 다시 클릭)으로 끝내고, 값 뒤에 조사를 붙이지 않는다(`'{값}': …`). 열 정의의 설명(마스터 엑셀 2행)은 메시지가 아니다.
안내서의 글은 흔한 업무 용어로, 한 문장에 한 가지를 적는다(자세한 조건 · 예외는 4절의 열 설명 한 곳에만 둔다 — 3.3절의 표는 요약이다).
그 안내를 그림으로 만든 페이지가 `docs/MASTER_GUIDE.html`이다 — 안내 글을 고치면 `python -X utf8 tools/make_guide.py`로 다시 만든다(시험이 비교한다).
멀티턴 사이징을 한 페이지로 보이는 자료가 `docs/MULTITURN_SIZING.html`이다(탭 둘: 직결 · Gearbox — 탭마다 상자 셋: Input → Sizing(master + 계산식 + 판정) → Result. 숫자 · 판정의 값은 예시 줄을 엔진이 계산한 것) — 원본 · 판단 규칙 · 틀을 고치면
`python -X utf8 tools/make_sizing_page.py`로 다시 만들고, 규칙에 계산 근거 · 경고가 생기면 그 도구의 표(식 `FORMULAS` · 판정 `CHECKS` — 판정에는 뜻과 그 값을 낸 수식(`uses`)을, 그 수식에는 수식의 뜻을 적는다)에 한 줄을 더한다(시험이 알린다).
대화는 한국어로 한다.

## SST에 맞춘다
- 요구(`Requirement`) 필드 이름은 SST 요구 속성(`a_*`)을 따른다(seating_torque, seating_safety_factor, included_safety_factor,
  stroke_time_tolerance_min/max, number_of_turns, min_number_of_starts_per_hour, requires_gearbox …).
- 원본은 평범한 표다(계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어, 플랜지, 옵션). 조합(SST Combinations)은 계산한다. 가격은 따로 둔다.
- 결과 한 줄은 조합(액추에이터 [+ 기어박스])이다. 조합 값은 SST `Cb*` 이름을 쓴다(CbRatedTorque, CbRatedThrust,
  CbMaxStartsPerHour, CbWeight, CbRankPrice). 순위는 순위 가격 오름차순, 같으면 동순위("=n").
- 결과 용어: Matching result, % of Seating(= 정격 ÷ 밸브 요구 × 100), Stroke time, Resultant thrust, Warnings.
- 기어 조합의 출력 플랜지는 조합마다 하나다 — 엔진이 기본을 정하고(규격 한도 안의 가장 작은 것), 다른 플랜지는 Product options의 Flange에서 고른다
  (플랜지마다 조합 한 줄로 늘리지 않는다 — 사용자 결정 2026-12-15). 보이는 이름 · 품명에는 플랜지가 붙고(`MA03 F16 3.7kW 56rpm / SB-V55M F40` ·
  `MA03/F16/3.7kW/56RPM/ON-OFF/SB-V55M/F40`), 고른 대안을 찾는 키(`Combination.label`)에는 붙지 않는다.
- 데이터시트는 SST Batch Table 양식(A–BC 55열)이다. 입력 양식(`templates/valve_input.xlsx`)은 밸브 값 16칸만 있는 시트 `Valves`와
  `Settings` 시트(견적 머리말 · 배치 공통)다. `Valves`의 열은 머리 이름으로 읽는다 — 단위는 머리 글의 `[ ]` 안이고, 그 줄만 다른 조건 · 드문 밸브 값은
  이름을 적어 열을 더한다(`Voltage [V]` · `Requires gearbox` …). Turns가 비면 Stroke length ÷ (Stem pitch × Stem starts)로 계산한다. Stroke time이 비면 Size(단위와 함께 적은 것 — `DN100` · `4"`) 1인치당 5초를 요구 시간으로 쓴다(글로브 · 초크는 뺀다).
  SST Batch 표 꼴의 엑셀(SST에서 내보낸 파일)도 그대로 읽는다.
- SST에서 확인한 동작은 `docs/sst.md`에 적는다. 확인하지 못한 것은 "확인필요"로 둔다.
- SST는 위의 구조 · 이름 · 양식과 `docs/sst.md`에서 확인한 공식까지만 따른다. 더 역설계하지 않는다(사용자 결정 2026-12-02).

## 층 — 바뀌는 이유가 다르면 파일도 다르다
| 층 | 위치 | 규칙 |
|---|---|---|
| ① 입력 | 입력 엑셀(`sizing/batch.py`) 또는 화면 직접 입력 + 프로젝트 JSON(`%LOCALAPPDATA%\actuator-sizing\projects`) | 입력 엑셀은 가져오기만 한다. 틀린 값은 기본값으로 바꾸지 않고 칸 주소("3행 G열 Valve required torque: …")와 함께 [Match]를 막는다 |
| ② 사이징 · 구성 원본 | `master/sizing.xlsx`(시트 8: 액추에이터 계열 · 크기 · 모델 · 토크표, 기어 계열 · 기어, 플랜지, 옵션) | 구조 + 시험으로 검증한 예제 몇 줄로 시작하고, 나머지는 사람이 채우며 쓰면서 검증한다. 모르는 값은 빈 칸 |
| ③ 가격 | `master/prices.xlsx`(시트 5) | 가격표 이름 · 날짜 · 통화는 `Meta` 시트에 한 번 적는다 |
| ④ 판단 | `sizing/domain/` | 순수 코드. openpyxl·pandas·nicegui를 import하지 않는다(시험이 막는다) |
| ⑤ 출력 | `sizing/output/` · 견적서 양식 `templates/quotation.xlsx` | 내용 객체와 엑셀 렌더러를 나눈다. 견적서 양식은 사람이 엑셀로 고치는 파일이다 — 값 칸은 `{{이름}}`으로 적고, 코드로 다시 만들거나 openpyxl로 다시 저장하지 않는다(묶은 그림 · 도형이 사라진다). 견적서에 원가 · 고객 배수를 싣지 않는다 |
| ⑥ 화면 · 명령줄 | `app/` (NiceGUI, 진입점 `main.py`) · `sizing/cli.py`(`python -m sizing`) | `sizing.service`만 부른다. 판단·가격 계산을 넣지 않는다 |

## 데이터 규칙 (틀린 사양 한 줄이 견적 오류가 된다)
- **빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0.** 셋을 섞지 않는다. 빈 칸을 0이나 추정값으로 바꾸지 않는다.
- 원본 엑셀은 1행 열 키, 2행 설명·단위, 3행부터 값이다. 숫자는 숫자 칸에 쓴다. 시트·열·형·허용값·값의 범위·열의 쓰임(판정에 쓴다 · 결과에 보이기만 한다 · 지금 읽지 않는다)은 `sizing/master/schema.py` 한 곳에 정의한다(요구와 같이 쓰는 허용값 — 상 · 주파수 · 회전 형식 — 은 `sizing/domain/requirement.py`의 것을 가져온다).
- 값은 그 값이 달린 대상의 표에 한 번 둔다(계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어). 자식 표에는 부모를 가리키는 키 열만 있다.
  예외 표(Overrides)는 두지 않는다 — 어떤 값이 크기마다 다르다고 밝혀지면 그 열을 크기 표로 내린다(스키마 한 줄 + 열 옮기기).
- 시트 사이 관계는 스키마의 `Column.ref`로 선언한다. 부모 행이 없으면 오류(Match를 막는다), 다른 표의 값이 없으면 경고다.
- 원본 · 화면 · 결과물에 출처 열 · 메모 열을 두지 않는다(사용자 결정 2026-12-04). 가격표가 어느 것인지는 `prices.xlsx`의 `Meta`에만 적는다.
  옛 `source` · `note` 값은 태그 `v2.7`에 있다.
- 화면 · 입력 엑셀 · 사유 글의 숫자는 Batch 단위(예: kgf·m · kgf · mm)로 받고 보인다. 저장 · 계산은 안쪽 단위(N·m · kN · mm · kg)다.
- 실주문 · 실견적은 `tests/`의 예제로만 쓴다(엔진 결과와 대조). 원본 · 코드 · 화면에 넣지 않고, 사이징 입력 · 원본 값 · 판단 규칙의 근거로 쓰지 않는다.
- kgf 환산은 9.8이다. 상수는 `sizing/domain/units.py` 한 곳에만 둔다.
- 계산은 손으로 하지 않고 코드로 한다. 조합 값(Cb*)도 엔진이 계산하고 표에 저장하지 않는다.

## 판단 규칙의 근거
- Inside Sales Guide(PUB000-120-00, 볼트 `3_Resources/제품/Inside Sales Guide (Electric Powered Actuators).md`) 쪽수,
  NOAH·삼보 원문서 쪽수, `docs/sst.md`를 클래스·함수 docstring에 적는다. 화면 · 사유 글 · 데이터시트에는 싣지 않는다.
- SST에 없는 규칙은 업계 best practice(지금은 Inside Sales Guide)에서 근거를 찾고 인수 시험으로 검증한다. 시험과 맞추려고 규칙을 고르지 않는다.
- 근거가 확인되지 않은 규칙은 `confidence="확인필요"`로 두고, 그 규칙으로 낸 판정은 "충족"이 아니라 "확인필요"가 된다.
- NOAH 관행이 Inside Sales Guide · SST 규칙과 다른 곳(속도 · 한 단계 큰 모터 · 기어 고르기 · 직결과 기어 · 요구 시간의 아래쪽)은 규칙에 넣지 않는다.
  엔진은 규칙대로 Matched를 내고, 사용자가 Alternatives에서 직접 고른다(사용자 결정 2026-12-06). 그 관행을 NOAH · 삼보에 묻지 않는다.
- 주로 보는 노트: `3_Resources/제품/Noah MA.md`, `Noah MS.md`, `기어박스.md`, `전동 액추에이터.md`, `2_Areas/업무프로세스/견적.md`, `사양 검토.md`

## 참조하지 않는 것
- 2.5단계 코드·표·시험·문서(git 태그 `v2.5`)와 옛 Excel·VBA. 근거로도 대조로도 쓰지 않는다.

## 쓰기 범위
- 이 폴더(`actuatorSizing`) 안에서만 쓴다.
- 볼트, NOAH ACTUATION의 다른 폴더, `noah_data.db`, `NOAH_SO_PO_DN.xlsx`, `Archived\` 카탈로그는 읽기만 한다. DB는 `sqlite3.connect(Path(p).as_uri() + "?mode=ro", uri=True)`로 연다.

## 환경
- Python: `C:\Users\Jeongtaek.Bang\AppData\Local\miniconda3\envs\actuator-sizing\python.exe` (conda가 PATH에 없다). 한글 출력은 `-X utf8`.
- 화면: NiceGUI. `run_app.bat`(= `python -X utf8 main.py`) → http://localhost:8510 (127.0.0.1에만 연다).
- 명령줄: `python -X utf8 -m sizing run 입력.xlsx [-o 출력.xlsx] [--quotation [견적서.xlsx]] [--master 폴더] [--force]` · `template` · `check`.
  `run_sizing.bat`에 입력 엑셀을 끌어다 놓으면 `run`이 돈다. 원본을 고친 뒤에는 `check`(또는 Data Admin [Reload])로 오류 · 경고 · 빈 칸을 본다.
- 테스트: `python -m pytest`. 화면 시험은 NiceGUI `user_simulation`(anyio)으로 브라우저 없이 돈다. Excel이 필요한 시험은 `@pytest.mark.excel`이고 기본 실행에서 건너뛴다(`-m excel`로 돌린다).
  실견적 전부를 세는 시험은 `@pytest.mark.quotes`이고 1분쯤 걸려 기본 실행에서 건너뛴다(`-m quotes`) — 판단 규칙 · 시험 고정본을 고친 뒤에 돌려 숫자의 움직임을 본다.
- 배포판(다른 PC용): `python -X utf8 tools/make_dist.py` → `dist/actuator-sizing-<커밋 날짜>-<커밋>.zip`. HEAD를 담는다(커밋하지 않은 변경은 빠진다) ·
  Python과 실행 패키지(`requirements.txt`의 `# dev` 윗줄과 그 의존)를 `runtime/`에 함께 담는다 ·
  마스터 데이터 안내를 그림과 함께 `MASTER_GUIDE.html`로 담는다(`tools/make_guide.py` — 숫자는 담긴 원본을 센다) · 가격표가 들어 있어 `dist/`는 커밋하지 않는다.
  `run_app.bat` · `run_sizing.bat`은 옆에 `runtime\python.exe`가 있으면 그것을, 없으면 conda env를 쓴다.
- PDF 추출(pymupdf·pdfplumber)은 env `rotork-work`로 돌린다. 이 도구의 실행 의존성에 넣지 않는다.
- 패키지를 더할 때는 사용자 승인을 받고 `requirements.txt`에 버전을 고정한다.

## Git
- 커밋은 단계마다 한다. 메시지는 `feat:`, `fix:`, `docs:`, `data:`, `chore:` 형식이고 끝에 세션이 지정한 Co-Authored-By 줄을 붙인다.
- 이 저장소에는 git 사용자 설정이 없다. 커밋할 때 직전 커밋의 작성자를 `-c user.name=… -c user.email=…`로 넘긴다.
- 저장소는 private이다(2026-11-24 확인). 가격·고객 배수·실견적 자료를 커밋하기 전에 `https://api.github.com/repos/JeongTaekBang/actuator-sizing`가 로그인 없이 404인지 다시 확인한다.
- 커밋할 때 같이 push한다(사용자 결정 2026-12-17).
