# CLAUDE.md — actuator-sizing

NOAH multi-turn 전동 액추에이터(MA·MS)와 삼보 기어박스(베벨 SB-V, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
같은 방식으로 사이징·구성하고 SST 양식 데이터시트를 내는 Python 도구다. NOAH의 다른 제품(NA·SR 등)은 SST를 쓴다.
화면은 SST 배치 화면이고, 기본값은 RQM General(Batch settings, Inside Sales Guide Appendix 4)이다. 설계 원문은 `docs/DESIGN.md`이고,
구현이 달라지면 그 문서도 같이 고친다. 숲을 보는 지도는 `docs/MAP.md`다 — 단계를 마치거나 구조가 바뀌면 지도도 같이 고친다.
대화는 한국어로 한다.

## SST에 맞춘다
- 요구(`Requirement`) 필드 이름은 SST 요구 속성(`a_*`)을 따른다(seating_torque, seating_safety_factor, included_safety_factor,
  stroke_time_tolerance_min/max, number_of_turns, min_number_of_starts_per_hour, requires_gearbox …).
- 원본 시트는 상속 층(계열 → 크기 → 모델)이고, Data Admin 화면이 SST 카드(Actuator · Gearbox · Manual handwheel · Options ·
  Combinations · Exclusions)로 묶어 보인다. 가격은 따로 둔다.
- 결과 한 줄은 조합(액추에이터 [+ 기어박스])이다. 조합 값은 SST `Cb*` 이름을 쓴다(CbRatedTorque, CbRatedThrust,
  CbMaxStartsPerHour, CbWeight, CbRankPrice). 순위는 순위 가격 오름차순, 같으면 동순위("=n").
- 결과 용어: Matching result, % of Seating(= 정격 ÷ 밸브 요구 × 100), Stroke time, Resultant thrust, Warnings.
- 밸브 입력과 데이터시트는 SST Batch Table 양식(A–BC 55열)이다.
- SST에서 확인한 동작은 `docs/sst.md`에 적는다. 확인하지 못한 것은 "확인필요"로 둔다.
- SST는 위의 구조 · 이름 · 양식과 `docs/sst.md`에서 확인한 공식까지만 따른다. 더 역설계하지 않는다(사용자 결정 2026-12-02).

## 층 — 바뀌는 이유가 다르면 파일도 다르다
| 층 | 위치 | 규칙 |
|---|---|---|
| ① 입력 | SST Batch 엑셀 + 프로젝트 JSON(`%LOCALAPPDATA%\actuator-sizing\projects`) | 입력 엑셀은 가져오기만 한다 |
| ② 사이징 · 구성 원본 | `master/sizing.xlsx`(액추에이터 · 기어박스 상속 층 · 참조 표 · Overrides) + `master/configuration.xlsx`(Product options) | 구조 + 시험으로 검증한 예제 몇 줄로 시작하고, 나머지는 사람이 채우며 쓰면서 검증한다. 모르는 값은 빈 칸 |
| ③ 가격 | `master/prices.xlsx` | 가격표 이름·날짜·원본을 적는다 |
| ④ 판단 | `sizing/domain/` | 순수 코드. openpyxl·pandas·nicegui를 import하지 않는다(시험이 막는다) |
| ⑤ 출력 | `sizing/output/` | 내용 객체와 엑셀 렌더러를 나눈다 |
| ⑥ 화면 | `app/` (NiceGUI, 진입점 `main.py`) | `sizing.service`만 부른다. 판단·가격 계산을 넣지 않는다 |

## 데이터 규칙 (틀린 사양 한 줄이 견적 오류가 된다)
- **빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0.** 셋을 섞지 않는다. 빈 칸을 0이나 추정값으로 바꾸지 않는다.
- 원본 엑셀은 1행 열 키, 2행 설명·단위, 3행부터 값이다. 숫자는 숫자 칸에 쓴다. 시트·열·형·허용값은 `sizing/master/schema.py` 한 곳에 정의한다.
- 값은 계열 → 크기 → 모델 중 한 층에 한 번 둔다. 자식 시트에는 물려받는 열이 없고, 자식이 다르면 Overrides에 예외 한 줄을 적는다.
- 출처는 행마다 `source` 한 칸 + `note`다. 문서끼리 다르면 채우는 사람이 정하고 note에 적는다.
- 실주문 · 실견적은 `tests/`의 예제로만 쓴다(엔진 결과와 대조). 원본 · 코드 · 화면에 넣지 않고, 사이징 입력 · 원본 값 · 판단 규칙의 근거로 쓰지 않는다.
- kgf 환산은 9.8이다. 상수는 `sizing/domain/units.py` 한 곳에만 둔다.
- 계산은 손으로 하지 않고 코드로 한다. 조합 값(Cb*)도 엔진이 계산하고 표에 저장하지 않는다.

## 판단 규칙의 근거
- Inside Sales Guide(PUB000-120-00, 볼트 `3_Resources/제품/Inside Sales Guide (Electric Powered Actuators).md`) 쪽수,
  NOAH·삼보 원문서 쪽수, `docs/sst.md`를 클래스·함수 docstring에 적는다.
- SST에 없는 규칙은 업계 best practice(지금은 Inside Sales Guide)에서 근거를 찾고 인수 시험으로 검증한다. 시험과 맞추려고 규칙을 고르지 않는다.
- 근거가 확인되지 않은 규칙은 `confidence="확인필요"`로 두고, 그 규칙으로 낸 판정은 "충족"이 아니라 "확인필요"가 된다.
- 주로 보는 노트: `3_Resources/제품/Noah MA.md`, `Noah MS.md`, `기어박스.md`, `전동 액추에이터.md`, `2_Areas/업무프로세스/견적.md`, `사양 검토.md`

## 참조하지 않는 것
- 2.5단계 코드·표·시험·문서(git 태그 `v2.5`)와 옛 Excel·VBA. 근거로도 대조로도 쓰지 않는다.

## 쓰기 범위
- 이 폴더(`actuatorSizing`) 안에서만 쓴다.
- 볼트, NOAH ACTUATION의 다른 폴더, `noah_data.db`, `NOAH_SO_PO_DN.xlsx`, `Archived\` 카탈로그는 읽기만 한다. DB는 `sqlite3.connect(Path(p).as_uri() + "?mode=ro", uri=True)`로 연다.

## 환경
- Python: `C:\Users\Jeongtaek.Bang\AppData\Local\miniconda3\envs\actuator-sizing\python.exe` (conda가 PATH에 없다). 한글 출력은 `-X utf8`.
- 화면: NiceGUI. `run_app.bat`(= `python -X utf8 main.py`) → http://localhost:8510 (127.0.0.1에만 연다).
- 테스트: `python -m pytest`. 화면 시험은 NiceGUI `user_simulation`(anyio)으로 브라우저 없이 돈다. Excel이 필요한 시험은 `@pytest.mark.excel`이고 기본 실행에서 건너뛴다(`-m excel`로 돌린다).
- PDF 추출(pymupdf·pdfplumber)은 env `rotork-work`로 돌린다. 이 도구의 실행 의존성에 넣지 않는다.
- 패키지를 더할 때는 사용자 승인을 받고 `requirements.txt`에 버전을 고정한다.

## Git
- 커밋은 단계마다 한다. 메시지는 `feat:`, `fix:`, `docs:`, `data:`, `chore:` 형식이고 끝에 세션이 지정한 Co-Authored-By 줄을 붙인다.
- 이 저장소에는 git 사용자 설정이 없다. 커밋할 때 직전 커밋의 작성자를 `-c user.name=… -c user.email=…`로 넘긴다.
- 저장소는 private이다(2026-11-24 확인). 가격·고객 배수·실견적 자료를 커밋하기 전에 `https://api.github.com/repos/JeongTaekBang/actuator-sizing`가 로그인 없이 404인지 다시 확인한다.
- push는 사용자가 한다.
