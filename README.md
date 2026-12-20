# actuator-sizing

NOAH multi-turn 전동 액추에이터(MA·MS)와 삼보 기어박스(베벨 SB-V, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
같은 방식으로 사이징·구성하고 SST 양식 데이터시트를 내는 도구다. NOAH의 다른 제품(NA·SR 등)은 SST를 쓴다.

- 설계 지도 (숲 보기 — 구조 · 흐름 · 구현된 것 · 앞으로): [docs/MAP.md](docs/MAP.md)
- 지금 설계 · 정한 것 · 열린 질문: [docs/DESIGN.md](docs/DESIGN.md)
- 마스터 데이터 안내 (master 엑셀의 값이 어디에 쓰이고 무엇을 채워야 하는가 — 원본을 채우는 사람이 읽는다): [docs/MASTER_GUIDE.md](docs/MASTER_GUIDE.md)
- 그 안내를 그림으로 (시트 간 관계 · 결과 ↔ 열 대응표 · 지금 빈 칸 — 브라우저로 연다): [docs/MASTER_GUIDE.html](docs/MASTER_GUIDE.html)
- 멀티턴 사이징 한 페이지 (탭 둘: 직결 · Gearbox — Input → Sizing(master + 계산식 + 판정) → Result, 브라우저로 연다): [docs/MULTITURN_SIZING.html](docs/MULTITURN_SIZING.html)
- 작업 규칙: [CLAUDE.md](CLAUDE.md)

## 쓰는 법 — 두 길, 같은 엔진

**① 엑셀 한 파일 → 데이터시트 (화면 없이)**
1. `templates/valve_input.xlsx`를 복사해 채운다. `Valves` 시트 = 밸브 줄이고, 밸브 값 16칸이 전부다(Valve tag · Quantity · Type · Size · Class ·
   Turn type · Valve required torque · Valve required thrust · MAST torque · MAST thrust · Coupling dimension · Stroke length · Stem pitch ·
   Stem starts · Turns · Stroke time). Turns를 비우면 Stroke length ÷ (pitch × starts)로 계산한다. MAST(밸브 스템이 견디는 토크 · 추력)는
   받았을 때만 적는다 — 비우면 비교하지 않는다. 단위는 머리 칸에서 고른다(`Valve required torque [kgf.m]` — 값을 적은 같은 종류의 열은 단위가 같아야 한다).
   열 순서를 바꾸거나 안 쓰는 열을 지워도 된다(머리 이름으로 읽는다). 그 줄만 다른 조건은 설정 이름을 머리로 적은 열을 더한다(`Voltage [V]` · `Requires gearbox` …).
   `Settings` 시트 = 견적 머리말 · 배치 공통 조건 · 안전율. 빈 칸은 기본값을 쓴다. 채운 보기는 `templates/example_batch.xlsx`다.
   안전율은 `Safety factors [%]` 표 안에서 Turn type과 Duty가 맞는 줄에 입력한다. `Turn type | Duty | Seating | Modulating | Included` 머리 행은 지우지 않는다.
   이 표의 열은 자리로 읽는다 — 열을 더하거나 지우거나 순서를 바꾸지 않는다. 시트 이름 `Settings`도 바꾸지 않는다(다른 이름의 시트는 읽지 않는다).
   줄에 적지 않은 Seating · Modulating 안전율은 이 표에서 가져온다. 화면에는 흐리게 보이고 데이터시트 S–V열에 적힌다.
   `Included`를 지정한 줄이 있으면(0 % 포함) 데이터시트에도 `Settings` 시트가 생긴다. 다시 가져올 때 같은 요구 토크와 추력을 계산하려면
   이 시트와 `Table`의 Line ID를 유지한다. 이전 버전에서 `Included`가 빠진 파일은 원래 입력 파일에서 값을 확인해야 한다.
   SST Batch 표 꼴의 엑셀(SST에서 내보낸 파일)도 그대로 읽는다.
2. 그 파일을 `run_sizing.bat`에 끌어다 놓는다(여러 파일도 된다) → 줄마다 Status · Matching result · Warnings가 찍히고, 옆에 `<이름>_datasheet.xlsx`가 생긴다.
   명령줄에서 `--quotation`을 붙이면 견적서 `<이름>_quotation.xlsx`(1쪽 견적서 + 상세)도 생긴다.
   입력 파일은 고치지 않는다. 틀린 칸은 "3행 G열 Valve required torque: …"처럼 알리고 멈춘다.

**② 화면** — `run_app.bat`을 두 번 누른다 → http://localhost:8510 (회사 PC 안에서만, 창을 닫으면 멈춘다)
- Home → New batch → [Import Excel](위 양식) 또는 [+ Line]으로 줄을 더해 격자 · Input 탭에 바로 넣는다.
  Home의 [Delete]는 배치를 목록에서 빼고 파일을 배치 폴더의 `_deleted`로 옮긴다(없애지 않는다).
- [Match] → 줄을 누르면 탭 다섯: Input · Result · Alternatives · Configuration(Product options · 옵션 → Item name) · Price(원가 · 배수 · 가격 — 내부용) → [Datasheet] · [Quotation](견적서: 1쪽 견적서 + 상세).
- **[선정 검토]** 또는 Alternatives의 후보를 누르면 현재 선정과 대안 두 개까지 함께 본다. [전체 후보 찾기]에서 모델 · 속도 · 기어를 검색하고 동순위 · OK · 같은 기어로 좁히거나 목표 시간에 가까운 순으로 볼 수 있다.
  - 상태나 경고 이름 옆의 개수를 누르면 해당 줄만 열린다. [다음 확인 ↓]은 목록 안에서 확인할 줄로 이동한다. [견적 전 점검]은 현재 적용한 조합을 기준으로 기술 판정, 구성 문제, 단가와 수량 누락을 보여 준다.
  - [변경 내용 확인 →]에서 새 조합의 경고, 옵션, 핸드휠과 출력 플랜지 초기화를 확인한다. 호환되는 수동 옵션 변경은 기본으로 유지한다. [선정 적용]을 눌러야 배치에 저장된다.
  - [실행 취소]는 해당 줄의 이전 선정과 구성을 함께 복원한다. 사유 메모와 취소 기록은 현재 세션에만 남는다. 그 줄을 다시 계산하거나 입력 · 구성을 고치면 기록이 지워진다.
- 격자 위의 열 보기(Input · Result · Warnings · All)에서 `Warnings`를 고르면 전체 줄의 경고를 한 표로 본다 — 줄마다 한 행, 경고 이름마다 한 열.
  노란 칸에 마우스를 올리면 사유 글이 뜨고, 열 머리를 누르면 그 경고가 있는 줄이 위로 온다.
- 줄이 많으면 격자 위 오른쪽의 [Expand]로 격자를 창 전체로 펼친다([Collapse] 또는 Esc로 접는다).
  [Export]는 지금 보는 표(보이는 열 × 모든 줄)를 엑셀로 받는다 — 경고 열이 실리면 사유 글이 둘째 시트 `Warning reasons`에 있다.
- 숫자는 Batch 단위(예: kgf·m · kgf · mm)로 넣고 본다. 단위 · 기본값은 Batch defaults의 [Edit]에서 바꾼다.

## 명령줄
```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m sizing run templates\example_batch.xlsx -o output\example_datasheet.xlsx   # 읽기 → Match → 데이터시트
& $py -X utf8 -m sizing run templates\example_batch.xlsx -o output\example_datasheet.xlsx --quotation output\example_quotation.xlsx   # 견적서도
& $py -X utf8 -m sizing template -o my_batch.xlsx                                           # 빈 입력 양식
& $py -X utf8 -m sizing check                                                               # 원본 오류 · 경고 · 빈 칸
& $py -X utf8 -m pytest                                                                     # 시험
& $py -X utf8 main.py                                                                       # 화면
& $py -X utf8 tools\make_dist.py                                                            # 배포판 zip (다른 PC용)
& $py -X utf8 tools\make_guide.py                                                           # docs\MASTER_GUIDE.html (마스터 데이터 안내를 그림으로)
& $py -X utf8 tools\make_sizing_page.py                                                     # docs\MULTITURN_SIZING.html (멀티턴 사이징 한 페이지)
```

## 다른 PC에서 쓰게 할 때 — 배포판
`python -X utf8 tools/make_dist.py` → `dist/actuator-sizing-<커밋 날짜>-<커밋>.zip`. 받는 사람은 zip을 풀고 `run_app.bat`을 누르면 된다 —
설치할 것이 없다(Python과 패키지가 `runtime/`에 들어 있다). 받는 사람이 읽는 안내는 zip 안의 `README.txt`다(원문 `tools/dist_readme.txt`).
- 배포판은 **커밋 하나**다. 도구 파일은 작업 폴더가 아니라 HEAD에서 뽑는다 — 커밋하지 않은 변경은 담기지 않고, 있으면 이름을 알린다.
- 담는 것: `app/` · `sizing/` · `main.py` · `master/`(가격표 포함 — 내부 자료) · `templates/` · bat 둘 · `README.txt` · `VERSION.txt` ·
  `MASTER_GUIDE.html`(마스터 데이터 안내를 그림과 함께 브라우저로 여는 한 파일로 — 숫자는 담긴 원본을 센 것이고 끝에 그 배포판의 마스터 데이터 점검 결과가 붙는다). 시험 · 그 밖의 문서는 담지 않는다.
- 만들면서 담은 Python으로 스스로 점검한다(`check` · `run_sizing.bat`으로 예시 · 화면 모듈). 실패하면 zip을 쓰지 않는다.
- 코드를 고치면 다시 만들어 보낸다. 원본 엑셀(`master/`) · 견적서 양식만 바뀌었으면 그 파일만 보내 덮어쓰게 해도 된다(Data Admin의 [Reload]).
  받는 사람의 배치는 폴더 밖(`%LOCALAPPDATA%\actuator-sizing\projects`)에 있어 새 판으로 갈아도 남는다.
- `dist/`는 커밋하지 않는다(가격표가 든 zip). Python 판이 바뀌면 `tools/make_dist.py`의 `EMBED_SHA256`에 python.org가 적은 값을 더한다.

## 원본을 채울 때
`master/sizing.xlsx`(시트 8) · `master/prices.xlsx`(시트 5)에 행을 더한다 — 1행 열 키 · 2행 설명 · 단위 · 3행부터 값.
빈 칸 = 미확인 · `N/A` = 해당 없음 · `0` = 실제 0. 고친 뒤 `python -m sizing check`(또는 화면 Data Admin의 [Reload])로
오류 · 경고 · 빈 칸을 본다. 오류가 있으면 [Match]가 막히고, 빈 칸은 Check(미확인)로 남았다가 채우면 풀린다.

한 크기를 더할 때 고치는 곳: `ActuatorSizes` 1행 · `Actuators`(베이스) · `ActuatorSpeeds`(토크표) · `ActuatorPrices`(가격).

열마다 어느 결과 · 경고에 쓰이는지, 사이징에 어떻게 들어가고 왜 필요한지(4절의 열 설명), 비어 있으면 어떻게 되는지, 지금 무엇을 채우면 되는지는 [docs/MASTER_GUIDE.md](docs/MASTER_GUIDE.md)에 있다.
그림으로 보려면 `docs/MASTER_GUIDE.html`을 브라우저로 연다 — 숫자는 만든 날의 원본이고, `python -X utf8 tools/make_guide.py`로 다시 만든다.

MA와 삼보 기어의 적용 범위, 발주 전 확인할 한도, 현재 마스터를 검산하는 방법은 [사이징 검토 보고서](docs/reports/2026-12-19_sizing_review.md)에 있다.

## 견적서 양식을 고칠 때
견적서는 `templates/quotation.xlsx`에 값을 채워 만든다. 프로그램을 업데이트할 때 양식도 같은 버전으로 가져온다.
- `Quotation`은 A4 세로 1쪽이다. 개정번호 · 항목 수 · 총수량 · 기술 확인이 필요한 항목 수와 금액을 요약한다.
- `Detail`은 A3 가로다. 직결과 기어 조합 모두 밸브 쪽 작동시간과 출력을 같은 열에서 비교한다.
  표 머리와 태그는 고정되고, 여러 쪽을 인쇄해도 머리가 반복된다. 숨긴 열을 펼치면 기어 한도 등 보조 사양을 볼 수 있다.
- `Technical review`에는 첫 번째 확인 사유와 나머지 건수(+숫자)가 나온다. `Flange rating` 경고는 다른 사유가 먼저 나와도 함께 표시한다.
  플랜지 한도를 넘었거나 이름 또는 한도 자료를 확인하지 못한 경우다. 어댑터를 쓰면 앱에서 밸브와 출력 양쪽의 비교 결과를 확인한다.
  발주 전 앱의 선정 검토와 Warnings에서 전체 사유를 확인한다. 가격 관련 사항은 `Pricing remarks`와 1쪽 옵션에서 확인한다.
- 물건이나 옵션의 단가가 빠지거나 `No match`가 있으면 견적 합계가 `PENDING`으로 나온다. 발송 전에 선정과 가격을 확인한다.

양식은 엑셀에서 고친다. 글자 · 테두리 · 색 · 로고 · 조건 문구 · 열 너비 · 숨긴 열을 바꿔 저장하면 다음 견적서부터 그대로 나온다.
- 값이 들어갈 칸에는 `{{이름}}`이 적혀 있다(예: `{{customer}}`, `{{line.valve_tag}}`). 다른 칸으로 옮기거나 지워도 된다.
  쓸 수 있는 이름은 `docs/DESIGN.md` 8절에 있다. 모르는 이름을 적으면 칸 주소와 비슷한 이름을 알리고 멈춘다.
- `{{line.…}}`은 `Detail` 시트의 한 행에만 적는다. 그 행이 밸브 줄 수만큼 되풀이된다(서식 · 수식 포함).
- 그림(로고 · 인증 마크)은 엑셀에서 넣고 옮기고 묶은 그대로 견적서에 나온다.
- 옵션은 `Quotation` 시트 아래 OPTIONS 칸의 13행에 `{{option.…}}`으로 적혀 있다. 옵션마다 한 줄씩 위에서부터 들어가고 남는 행은 빈 칸이다.
  옵션 줄을 더 받으려면 그 행을 복사해 늘린다(자리가 모자라면 견적서를 만들지 않고 알린다).
- 금액 · 합계는 수식이다. 견적서에서 단가를 손으로 고치면 합계와 1쪽 금액이 따라 바뀐다. 기술 확인 건수는 견적을 만든 시점의 값이다.
- 상세의 Base unit price는 액추에이터 + 기어박스 값이고, 옵션 값은 1쪽의 OPTIONS 줄에 따로 나온다(값 = 원가 × 고객 배수).
  가격을 모르는 옵션도 줄은 나온다 — 단가는 빈 칸이고 "Price not available"이 붙는다.
- 도장비 등은 OPTIONS의 빈 줄에 설명(C열) · 수량(R열) · 단가(T열)를 적는다. 번호는 생략해도 된다. 가산 항목과 올림 규칙은 자동 적용하지 않는다.
- 엔진에 없는 칸(ATTN · TEL · 압력 · 온도 · Wiring No. …)은 빈 칸으로 나온다.

## 폴더
```
templates/       입력 양식(valve_input.xlsx) · 지어낸 예시(example_batch.xlsx) · 견적서 양식(quotation.xlsx)
master/          원본 엑셀: sizing.xlsx(액추에이터 · 기어박스 · 플랜지 · 옵션) · prices.xlsx(가격, 내부)
sizing/batch.py  입력 엑셀 읽기 · 양식 만들기        sizing/project.py  배치 JSON
sizing/domain/   판단 (순수 코드)
sizing/master/   원본 정의(schema) · 읽기(reader) · 점검(checks)
sizing/service/  SizingSession — 화면과 명령줄이 부르는 한 곳 (동작은 일의 종류대로 session_*.py에 나뉘어 있다)
sizing/output/   데이터시트 · 견적서(양식 채우기)
sizing/cli.py    명령줄 (python -m sizing run · template · check)
app/             화면 (NiceGUI) — main.py가 진입점
tools/           make_master_templates.py(빈 원본) · make_templates.py(입력 양식 · 예시) · make_dist.py(배포판 zip) · make_guide.py(마스터 데이터 안내를 그림으로 — 틀은 guide_page.html) · make_sizing_page.py(멀티턴 사이징 한 페이지 — 틀은 sizing_page.html)
dist/            배포판 zip (커밋하지 않는다)
tests/           시험 (예제 원본은 tests/fixtures/master)
```

## 진행
| 단계 | 내용 | 상태 |
|---|---|---|
| 다시 짓기 (2026-12-02) | 원본을 계열 → 크기 → 모델 구조로, 시험으로 검증한 예제 몇 줄로 시작. SST 배치 화면 · Batch settings · Data Admin (그 전 상태는 태그 `v2.6`) | 끝 |
| 정리 P0–P7 (2026-12-04) | 입력 한 파일 + 명령줄, 화면 = 줄 격자 + 탭, Batch 단위, 출처 열 · 예외 표 제거, 원본 파일 2 · 시트 13 (그 전 상태는 태그 `v2.7`) | 끝 |
| 견적서 (2026-12-05) | BACK DATA(MA01–06 토크표 · 기어 52종 · 가격)를 원본에, 견적서(1쪽 견적서 + 상세)를 양식 `templates/quotation.xlsx`로 | 끝 |
| 다음 | `master/`의 빈 칸 · 없는 행 채우기(가격 행이 없는 기어 14종 · 옵션 15개, MS — `python -m sizing check`가 센다), NOAH · 삼보 질문, 실견적을 더 넣어 일치 수 다시 세기(`python -m pytest -m quotes` — 지금 9건 · 서로 다른 줄 186 가운데 맨 위 일치 90 · 동순위 30) | 사람이 채운다 |
