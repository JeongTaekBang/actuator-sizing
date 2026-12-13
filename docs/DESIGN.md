# actuator-sizing — 지금 설계

> 2026-12-04 정리(P0–P7, 사용자 승인) 뒤의 설계다. 구현이 이 문서와 달라지면 이 문서를 같이 고친다.
> 작업 규칙은 루트 `CLAUDE.md`, 숲 지도는 `docs/MAP.md`, SST에서 확인한 것은 `docs/sst.md`, RQM 화면 항목은 `docs/rqm.md`다.
> 옛 설계 · 단계 기록은 git에 있다(2026-12-02 다시 짓기 전 = 태그 `v2.6`, 2026-12-04 정리 전 = 태그 `v2.7`).

## 1. 무엇을 하나
- NOAH multi-turn 전동 액추에이터(MA · MS)와 삼보 기어박스(베벨 SB-V · SB-VH, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
  같은 방식으로 사이징 · 구성하고, SST Batch 양식 데이터시트를 낸다. NOAH의 다른 제품(NA · SR)은 SST가 한다.
- 길은 둘이고 엔진 · 검증은 하나다: **입력 엑셀 한 파일 → 명령줄 → 데이터시트**, 또는 **화면**(Home → Batch: 줄 격자 + 고른 줄의 탭).
  기본값은 AX2009 RQM General 탭과 같은 Batch settings다.
- "하나를 알면 열을 안다": 엔진은 제품 이름 · 상수를 모른다. 계열 · 크기 · 모델 · 기어 행을 더하면 코드 수정 없이 돈다
  (가상 제조사로 끝까지 도는 일반성 시험이 증거다).
- 프로토타입 먼저: 구조와 시험으로 검증한 예제 몇 줄로 끝까지 돌게 하고, 실 데이터는 행을 더하며 채운다(사용자 결정 2026-12-04).

## 2. 정한 것 (사용자 결정)
| 날짜 | 정한 것 |
|---|---|
| 2026-12-01 | 대상은 MA · MS + 삼보 기어박스뿐이다. 참조는 SST · AX2009 RQM(ISG Appendix 4) · 볼트 노트 · NOAH · 삼보 원문서다. v2.5 코드 · 표와 옛 Excel · VBA는 참조하지 않는다 |
| 2026-12-01 | 밸브 입력과 데이터시트는 SST Batch 양식이다. 화면은 NiceGUI다 |
| 2026-12-02 | SST는 구조 · 이름 · 양식과 `docs/sst.md`에서 확인한 공식까지만 따른다. 더 역설계하지 않는다 |
| 2026-12-02 | SST에 없는 판단 규칙은 업계 best practice(Inside Sales Guide)에서 근거를 찾는다. 근거가 없는 규칙의 판정은 Check(확인필요)다 |
| 2026-12-02 | Included % = 밸브 토크 · 추력에 이미 들어 있는 SF다 (ISG p.55). 식은 2026-12-05에 SST 식으로 바꿨다 — 아래 |
| 2026-12-02 | Requires gearbox Any = 직결이 통과하면 직결이 먼저, 기어 조합은 그 뒤 대안(ISG p.84). Yes = 기어 조합만, No = 직결만 |
| 2026-12-02 | 사이징 엔진은 옵션을 모른다. 순위 가격 = 액추에이터(크기 × kW) + 기어(원가 × 배율). 옵션은 Product options에서 붙는다 |
| 2026-12-02 | 원본은 엑셀이다. SQLite는 쓰지 않는다. Actuators 한 행 = 모델 = 크기 + 출력 플랜지 |
| 2026-12-02 | 원본은 계열 → 크기 → 모델 구조로 짓고, 시험으로 검증한 예제 몇 줄로 시작한다. 나머지는 사람이 채우고 쓰면서 검증한다 |
| 2026-12-02 | 실주문 · 실견적은 `tests/`의 예제로만 쓴다. 원본 · 코드 · 화면 · 문서에 넣지 않는다 |
| 2026-12-02 | 라벨 · 격자 머리 · 단추 · Warnings 이름은 SST/RQM 영어다. 판정 사유 · 계산 근거 문장만 한국어다 |
| 2026-12-02 | 같은 순위 가격 안에서는 요구 작동시간에 가장 가까운 속도가 먼저다(ISG p.70: 이상 rpm = turns ÷ 요구 시간) |
| 2026-12-02 | MS 값은 NOAH 최신 MS 토크표를 받은 뒤 넣는다. 기본 선택 계열은 MA다(MS가 싸서 기본에 넣으면 작은 밸브 선정이 바뀐다) |
| 2026-12-05 | 요구 값은 SST 식 그대로다: 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %). 하한이 없고(Included가 더 크면 밸브 값보다 작아진다) 시팅 · 모듈레이팅, 토크 · 추력에 같다 (SST 사용 안내서 7쪽) |
| 2026-12-05 | Quantity가 빈 줄 · [Match]를 돌리지 않은 줄이 있으면 견적서를 막고 줄 번호를 알린다. 데이터시트는 나가고, 돌리지 않은 줄의 Output 칸은 비운다(SST의 Capture) |
| 2026-12-05 | 새 판정은 SST 사용 안내서 · ISG에 근거가 있는 것만 넣고, 비교할 값이 원본에 없으면 떨어뜨리지 않고 Check(확인필요)로 드러낸다 |
| 2026-12-04 | 원본의 표 구조(계열 → 크기 → 모델 · 토크표, 기어 계열 → 기어)는 남기고 그 위에 얹힌 것을 걷어낸다 — 예외 표 `Overrides` · 빈 `Exclusions` · `OptionRules` · 나뉜 기어 시트 · `configuration.xlsx`. 파일 2 · 시트 13 |
| 2026-12-04 | `source` · `note` 열을 원본 엑셀에서도 없앤다. 화면 · 사유 글 · 결과물에 출처 · 문서 이름 · 제조사 꼬리표를 싣지 않는다. 규칙의 근거는 코드 docstring에만 둔다 |
| 2026-12-04 | 입력은 엑셀 양식과 화면 직접 입력 둘 다다. 줄마다 다른 조건은 `Table` 시트의 SST 열 뒤(BH–BW), 배치 공통은 `Settings` 시트에 적는다 (양식의 모양은 2026-12-07에 바꿨다 — 아래 줄) |
| 2026-12-04 | 화면은 줄 목록 + 탭 한 화면이다(Input · Result · Alternatives · Options & price). 설명 문단 대신 상태 칩 · 짧은 안내만 둔다 |
| 2026-12-04 | 격자 · 폼 · 결과 · 사유 글의 숫자는 Batch 단위(예: kgf·m · kgf · mm)로 받고 보인다 |
| 2026-12-05 | NOAH BACK DATA(토크표 · 기어박스 · 가격)를 원본에 넣는다 — 제품 · 가격표이지 견적 줄이 아니다. BACK DATA에 없는 값은 빈 칸으로 둔다. 견적 줄은 `tests/`에서만 엔진과 견준다 |
| 2026-12-05 | 견적서(1쪽 견적서 + 상세)를 낸다. 양식은 `templates/quotation.xlsx` 한 파일이다 — 사람이 엑셀로 고치고 코드로 다시 만들지 않는다. 값이 들어갈 칸은 `{{이름}}`으로 적는다. 금액 · 합계는 수식으로 남긴다(내보낸 뒤 단가를 손으로 고쳐도 합계가 맞게). 가격은 지금 계산 그대로(원가 × 고객 배수)다 — 가산 항목 · 올림은 넣지 않았다. 원가 · 배수는 견적서에 싣지 않는다. Pillow를 고정한다(양식의 로고) |
| 2026-12-05 | 견적서는 물건 값(액추에이터 + 기어박스)과 옵션 값을 따로 적는다 — 상세의 Base Unit Price는 물건 값이고, 옵션은 1쪽의 OPTION PRICE 줄에 옵션마다 한 줄이다(수량 = 그 옵션이 붙은 줄의 수량 합). 제안가 = 물건 값 + 옵션 값들(값마다 원 단위 반올림)이라 두 표의 합과 같다. 가격을 모르는 옵션도 줄은 싣는다. 1쪽은 1쪽이어야 하므로 옵션 줄은 양식의 정해진 행에 차례로 넣는다(행을 끼워 넣지 않는다). 양식의 문서 속성(작성자 이름)은 견적서에 싣지 않는다 |
| 2026-12-05 | 양식의 그림(로고 · 묶은 인증 마크 · 도형)은 양식 파일의 그림 부분을 그대로 견적서에 옮긴다 — 엑셀에서 넣고 묶은 그대로 나온다. 양식 파일을 코드(openpyxl)로 다시 저장하지 않는다(묶은 그림이 사라진다) — 칸을 고칠 일이 있으면 엑셀에서 고친다 |
| 2026-12-05 | 고객은 견적 머리말의 Customer 한 곳에만 둔다(배치 파일 v4). 고객 배수 · 화면 · 견적서가 그 값을 쓴다 — Batch settings에서 지우면 고객 없음(기본 배수)이 된다. 전에는 두 곳에 적어 폼에서 지워도 남았다 |
| 2026-12-06 | 판단 규칙은 Inside Sales Guide · SST 사용 안내서대로 둔다. NOAH 관행이 그와 다른 곳(속도 · 한 단계 큰 모터 · 기어의 크기와 형 · 직결과 기어 · 요구 시간 구간의 아래쪽 · 추력 한도)은 규칙에 넣지 않는다 — 엔진은 규칙대로 Matched를 내고, 사용자가 NOAH 관행을 보아 Alternatives에서 직접 고른다(Alt.). 그 관행을 NOAH · 삼보에 묻지 않는다(10절의 5 · 6 · 20 · 21 · 22) |
| 2026-12-07 | 웜기어의 입력 회전은 기어비 ÷ 4로 계산한다(ISG p.80 · 86) — `Gearboxes`의 `turns_to_close` 열을 없앤다. 원본의 웜 29행 모두 그 열이 기어비 ÷ 4와 같았다(기어비 131.7인 두 기어만 32.9 ↔ 32.925). 값은 한 번 두고 계산은 코드로 한다. 견적서 상세의 "Turns to close" 칸은 그대로이고 계산한 값이 찍힌다 |
| 2026-12-07 | Adaption 사유(액추에이터 ↔ 기어 입력)에 견준 값을 적는다 — 기어 입력 플랜지 · 입력축과 액추에이터 플랜지 · key 베이스 보어 최소–최대, 빈 칸이 있으면 원본에 없는 값의 이름. 맞으면 값이 실린 OK 줄을 낸다(전에는 줄이 없었다). 판정(`ActuatorModel.mates`)과 평가 전 거르기는 그대로다 |
| 2026-12-07 | 토크 스위치 설정을 결과에 보인다(NOAH 견적 양식의 Output setting torque) — 필요 = 요구 토크 ÷ MA, 상한 = 밸브 쪽 정격 ÷ MA(직결은 ÷ MA 없이), % = ÷ 모터 최대 토크(토크표 값). 표시 값이고 판정 · 순위에 쓰지 않는다 — MA 토크 스위치의 눈금 기준과 설정 범위가 확인필요라서다. Output performance 카드 · Calculation · 견적서 이름(`setting_torque` …)에 나온다. 데이터시트(SST 표)에는 그 열이 없어 싣지 않는다. 올림 · 내림은 하지 않는다 |
| 2026-12-07 | 입력 양식에 스템 칸 둘(`Stem pitch` · `Stem starts`)을 더한다 — Turns가 비면 Turns = Stroke length ÷ (Stem pitch × Stem starts)로 계산한다(ISG p.70–71). 적은 Turns가 먼저다. Starts가 비면 1로 보지 않는다(빈 칸 = 미확인 — 한 줄 나사면 1을 적는다). SST 표(A–V)에는 없는 칸이다(SST 표 꼴의 파일에서는 줄 설정 열 뒤 BX · BY — 머리 글이 맞을 때만 읽는다). 화면의 Turns 칸은 계산값을 흐리게 보이고, 데이터시트 O열 · 견적서의 `number_of_turns`는 사이징에 쓴 Turns다. 데이터시트는 SST 양식 A–BC 그대로라 스템 칸은 싣지 않는다. TPI 칸은 두지 않는다(Pitch = 25.4 ÷ TPI mm) |
| 2026-12-07 | SST Batch 표의 Linear speed(AR열, mm/sec)를 채운다 — Stroke length ÷ 작동시간(스템 속도). Stroke length가 없는 줄 · Part-turn 줄은 빈 칸이다. SST가 이 열에 넣는 값은 확인하지 못했다(`docs/sst.md` 확인필요). Output performance 카드 · Calculation · 데이터시트에 나온다 |
| 2026-12-07 | 완충 베이스(TCB) 확인을 넣는다 — 직결 thrust 베이스 줄의 스템 속도가 계열의 추천 속도(`ActuatorRanges.tcb_gate_mm_min` · `tcb_globe_mm_min`, MA는 600 · 300 mm/min) 이상이면 `Thrust compensation base` Check를 낸다. 카탈로그는 이상 · 이하를 적지 않는다 — 고속 작동 때의 하중을 받는 옵션이라는 글대로 이상으로 읽는다(사용자 확인). 방향이 원문서에 없어 확인필요이므로 떨어뜨리지 않고, 미만이라고 OK 줄도 내지 않는다. 견준 값(스템 속도 · 추천 속도)은 이상이든 미만이든 판정 없이 Coupling 카드의 `Thrust compensation base` 칸과 Calculation 한 줄에 나온다(2026-12-08 — 판정 줄이 없는 것이 느려서인지 견주지 못해서인지 알 수 있게. 기어 조합 · non-thrust 베이스는 N/A, 견줄 값이 없으면 —). 밸브 종류는 Type 글(gate · globe)에서 읽고, 둘 다 아니면 낮은 쪽과 견준다 — 그래서 Type은 고치면 그 줄을 다시 Match하는 칸이 됐다. 옵션 · 가격으로 자동 추가하지 않는다(원본 `Options`에 TCB 행이 없다) |
| 2026-12-07 | 입력 양식은 밸브 값 14칸만 있는 시트 `Valves` 하나(+ `Settings`)다 — SST 표 꼴의 양식은 칸이 많아 헷갈린다. 열은 자리가 아니라 머리 이름으로 읽는다(순서를 바꾸거나 안 쓰는 열을 지워도 된다). 그 줄만 다른 조건 · 드문 밸브 값은 이름을 적어 열을 더한다. 모르는 머리 · 머리 없는 열의 값은 오류다. SST 꼴의 빈 양식(`sst_batch_input.xlsx`)은 없앤다 — SST 꼴은 데이터시트로만 낸다(A–BC 전부: 밸브 값 A–V를 되적은 것 + 결과 W–BC — 입력 양식이 바뀌어도 그대로다). SST 꼴 엑셀을 읽는 코드는 그대로 둔다(이미 채운 파일 · SST에서 내보낸 파일 · 시험 입력 — 양식 · 화면 · 안내 글에는 나오지 않는다). 구현하며 정한 것: 단위는 머리 글의 `[ ]`, 견적 머리말은 `Settings` 시트 — 표 위에 머리말 · 단위 칸을 두면 열을 통째로 지우거나 옮길 때 그 칸이 깨진다 |
| 2026-12-08 | 입력 양식에 `MAST torque` · `MAST thrust` 두 칸을 더한다(밸브 값 16칸 — 요구 토크 · 추력 바로 뒤). MAST 판정(`Mast` — stall과 견준다)은 이미 있었지만 값은 이름으로 열을 더해야 적을 수 있었다. 판정은 그대로다 — 떨어뜨리지 않고 순위를 바꾸지 않는다. stall 배수를 모르는 계열의 사유 글만 1.5배로도 넘는 것(`> MAST`)과 2배일 때만 넘는 것(`2배이면 MAST를 넘는다`)을 나눠 적는다. 같이 정한 것: 값이 없는 열의 머리 단위는 따지지 않는다 — 양식의 토크 · 힘 열이 둘씩이 되어, 요구 토크 단위만 kgf.m로 바꾸고 MAST를 비워 둔 파일이 [Match]에서 막히면 안 된다(잘못 읽을 값이 없다). 값이 든 열끼리는 전처럼 단위가 같아야 한다 |
| 2026-12-08 | 격자에 열 보기 `Warnings`를 더한다(`Input · Result · Warnings · All`) — 전체 줄 × 경고 이름 표다(RQM Warnings 탭의 꼴, ISG p.102). 경고는 격자의 개수("⚠ 2")와 줄을 눌렀을 때의 Result 탭에만 보여서, 어느 줄에 무슨 경고가 있는지 보려면 줄마다 눌러야 했다. 열 = `Input`(입력에서 빠진 것) + 경고 이름 16개(`WARNING_NAMES` 차례 — Result 탭 Warnings 표의 이름 그대로). 칸 = 고른 조합의 판정 아이콘(✅ · ⚠ · ❓ — 같은 이름의 판정이 둘이면 나쁜 쪽), 빈 칸 = 그 줄에서 견주지 않았다. 충족이 아닌 칸은 노랗고, 마우스를 올리면 사유 글(Result 탭의 Reason 그대로)이 뜨고, 열 머리를 누르면 그 경고가 있는 줄이 위로 온다. 상태 칩 옆에 경고 이름별 줄 수를 보인다(경고 열이 보이는 Warnings · All 보기에서만). 판정 · 순위 · 데이터시트는 그대로다 — 이미 있는 판정을 보이는 방법만 더했다. 넣지 않은 것: 경고별로 줄을 묶은 목록 화면(열 하나를 정렬하면 같은 것을 본다) · 데이터시트와 견적서에 경고 싣기(SST 양식에 없는 칸이다) |
| 2026-12-08 | 격자를 창 전체로 펼치고(`[Expand]`) 지금 보는 표를 엑셀로 받는다(`[Export]`) — 접힌 격자는 높이가 420px에서 멈춰(아래에 고른 줄의 탭이 보여야 한다) 줄이 많은 배치를 훑기에 모자란다. Expand = 격자 묶음(칩 줄 + 격자)이 브라우저 창을 덮는다(앱바 · 도구 줄 · 아래 탭은 가려진다). 단추는 `[Collapse]`가 되고 Esc로도 접힌다(칸을 고치는 중의 Esc는 전처럼 고치기 취소다). 격자를 새로 만들지 않는다 — 스크롤 · 체크한 줄 · 정렬이 남는다. 접힌 높이는 그대로다. Export = 그 열 보기의 보이는 열([Columns]에서 숨긴 열은 뺀다) × 모든 줄(Line ID 차례), 파일 `<배치>_<보기>.xlsx`. 경고 열이 실리면 사유 글을 둘째 시트 `Warning reasons`에 적는다(엑셀에는 툴팁이 없다). SST 양식이 아니다 — 판정 · 순위 · 데이터시트 · 견적서는 그대로다. 넣지 않은 것: 명령줄의 격자 내보내기 · 화면에서 눌러 둔 정렬과 체크한 줄만 내보내기 · 펼친 화면 안의 줄 탭 · 브라우저 전체 화면 API(요소만 띄우면 [Columns] 창 · 알림이 그 밑에 가려진다 — 더 넓게 보려면 F11을 같이 누른다) |
| 2026-12-08 | 다른 PC에서 직접 돌려 보며 검증할 수 있게 배포판을 낸다 — 폴더 zip에 Python(python.org의 내장용 배포본)과 패키지를 함께 담아, 풀고 `run_app.bat`만 누르면 된다(설치 없음 · 새 패키지 없음). 배포판은 커밋 하나다(HEAD에서 뽑는다) — 받은 사람이 알려 준 결과를 버전으로 되짚을 수 있다. 가격표(`master/prices.xlsx`)를 담는다 — 순위가 순위 가격 오름차순이라 가격이 없으면 Matching result가 달라진다. 받는 사람은 가격을 봐도 되는 사람이고, `dist/`는 커밋하지 않는다 |
| 2026-12-09 | 원본을 채우는 사람이 읽는 안내 문서를 둔다(`docs/MASTER_GUIDE.md`) — 배포판을 받은 사람이 원본을 채우며 검증에 참여하는데, 열의 뜻이 엑셀 2행의 짧은 설명과 이 설계 문서에만 있었다. 적는 것: 표 사이의 관계 · 적는 규칙 · 결과와 경고 이름마다 보는 열과 그 열이 비면 어떻게 되는지 · 시트별 열 · 지금 채울 것(효과가 큰 차례, 값마다 아는 곳) · 자주 하는 일 · 고친 뒤 확인. 근거 문서의 이름 · 쪽수와 실주문 값은 싣지 않는다. 배포판에는 브라우저로 여는 `MASTER_GUIDE.html`로 담고 끝에 그 배포판의 원본 점검 결과(`check`의 출력)를 붙인다 — "지금 채울 것"은 쓴 날의 원본이고 그 목록은 담긴 원본 그대로다 |
| 2026-12-09 | 원본 안내를 그림으로 만든 페이지를 둔다(`docs/MASTER_GUIDE.html`, `tools/make_guide.py`) — 표와 글만으로는 시트 사이의 관계 · 열과 결과의 이어짐 · 지금 빈 곳이 한눈에 들어오지 않는다. 손으로 쓰지 않고 만든다: 글은 안내의 표, 구조는 `schema.py`, 숫자는 원본을 읽어 센다(같은 내용을 두 번 적지 않는다). 담는 것: 원본의 지금 상태 · 표 사이의 관계 · 결과 한 줄이 만들어지는 길 · 결과 ↔ 열(눌러 보는 지도) · 무엇을 채우면 되나(아는 곳으로 거른다) · 안내 글 전체(1절의 글 나무는 글 자리에 상자와 선으로 그린다 — 들여쓴 깊이가 위 · 아래 시트이고, 정의의 "없으면 오류"인 관계와 다르면 만들지 못한다). 파일 하나로 열린다(바깥 글꼴 · 스크립트 없음). 안내의 "원본 열" 칸은 `시트.열`로 적는다 — 지도가 그 이름으로 잇고, 정의에 없는 이름이면 만들지 못한다. 페이지의 숫자는 만든 날의 원본이고, 배포판은 담긴 원본으로 다시 세어 같은 페이지를 담는다 |
| 2026-12-10 | 원본 안내 4절에 열마다의 풀이를 단다 — 표의 한 줄("최대 starts/h · Starts · Check")로는 그 값을 아는 곳(연구소 · 삼보)에 "이 값이 왜 필요한가"를 설명하지 못한다. 3절의 결과 · 경고가 읽는 열 63개에 풀이 45개(짝인 열은 묶는다)를 달고, 풀이 하나는 네 줄이다: 무엇인가 · 사이징에서(어느 판정이 무엇과 견주나, 넘으면 어떻게 되나) · 없으면 · 물을 것(누구에게 무엇을 — 뜻이 확인필요인 값은 그 물음까지). 규칙 코드에서 확인한 동작만 적고, 근거 문서의 이름 · 쪽수와 실주문 값은 싣지 않는다(식의 보기는 지은 숫자다). 읽지 않는 열(3.5절) · 설명 열에는 달지 않는다. 페이지에서는 지도에서 그 열을 누르면 나오는 칸에 함께 나온다. 결과가 읽는 열에 풀이가 없거나 꼴이 어긋나면 시험 · 도구가 막는다 |
| 2026-12-10 | 멀티턴 사이징을 한 페이지로 보이는 자료를 둔다(`docs/MULTITURN_SIZING.html`, `tools/make_sizing_page.py`) — 시연 미팅에 오는 사람이 미리 읽는다. 전하는 말은 하나다: **master만 잘 갖춰져 있으면, 밸브 한 줄을 넣는 것으로 계산식이 사이징을 한다.** 페이지는 탭 둘(직결 · Gearbox — 사용자: 직결 탭과 gearbox 탭)이고 탭마다 상자 셋이다 — 위에 Input(입력 양식의 칸 + Batch settings, 이름과 값), 가운데 Sizing(master의 표 + 계산식 한 줄씩 + 판정 한 줄씩 — 식의 이름은 Input에서 온 것과 master에서 온 것 두 색, 오른쪽에 예시의 값 · 결과), 아래에 Result(고른 조합과 네 값). 표 위주의 첫 판(`15bafee`)과 흐름도 · 칩 · 카드의 둘째 판(`520d91c`)은 복잡해서 버렸다(사용자: 가운데 함수 같은 상자 하나, 그 위는 Input 그 밑은 결과 — 덧붙이지 않는다). 예시는 탭마다 지어낸 한 줄(`templates/example_batch.xlsx`의 직결 줄 `EXAMPLE-1` · 베벨기어 줄 `EXAMPLE-3` — part-turn 웜기어 줄은 쓰지 않는다)이고 숫자는 손으로 적지 않는다 — 그 줄을 사이징해 엔진이 낸 값을 싣는다. 판정은 경고 이름 17가지를 빠짐없이 싣는다(사용자) — 판정마다 견주는 식, 견주는 값을 낸 수식(식 · 엔진이 숫자를 넣은 식과 결과 · 그 수식의 뜻 — 요구 토크 = Valve required torque × (1 + Seating %) ÷ (1 + Included %) = 250 × (1 + 0%) → 250.0 N·m), 그 예시에 엔진이 낸 줄(결과 + 값이 든 사유 글 — 하나도 빼지 않는다), 판정의 뜻(무엇을 보는 판정이고 걸리면 어떻게 되는가)이다(사용자: Check에 어떻게 계산됐는지 수식과 값, 그 수식의 의미 — 견주는 식과 사유 글만 실은 판은 수식이 없다고 돌려보냈다). 뜻은 규칙 본문을 읽고 사람이 쓴다. 그 예시에서 줄이 나오지 않는 판정은 어느 때 나오는지를 적는다. 후보 수 · 순위 표 · 가격 금액 · 근거 문서의 이름 · 쪽수 · 실주문 값은 싣지 않는다. 한국어 · 용어는 화면의 SST 영어 그대로. 멀티턴만 다루고 배포판에는 담지 않는다 |
| 2026-12-10 | `Flanges`에 ISO 5210의 표 전체(F05–F60 열둘 — 최대 토크 · 추력 · 볼트 원 · 볼트)를 싣는다 — 규격의 값이라 제조사에 물을 것이 아니다. 값은 볼트의 ISO 5210 노트(규격 Table 1 · 2와 대조한 표)에서 옮겼고, 적혀 있던 아홉 행의 값과 어긋나는 것이 없었다. F20은 ISO 5210 · ISO 5211 어느 표에도 없는 이름이라 싣지 않는다(삼보에 묻는다 — 경고는 그대로다). ISO 5211(part-turn)의 행은 싣지 않았다 — 이 시트는 이름의 기준표로만 쓰고(값은 읽지 않는다), 같은 이름의 한도가 규격마다 달라 (F10: ISO 5210 100 N·m · ISO 5211 500 N·m) 값을 읽는 판정이 생길 때 어느 규격의 행을 볼지와 함께 정한다(같은 날 아래 행에서 정했다) |
| 2026-12-10 | 판정 `Flange rating`을 더한다 — 밸브 쪽 플랜지의 규격 한도를 조합의 정격 토크 · Resultant thrust와 견준다(Multi-turn 줄은 ISO 5210의 토크 · 추력, Part-turn 줄은 ISO 5211의 토크). ISG p.66–67이 사람이 하라고 적은 확인이다: 사이징 도구는 맞는 플랜지를 가리키지 않으니 조합의 출력 토크(나사 스템 게이트 밸브는 resultant thrust도)를 부록의 표와 견준다. SST에는 없는 판정이다. 줄에 Flange가 있으면 그 플랜지(밸브의 플랜지), 없으면 조합이 내는 플랜지마다 한 줄. OK 아니면 Check만 낸다 — 제조사 정격이 제 플랜지의 규격 값을 넘는 일이 흔하다(원본의 MA01–03 토크표 162칸 가운데 84칸, 출력 플랜지가 적힌 기어 8종 모두). 요구는 한도 안이고 정격만 넘으면 설정 토크를 낮추거나 밸브메이커에 정격을 알리고, 요구부터 넘으면 밸브 플랜지를 밸브메이커에 확인한다. 한도를 모르면(그 규격에 그 이름의 행이 없다 — F20 · 한도가 빈 칸 · 조합의 플랜지가 빈 칸) 판정을 내지 않는다. 볼트 원의 mm는 따로 견주지 않는다 — 이름이 볼트 원과 볼트를 정하므로 이름을 견주는 Adaption이 곧 그 비교다. SST의 입력 Flange rated torque는 무엇을 하는지 확인하지 못해 넣지 않는다. `Flanges`에 ISO 5211의 표(F03–F100 열여섯 — 최대 토크, 추력은 `N/A`, 볼트 원 · 볼트는 문서로 확인한 F07–F16만)를 싣고, 엔진이 이 시트를 `Catalog.flanges[(규격, 이름)]`로 읽는다. 순위 가격 · Matched에 드는 조합은 그대로다 — 같은 순위(=n) 안에서 요구 시간과의 가까움이 같을 때만 경고가 적은 조합이 앞에 온다. 요구 시간이 없는 줄은 가까움이 모두 같으므로, 그런 줄에서는 맨 위에 오는 속도가 바뀔 수 있다(실견적 세기에서 12줄 — 9절). 이 차례는 그대로 둔다(사용자 결정 2026-12-10). Warnings 보기의 이름은 16 → 17개 |
| 2026-12-13 | 원본을 카탈로그로 채운다(사용자 요청 — 12-11 회의에서 액추에이터 자료가 1순위). 근거 문서는 NOAH MA 카탈로그 국문(2026-01) · 영문(2026-05)과 삼보 카탈로그 2020이고, 옮긴 값 · 견준 값 · 넣지 않은 값은 보고서 `docs/reports/2026-12-13_master_catalog_fill.md`에 쪽수와 함께 적었다. MA04–06 모델 행은 영문의 Base 표대로 넣는다: MA04 F25 · F30, MA05 F35, MA06 F40. 국문 표는 MA04 F25 · MA05 F30 · MA06 F35 · MA07 F40으로 적었는데, 영문의 모델 번호(MA001–022)가 크기마다의 모터 수(3 · 3 · 4 · 4 · 4 · 4)와 맞고, F30 · F35 · F40의 최대 토크(3,920 · 7,840 · 15,680 N·m)가 MA04 · MA05 · MA06 토크표의 최대와 같으며, 토크표에 MA07이 없다 — 국문 표가 한 칸씩 밀린 것으로 읽는다(열린 질문 11에 NOAH 확인이 남는다). 삼보 기어는 Technical Data(p.184–191 베벨 · p.194–202 웜)의 출력 플랜지 · 보어(웜 Bore · 베벨 KEY) · 스템(베벨 TW)을 넣는다. 기어 입력 플랜지 · 입력축은 넣지 않는다 — M · O · V 선정표(p.20)는 입력 플랜지를 F10–F40 가운데 액추에이터에 맞춰 고르는 목록으로, 입력축을 최대 지름(Max ΦD)으로 적는다. 원본의 두 열은 플랜지 하나 · 축 지름 하나를 견주므로, 최대 지름을 그대로 넣으면 더 가는 축으로 붙일 수 있는 조합까지 걸러진다(열린 질문 2) |
| 2026-12-13 | Thrust 베이스 최대 토크(`Actuators.thrust_max_torque_nm`)에 카탈로그 베이스 표(MA p.8)의 최대토크를 Key 베이스와 같은 값으로 적는다(사용자 결정). 표는 최대토크를 모델 · 플랜지마다 하나만 적었고 그 머리 글에 베이스 이름이 없다 — 베이스 이름은 치수 열(Key · Screw)에만 붙었고, F25 · F30은 같은 Key · Screw 치수에 최대토크가 달라 토크가 키 · 보어가 아니라 플랜지를 따른다. 그 값이 넘으면 안 되는 한도인지는 그대로 확인필요라(열린 질문 1), 깎은 정격으로 모자라고 모터 최대 토크로는 되는 직결 thrust 조합은 Fail이 아니라 Check다. 지어낸 줄로 견주면 1순위는 그대로이고, 직결 thrust 줄마다 붙던 "THRUST 최대 토크 미확인"이 없어진다(learn.md M10) |
| 2026-12-13 | 베이스의 스템 최소 · 보어 최소(`Actuators.thrust_stem_min_mm` · `key_bore_min_mm`, 7행)에 0을 적는다(사용자 결정). 구동부(Thrust 베이스의 스템 너트 · Key 베이스의 보어)는 가공하지 않은 채 와서 스템 · 축이나 기어 입력축에 맞춰 깎으므로 아래 한도가 없다 — ISG p.90–91, SST 결과(NRS · RS dia. max)와 NOAH 카탈로그 베이스 표도 최대만 적는다. 빈 칸은 미확인이라 0과 섞지 않는다. 지어낸 줄로 견주면 1순위 · Matched 수는 그대로이고 직결 줄의 "최소 치수 미확인"이 없어진다(learn.md M12) |
| 2026-12-13 | 기어 입력 열을 카탈로그의 꼴로 바꾼다(사용자 결정 — 형식이 다르다고 비워 두지 말고 구조를 바꿔 채운다). 삼보 M · O · V 선정표(p.20)는 기어마다 붙는 입력 플랜지 여럿(F10 · F14 · F16 · F25 · F30 · F35 · F40, Support Type은 F30까지)과 입력축 최대 지름(Max ΦD)을 적는다 — `Gearboxes.input_flange`(하나) → `input_flanges`(목록), `input_shaft_mm`(지름) → `input_shaft_max_mm`(최대 지름). 짝(`ActuatorModel.mates`): 모델 플랜지가 목록에 없으면 거른다. 보어는 기어 입력축에 맞춰 깎으므로(ISG p.90–91) 최대 지름이 보어 최대 안이면 붙는다. 최대 지름이 보어 최대보다 굵으면 기어가 더 가는 축으로 나와야 붙는데 카탈로그는 최대만 적는다 — 거르면 될 수도 있는 조합을 잃고, OK로 두면 안 될 수도 있는 조합을 권하므로 Check(확인필요)로 남긴다. 가장 굵은 축도 보어 최소에 못 미치면 거른다. 위 12-13 행의 "기어 입력 플랜지 · 입력축은 넣지 않는다"를 바꾼다(learn.md M11) |

## 3. 데이터 — 평범한 표 (`master/`, 정의는 `sizing/master/schema.py` 한 곳)
**규칙**
- 빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0. 셋을 섞지 않는다.
- 값은 그 값이 달린 대상의 표에 한 번 둔다. 자식 표에는 부모를 가리키는 키 열만 있고 부모 표의 열을 다시 적지 않는다(스키마 시험이 막는다).
  자식이 부모 값을 "물려받는다"는 것은 부모 표의 행을 찾아 읽는다는 뜻뿐이다.
- 예외 표는 없다. 어떤 값이 크기마다 다르다고 밝혀지면 그 열을 크기 표로 내린다(스키마 한 줄 + 열 옮기기).
- 시트마다 키가 하나다(굵은 열). 시트 사이 관계는 열에 선언한다(`Column.ref`): 부모 행(`parent`)이 없으면 오류, 다른 표의 값(`lookup`)이 없으면 경고.
- 1행 열 키, 2행 짧은 설명과 단위, 3행부터 값. 1행이 정의와 다르면 그 시트는 읽지 않고 오류로 알린다. 출처 · 메모 열은 없다.
- 짧은 목록은 한 칸에 `|`로 적는다(전압 · 주파수 · 출력 플랜지 · 옵션 대상).
- 사이징 시트 일곱(계열 · 크기 · 모델 · 토크표 · 기어 계열 · 기어 · 옵션)에 열을 더할 때 고치는 곳은 둘이다: 스키마의 열 한 줄 +
  엔진 객체(`catalog.py` · 옵션은 `configuration.py`)의 같은 이름의 칸 한 줄. 행을 객체로 옮기는 길이 하나(`from_columns` — 칸 이름 = 열 이름)라서
  그렇다. 한쪽만 더하면 시험(`test_schema.py`)이 어느 열 · 어느 칸(어느 클래스 · 어느 시트)인지 알린다 — 빈 목록으로만 남는 칸도 잡는다.
  가격 시트 다섯(`PriceBook`이 행을 직접 읽는다)은 이 길이 아니다 — 열을 더하면 읽는 코드도 고친다.
  모델 · 기어가 부모 행(크기 · 계열)에서 넘겨받는 이름(`__getattr__`)과 같은 이름의 칸 · 속성을 제 클래스에 두지 않는다(같은 시험이 막는다 —
  제 칸이 부모 값을 말없이 가린다. 기어의 `gear_type`만 일부러 겹친다: 계열의 종류가 클래스를 고르므로 늘 같은 값이다).
  모델의 베이스 열(`thrust_*` · `key_*`)만 `ActuatorModel.from_row`에서 `Base`에 담는 줄이 하나 더 있다. 엑셀 1행에 열을 넣는 일은 사람이 한다.

**시트**
| 파일 | 시트 (키) | 한 행 | 적는 값 |
|---|---|---|---|
| `sizing.xlsx` | ActuatorRanges (range) | 계열 (MA) | 제조사 · 외부 이름 · turn type · 기본 선택 · 상 · Hz · 표준/옵션 전압 · 듀티 정격 · IP · 주위온도 · Ex d · max starts/h · max turns · 모듈레이팅 토크 % · stall 배수 · 표준 핸들 · 기본 제어 표기 |
| | ActuatorSizes (size) → 계열 | 크기 (MA01) | 무게 · 사이드/탑 핸들 비 · 지름 (없는 핸들은 N/A) |
| | Actuators (size, flange) → 크기 | 모델 (MA01 F10) | Thrust 베이스(최대 추력 · 스템 최대/최소 · 최대 토크) · Key 베이스(보어 최대/최소 · 최대 토크) |
| | ActuatorSpeeds (size, phase, kW, Hz, rpm) → 크기 | 토크표 한 칸 | 최대 · 정격 토크 |
| | GearboxRanges (series) | 기어 계열 (SBWG · SB-V · SB-VH) | 제조사 · 종류(worm/bevel) · 입력(M · O · V) · IP · Ex d |
| | Gearboxes (gearbox) → 기어 계열 | 기어 한 종 | 비 · MA · 최대 입력/출력 · 최대 추력 · 최대 입력 rpm · 입력 플랜지(붙는 것 모두) · 입력축 최대 지름 · 출력 플랜지 · 보어 · 스템 · 무게 |
| | Flanges (standard, flange) | ISO 5210 · ISO 5211 플랜지 | 규격 한도(최대 토크 · 추력 — Flange rating이 읽는다) · 볼트 원 · 볼트(사람이 보는 값) |
| | Options (option) | 옵션 | 묶음 · 쓸 수 있는 계열 · 크기 / 안 되는 크기 · 자동으로 붙는 조건(`added_when`) · Item name 표기 · 모듈레이팅 정격 점검 · 조건 글 |
| `prices.xlsx` | Meta (item) | 가격표 이름 · 날짜 · 통화 · 기준 | |
| | ActuatorPrices (size, kW) · OptionPrices (option, applies_to) · GearboxPrices (gearbox) · Customers (customer) | 가격 (내부) | 크기 × kW · 옵션(`*` · 계열 · 크기 중 가장 구체적인 것) · 기어 원가 × 배율 · 고객 배수 |

- 기어의 종류(웜 · 베벨)는 시트가 아니라 계열의 `gear_type`이 정한다. 그 종류에 없는 칸은 `N/A`다(웜: 최대 추력 · 스템) — 빈 칸이면 경고.
  웜의 입력 회전(Turns to close)은 열이 아니라 계산이다: 비 × 회전각 ÷ 360(90°면 비 ÷ 4).
- 옵션이 자동으로 붙는 조건은 `Options.added_when` 한 열이다: `duty=Modulating` · `enclosure=Explosionproof` · `supply=option`(옵션 전압). 붙지 않는 옵션은 `N/A`.
- 조합(액추에이터 × 기어)과 옵션 가능 여부는 계산한다. 기어 짝은 모델 출력 플랜지가 기어 입력 플랜지 목록에 있고, 기어 입력축 최대 지름이 key 보어 안이면 맞다
  (보어 최대보다 굵으면 더 가는 축이 되는지 확인필요).
- 설명만 하는 열(`Column.info`: 제조사 · 설명 · 조건 글 …)은 빈 칸으로 세지 않는다.

**점검** (`sizing/master/checks.py` — 읽을 때마다 전부 돈다)
- 오류(Match를 막는다): 못 읽는 값 · 겹친 키 · 빈 키 · 정의와 다른 열 머리 · 없는 시트 · 부모 행이 없는 자식 · 부모를 가리키는 칸이 빈 자식
  (계열이 빈 크기 · 기어 계열이 빈 기어) · 2행(설명 · 단위 행)에 적힌 값 · 0 이하의 rpm · kW · 토크 · 기어 비 · MA · stall 배수 ·
  모듈레이팅 비율 · 고객 배수(`checks.POSITIVE`) · 숫자가 아닌 전압 항목(`380,440`) · 허용값이 아닌 상 · 주파수 항목.
  열 수 없는 파일(저장 중 · 깨진 엑셀)은 그 원본의 오류 한 줄이 된다 — 프로그램은 멈추지 않는다.
- 경고: 다른 표에 없는 값(플랜지 · 옵션 대상 · 가격 행의 크기 …), 모델 행(`Actuators`)이 없는 크기, 가격 행이 없는 토크표 (크기, kW) · 기어 · 옵션,
  기본 배수(`*`) 행이 없는 고객 표, 값 규칙
  (정격 ≤ 최대 · MA < 비 · 입력 × MA ≈ 출력 · TW ≥ KEY · 배율 ≥ 1 · 가격 > 0 …), 옵션 전압이 있는 계열이 있는데 `supply=option`으로 붙는 옵션이 없다,
  종류에 없는 기어 칸이 `N/A`가 아니다, 종류가 빈 기어 계열.
- 빈 칸(미확인)은 시트 · 열별로 센다. `python -m sizing check`와 Data Admin이 같은 목록을 보인다.

**지금 내용 (2026-12-05)**
- 예제 줄(E1–E3)의 행에 NOAH BACK DATA(2024-02-15)의 MA 토크표 · 삼보 기어 · 가격을 더했다: 계열 1 · 크기 6 · 모델 3 · 속도 378
  (MA01–06 × kW × 50/60 Hz) · 기어 계열 3 · 기어 52(웜 29 · 베벨 23) · 플랜지 28(ISO 5210 열둘 · ISO 5211 열여섯) · 옵션 3 / 액추에이터 가격 22 · 옵션 가격 1 · 기어 가격 38 · 고객 1.
  - 토크표는 카탈로그 토크표와 칸마다 같다(378칸). BACK DATA에만 있는 두 칸(MA03 7.5 kW 46/56 rpm)은 넣지 않았다.
  - BACK DATA에 없는 값은 빈 칸이다: 새 속도 행의 정격 토크, 새 기어의 출력 플랜지 · 보어 · 스템 · 무게, MA04–06의 무게 · 사이드 핸들 비.
  - 넣지 않은 것: MS(최신 토크표를 받은 뒤), 옵션 가격(INCHING — Options에 없는 옵션), 기어 사양이 없는 가격 행 셋.
- MA04–06은 크기 · 토크표 · 가격은 있고 모델 행(`Actuators`: 출력 플랜지 · 베이스)이 없었다 — 2026-12-13에 카탈로그로 넣었다(아래).
- 시험 고정본은 둘이다: `tests/fixtures/master/`(예제 E1–E3의 행뿐) · `tests/fixtures/master_backdata/`(2026-12-05의 `master/` 그대로, 실견적 대조가 쓴다).
  사람이 `master/`에 행을 더해도 시험은 깨지지 않는다.
- 점검(2026-12-13): 오류 0, 경고 3(출력 플랜지 F20이 Flanges에 없다 — 베벨 3 · 웜 6 · 가격 행이 없는 기어 14종 · 가격 행이 없는 옵션 EXP · HV600), 빈 칸 576칸
  (새 속도 행의 정격 토크 333, 기어 입력 플랜지 · 축 · 최대 입력 rpm · 무게 각 52, ISO 5211 플랜지의 볼트 원 11 …).
  채우기 전(2026-12-05 – 12-12)은 경고 4(모델 행이 없는 크기 MA04–06 포함) · 빈 칸 692칸이었다.
- 예제 세 줄(`templates/example_batch.xlsx`, 2026-12-13 원본): 첫 줄(직결)은 OK다. 둘째 · 셋째 줄(웜 · 베벨)의 Check는 기어 입력 플랜지 · 축의 빈 칸(Adaption)과 Flange rating이다. 빈 칸은 사람이 채우면 풀린다.
  Flange rating의 Check만 빈 칸이 아니다 — 요구 · 정격 토크가 플랜지의 규격 한도를 넘는다는 계산의 결과라, 채워도 남는다.
  아래 한도가 없는 베이스는 최소에 `0`을 적는다(빈 칸은 미확인이다) — MA01–06이 그렇다(아래).
- 나머지(MS · 옵션 · 빈 칸)는 사람이 채운다.

**카탈로그로 채움 (2026-12-13)** — 옮긴 값마다의 쪽수 · 견준 값 · 넣지 않은 값은 보고서 `docs/reports/2026-12-13_master_catalog_fill.md`에 있다.
- `Actuators` 4행: MA04 F25 · MA04 F30 · MA05 F35 · MA06 F40 — Thrust 베이스 최대 추력 · 스템 최대, Key 베이스 보어 최대 · 최대 토크(NOAH MA 카탈로그 영문 p.8, 2절의 결정).
  스템 최소 · 보어 최소는 0이다(아래). MA04–06이 후보가 된다(MA04는 플랜지 F25 · F30의 두 모델).
- `Actuators` 7행의 Thrust 베이스 최대 토크: 카탈로그 베이스 표의 최대토크(모델 · 플랜지마다 한 값)를 Key 베이스와 같은 값으로 적었다 — 사용자 결정(2026-12-13, 2절 · learn.md M10).
- `Actuators` 7행의 스템 최소 · 보어 최소: 0을 적었다 — 구동부(스템 너트 · 보어)를 스템 · 축에 맞춰 깎아 아래 한도가 없다(ISG p.90–91, 카탈로그는 최대만 적는다) — 사용자 결정(2026-12-13, 2절 · learn.md M12).
- `Gearboxes`: 웜 26종의 출력 플랜지 · 보어, 베벨 18종의 출력 플랜지 · 보어(KEY) · 스템(TW) — 106칸(삼보 카탈로그 2020 Technical Data p.184–191 · 194–202).
  `GearboxRanges` SBWG의 외함 IP67(p.90). 출력 플랜지 · 보어 · 스템은 이제 52종 모두 찼다.
- 이미 있던 값은 하나도 바꾸지 않았다 — 견준 것: 토크표 378칸(국문 · 영문 p.3), MA01–03 베이스 · 플랜지 볼트 원(p.8), 계열 값(p.2–4 · 7 · 8),
  기어 52종의 비 · MA · 최대 입력 · 최대 출력 · 추력과 출력 플랜지 · 보어 · 스템 252칸. 다른 칸은 없다(SB-V5HM 기어비 6.56 · 카탈로그 6.55556은 같은 59/9의 반올림이라 그대로 둔다).
- 넣지 않은 것: 기어 입력 플랜지 · 입력축(2절의 결정 · 열린 질문 2), 기어 무게 · 최대 입력 rpm · 방폭(카탈로그에 M · O · V 입력의 값이 없다),
  MA starts/h · stall 배수 · 최대 회전수 · 무게 · MA04–06 핸들 비 · 핸들 지름(두 카탈로그에 없다), 원본에 없는 삼보 기어 23종(베벨 SB-VS10 · VS20 · V0 · V9 · V9H · V10 · V10H와
  C형 아홉, 웜 SBWG-10 · 11 · 11-1S · 12 · 12-1S · 13 · 13-1S — 원본에 사양 행도 가격 행도 없다), 리니어 키트 ML1–ML5(Linear는 도구의 범위 밖이다).

**채우는 길**: 엑셀에 행을 더한다 → `python -m sizing check` 또는 Data Admin [Reload] → 오류 · 경고 · 빈 칸을 본다. 불러오기 단추 · 불러온 기록은 없다 —
읽을 때마다 점검하고, 읽은 뒤 파일이 바뀌면 [Match]가 "[Reload]로 다시 읽는다"로 막힌다.
한 크기를 더할 때 고치는 곳: `ActuatorSizes` 1행 · `Actuators` · `ActuatorSpeeds` · `ActuatorPrices`.
원본을 채우는 사람이 읽는 안내는 `docs/MASTER_GUIDE.md`다(열마다 쓰이는 결과 · 경고, 비면 어떻게 되나, 결과가 읽는 열의 풀이 — 무엇인가 · 사이징에서 · 없으면 · 물을 것, 지금 채울 것). 열 · 경고 이름 · 빈 칸일 때의 동작을 바꾸면 그 문서도 고친다 —
빠진 열 · 없는 이름은 시험(`tests/test_master_guide.py`)이 알리고, 글(쓰이는 곳 · 비어 있으면 · 지금 채울 것)은 사람이 맞춘다.
그 안내를 그림으로 만든 페이지가 `docs/MASTER_GUIDE.html`이다(`python -X utf8 tools/make_guide.py`) — 안내 글을 고치면 다시 만든다(시험이 견준다).
멀티턴 사이징을 한 페이지로 보이는 자료는 `docs/MULTITURN_SIZING.html`이다(`python -X utf8 tools/make_sizing_page.py [--master 폴더] [--out 파일]`) — 탭마다 예시 한 줄(직결 · 베벨기어)을 그 원본으로 사이징해 만든다(프로젝트 파일을 쓰지 않는다). 페이지의 숫자는 만든 날의 원본 것이라 원본 · 규칙 · 틀을 고치면 다시 만든다. 엔진이 도구의 표(식 `FORMULAS` · 판정 `CHECKS`)에 없는 계산 근거 · 경고의 이름을 내면 만들기를 멈춘다 — 그 표에 한 줄을 더한다(판정에는 뜻 `why`도 적는다 — 비면 멈춘다).

## 4. 엔진 (`sizing/domain/`, 순수 코드)
- **나무** (`catalog.py`): ActuatorRange → ActuatorSize → ActuatorModel · Speed, GearboxRange → Gearbox(WormGearbox · BevelGearbox —
  계열의 `gear_type`이 정한다). 자식은 부모 객체의 값을 그대로 읽는다(`model.ip` = 계열의 IP, `gearbox.ip` = 기어 계열의 IP —
  부모 클래스에 칸을 더하면 자식에서 바로 읽힌다). 값마다 출처를 따라가는 장치는 없다.
- **요구** (`requirement.py`): `Requirement` = 밸브 줄(SST Batch 표 A–V) + 그 줄의 설정. 줄의 설정 = Batch settings + 줄이 덮어쓴 칸
  (`line_settings`, `LINE_INPUTS` — SST `a_*` 줄 속성). 밸브 SF · 커플링(Batch 표 열)도 같은 규칙(줄 값 ?? Batch settings)이다.
  줄 입력의 검증은 서비스의 한 곳(`SizingSession._stored_input`)이다 — 격자 칸 · 폼 · 입력 엑셀이 같이 지난다.
- **조합** (`combination.py`): DirectDrive(multi-turn 직결) · GearedDrive(베벨 = multi-turn, 웜 = part-turn). 확실히 안 되는 기어 조합은 평가 전에 거르고 이유별로 센다.
- **규칙** (`rules.py`): RQM Warning마다 규칙 객체 하나, `STEPS` 차례 = 판정 · 계산 근거 차례. 근거(코드 docstring에 쪽수를 적는다):
  | 규칙 | 근거 |
  |---|---|
  | 요구 토크 · 추력 = 값 × (1 + Required 또는 Modulating %) ÷ (1 + Included %) | `docs/sst.md` (SST 사용 안내서 7쪽) · ISG p.54–55 |
  | 모듈레이팅 추력: 추력 한도를 넘으면 Fail, 안 넘어도 Check(원본에 모듈레이팅 추력 정격이 없다) | `docs/sst.md` (Mod. thrust 칸) |
  | Gearbox RPM: 액추에이터 rpm > 기어 최대 입력 RPM이면 Check — 떨어뜨리지 않는다. 값이 있을 때만 | `docs/sst.md` (SST 사용 안내서 9쪽) |
  | Limited turns: 액추에이터 회전수 > 계열 `max_turns`이면 Check. 값이 있을 때만 | `docs/rqm.md` (RQM Warnings) |
  | Linear speed = Stroke length ÷ 작동시간 (mm/sec) — Stroke length가 있는 Multi-turn 줄만. 표시 값이다 | `docs/sst.md` (Batch 표 AR열 — 넣는 값은 확인필요) |
  | Thrust compensation base: 직결 thrust 베이스 줄의 스템 속도 ≥ 계열의 추천 속도(gate · globe)이면 Check — 떨어뜨리지 않고, 미만이면 판정 줄이 없다(견준 값은 계산 근거에 남는다). Type이 gate · globe가 아니면 낮은 쪽과 견준다. 값이 있을 때만 | NOAH MA 카탈로그 p.4 · MS p.4 · p.9. 이상 · 이하는 원문서에 없다(확인필요) |
  | Rim pull: Max rim pull을 받았는데 원본에 림풀을 낼 값이 없다 → Check | `docs/rqm.md` (RQM Warnings · Handwheel 탭) |
  | Coupling type: 아는 이름(`requirement.COUPLING_KINDS`)만 그 뜻대로, 모르는 글자는 추력 요구로 정하고 Check | `docs/sst.md` (고르는 목록) |
  | MAST는 stall과 비교 (stall = 모터 최대 토크 × 기어 MA × 계열 stall 배수). 배수가 비면 ISG 1.5–2배 띠로 본다 — 2배로도 MAST 안이면 OK, 아니면 Check(사유 글은 1.5배로도 넘는지 · 2배일 때만 넘는지를 나눠 적는다). 떨어뜨리지 않고 순위를 바꾸지 않는다. MAST 추력을 받고 밸브 추력 · 토크가 없으면 비교하지 못했다고 Check | ISG p.56–57 |
  | Turns: 적은 값이 먼저다. 비면 Stroke length ÷ 리드, 리드 = Stem pitch × Stem starts. 셋 중 하나라도 없으면 Turns가 없는 줄이다 — Starts를 1로 보지 않는다 | ISG p.70–71 · 데이터 규칙 |
  | 웜기어 조합 최소 작동시간 5 s (베벨 조합에는 없다) | ISG p.61 |
  | 작동시간 구간 = 요구 × (1 − Tol−) … × (1 + Tol+), % of Seating, Resultant thrust | `docs/sst.md` (SST 확인) |
  | Requires gearbox Any → 직결 먼저 | ISG p.84 |
  | 같은 순위 가격 → 요구 시간에 가까운 속도 | ISG p.70 |
  | 모듈레이팅 정격 = 베이스 한도로 깎은 액추에이터 토크 × 계열 모듈레이팅 % (기어 조합은 그 값을 기어로 올린다). 비율이 비면 Check. 깎은 값으로만 모자라고 모터 최대로는 되면 시팅 토크처럼 Check | 계열 행의 `modulating_torque_pct` |
  | 출력 플랜지: 조합의 플랜지가 빈 칸이면 Check(미확인), `N/A`거나 다르면 Fail (Adaption allowed · Match torque only면 Check) | RQM p.98 · 데이터 규칙 |
  | Flange rating: 밸브 쪽 플랜지의 규격 한도(Multi-turn 줄은 ISO 5210의 토크 · 추력, Part-turn 줄은 ISO 5211의 토크) ≥ 조합의 정격 토크 · Resultant thrust이면 OK, 넘으면 Check — 떨어뜨리지 않는다. 줄에 Flange가 있으면 그 플랜지, 없으면 조합의 플랜지마다 한 줄. 한도를 모르면 판정 줄이 없다 | ISG p.14 · p.66–67 · 표 p.88 · p.93 |
  | 직결 Coupling dimension: 베이스 최소 – 최대 안이면 OK. 최소가 빈 칸이면 최대 안이어도 Check(미확인) — 기어 짝(`mates`)과 같다 | `docs/sst.md` (Coupling Max/Min dimension) · 데이터 규칙 |
  | 기어 짝(Adaption): 모델 플랜지가 기어 입력 플랜지 목록에 있고 기어 입력축 최대 지름이 key 베이스 보어 최소 – 최대 안이면 OK. 목록에 없거나 가장 굵은 축도 보어 최소에 못 미치면 평가 전에 걸러진다. 최대 지름이 보어 최대를 넘으면 Check — 기어가 더 가는 축으로 나오는지 카탈로그에 없다(확인필요). 빈 칸이 있으면 Check. 사유에 견준 값과 원본에 없는 값을 적는다 | 삼보 카탈로그 p.20 · ISG p.90–91 · 데이터 규칙 · 10절의 2 |
  | 토크 스위치 설정(판정 없음 — 표시 값): 필요 = 요구 토크 ÷ MA, 상한 = 정격 ÷ MA(직결은 ÷ MA 없이), % = ÷ 모터 최대 토크 | ISG p.56 · 80–81. MA의 눈금 기준 · 설정 범위는 확인필요 — 그래서 판정하지 않는다 |
- **견주기**: 요구와 한도는 `values.at_least` · `at_most`로 견준다 — 10억분의 1 안쪽은 같은 값이다(170 × 1.1 = 187.00000000000003이 정격 187에서 떨어지지 않게).
  평가 전 거르기(`GearedDrive.screen`)와 Product options의 모듈레이팅 점검도 같은 잣대다.
- **제품 사실은 데이터다**: 모듈레이팅 % · stall 배수 · max starts/h · 완충 베이스 추천 속도 · 기어 방폭 · 계열 외부 이름 · 기본 선택 계열 · 기본 제어 표기 ·
  옵션 Item name 표기 · 모듈레이팅 정격 점검 · 옵션이 붙는 조건. 빈 칸이면 조용히 기본값을 쓰지 않고 Check다.
- **사유 글**: 원본의 물건 이름으로 무엇이 비었는지만 말한다("MA02 F14 THRUST 최대 토크 미확인"). 출처 · 문서 이름 · 제조사 꼬리표는 없다.
  기어 짝(Adaption)은 견준 값을 다 적는다("SBWG-01-1SM 입력 플랜지 F10 = MA01 F10 · 입력축 최대 25 mm, MA01 F10 NON-THRUST 허용 0–30 mm") —
  빈 칸이 있으면 끝에 "원본에 없는 값: 기어 입력 플랜지 · 입력축, 베이스 보어 최소"처럼 그 이름을 적고, 입력축 최대가 보어 최대를 넘으면
  "축을 30 mm 이하로 낼 수 있는지 확인필요"를 적는다.
  숫자는 그 줄의 Batch 단위와 이름으로 찍는다(`units.Quantity`) — 기본 단위(N·m · kN · mm)에서는 글이 그대로이고, 단위가 10배 커질 때마다
  소수 한 자리를 늘리고(kgf·m +1) 작아지면 줄인다(kgf −2). 반올림한 글자가 판정과 어긋나게 읽히면(19.08 < 19.092가 "19.1 < 19.09"로)
  바로 읽힐 때까지 자리를 늘린다(`rules._more_digits`). 계산 근거의 식은 값을 낸 길 그대로 적는다(기어 최대 입력이 걸리면 식에 보인다).
- **평가 · 순위**: `Evaluation`은 바뀌지 않는다(판정 `Check(name, status, message)` · 계산 근거 `TraceLine(label, expr, result)` · `Performance` → SST `Cb*` 이름).
  `Ranking` = 순위 가격 오름차순, 같으면 동순위 "=n", Requires gearbox가 Any이고 multi-turn이면 통과한 직결 묶음이 먼저.
  떨어진 조합(Rejected)은 가까운 차례다: 떨어진 항목 수 → 토크 모자람 → 토크 여유.
- **판정**: OK · Check · Input missing(통과, 고를 수 있다) · Not evaluable · Fail(고를 수 없다). 라벨은 `Status.text` 한 곳이다.
- **NOAH 관행은 고르기로 넣는다**(사용자 결정 2026-12-06): 엔진의 1순위는 ISG · SST 규칙이 낸 답이다. NOAH가 다르게 고르는 줄은 사용자가
  Alternatives의 Matched에서 그 조합을 고른다(`SizingSession.select` — 배치 파일에 남고 데이터시트 · 견적서가 그 조합으로 나간다).
  고를 수 있는 것은 Matched뿐이다. 엔진이 떨어뜨린 조합(Rejected)을 쓰려면 그 줄의 입력(작동시간 허용 % · 안전율)을 고쳐 다시 Match한다 —
  규칙을 건너뛰는 단추는 없다. 고르기는 화면에만 있다: 명령줄 `run`과 입력 엑셀에는 대안을 고르는 칸이 없어 늘 1순위가 나간다.
- **구성 · 가격** (`configuration.py` · `pricing.py`): 기본 옵션 = 그 줄의 Control type 카드 + `added_when`으로 붙는 옵션. Item name = 크기/kW/RPM/제어 표기/옵션/기어.
  `PriceBook.cost(Bom)` 한 곳이 원가 줄(액추에이터 → 옵션 → 기어)을 내고, 견적은 물건 값((액추에이터 + 기어) × 고객 배수)과
  옵션 값(옵션마다 × 고객 배수)을 따로 원 단위로 낸다 — 제안가 = 그 합, 금액 = 제안가 × 수량.
- **단위** (`units.py`): 종류(torque · force · length · mass · rim_pull)별 환산 한 쌍(`to_unit` · `from_unit`)과 표시 이름. kgf 상수 9.8은 여기만 있다.

## 5. 입력 (`sizing/batch.py` · `templates/`)
- **입력 양식** `templates/valve_input.xlsx` = `sizing.batch.template_bytes()` 그대로(앱의 [Input template] · `python -m sizing template`과 같다).
  - 시트 `Valves`: 1행 도움말, 2행 머리, 3행부터 밸브 줄. 양식에는 **밸브 값 16칸**(`TEMPLATE_COLUMNS`)만 있다 — Valve tag · Quantity · Type · Size · Class ·
    Turn type · Valve required torque · Valve required thrust · MAST torque · MAST thrust · Coupling dimension · Stroke length · Stem pitch · Stem starts ·
    Turns · Stroke time. 1행 도움말은 줄을 바꿔 다 보이게 적는다.
    - **열은 자리가 아니라 머리 이름으로 읽는다**(`_valves_layout`). 머리 줄 = `Valve required torque` 머리가 있는 첫 행(위에서 30행 안)이다. 열 순서를 바꾸거나
      안 쓰는 열 · 도움말 줄을 지워도 된다 — `Valve required torque` 열만 꼭 있어야 한다. 이름은 대소문자 · 빈칸 · 끝의 `:` · `[단위]`를 가리지 않는다.
    - **단위는 머리 글의 `[ ]` 안이다**(`Valve required torque [kgf.m]` — 머리 칸의 목록에서 고른다). 값이 든 토크 · 힘 · 길이 열의 머리에 단위가 없거나, 모르는 단위거나,
      같은 종류의 열끼리 다르면 오류다. 값이 없는 열의 단위는 따지지 않는다(잘못 읽을 값이 없다 — 비워 둔 MAST 칸의 머리가 Nm인 채로 요구 토크만
      kgf.m로 바꿔도 된다). 그 종류에 값이 든 열이 없을 때만 빈 열의 단위를 쓴다. 파일의 단위가 Batch 단위가 된다. 머리에 없는 종류와 결과에만 쓰는 단위(무게 · rim pull)는 지금의 Batch 단위가 남는다.
      단위가 정해진 열(`Stroke time [sec]` · `Voltage [V]` · `… [%]`)에 다른 단위를 적으면 오류다.
    - **더 필요한 열은 머리 이름을 적어 더한다**(`NAMED_COLUMNS`): 드문 밸브 값(Line ID · Coupling type · Modulating torque ·
      Modulating thrust · Safety factor torque · Safety factor thrust · Safety factor modulating torque · Safety factor modulating thrust)과
      그 줄만 다른 조건(Duty · Phase · Voltage · Frequency · Starts / hour · Enclosure type · Control type · Flange · Time − · Time + · Actuator ranges ·
      Gearbox ranges · Requires gearbox · Match torque only · Adaption allowed — Turn type은 양식에 있다). 줄 설정의 빈 칸 = Settings 값을 물려받는다.
    - 모르는 머리 · 머리 없는 열에 값이 있으면 오류다(오타 난 열의 값이 말없이 버려지지 않는다 — 적을 수 있는 열 이름을 같이 알린다). 같은 머리가 둘이어도 오류다.
    - Line ID 열이 없으면 줄 차례대로 1 · 2 · 3…을 붙인다(알리지 않는다).
    - MAST 칸: MAST torque · MAST thrust — 밸브메이커가 준 스템 한도다. 밸브 값이다(물려받지 않는다). 빈 칸 = 견주지 않는다(판정 줄이 없다).
      적은 줄은 `Mast` 규칙이 stall과 견준다(4절).
    - 스템 칸: Stem pitch(길이 단위 — inch면 1 ÷ TPI) · Stem starts(1 이상의 정수). 밸브 값이다(물려받지 않는다). Turns가 빈 줄은 Stroke length ÷ (pitch × starts)로
      Turns를 낸다. Pitch ≤ 0 · 정수가 아닌 Starts는 칸 주소와 함께 [Match]를 막는다.
    - 시트에는 머리 줄(과 도움말 줄)과 값뿐이다 — 견적 머리말 · 단위 칸을 표 위에 두지 않는다(열을 통째로 지우거나 옮겨도 깨지는 칸이 없게).
  - 시트 `Settings`: 견적 머리말(Quote Number · Revision # · Customer · Description · Assignee · Created) + 배치 공통 — `Setting | Value | Allowed values | Default`
    줄(줄 설정과 같은 항목 + Coupling type)과 안전율 표. Value가 빈 칸이면 건드리지 않는다(명령줄에서는 기본값, 앱에서는 지금의 Batch defaults).
  - 드롭다운은 고정 목록에만 건다(Turn type · 머리 칸의 단위 · Settings의 고정 목록 — 원본에서 오는 계열 · 전압 · 옵션 목록은 걸지 않는다). 목록에 없는 값은 엑셀이 받지 않는다.
- **SST Batch 표 꼴의 엑셀도 그대로 읽는다**(시트 `Table` — SST에서 내보낸 파일 · 2026-12-07 이전의 입력 양식). 값은 열 자리(A–V)로 읽고, 단위는 단위 칸
  (S2 · U2 · W2 · S3 · U3), 머리말은 1–3행이다. SST 표 뒤의 줄 설정 열(BH–BW) · 스템 열(BX–BY)은 6행 머리 글이 맞을 때만 읽고, Settings 시트가 없어도 된다.
  양식 · 화면 · 안내 글에는 이 꼴이 더 나오지 않는다 — SST 꼴은 데이터시트로만 낸다.
  - 두 꼴은 "어느 열이 어디 있는가"(`_Layout`)만 다르고 줄은 같은 코드가 읽는다(숫자 · 범위 · 단위 환산 · Line ID · 겹침 · 병합 칸 · 수식 검사는 한 벌).
  - 시트 `Valves`가 있으면 입력 양식이다. 없으면 `Table`(없으면 첫 시트)을 보고, SST 머리(A6 Line ID · I6 torque)면 SST 표, 아니면 입력 양식으로 읽어 본다.
    머리 줄을 찾지 못하면 "입력 양식이 아니다"로 읽지 않는다.
- 우선순위: 파일에 적힌 값(Settings · 줄 설정 · 단위)이 이긴다. 머리말(Quote Number …)은 배치에 이미 있으면 배치 값이고,
  파일 값과 다르면 알린다(고객이 다르면 고객 배수도 다르다).
- 틀린 값은 말없이 기본값이 되지 않는다 — "3행 G열 Valve required torque: …"로 `batch_errors`에 들어가 [Match] · `run`을 막는다.
  - 숫자: 쉼표는 천 단위(`1,234.5`)일 때만 받는다(`1,5` · `1.234,5`는 오류). NaN · 무한대는 숫자가 아니다(`requirement.number_of` 한 곳).
  - 범위: 밸브 숫자 칸은 0 이상(SST 칸 범위, `docs/sst.md`), Quantity는 1 이상의 정수, 안전율은 0 이상, 전압은 0보다 크다.
    Stroke time tolerance는 막지 않는다(Time +%가 음수면 위 끝이 요구 시간보다 짧다는 뜻이다).
  - % 칸: 엑셀 % 서식(0.2로 저장한 20%)의 **숫자**만 100배 한다. 서식에 글자로만 적힌 %(`0"%"`)와 % 서식 칸에 글자로 적힌 값(`"20"`)은 그대로 읽는다.
  - 수식 칸: 계산값이 파일에 없는 수식(엑셀이 아닌 도구가 써 넣은 수식)은 빈 칸으로 읽힌다 — 읽는 칸(머리말 · 단위 · 밸브 입력 · 줄 설정 ·
    Settings 시트)에 있으면 "3행 H열: 수식의 계산값이 파일에 없다"로 막는다(엑셀에서 열어 저장하면 풀린다). 수식이 없는 파일은 한 번만 읽는다.
  - 단위: 토크 · 힘 · 길이의 단위(머리 글 — SST 표에서는 단위 칸)가 없으면 오류다(값을 어떤 단위로 읽을지 모른다). SST 표의 빈 무게 · rim pull 칸은 기본 단위로 보고 알린다.
  - 격자 칸 · Input 탭 · Batch settings 폼도 같은 검증을 지난다. 폼의 빈 Tol. %는 0이 되지 않고 그 칸을 알린다.
  - Coupling type은 아는 이름만 그 뜻대로 읽는다(thrust · non-thrust · Thrust Base - Threaded · Bore and Rectangular/Square Key ·
    Female Square · Flat Head · Male Square). 모르는 글자는 칸 자리와 함께 알리고, 추력 요구로 thrust · non-thrust를 정한 뒤 결과에 Check로 남긴다.
- 알리기만 하는 것(`batch_issues`): 빈 Line ID를 붙였다 · 빈 Quantity(1로 바꾸지 않는다 — 견적서를 낼 때 막는다) ·
  머리말이 배치와 다르다 · SST 표에서: A–V 머리 글이 SST와 다르다(값은 열 자리로 읽는다) · 머리의 단위가 단위 칸과 다르다.
- 시트 이름(`Valves` · `Table` · `Settings`)은 대소문자 · 빈칸을 가리지 않고 찾는다. 값이 든 줄만 읽는다(서식만 있는 빈 줄 수만 개는 훑지 않는다).
- `templates/example_batch.xlsx`: 지어낸 예시 세 줄(직결 · 웜 · 베벨, 태그 EXAMPLE-n) — 실주문 값이 아니다. 첫 줄은 Turns를 비우고 Stroke length · Stem pitch · Stem starts로 내게 했고 MAST 두 칸도 첫 줄에만 적었다(비운 줄은 견주지 않는다). 셋째 줄은 더한 열 `Requires gearbox`를 보인다. `tools/make_templates.py`가 두 파일을 쓴다(시험이 견준다).

## 6. 서비스 (`sizing/service/`) — 화면과 명령줄이 부르는 한 곳
- `SizingSession` = 배치 하나. 원본(`MasterData`) · 엔진 · 구성 · 가격 · 폼(`forms.py`) · 격자 내용(`views.py`)에 일을 넘긴다.
  `SizingSession(persist=False)`는 프로젝트 JSON을 쓰지 않는다(명령줄).
- 창구는 하나지만 동작은 일의 종류대로 **조각 파일**에 나눠 담았다. 조각은 아래에서 위로 쌓인다(각 클래스가 바로 아래 클래스 위에 얹힌다):

  | 파일 · 클래스 | 맡는 일 |
  |---|---|
  | `session_state.py` · `SessionState` | 상태(`__init__` 한 곳) · 원본 읽기 · 저장 · 두 약속: 결과를 버린다(`_invalidate`) · 프로젝트가 바뀌었다(`_changed`) |
  | `session_inputs.py` · `SessionInputs` | Batch settings · 줄 읽기 · 줄 고치기 · 줄 입력의 검증(`_stored_input`) |
  | `session_import.py` · `SessionImport` | 입력 엑셀 가져오기 |
  | `session_match.py` · `SessionMatch` | [Match] · 대안 고르기 · 줄 상태 |
  | `session_product.py` · `SessionProduct` | Product options · 최종 모델 · 가격 |
  | `session_documents.py` · `SessionDocuments` | 데이터시트 · 견적서 |
  | `session_screen.py` · `SessionScreen` | 화면이 그리는 내용(Batch 격자 · 아래 패널) |
  | `session.py` · `SizingSession` | 창구 — 세션 열기(`shared` · `resume`) · 배치 파일 |

  위 조각은 아래 조각을 부르고, **아래 조각은 위 조각을 부르지 않는다**. 상태는 `SessionState.__init__`에서만 만들고, 같은 이름을 두 조각이
  정의하지 않는다(구조 시험 `test_session_slices_call_only_downwards`가 셋을 막는다 — 조각 파일의 import 방향도 본다). 새 동작은 그 일을 맡은 조각에 더한다.
  조각 안에서는 늘 `self.이름(...)`으로 부른다 — 시험이 세션 하나의 동작(`match` · `_price_of` …)을 바꿔 끼운다.
  부르는 쪽(화면 · 명령줄 · 시험)은 `SizingSession` 하나만 안다.
- `MasterData`(`master.py`): 원본 둘을 읽고 점검한다. `ready` = 다 읽었고 오류 0. `status()` = 파일마다 경로 · 시트(이름 · 행 수) · 오류 · 경고 · 한 줄 소개
  (가격은 "Price list: 이름 · 날짜 · 통화"). 못 여는 파일(엑셀 저장 중 · 동기화 중)은 오류 한 줄이다. `blank_cells()` = 시트 · 열별 빈 칸.
- 줄: `add_line` · `duplicate_line` · `delete_lines` · `update_line`(밸브 값, 숫자 칸은 숫자만) · `set_input`(줄 입력, Batch settings와 같으면 덮어쓰지 않는다,
  원본에 없는 계열 · 옵션 이름은 받지 않는다) · `edit_cell`(격자 칸 · 폼 칸 → 둘 중 하나, Batch 단위 값을 안쪽 단위로 바꾼다) · `reset(line_ids)`.
- Batch settings: `settings_choices`(고를 거리 — 전압 · 옵션 카드 · 출력 플랜지 · 계열 · 기어 계열 · 단위. 단위 목록은 `units.CHOICES` 한 곳이고
  입력 양식의 고르기 목록도 그것을 쓴다) · `settings_form` · `apply_settings_form`. Max. rim pull 칸은 Batch 림풀 단위로 보이고 받는다(저장은 N) —
  숫자를 고치지 않았으면 저장된 값 그대로다. `apply_settings` — 설정이 바뀌면 모든 줄의 결과를 지운다. 설정이 그대로면(머리말만 바뀌었거나 아무것도 바뀌지 않았으면)
  결과는 그대로다. 단위(`Units`)는 모르는 · 빈 단위로는 만들어지지 않는다(ValueError) — 폼 · 입력 엑셀 · 배치 파일 어디서 오든 같은 곳에서 막힌다.
- `import_batch`: 줄 + Settings의 빈 칸이 아닌 값 + 줄 설정 + 단위를 들인다. 배치 고객이 비어 있으면 머리말의 Customer를 넣는다.
  값을 모두 바꾼 뒤 한 번에 넣는다 — 읽다가 멈추면 배치는 그대로다.
- 줄에 딸린 저장(덮어쓴 칸 · 고른 대안 · Product options · 핸들 — `project.PER_LINE`)은 `Project.forget(line_ids, keep)` 한 곳에서 비운다
  (줄 지우기 · Reset · 가져오기 · 대안 바꾸기). 줄에 딸린 저장을 더하면 `PER_LINE`에 이름을 더한다.
- `match(line_ids)`: 고른 줄을(없으면 모든 줄을) 사이징한다. 계산하는 사이 무엇이든 바뀌면 섞인 결과를 들여놓지 않는다(세대).
  한 번에 하나만 돈다 — 도는 중에 또 부르면 RuntimeError이고, 도는 중인지는 `matching`으로 안다(화면이 떠났다 돌아와도 안다).
  줄을 고치면 그 줄의 결과만, Batch settings · 원본이 바뀌면 모든 줄의 결과를 지운다(Not sized).
  `match_blocked`: 원본을 못 읽었다 · 점검 오류 · 읽은 뒤 원본 파일이 바뀌었다 · Batch 파일 오류.
- 배치: `new_project`(파일을 먼저 쓰고 바꾼다 — 못 쓰면 지금 배치가 그대로다) · `open_project` · `delete_batch`(배치 파일을 `_deleted`로 옮긴다. 열려 있는 배치를 지우면 빈 새 배치가 되고,
  그 파일은 무엇을 넣을 때 생긴다. 프로젝트 폴더의 배치 파일이 아니면 손대지 않는다) · `batches()`(Home 목록 — 배치 파일 전부, 최근에 고친 것부터.
  [Open]과 같은 읽기(`Project.load`)를 거치므로 읽을 수 없는 파일은 "읽을 수 없음: 까닭"으로 남고, 까닭이 없는 줄은 열린다).
  배치를 열면 결과를 다시 계산한다(`_recompute`). 다시 계산이 깨져도 배치는 열린다 — 줄은 Not sized로 남고 까닭을 알린다.
- `select(line, label)`: 그 줄의 Matched에 있는 대안만 고른다(1순위가 아니면 Alt.). 다시 Match해 고른 대안이 없어지면 1순위로 돌리고 알린다.
  핸들은 고른 모델의 것이다 — 다시 Match해 고른 모델이 바뀌고 새 모델에 그 핸들이 없으면 지우고 알린다("Line 1: 고른 핸들 top은 MA03에 없어
  표준 핸들로 돌렸다"). 최종 모델(`Configurator.final`)도 그 모델에 없는 핸들은 싣지 않고 Problems에 적는다.
- Product options: 줄에는 **사람이 더한 것 · 뺀 것만** 적어 둔다. `selected_options(line)` = (자동 옵션 − 뺀 것) ∪ 더한 것이고,
  자동 옵션(Control type 카드 + `Options.added_when`)은 늘 지금의 요구 · 조합으로 다시 계산한다 — 옵션을 누른 뒤에 Duty · 전압 ·
  Enclosure를 바꿔도 PCU · HV600 · EXP가 붙는다. `set_options(line, codes)`는 자동 옵션과 견줘 차이만 적고,
  `apply_options_to_all(line)`은 그 줄의 더한 것 · 뺀 것을 Matching result가 있는 줄에 옮긴다(다른 줄의 자동 옵션은 그대로다).
  자동 옵션을 뺀 구성은 Problems에 적힌다("PCU: 이 줄의 요구(Duty Modulating)가 붙이는 옵션인데 빠져 있다").
  배치에 저장된 Control type 카드가 원본 Options에서 사라졌으면 그것도 Problems에 적힌다(말없이 빠지지 않는다).
  Item name에는 표기(`item_name_token`)가 있는 옵션을 모두 적는다.
  대안을 바꾸면(`select`) 그 줄의 더한 것 · 뺀 것 · 핸들을 지운다(SST도 고른 제품을 바꾸면 Product options를 처음으로 돌린다).
- 화면 내용(`views.py`): `grid_columns(view)`(보기 `Input` · `Result` · `Warnings` · `All` — 열의 종류 valve · input · result · warning이 정한다, 열 머리에 Batch 단위) ·
  `batch_rows()`(경고 칸 `w_…` = 판정 아이콘, `_why` = 그 칸의 사유 글, `_warned` = 충족이 아닌 칸) ·
  `grid_export(view, hidden)`(지금 보는 격자를 엑셀로 — 보이는 열 × 모든 줄, 경고 열이 실리면 사유 줄 `warning_reasons`. 쓰는 것은 `output/grid_sheet.py`) · `status_counts()` · `warning_counts()`(경고 이름별 줄 수) · `defaults_summary()` · `input_form(line)`(묶음별 칸: 지금 값 · 물려받았는가 · Batch 기본값) ·
  `line_detail(line)`(Matched · Rejected · Product options · 성능 패널 넷 · Warnings · 계산 근거 · Item & price).
- 프로젝트(배치) 파일 JSON v4(`%LOCALAPPDATA%\actuator-sizing\projects`): 바뀔 때마다 저장한다(내용이 같으면 쓰지 않는다, Windows가
  잠깐 잡으면 바꿔치기를 다시 한다). 임시 파일 이름은 쓸 때마다 다르고(서로 덮지 않는다), 바꿔치기가 끝내 막히면 임시 파일을 지운다.
  저장은 안쪽 단위다. v1 파일의 줄 Requires gearbox는 열 때 줄 입력으로 옮긴다.
  v3의 `options`는 줄마다 `{"add": […], "remove": […]}`이다. v2 파일의 옵션(고른 옵션 전체 목록)은 그 목록 그대로 쓰고,
  그 줄의 옵션을 다시 고르면 v3 꼴로 적힌다. v4: 고객은 머리말(`header["customer"]`) 한 곳에만 적는다 — v3까지 따로 적던 `customer`는
  열 때 머리말로 옮긴다(머리말에 이미 있으면 그 값이 남는다). 고객 배수 · 화면 · 견적서가 모두 그 값을 쓴다.
- 데이터시트: `datasheet_notes()`([Match]를 돌리지 않은 줄 — Output 칸이 빈 채로 나간다) · `datasheet()`(파일).
- 견적서: `quotation_blocked()`(양식 파일이 없다 · 사이징된 줄이 없다 · 모든 줄이 No match다 · [Match]를 돌리지 않은 줄이 있다 · Quantity가 빈 줄이 있다 — 줄 번호를 알린다) · `quotation_notes()`(단가 없이 실리는 줄: No match · 물건 값 빠짐, 단가 없이 실리는 옵션) · `quotation()`(파일).
  SUBJECT는 머리말의 Description, 없으면 배치 이름이다 — 이름을 주지 않은 배치의 자리 표시("New batch")는 싣지 않는다.
  양식 폴더는 `templates/`이고 환경 변수 `ACTUATOR_SIZING_TEMPLATES`로 바꾼다.
- 명령줄(`sizing/cli.py`, service만 부른다): `run 입력.xlsx [-o 출력] [--quotation [파일]] [--master 폴더] [--force]` — 줄마다 Status · Matching result · Warnings를 찍고
  데이터시트를 쓴다(기본 `<입력>_datasheet.xlsx`, 있으면 `--force`가 있어야 덮는다). 입력 · 원본 오류와 밸브 줄이 하나도 없는 파일은 종료 코드 1이고 아무것도 쓰지 않는다.
  맞는 것이 없는 줄은 오류가 아니라 결과다. `--quotation`을 붙이면 견적서도 쓴다(기본 `<입력>_quotation.xlsx`) — 견적서를 만들 수 없으면
  (사이징된 줄이 없다 · 맞는 조합이 있는 줄이 없다 · 양식이 틀렸다) 데이터시트도 쓰지 않는다. 두 파일의 내용을 다 만들고, 이미 있는 파일을 쓸 수 있는지(엑셀에서 열려 있지 않은지)
  본 뒤에 쓴다 — 하나만 바뀐 채로 끝나지 않는다. `run --quotation 입력.xlsx`처럼 입력을 뒤에 적어도 된다(그 파일이 입력, 견적서는 기본 이름).
  `template [-o 경로]` · `check [--master 폴더]`.
  `run_sizing.bat`: 끌어다 놓은 파일마다 `run`을 돌린다(여러 파일도 된다). 파일은 전체 경로로 넘기므로 다른 폴더에서 불러도 된다.
  데이터시트가 이미 있으면 덮을지 묻고, 답이 없으면 그 파일은 건너뛴다.
- 배포판(`tools/make_dist.py` → `dist/actuator-sizing-<커밋 날짜>-<커밋>.zip`): 다른 PC에서 풀고 `run_app.bat`을 누르면 도는 폴더다.
  HEAD의 `app` · `sizing` · `main.py` · `master` · `templates` · bat 둘을 뽑고(`git archive` — 커밋하지 않은 변경은 담기지 않고 이름을 알린다),
  `runtime/`에 python.org의 내장용 Python(받은 zip은 `dist/cache`, 스크립트에 적은 SHA-256과 대조)과 실행 패키지를 담는다 — 패키지는
  `requirements.txt`의 `# dev` 윗줄과 그 의존(`uvicorn[standard]` 같은 extra의 것까지)이고, 이 env에 깔린 파일을 그대로 복사한다.
  `runtime/python3xx._pth`가 모듈을 찾는 길을 폴더 안으로만 한정한다(받는 PC의 다른 Python · 환경 변수를 보지 않는다).
  `run_app.bat` · `run_sizing.bat`은 옆에 `runtime\python.exe`가 있으면 그것을, 없으면 conda env를 쓴다 — 저장소와 배포판이 같은 bat이다.
  안내 글 `tools/dist_readme.txt`가 `README.txt`로, 버전(커밋 · Python · 패키지 판)이 `VERSION.txt`로 들어간다.
  원본 안내(HEAD의 `docs/MASTER_GUIDE.md`)는 `MASTER_GUIDE.html` 한 파일로 담는다 — `tools/make_guide.py`가 담긴 원본으로 숫자를 세어 그림과 함께 만들고(글 → HTML은 `markdown2` — nicegui와 함께 깔리는 패키지다), 끝에 스스로 점검 때 담은 Python이 낸
  `check`의 출력(그 배포판의 경고 · 빈 칸)을 붙인다. 시험 · 그 밖의 문서는 담지 않는다.
  만들 때마다 담은 Python으로 스스로 점검하고, 실패하면 zip을 쓰지 않는다 — Python · conda 환경 변수 없이, PATH는 Windows 폴더만,
  LOCALAPPDATA는 빈 폴더로(bat이 이 PC의 conda env로 넘어가 통과하지 않게): `check` · `run_sizing.bat`으로 예시 사이징 ·
  화면 모듈 import와 불러온 모듈이 모두 폴더 안의 파일인지. 배치는 폴더 밖(`%LOCALAPPDATA%\actuator-sizing\projects`)에 있어 새 판으로 갈아도 남는다.

## 7. 화면 (`app/`, NiceGUI) — 줄 목록 + 탭
- `layout.py`: 앱바 가운데 "Sizing & Selection", 오른쪽 Data 칩(✓ · ⚠ 파일이 바뀜 · ✗ 오류 → Data Admin), 경로 "Home / Batch".
  버튼 · 칸 처리기가 잡지 못한 오류는 여기 한 곳(`report`, `ui.on_exception`)에서 화면에 알린다("처리하지 못했다 (TypeError): …") —
  눌렀는데 아무 일도 없는 것처럼 보이지 않는다. 자세한 것은 콘솔 기록에 남는다.
- 알림(`parts.py`): 여러 줄은 하나로 묶어 띄운다(`notify_all` — 앞의 다섯 줄 + 남은 개수. 데이터시트 · 견적서의 알림, 세션 알림).
  세션이 쌓아 둔 알림(`session.notices` — 열지 못한 배치 파일, 새 결과에 없는 고른 대안 · 핸들, 다시 계산하지 못했다)은
  `tell_notices`가 한 번 보이고 비운다: 앱을 열 때, Batch 화면을 열 때, Match가 끝났을 때.
- 대화창은 페이지마다 하나다(`parts.reopened`) — 열 때마다 내용을 새로 채운다. 열 때마다 새로 만들면 닫힌 대화창과 그 칸의 값 묶기가 쌓인다.
- `home.py`: 배치 목록 전부(Batch · Batch reference number · Customer · Lines · Last modified) · New batch · Open · Delete. 읽을 수 없는 파일은 까닭을 보이고 [Open]이 없다.
  Delete는 한 번 확인하고 지운다 — 파일은 없애지 않고 프로젝트 폴더의 `_deleted`로 옮긴다(탐색기에서 되돌릴 수 있다). 열 수 없는 파일도 지울 수 있다.
- `batch.py` — 위에서 아래로:
  1. 머리(Batch 이름 · reference · Customer · Assignee · 가져온 파일).
  2. 도구 줄 하나: 왼쪽 = 입력([Import Excel] [+ Line] [Duplicate] [Delete] [Reset]), 오른쪽 = 결과([Match] 주 단추 · [Datasheet] · [Quotation]).
     막혀 있으면 이유를 한 줄 띠로 보인다. Delete · Duplicate는 체크한 줄에, 없으면 보고 있는 줄에 한다. Match · Reset은 체크한 줄에, 없으면 모든 줄에 한다.
     [Match]는 도는 중에 또 눌러도 한 번만 돈다. 도는 중에 다른 화면으로 가면 조용히 끝나고(결과는 세션에 남는다), 아직 도는 중에
     돌아오면 단추가 도는 모양으로 기다렸다가 끝나면 결과를 그린다. 막힌 까닭 띠와 앱바의 Data 칩은 늘 같이 다시 그린다(같은 원본 상태다).
  3. Batch defaults 한 줄 요약(조건 · 단위) + [Edit] → Batch settings 창.
  4. 상태 칩(Lines · OK · Check · No match · Not sized) + 열 보기 넷(Input · Result · Warnings · All) + [Columns] [Export] [Expand].
     [Export] = 지금 보는 표를 엑셀로 받는다(`<배치>_<보기>.xlsx` — 보이는 열 × 모든 줄, 8절). [Expand] = 이 줄과 격자(묶음 `.grid-area`)가 창 전체를 덮는다 —
     [Collapse] 또는 Esc로 접는다(칸 안 편집기 · 고르는 목록에서 누른 Esc는 격자의 고치기 취소라 넘기지 않는다). 펼쳐도 격자는 그대로다:
     묶음에 클래스 `grid-expanded`만 붙였다 뗀다(`layout.py`의 CSS — 앱바 위 · 대화창 아래에 뜨고, 격자가 남는 높이를 다 쓴다).
     격자 요소의 style을 바꾸면 격자가 새로 만들어져 스크롤 · 체크한 줄 · 정렬이 사라진다. 펼친 상태는 페이지 상태라 가져오기 · 설정 변경으로 다시 그려도 남는다.
     경고 열이 보이는 보기(Warnings · All)에서는 칩 옆에 경고 이름별 줄 수가 붙는다("Lines with  Low torque 6 · MAST 2" — 경고가 없으면 없다).
  5. 줄 격자: 칸에서 바로 고친다. 덮어쓴 칸은 굵게, 결과 열은 회색. Matching result와 Valve tag는 어느 보기에서나 왼쪽에 고정이다.
     Warnings 보기 = 줄 × 경고 이름(`Input` + 17개, 좁은 열 · 머리 글은 줄을 바꾼다): 칸은 판정 아이콘(가운데), 충족이 아닌 칸은 노랗다, 빈 칸 = 견주지 않았다.
     칸에 마우스를 올리면 사유 글(같은 이름의 판정이 둘이면 줄을 바꿔 둘 다), 열 머리를 누르면 그 경고가 있는 줄이 위로(다시 누르면 반대, 한 번 더 누르면 원래 차례).
     화면은 서비스가 준 아이콘 · `_why` · `_warned`를 그리기만 한다 — 어느 칸이 경고인지는 화면이 정하지 않는다.
  6. 고른 줄의 탭(`line_panel.py`) — 격자에서 줄을 누르면 바뀐다.
  - 빈 배치: 카드 둘 — "Import Excel"(올리기 + 양식 받기) · "Enter lines here"([+ Line] → 첫 줄의 Input 탭).
- `line_panel.py` 탭 넷:
  - **Input** — 그 줄의 입력 폼. 묶음: Valve · Torque & thrust · Stroke · Duty & power supply · Selection · Safety factors. 물려받는 칸은 Batch defaults 값을 흐리게,
    값을 넣으면 굵게, 지우면(여러 개 고르기는 모두 지우면) 다시 물려받는다. 격자와 같은 `edit_cell`을 부른다(검증이 한 곳).
    숫자 칸도 글자 칸이다(`inputmode=decimal`) — 친 글자를 그대로 서비스에 넘긴다. 브라우저의 숫자 칸(type=number)은 읽지 못한 글자("2e")를
    빈 칸으로 넘겨 저장된 값이 알림 없이 지워진다. 읽을 수 없는 글자("1,5")는 알리고 값은 그대로다.
  - **Result** — 성능 패널 넷(Output · Coupling · Actuator · Gearbox — Output에 Torque switch setting (min) · (max) 두 줄, Coupling에 Thrust compensation base 한 줄: `508 < 600 mm/min` · `⚠ Check — 717 ≥ 600 mm/min` · N/A · —) + Warnings(Warning · Status · Reason) + 접힌 Calculation(What · Expression · Result).
    Match를 누르면 이 탭으로 온다.
  - **Alternatives (n)** — Matched 격자(누르면 그 대안이 Matching result, Alt. 표시) + Rejected와 이유.
  - **Options & price** — Product options(Actuator handwheel · Coupling · Power supply · 옵션, 조건 글) + Item & price (internal).
- `settings_dialog.py`: Batch settings(RQM General + 안전율 표 + 단위 + 머리말). 고를 거리는 서비스가 준다. 저장된 값이 목록에 없어도
  (엑셀에서 온 단위 이름 `kgm`, 고른 계열의 목록에 없는 전압, 원본에서 사라진 플랜지) 그대로 보이고 [Apply]가 지우지 않는다.
  [Apply]의 알림은 설정이 바뀌었을 때만 "press Match again"을 붙인다. `admin.py`: Data Admin(원본 둘의 시트 · 행 수 · 오류 · 경고 ·
  빈 칸 목록, [Reload]).
- 화면은 `sizing.service`만 부르고 계산 · 바꾸기를 하지 않는다. 화면 글에 "Source" · 문서 이름 · 쪽수가 없다(구조 시험이 막는다).
- 숫자는 Batch 단위로 보이고 받는다. Batch defaults의 단위를 바꾸면 값은 그대로이고 표시만 바뀐다.

## 8. 출력 (`sizing/output/`)
- 데이터시트 = SST Batch 표(시트 `Table`, A–BC 55열: Input A–V + Output W–BC) + 내부 시트 `Item & price`(Line ID · Status · Matching result ·
  Item name · Options · Cost · Missing prices · Multiplier · Price · Quantity · Amount · Problems, 맨 위에 고객에게 보내지 않는다고 적는다).
  값은 Batch 단위로 쓴다. 양식은 바꾸지 않았다. [Match]를 돌리지 않은 줄은 Output 칸(W–BC)이 빈 채로 나가고
  (SST의 Capture 상태 — `docs/sst.md`) 내부 시트의 Status는 Not sized다. "No match"는 돌렸는데 맞는 것이 없는 줄에만 적는다.
- 글 값은 글로 쓴다(`batch.write_cell` 한 곳 — 데이터시트 · 견적서 · 머리말): "="로 시작하는 태그가 수식이 되지 않고,
  엑셀이 받지 못하는 제어 문자는 뺀다. 견적서의 줄 번호는 숫자 그대로인 Line ID만 숫자로 싣는다("007"은 글 그대로).
- 내용 객체(`content.py`)와 엑셀 렌더러(`datasheet.py` · `quotation.py` · `xlsx_template.py` · `grid_sheet.py`)를 나눈다.
- **격자 내보내기**(`grid_sheet.py`) = 화면의 줄 격자를 그대로 옮긴 엑셀(`<배치>_<보기>.xlsx`, 화면의 [Export]). SST 양식이 아니다 — 안에서 줄을 훑고 거르는 표다.
  시트 1 = 보기 이름: 묶음 머리 행(같은 묶음은 칸을 합친다 — 묶음이 없는 Warnings 보기는 머리가 한 행이다) + 열 머리(단위 포함, 자동 필터) + 줄마다 한 행.
  왼쪽 고정 열과 머리는 틀 고정이다. 화면의 표시를 따른다 — 충족이 아닌 경고 칸은 노란 바탕, 덮어쓴 칸은 굵게, 계산해 보인 Turns는 흐리게.
  경고 열이 실린 보기(Warnings · All)에는 시트 `Warning reasons`(Line ID · Valve tag · Matching result · Warning · Status · Reason — 줄 × 경고 이름마다 한 행,
  ✅ 줄도 실린다)가 붙는다. 줄은 Line ID 차례이고 Match하지 않은 줄 · No match 줄도 실린다. 격자에 없는 것(원가 · 고객 배수)은 실리지 않는다.
  렌더러는 열 · 줄(dict)을 받아 쓰기만 한다 — 무엇을 실을지는 서비스(`grid_export`)가 정한다.
- **견적서** = 양식 `templates/quotation.xlsx`에 값을 채운 파일(`<배치>_quotation.xlsx`). 시트 `Quotation`(1쪽 견적서, A4 세로) · `Detail`(상세, 가로).
  고객에게 보내는 파일이다 — 원가 · 고객 배수 · 내부 시트가 없다.
  - 1쪽은 요약 한 줄이다: Model : 실린 액추에이터 크기, 수량 · 금액은 `Detail`의 합계 칸을 가리키는 수식. 줄이 많아도 1쪽이다.
  - 1쪽 아래 OPTION PRICE 칸(양식 37–49행)은 옵션마다 한 줄이다: 설명("코드 — 원본의 옵션 이름") · 수량(그 옵션이 붙은 줄들의 수량 합) · 옵션 값 ·
    금액 수식. 차례는 원본 Options 시트 차례다. 같은 옵션의 값이 크기에 따라 다르면 값마다 줄을 나누고 설명에 크기를 적는다.
    가격을 모르는 옵션도 싣는다 — 단가 빈 칸, 설명 끝에 "Price not available". 옵션이 없으면 그 행들은 빈 칸이다.
  - 상세는 밸브 줄마다 한 줄: 밸브 값 · 고른 액추에이터(크기 · kW · rpm · 토크) · 기어박스(종류 · 이름 · 비 · MA · Turns to close · 한도) · 수량 · 물건 값
    (Base Unit Price = 액추에이터 + 기어박스. 옵션은 들지 않는다).
    작동시간 · 최종 토크는 기어박스가 있으면 기어박스 쪽 칸에, 없으면 액추에이터 쪽 칸에 들어간다. 금액 = 단가 × 수량 수식, 합계 = `SUM` 수식.
  - 값은 `Quote` 그대로다: 물건 값 `base_price` = (액추에이터 + 기어박스) 원가 × 고객 배수, 옵션 값 = 옵션 원가 × 고객 배수, 제안가(`unit_price`,
    화면 · 데이터시트) = 그 합 — 견적서 두 표(BASE PRICE · OPTION PRICE)의 합과 같다. 물건 값을 모르는 줄은 단가 빈 칸 + Remark "Price not available",
    맞는 것이 없는 줄은 Remark "No match" — 줄 · 옵션을 빼지 않고, 화면 · 명령줄이 알린다. 사이징된 줄이 하나도 없거나,
    [Match]를 돌리지 않은 줄(Not sized) · Quantity가 빈 줄이 하나라도 있으면 만들지 않고 그 줄 번호를 알린다(사용자 결정 2026-12-05 —
    안 돌린 줄이 "No match"로, 빈 수량이 0원으로 나가지 않게). 수량이 빈 줄은 화면의 금액도 빈 칸이다(1로 계산하지 않는다).
  - 엔진에 없는 칸(ATTN · TEL · DIR · CP · 압력 · 온도 · TPI · Wiring/Drawing No. · LOCATION · SPD)은 빈 칸이다 — 손으로 채운다.
  - Output setting torque 두 칸(상세 Z · AA열)은 토크 스위치 설정(필요)이다 — 줄 틀에 `{{line.setting_torque_pct}}` · `{{line.setting_torque}}`를 적으면 찍힌다.
    양식에 그 이름을 적기 전에는 빈 칸이다(양식은 사람이 엑셀에서 고친다).
- **양식 고치는 법** (`xlsx_template.py`의 규칙 — 견적을 모르는 일반 도구다):
  - 글자 · 테두리 · 색 · 로고 · 조건 문구 · 열 너비 · 숨긴 열 · 인쇄 설정은 엑셀에서 고쳐 저장하면 다음 견적서부터 그대로 나온다.
  - 값이 들어갈 칸에 `{{이름}}`을 적는다. 칸 전체가 `{{이름}}` 하나면 값 그대로(숫자는 숫자), 글 안에 섞여 있으면 글자로 들어간다.
    배치 값: `date` · `quote_number` · `revision` · `customer` · `description` · `assignee` · `models` · `unit.torque` · `unit.force` · `unit.length` · `unit.mass`.
    줄 값 `line.…`: 입력 열 키(단위 꼬리 `_nm` · `_kn` · `_mm`는 뗀다 — `line.seating_torque`), 출력 열 키(`line.CbRatedTorque` …),
    스템 칸(`line.stem_pitch` · `line.stem_starts`) — `line.number_of_turns`는 사이징에 쓴 Turns다(적은 값, 없으면 스템 값으로 계산한 값),
    견적서 전용(`duty` · `required_seating_torque` · `required_seating_thrust` · `item_name` · `motor_kw` · `actuator_torque` · `actuator_stroke_time` ·
    `GearboxName` · `GearboxMechanicalAdvantage` · `gearbox_type` · `gearbox_turns` · `gearbox_max_input` · `gearbox_max_output` · `gearbox_stroke_time` ·
    `gearbox_output_torque` · `setting_torque` · `setting_torque_pct` · `setting_torque_max` · `setting_torque_max_pct`(토크 스위치 설정 — 필요와 상한,
    토크와 %) · `options`(그 줄의 옵션 코드) · `base_price`(물건 값) · `unit_price` · `amount`(옵션까지 합친 제안가 · 금액 —
    옵션 줄과 같이 쓰면 옵션이 두 번 든다) · `remark`). 값은 Batch 단위다.
    옵션 값 `option.…`: `no` · `code` · `name` · `description` · `lines`(그 옵션이 붙은 줄 번호) · `quantity` · `unit_price` · `remark`.
    모르는 이름은 칸 주소와 비슷한 이름을 알리고 멈춘다.
  - 목록 이름(`{{line.…}}` · `{{option.…}}`)을 한 시트에서 한 행(줄 틀)에만 적으면 그 행을 항목 수만큼 되풀이한다 — 서식 · 가로 병합 · 행 높이 · 수식을 같이.
    수식은 평범하게 적는다: 줄 틀보다 아래 행을 가리키면 따라 내려가고, 줄 틀에서 끝나는 범위(`SUM(AK15:AK15)`)는 마지막 줄까지 늘어난다.
    줄 틀 둘레의 것도 같은 규칙으로 움직인다 — 병합 · 행 높이 · 인쇄 영역 · 인쇄 제목 · 쪽 나눔 · 자동 필터 · 틀 고정 · 조건부 서식 ·
    데이터 유효성 · 이름 정의 · 하이퍼링크. 줄 틀보다 아래면 늘어난 만큼 내려가고, 줄 틀을 품은 범위(상세의 자동 필터 · 인쇄 영역)는
    마지막 줄까지 늘어난다(시트 끝까지 잡은 범위는 그대로다).
  - 옮기지 못하는 것은 틀린 파일을 내지 않고 칸 주소와 함께 멈춘다: 줄 틀 아래의 그림(그림 자리는 옮기지 않는다 — 줄 틀 위에 둔다),
    줄 되풀이에 걸리는 배열 수식(평범한 수식으로 바꾼다), 줄 틀에 닿거나 그 아래에 있는 엑셀 표(범위로 바꾼다),
    열 전체로 잡은 인쇄 영역(`$A:$F` — openpyxl이 읽다가 버린다. 행까지 적는다).
  - `{{이름}}`은 값 칸에만 적는다. 수식 · 메모 · 머리글/바닥글 안의 이름은 채우지 않으므로 멈추고 그 자리를 알린다(결과에 중괄호째 남지 않게).
  - 목록 이름을 여러 행에 똑같이 적으면(행을 복사한 것) 그 행들이 자리다 — 위에서부터 항목을 하나씩 넣고 남는 행은 비운다.
    행을 끼워 넣지 않아 쪽 모양이 그대로다(1쪽의 옵션 줄이 이렇다). 항목이 자리보다 많으면 멈추고 알린다 — 양식에서 그 행을 복사해 늘린다.
    자리 행들의 칸이 서로 다르면(엉뚱한 곳에 남은 이름) 멈춘다.
  - 양식의 문서 속성(작성자 · 마지막 수정자 · 사용자 정의 속성)은 견적서에 싣지 않는다 — 양식을 엑셀에서 저장한 사람의 이름이 고객에게 가지 않게.
  - 견적서는 엑셀이 열 때 수식을 다시 계산한다(`fullCalcOnLoad`) — 양식에 저장된 옛 계산값이 보이지 않는다.
  - 양식은 병합 칸의 테두리를 엑셀이 저장한 그대로 읽는다(openpyxl 기본 읽기는 병합 안쪽 선을 가장자리에 다시 그린다 — `open_form`이 막는다).
  - 그림(로고 · 인증 마크 · 도형)은 엑셀에서 넣고 옮기고 묶은 그대로 나온다. 견적서를 쓸 때 시트마다 양식의 그림 부분(drawing)과 그것이 가리키는
    그림 파일을 파일째 옮긴다 — openpyxl은 그림을 다시 써서 묶은 그림에서 하나만 남기고 자르기 · 도형을 잃으므로 거치지 않는다.
    같은 까닭으로 양식 파일 자체를 openpyxl로 다시 저장하지 않는다(시험이 임시 폴더에 만드는 양식은 예외다).
  - 처음 양식은 쓰던 견적 엑셀의 두 시트에서 틀만 떠 왔다(고객 · 태그 · 가격 · 담당자 값, 내부 가격 열, 문서 속성은 가져오지 않았다).

## 9. 검증
- `python -m pytest` — 모두 통과해야 한다(2026-12-10: 465개). 실견적 전부 세기 4개는 1분쯤 걸려 `python -m pytest -m quotes`로 따로 돌린다.
- 실견적 대조(`tests/test_quote_lines.py`, 고정본 `tests/fixtures/master_backdata`): 실견적 한 건의 버터플라이 15줄(MA + 웜)을 그 견적의 조건으로 돌린다.
  실제 선정이 엔진의 Matched 안에 있다 15 / 15, 엔진 1순위 = 실제 선정 3 / 15 — 나머지는 엔진이 더 싼 조합(같은 기어에 한두 단계 작은 모터)을 먼저 고른다.
  잣대는 앞의 수다 — 실제 선정이 Matched 안에 있어 사용자가 고를 수 있는가(사용자 결정 2026-12-06: NOAH 관행은 Alternatives에서 고른다).
  엔진 1순위와 같은가는 참고로 센다. 규칙을 숫자에 맞추지 않는다.
- 실견적 전부 세기(`tests/test_quote_count.py`, 같은 고정본): 밸브 값과 실제 선정이 같이 적힌 견적 9건 · 510줄(서로 다른 줄 186)을 견준다.
  줄은 `tests/quote_extract.py`가 원문에서 뽑아 `tests/fixtures/quotes/lines.csv`에 두고(가격 · 담당자 이름은 뽑지 않는다), `tests/quote_lines_all.py`가 넣고 나눈다.
  문서에 적힌 그대로(토크 · 추력 × 문서의 배수, 적힌 시간 구간, Requires gearbox Any)면 엔진 맨 위 = 실제 선정 90, 가격이 같은 동순위 30,
  Matched 안이지만 맨 위가 아님 43, 엔진이 떨어뜨림 15, 후보가 아님 8이다. 토크 ÷ 0.9(설정 90 % 이하)를 더하면 96 · 34 · 26 · 22 · 8이다.
  잣대로 읽으면(문서 그대로일 때): Matched 안이라 고를 수 있는 줄 163(90 + 30 + 43), 고를 수 없는 줄 23 — 엔진이 떨어뜨린 15는 그 줄의 입력을 고쳐
  다시 Match해야 하고, 후보가 아닌 8은 원본의 행이 차야 한다.
  갈리는 까닭(문서 그대로일 때) — 규칙을 고칠 목록이 아니라, 사용자가 Alternatives에서 무엇을 보고 고르는지의 목록이다:
  - 속도 30 — 순위 가격은 크기 · kW로 정해져 속도가 달라도 같다. 엔진은 요구 시간에 가까운(느린) 속도를 먼저 놓는데, 실제 선정은 더 빠른 속도가 많다.
    요구 시간이 없는 줄은 가까움이 모두 같아 경고가 적은 속도가 앞에 온다 — Flange rating(2026-12-10)이 생기면서 Resultant thrust가 플랜지의 규격 추력을 넘는
    느린 속도가 뒤로 가, 그런 줄 12개(한 문서)의 맨 위가 바뀌어 84 · 36이 90 · 30이 됐다. 가격 · 순위는 그대로다
    (같은 가격의 속도들 가운데 가장 느린 것 76 · 가운데 31 · 가장 빠른 것 5).
  - 같은 크기의 더 큰 모터 23 — 14는 설정 90 % 이하로 풀린다. 실제 선정 162줄 가운데 156줄이 설정 90 % 이하다(열린 질문 6).
    작동시간이 상한의 90 % 안인 선정은 157줄 가운데 139줄이다 — 시간에는 90 %가 두루 맞지 않는다.
  - 다른 기어 14 — 엔진이 더 싼 기어 조합을 고른다. 기어를 쓰라고 알려 줘도(Requires gearbox Yes) 기어를 쓴 23줄의 일치는 6 그대로다 —
    기어 입력 플랜지 · 축(열린 질문 2)이 차야 실제로 맞물리는 조합만 남는다.
  - 요구 구간의 아래쪽 10 — 실제 선정은 "40 ~ 120 s"의 40보다 빠른 직결이다. 엔진은 그것을 떨어뜨리고 베벨 기어로 늦춘 조합을 고른다.
  - 추력 4 — 추력 × 배수가 그 크기의 추력 한도를 넘는 선정이다. 배수 없이 넘는 선정은 없다(열린 질문 6).
  - 원본에 없는 행 8 — MA04–06 모델 행(열린 질문 11).
  - 엔진 맨 위의 정격(Key 베이스 한도로 깎은 값)이 요구보다 작은데 Check로 남은 줄 11 — 베이스 '최대토크'의 뜻(열린 질문 1)이 정해지면 움직인다.
    직결 선정 155줄 가운데 11줄은 요구 토크가 그 크기의 Key 베이스 최대 토크보다 크다.
  문서에 적힌 정격 토크는 172줄 가운데 168줄이 토크표와 같다. 다른 넷은 토크를 올리기 전의 표로 낸 견적 셋과 MA01 0.75 kW 72.5 rpm 한 줄(문서 180 · 표 144 N·m, 확인필요)이다.
  규칙을 이 숫자에 맞추지 않는다 — 판단 규칙 · 고정본을 고친 뒤에 다시 세어 움직임을 본다.
- 예제 시험(`tests/test_examples.py`): 실주문 세 줄을 엔진의 세 길에서 하나씩 — 직결 multi-turn · 웜 part-turn · 베벨 multi-turn — 고른다.
  엔진 1순위 = NOAH 선정, 정격 토크 · 작동시간 · % of Seating · 순위 가격이 식대로다. E4는 Product options(Item name · 원가 · × 고객 배수 ·
  모듈레이팅 정격 점검). 세 줄을 한 배치에 넣고 줄 입력으로 조건을 덮어써도 같은 결과다.
- 명령줄 시험(`tests/test_cli.py`): 예제 세 줄을 엑셀 하나에 넣고 `run` → 1순위 = NOAH 선정, 덮어쓰기 거절 · 입력/원본 오류의 종료 코드 · `template` · `check` ·
  `--quotation 입력.xlsx` 차례 · 한 파일을 쓸 수 없으면 둘 다 안 씀 · `run_sizing.bat`(다른 폴더 · 상대 경로 · 두 파일 — Windows에서만 돈다) ·
  커밋된 예시 파일이 돈다.
- 견적서 시험: 채우는 규칙은 시험 안에서 만든 작은 양식으로(`tests/test_xlsx_template.py`: 값 · 글, 줄 되풀이의 서식 · 병합 · 행 높이, 수식, 인쇄 영역,
  자리 행(차례로 · 남는 행 빈 칸 · 모자라면 오류 · 칸이 다르면 오류), 모르는 이름, 병합 칸 테두리, 문서 속성, 양식의 그림(묶은 그림 포함)이 그대로,
  줄 틀 둘레의 것(자동 필터 · 인쇄 제목 · 틀 고정 · 쪽 나눔 · 조건부 서식 · 데이터 유효성 · 이름 정의 · 링크)이 줄을 따라감 — 60줄 포함,
  옮기지 못하는 것(배열 수식 · 열 전체 인쇄 영역 · 줄 틀 아래 그림 · 엑셀 표)과 값 칸 밖의 이름 거절, 사용자 정의 속성 없음 · 열 때 다시 계산), 견적서는 저장소의 실제 양식으로
  (`tests/test_quotation.py`: 줄 값 · 단가 = 물건 값 · 옵션 줄(수량 합 · 값마다 한 줄 · 가격 없는 옵션) · 합계 수식 · 1쪽이 상세를 가리킴 ·
  No match · 물건 값 빠진 줄 · 원가와 배수가 없음 · Batch 단위 · 양식을 고치면 그대로 나옴). 엑셀에서 확인한 것(2026-12-05): 1쪽은 1쪽, 40줄이면 상세만 2쪽,
  단가를 손으로 고치면 합계와 1쪽 금액이 따라 바뀐다. 옵션 셋이 실려도 1쪽은 1쪽이고 OPTION PRICE TOTAL이 맞다.
  양식 오른쪽 위에 묶어 넣은 인증 마크 넷이 견적서에 그대로 나온다.
- 일반성 시험(`tests/test_generality.py`): 가상 계열 · 웜 · 베벨이 코드 수정 없이 사이징 · 순위 · 구성 · 데이터시트까지 돈다. 계열 값은 그 계열의 모든 크기에 통한다.
  사유 글에 엔진에 박힌 이름 · 꼬리표가 없다.
- 규칙 시험(`tests/test_domain.py`, 빌더 `tests/builders.py`) · 원본 시험(스키마 · 읽기 · 점검) · 입력 엑셀 · 서비스 · 화면(user_simulation) 시험.
- 배포판 시험(`tests/test_dist.py`): 담는 패키지 — 시험용(`# dev` 아래)은 빠지고, extra로 오는 의존은 들고, `app` · `sizing` · `main.py`가
  import하는 바깥 패키지는 모두 담긴다. 배포판 자체는 만들 때마다 스스로 점검한다(6절).
- 원본 안내 시험(`tests/test_master_guide.py`): 문서 4절의 시트 · 열이 정의(`schema.py`)와 같고, 3.3절에 경고 이름이 모두 있고, 글 속의 열 이름이 있는 이름이다.
  그림으로 만든 페이지(`docs/MASTER_GUIDE.html`)는 지금의 안내 글 · 정의 · 틀로 만든 것과 같고(페이지에 담긴 원본 상태 그대로 다시 만들어 견준다), 바깥 파일을 부르지 않는다.
  4절의 풀이는 그 시트의 열을 가리키고 한 열에 하나이며, 3절의 결과 · 경고가 읽는 열에는 모두 있다(네 줄이 다 있어야 한다).
- 멀티턴 사이징 한 페이지 시험(`tests/test_sizing_page.py`): 고정 원본(`tests/fixtures/master_backdata`)으로 만든 페이지가 탭 둘(직결 · Gearbox)이고 탭마다 상자 셋(Input · Sizing · Result)이며, 예시 줄의 계산 근거가 빠짐없이 그 이름의 식 줄에 값으로, 엔진이 낸 판정 줄(결과 + 사유 글)이 빠짐없이 그 경고 이름의 줄에 실리고, 엔진이 계산 근거에 붙이는 이름마다 식이, 경고 이름마다 판정 줄과 뜻이 있으며, 판정 줄에 그 값을 낸 수식이 엔진의 숫자 · 수식의 뜻과 함께 실린다. 가격 · 출처가 없다.
  적은 `시트.열`은 정의에 있고 판정마다의 열은 원본 안내 3.3절과 같다. 가격 금액 · 출처 · 바깥 파일이 없다. `docs/`의 페이지는 지금의 틀 · 풀이 표로 만든 것과 같다(페이지에 담긴 내용 그대로 다시 만들어 견준다).
- 구조 시험(`tests/test_structure.py`): 층 규칙(domain 순수 · app과 cli는 service만 · batch는 domain만), kgf 상수 한 곳, tests/ 밖(양식 · 예시 파일 포함)에
  속어 · 실주문 이름 · 견적 번호가 없다, 화면 · 결과에 출처가 없다.
- 2026-12-04 정리는 다시 짓기 전에 뜬 결과(예제 + 지어낸 변형 줄의 Matched · Rejected · 계산 · 품명 · 원가 · 데이터시트 칸)와 단계마다 견주며 했다.
  달라진 것은 사유 글의 꼬리표뿐이다. 원본 옮기기는 옛 칸 665개를 새 파일과 하나하나 대조했다(빠진 칸 0).
- 화면 확인: 내장 미리보기 `actuator-sizing-demo`(8511, 앱 홈 `output/preview-home`)로 실제 배치를 건드리지 않고 연다.

## 10. 열린 질문 — 사람이 채울 것 · 물을 것
보낼 질문지(실견적의 예시 줄을 붙인 것)와 회신 양식은 `output/requests/`에 둔다 — git에 넣지 않는다.

묻는 것은 원본에 적을 사실이다(빈 칸 · 값의 뜻 · 가격). NOAH가 조합을 고르는 관행(5 · 6 · 20 · 21 · 22)은 묻지 않는다 — 규칙은 ISG · SST대로 두고
사용자가 Alternatives에서 고른다(사용자 결정 2026-12-06). 그 다섯은 "닫음"으로 두고, 실견적에서 센 것은 고를 때 보는 참고로 남긴다.
번호는 다른 문서가 가리키므로 바꾸지 않는다.
1. (NOAH 기술) 베이스 표의 "최대 토크"가 베이스 한도인가, 액추에이터 최대 토크인가. 카탈로그 베이스 표(MA p.8)에는 최대토크가 모델 · 플랜지마다 한 값이라 Thrust · Key 베이스 칸에 같은 값을 적었다(사용자 결정 2026-12-13, learn.md M10). 한도인지 모르니 그 값으로 깎아 모자라고 모터 최대 토크로는 되는 조합은 Fail이 아니라 Check다.
   실견적(9절): MA01–03 직결 선정 155줄 가운데 11줄은 요구 토크가 그 크기의 Key 베이스 값을 넘는다(Thrust 베이스에는 쓰지 않는 것으로 보인다).
   요구 토크가 한 크기 작은 것의 그 값을 넘어 큰 크기를 고른 것으로 보이는 줄도 4줄 있다. 기어 선정 23줄 가운데 2줄은 기어 입력에 필요한 토크가 그 값을 넘는다.
2. (삼보) 기어 입력 플랜지 · 입력축 — MA와의 짝(어댑터 · 플레이트 예외 포함). 지금 빈 칸이라 모든 기어 조합이 Check다.
   (2026-12-13) 카탈로그 p.20(M · O · V 선정표)은 입력 플랜지를 모델마다 F10–F40(지지형 -1S · -1SD는 F10–F30) 가운데 액추에이터에 맞춰 고르는 목록으로,
   입력축을 최대 지름(Max ΦD — SB-V1 Φ35, SB-V5 Φ45, SBWG-03 Φ35 …)으로 적는다. 묻는 것: 최대 지름보다 가는 축으로 만들 수 있는가(MA01 보어 최대 30 mm ↔ SB-V1 Φ35),
   H형(SB-V…H)의 입력축. 답에 따라 열을 목록 · 최대 지름으로 바꿀지 정한다 — 지금 열로는 옮기지 못해 넣지 않았다.
   최대 지름을 고정으로 읽으면 364짝(모델 7 × 기어 52) 가운데 81, 맞춰 만든다고 읽으면 28(지지형 × F35 · F40)이 걸러진다(learn.md M11).
3. (NOAH 기술) MA max starts/h(ON-OFF · MODULATING이 다른가) · stall 배수(ISG는 IQ · CKc 1.5배, 비지능형 2배) · 무게 · 핸들 지름.
   MA 카탈로그(국문 · 영문)에는 넷 다 없다 — 듀티 정격(S2 15분 · S4 35 %)만 있다(2026-12-13).
4. (NOAH 기술) MODULATING 정격에 카탈로그의 최대 토크 % 규칙을 쓰는가.
5. (닫음 2026-12-06 — Alternatives에서 고른다) 직결과 기어: 엔진은 직결이 통과하면 직결을 먼저 놓는다(ISG p.84). 기어 조합은 그 뒤 대안이다.
   실견적: 추력(배수 전)이 MA03 한도를 넘는 15줄 가운데 7줄이 MA04–06 직결, 8줄이 MA02 · MA03 + 베벨이다.
6. (닫음 2026-12-06 — Alternatives에서 고른다) 토크 여유 · 추력 한도: 엔진은 요구 값(값 × 안전율, SST 식)을 넘는 가장 싼 조합을 먼저 놓고,
   추력 × 배수가 한도를 넘으면 떨어뜨린다. 한 단계 큰 모터는 Matched에서 고른다.
   실견적: 설정 %가 적힌 162줄 가운데 156줄이 90 % 이하다(넘는 것은 95 % 넷 · 100 % 둘). 작은 모터로도 90 % 이하인데 큰 모터를 고른 INCHING 줄이 5줄 있다.
   추력 × 배수가 한도를 넘는 선정은 4줄, 배수 없이 넘는 선정은 없다(가장 큰 것이 한도의 89 %) — 그런 조합을 쓰려면 그 줄의 추력 안전율을 고쳐 다시 Match한다.
7. (NOAH 영업) 가격 BACK DATA가 원가인가 판매가인가(`Meta`의 basis가 빈 칸이다). EXP · HV600 등 가격이 없는 옵션(그 옵션이 붙는 줄은 원가 · 견적이 미확인이다).
8. (삼보) 베벨 출력 플랜지 F20이 어떤 플랜지인가 — ISO 5210 · ISO 5211의 표에 없는 이름이다(볼트 원 · 볼트 · 한도. Flanges 행이 없다), 최대 출력에 들어 있는 안전율, M · O · V 입력의 무게 · IP · 방폭.
   (2026-12-13) 웜 SBWG-03 · 03-1S · 35 · 35-1S · 04 · 04-1S에도 F20이 괄호로 적혀 있다(경고가 9행이 됐다). 표의 비고는 "Max Output Torque includes safety factor"뿐이고 안전율 값은 없다.
   IP는 웜 · 베벨 모두 IP67이다(p.90 · p.10). 카탈로그 표지에 방폭 표시가 있으나 계열마다의 방폭은 적혀 있지 않다.
9. (NOAH 기술) MS 최신 토크표(MS01–04 × 상 × kW × 50/60 Hz → 최대 · 정격 토크, BLDC 포함)와 베이스 · 핸들 · 무게 · 가격.
10. (SST) 묶음 아래 열의 머리 글, 드롭다운 목록 전체 — HAR에 없었다(`docs/sst.md` 확인필요). 열 보기는 SST의 여섯이 아니라 우리 넷(Input · Result · Warnings · All)이다.
11. (NOAH 기술) MA04–06의 출력 플랜지 — 카탈로그 국문 base 표(MA04 F25 · MA05 F30 · MA06 F35)와 영문(MA011–014 F25 · F30, MA015–018 F35, MA019–022 F40)이 다르다.
    정해지면 `Actuators` 행(플랜지 · Thrust/Key 베이스)을 넣는다. F40의 `Flanges` 행은 있다(2026-12-10).
    (2026-12-13) 영문대로 넣었다(2절). 국문 자신의 토크표(p.3)도 MA011–014 = MA04 · 최대 3,920 N·m로 적어 영문과 같다 — 국문 Base 표(p.8)의 크기 이름이 한 칸씩 밀린 것인지 NOAH 기술의 확인이 남는다.
12. (NOAH 기술) BACK DATA의 MA03 7.5 kW 46/56 rpm(1,175 N·m)은 카탈로그 토크표에 없는 칸이다 — 그 속도가 있는가.
13. (NOAH 영업) 가격이 없는 기어 14종(SBWG-04M–09M 여덟, SB-V75M · V8M · V85M · V6HM · V75HM · V85HM) — 그 기어가 든 조합은 순위 가격이 미확인이다.
14. (NOAH 기술) 새 속도 행의 정격 토크(지금 있는 45행의 정격은 토크 상향표에서 왔다). 새 기어 44종의 출력 플랜지 · 보어 · 스템은 삼보 카탈로그로 채웠다(2026-12-13).
15. (NOAH 영업) 견적서의 가산 항목(도장비 · PLUG · ADAPTOR · warranty · 방폭 · 베이스 종류)과 올림 — 규칙과 값이 정해지면 가격 층에 넣는다.
    지금은 견적서에서 손으로 더한다(금액 · 합계가 수식이라 따라 맞는다 — 1쪽 OPTION PRICE의 빈 줄에 적으면 OPTION PRICE TOTAL에 든다).
16. (사용자) 견적서 양식에 손으로 적힌 것 — "PAGE : 1 OF 2" · "PAGE : 2 of 2"(상세가 두 쪽을 넘어도 그대로다), 줄 틀의 채움 색(액추에이터 토크 · 기어박스 칸 · SPD).
    바꾸려면 `templates/quotation.xlsx`에서 고친다.
17. (NOAH 기술) 모듈레이팅 추력 정격(SST의 Mod. thrust)이 따로 있는가 — 지금은 추력 한도 하나와 견주고 Check다.
18. (NOAH 기술) 핸드휠 림풀(또는 핸드휠 효율) · 계열의 최대 출력 회전수(`max_turns`) · 삼보 기어의 최대 입력 RPM — 값이 없어 Rim pull은 늘 Check이고, Limited turns · Gearbox RPM은 비교하지 않는다.
    MA 카탈로그와 삼보 카탈로그 2020에도 없다(2026-12-13) — 삼보의 최대 입력 RPM은 삼보에 묻는다.
19. (SST) Coupling type "Thrust Base - Key"의 뜻(스템 치수를 어느 한도와 견주는가) — 지금은 모르는 이름으로 보고 Check다.
    (NOAH 기술) 완충 베이스(TCB) 추천 속도 gate 600 · globe 300 mm/min이 "이상"인가 — 카탈로그는 화살표로만 적었다. 지금은 이상으로 읽고 Check만 낸다.
    (SST) Batch 표 Linear speed 열에 SST가 넣는 값 — 지금은 Stroke length ÷ 작동시간을 넣는다.
20. (닫음 2026-12-06 — Alternatives에서 고른다) 속도: 순위 가격이 같은 속도들은 동순위("=n")로 나란히 나오고, 엔진은 요구 시간에 가까운 것을 먼저 놓는다(ISG p.70).
    실견적: 크기 · kW가 맞은 120줄에서 실제 선정은 가장 느린 것 76 · 가운데 31 · 가장 빠른 것 5(속도가 하나뿐 8)다. 속도를 먼저 정하고 모터를 고른 것으로 보이는 줄이 4줄 있다.
    남은 것 (NOAH 영업): 속도가 달라도 가격이 같은 것이 맞는가 — 가격표의 사실이라 묻는다.
21. (닫음 2026-12-06 — 줄의 입력으로 정한다) 작동시간 구간: 엔진은 요구 × (1 − Tol−) … × (1 + Tol+) 밖의 조합을 떨어뜨린다(SST). 아래쪽보다 빠른 조합을 쓰려면
    그 줄의 Tol−를 넓혀 다시 Match한 뒤 고른다. 실견적: 10줄이 아래쪽보다 빠른 직결이다. 상한이 적힌 157줄 가운데 18줄이 상한의 90 %를 넘는다.
22. (닫음 2026-12-06 — Alternatives에서 고른다) 기어의 크기와 형: 엔진은 통과한 기어 조합을 순위 가격 순으로 낸다. 웜 기본형(…M)과 -1SM 형, 한 단계 큰 기어는 Matched에서 고른다.
    실견적: 기어 선정 23줄 가운데 엔진 맨 위와 같은 것은 6줄이다. 웜 14줄 가운데 13줄이 -1SM 형이고, 기어가 엔진이 낸 것보다 한 단계 큰 줄이 많다.
    기어 입력 플랜지 · 축(2번)이 차면 붙지 않는 조합이 걸러져 Matched가 짧아진다 — 그것은 사실이라 그대로 묻는다.
23. (NOAH 기술) MA01 0.75 kW 72.5 rpm(60 Hz)의 토크 — 토크표는 144 N·m, 실견적 한 줄은 180 N·m다.
