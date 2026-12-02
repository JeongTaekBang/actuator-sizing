# actuator-sizing

NOAH multi-turn 전동 액추에이터(MA·MS)와 삼보 기어박스(베벨 SB-V, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
같은 방식으로 사이징·구성하고 SST 양식 데이터시트를 내는 도구다. NOAH의 다른 제품(NA·SR 등)은 SST를 쓴다.

- 설계 지도 (숲 보기 — 구조 · 흐름 · 구현된 것 · 앞으로): [docs/MAP.md](docs/MAP.md)
- 지금 설계 · 정한 것 · 열린 질문: [docs/DESIGN.md](docs/DESIGN.md)
- 작업 규칙: [CLAUDE.md](CLAUDE.md)

## 흐름 (SST 배치 화면)
Home(배치 목록) → Batch: Import Excel(SST Batch 양식) · Batch settings(RQM General 기본값) → 격자 칸으로 줄 입력 덮어쓰기 →
[Match] → 줄마다 Matched(대안) · Product options · 성능 패널 → Datasheet. 원본 엑셀이 바뀌면 Data Admin에서 [Reload] → [Load].

## 진행
| 단계 | 내용 | 상태 |
|---|---|---|
| 다시 짓기 P0–P1 | 원본을 상속 구조(계열 → 크기 → 모델)로, 시험으로 검증한 예제 몇 줄로 시작. 옮겨 적기 도구 · 대량 인수 시험을 지움 (옛 상태는 태그 `v2.6`) | 끝 (2026-12-02) |
| P2 | 엔진이 제품 사실을 원본에서 읽는다 — 가상 제조사로도 코드 수정 없이 돈다 | 끝 (2026-12-02) |
| P3 | 서비스 = 배치와 줄, 줄 입력은 Batch settings를 물려받는다, Match · Reset은 고른 줄에 | 끝 (2026-12-02) |
| P4 | SST 배치 한 화면 · Batch settings · Data Admin, 영어 라벨 | 끝 (2026-12-02) |
| P5 | 문서 · 구조 시험 | 끝 (2026-12-02) |
| 다음 | `master/`에 실제 행 채우기(MA04–06 · 기어 · 가격 · MS), NOAH · 삼보 질문 | 사람이 채운다 |

## 폴더
```
master/          원본 엑셀: sizing.xlsx(액추에이터 · 기어박스) · configuration.xlsx(Product options) · prices.xlsx
sizing/domain/   판단 (순수 코드)
sizing/master/   원본 정의(schema) · 읽기 · 점검 · 불러온 기록
sizing/service/  SizingSession — 화면 · 명령줄이 부르는 한 곳
sizing/output/   데이터시트
app/             화면 (NiceGUI)
main.py          화면 진입점
tools/           make_master_templates.py — 스키마로 빈 원본을 만든다
tests/           시험 (예제 원본은 tests/fixtures/master)
```

## 실행
화면: `run_app.bat`을 두 번 누른다 → http://localhost:8510 (회사 PC 안에서만, 창을 닫으면 멈춘다).

```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m pytest      # 시험
& $py -X utf8 main.py        # 화면
```

원본을 채울 때: `master/*.xlsx`에 행을 더하고(1행 열 키 · 2행 설명 · 3행부터 값, 맨 끝 source · note) 화면의 Data Admin에서
[Reload] → 바뀐 칸 · 점검 경고를 보고 [Load]. 빈 칸은 미확인(Check)으로 남고, 채우면 풀린다.
