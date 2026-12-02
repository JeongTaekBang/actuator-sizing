# actuator-sizing

NOAH multi-turn 전동 액추에이터(MA·MS)와 삼보 기어박스(베벨 SB-V, 웜 SBWG)를 Rotork Sizing & Selection(SST)과
같은 방식으로 사이징·구성하고 SST 양식 데이터시트를 내는 도구다. NOAH의 다른 제품(NA·SR 등)은 SST를 쓴다.

- 설계 지도 (숲 보기 — 구조 · 흐름 · 구현된 것 · 앞으로): [docs/MAP.md](docs/MAP.md)
- 설계: [docs/DESIGN.md](docs/DESIGN.md)
- 작업 규칙: [CLAUDE.md](CLAUDE.md)

## 흐름 (AX2009 RQM 사이징 툴 + SST)
0 데이터(구성 모델·가격 원본 ✓) → 1 기본 설정 → 2 밸브 데이터(SST Batch 양식) → 3 계산·깡통 모델 → 4 구성·최종 모델 → 5 데이터시트

## 진행
| 단계 | 내용 | 상태 |
|---|---|---|
| 0 | 정리(태그 `v2.5`), 새 CLAUDE.md·설계, NiceGUI 뼈대 | 끝 (2026-12-01) |
| 1 | SST·RQM 마저 읽기(docs/sst.md · docs/rqm.md), 원본 엑셀 스키마·빈 양식 | 끝 (2026-12-01) |
| 2 | MA 직결 세로 조각(값 → 판단 → 화면 0–5 → 데이터시트), 양식-2 72대 인수 시험(63/72) | 끝 (2026-12-01) — 같이 클릭해 보기 |
| 3 | 삼보 웜 + MA(part-turn): SBWG 32종(카탈로그 2020 + BACK DATA 대조), SJV 15대 인수 시험(3/15 같음, 다른 12대 이유 확인) | 끝 (2026-12-01) — 삼보·NOAH 확인 대기 |
| 4 | 삼보 베벨 + MA(multi-turn): SB-V 23종(카탈로그 2020 + BACK DATA 대조), 직결 우선 + 줄별 Requires gearbox, SABIYA 46줄 인수 시험(20/46 같음, 33/46 같은 가격) | 끝 (2026-12-02) — 삼보·NOAH 확인 대기 |
| 5 | MS: 계열 틀만 넣었다(값은 NOAH 최신 MS 토크표를 받은 뒤, `master/sources/ms`). 원본 도구가 자기 행만 바꾸게 정리 | 틀 끝 (2026-12-02) — NOAH 자료 대기 |
| 6 | 견적서 | 상업 조건 확인 뒤 |

## 폴더
```
master/          원본 엑셀: sizing.xlsx(액추에이터 · 기어박스) · configuration.xlsx(옵션) · prices.xlsx
sizing/domain/   판단 (순수 코드)
sizing/master/   원본 읽기·점검·변경 기록
sizing/output/   데이터시트
sizing/service.py  SizingSession — 화면·명령줄이 부르는 한 곳
app/             화면 (NiceGUI)
main.py          화면 진입점
tests/           시험
```

## 실행
화면: `run_app.bat`을 두 번 누른다 → http://localhost:8510 (회사 PC 안에서만, 창을 닫으면 멈춘다).

```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m pytest      # 시험
& $py -X utf8 main.py        # 화면
& $py -X utf8 tools/build_ma_master.py   # MA 값을 원문서에서 원본 엑셀로 (값이 있으면 건너뜀)
& $py -X utf8 tools/build_prices.py      # 가격 BACK DATA → prices.xlsx (한 시트만: --force --only GearboxPrices)
& $py -X utf8 tools/build_worm_master.py # 삼보 웜기어 → Gearboxes (BACK DATA와 칸마다 대조, 웜 행이 있으면 건너뜀)
& $py -X utf8 tools/build_bevel_master.py # 삼보 베벨기어 → Gearboxes (BACK DATA와 칸마다 대조, 베벨 행이 있으면 건너뜀)
& $py -X utf8 tools/build_ms_master.py    # MS 계열 틀 (값은 NOAH 최신 표를 받은 뒤)
```
원본 도구는 모두 자기 행만 바꾸고 다른 계열 · 기어 행은 둔다(`tools/master_rows.py`).
