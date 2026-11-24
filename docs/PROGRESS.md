# 진행 메모 — 다음 작업자가 이어서 볼 것

마지막 갱신: 2026-11-24 (1단계 도중에 멈춤)

## 끝난 것
- **0단계**: VBA를 `legacy/`로 옮김, `CLAUDE.md`·`README.md`·`docs/DESIGN.md`, `.gitignore`, env `actuator-sizing`에 xlwings 0.37.12·streamlit 1.67.0 설치(시험 통과), `requirements.txt` 고정.
- **모델 정보 테이블** (`data/catalog/`)
  - NA·SA: GECK-Ver.A 카탈로그 쪽 이미지에서 옮겨 적고 `tools/verify_geck.py`로 대조했다. NA는 PDF 텍스트 층과, SA는 `noah_torque_tables.md`(독립된 옮겨 적기)와 칸마다 일치. `noah_torque_tables.md`의 NA 값 몇 칸은 카탈로그와 달라 출처로 쓰지 않는다.
  - MA: Rev G 엑셀에서 `tools/import_ma_revg.py`로 378행. 베이스(플랜지·추력·스템)는 GECK p.7.
  - electrical, options(ICO N/A·FREE에서 `tools/import_ico_options.py`), enclosure, flanges, aliases, conflicts(4건), `_schema.csv`(열마다 자료형·용도·제공 부서).
- **ICO 스냅샷** `data/pricing/ico_2026.csv` + `.meta.json`(원본 sha256). 계획보다 앞당겼다: 1단계 순위가 "조건을 맞춘 후보 가운데 ICO 원가가 낮은 쪽"을 쓰기 때문이다. 고객 배수·과거가·제안가는 그대로 2단계.
- **도메인·엔진·검증기**: `sizing/domain/`(quantity, status, checklist, project, actuator, drive, checks 8개, pricing, ranking, trace, verifier), `sizing/engine.py`, `sizing/repository.py`, `sizing/service.py`, `sizing/output/result_sheets.py`, `size.py`.
- **입력 양식** `templates/project_input.xlsx` (`tools/make_input_template.py`). Multi-turn 앞 18열은 양식-2와 같다.
- **벤치마크** `tests/benchmark/bench.py` → `output/benchmark/report.md`. 고정 데이터 `tests/fixtures/`(ma72_input·expected·project, part_turn_golden).
- **빈 칸 보고서** `gaps.py` → `output/catalog_status_YYMMDD.xlsx`(표마다 색칠, 부서별 요청 시트, 출처 충돌 시트). 지금: NOAH 기술 요청 189칸(주로 MA·SR 정격전류, NA AC24V 가능 여부, NA120·NA350 플랜지), 출처 충돌 4건.

## 벤치마크 결과 (2026-11-24)
| | 허용오차 0% | 1% |
|---|---|---|
| MA 72개: 독립 검증 통과 | 72/72 | 72/72 |
| MA 72개: 모델·kW·rpm 일치 | 63/72 | 62/72 |
| MA 72개: 설정 % 일치 | 68/72 | 68/72 |
| part-turn 정답 10건 일치 | 6/10 | 8/10 |

양식-2에서 새로 확인한 NOAH MOV 관행(SizingPolicy `NOAH MOV 관행`에 넣었다, 확인필요):
- rpm: 작동시간 ≤ 요구 상한 × 0.9 인 것 가운데 가장 느린 것
- 설계 토크(토크 × 1.5)가 2 kg·m보다 작으면 2 kg·m로 본다 (14줄 모두 R열을 손으로 덮어썼다)

## 사용자와 정할 것 (1단계 멈춤 지점)
1. **부족 허용오차**: NOAH는 1% 안쪽 부족을 받아 준 적이 있다(Flomatic NA028 실제 SF 1.29·NA350 1.298을 1.3으로, MA05 추력 677 > 670 kN). 기본을 0%(엄격)로 둘지 1%로 둘지. 1%면 part-turn은 맞지만 MA 1줄(행 14)이 MA02 0.75 kW로 바뀐다.
2. **MA03 3.7 kW vs 5.5 kW (행 54–56)**: 3.7 kW가 여유 0.1%로 통과하는데 NOAH는 5.5 kW를 골랐다. 최소 여유가 있는지 NOAH에 물을지.
3. **설정 % 예외 (행 14)**: 65.06%를 NOAH는 65%로 적었다(올림 규칙이면 70%).
4. 볼트 저장 제안: NOAH MOV 관행(작동시간 여유 10%, 최소 2 kg·m), `noah_torque_tables.md`가 카탈로그와 다르다는 점.

## 남은 1단계 작업
- `tests/` pytest: 단위(환산 9.8, turns, 작동시간 표기, SizingPolicy), 구조(domain이 openpyxl·xlwings·sqlite3·pandas를 import하지 않음, `NA`·`N/A`·빈 칸 구분), 검증기(일부러 틀린 선택을 잡는다), 스키마 점검(키 중복, 크기별 토크 단조성), 벤치마크 기준값.
- part-turn 시험 워크북(`tests/fixtures/`)으로 `size.py` 끝까지 돌려 보기와 결과 시트 눈으로 확인.
- README 진행 표, `docs/DESIGN.md`에 계획과 달라진 점(ICO 스냅샷 앞당김, 작동시간 여유·최소 설계 토크·부족 허용오차, 플랜지 불일치 = 불가, 스템 Deviation은 순위에 안 씀) 반영.
- 1단계 커밋 → 멈춤 지점 보고.

## 실행
```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 size.py tests\fixtures\ma72_project.xlsx --out output\ma72_result.xlsx
& $py -X utf8 -m tests.benchmark.bench
& $py -X utf8 gaps.py
```
