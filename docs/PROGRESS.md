# 진행 메모 — 다음 작업자가 이어서 볼 것

마지막 갱신: 2026-11-30 (1단계 끝, 2단계 전)

## 끝난 것
- **0단계**
  - VBA를 `legacy/`로 옮겼다. `CLAUDE.md`·`README.md`·`docs/DESIGN.md`와 `.gitignore`를 새로 썼다.
  - env `actuator-sizing`에 xlwings 0.37.12·streamlit 1.67.0을 깔았다(시험 통과). `requirements.txt`에 버전을 고정했다.
- **1단계**
  - **모델 정보 테이블** (`data/catalog/`)
    - NA·SA: GECK-Ver.A 카탈로그. `tools/verify_geck.py`로 대조했다.
    - MA: Rev G 378행(`tools/import_ma_revg.py`). 베이스는 GECK p.7.
    - 그 밖: electrical, options(ICO N/A·FREE), enclosure, flanges, aliases, conflicts(4건), `_schema.csv`.
  - **ICO 스냅샷** `data/pricing/ico_2026.csv` + `.meta.json`(원본 sha256). 계획보다 앞당겼다. part-turn 순위가 원가를 쓰기 때문이다.
  - **도메인·엔진·검증기·결과 시트**: `sizing/`, `size.py`. 결과 시트는 선정·검증·대안·빈 칸 넷이다.
  - **입력 양식** `templates/project_input.xlsx`(`tools/make_input_template.py`). Multi-turn 앞 18열은 양식-2와 같다. 2026-11-30에 Project 시트에 `부족 허용오차 (%)` 두 칸을 더했다.
  - **벤치마크** `tests/benchmark/bench.py` → `output/benchmark/report.md`.
  - **빈 칸 보고서** `gaps.py` → `output/catalog_status_YYMMDD.xlsx`. NOAH 기술 요청 189칸(주로 MA·SR 정격전류, NA AC24V 가능 여부, NA120·NA350 플랜지), 출처 충돌 4건.
  - **시험**: `python -m pytest`로 264개. 내용은 단위, 점검 8개의 상태별 예, 독립 검증기, 표 점검(키·단조성·참조·제공 부서·②③ 정합성), 구조(층 import 금지, 9.8 상수 한 곳), 입력 오류, 벤치마크 기준값, 명령줄 끝까지 돌리기다.
    - 일부러 버그 7개를 넣어 모두 잡히는지 확인했다.
  - **part-turn 시험 워크북**: `tools/make_part_turn_fixture.py`가 정답 CSV에서 `tests/fixtures/part_turn_project.xlsx`를 만든다. 명령줄 결과와 벤치마크 결과가 10건 모두 같다.
- **2026-11-30에 고친 것**
  - `.gitignore`의 `output/`이 `sizing/output/`까지 막아 `result_sheets.py`가 지난 커밋에 빠져 있었다. 루트로 고정했다(`/output/`).
  - 검증기가 9.8을 따로 들고 있었다. 이제 `quantity.KGF_N`을 쓴다.
  - 양식-2 Rising/Rotating 표기 `Y / N`을 읽지 못해 빈 값이 되었다. 이제 `N / Y`(rotating)은 non-thrust 베이스 한도로 본다.
  - ICO MA03 행(0원, 비고 Temporary)이 결과에 "0원"으로 나왔다. 이제 미확인이다.
  - 불가 사유에 몇 % 모자란지 적는다. 맞는 모델이 없으면 가장 가까운 후보도 적는다.
  - 허용오차 안으로 모자란 경우 메시지를 `≥`가 아니라 `<`로 적는다.

## 벤치마크 결과 (2026-11-30 — 11-24와 같다)
| | 허용오차 0% | 1% |
|---|---|---|
| MA 72개: 독립 검증 통과 | 72/72 | 72/72 |
| MA 72개: 모델·kW·rpm 일치 | 63/72 | 62/72 |
| MA 72개: 설정 % 일치 | 68/72 | 68/72 |
| part-turn 정답 10건 일치 | 6/10 | 8/10 |

- 0%에서 NOAH와 모델이 다른 줄은 양식-2 행 54–62다. 설정 %가 다른 줄은 행 14다.
- 1%에서는 행 14가 MA02 0.75 kW로 바뀐다.
- `tests/test_benchmark.py`가 이 숫자와 줄 목록을 고정한다. 바뀌면 이유를 확인하고 시험과 이 표를 같이 고친다.

## 정한 것 (2026-11-30, 사용자)
1. **부족 허용오차**
   - 기본은 0%(엄격)다. Project 시트의 Multi-turn·Part-turn `부족 허용오차 (%)` 칸(0~5%)으로 건마다 켠다.
   - 켜면 허용오차 안의 부족은 ⚠ 확인필요가 된다. 독립 검증기도 같은 값을 쓴다.
2. **NOAH와 다른 줄**은 도구 규칙을 그대로 두고 NOAH에 묻는다(아래).

## NOAH에 물을 것 (NOAH 기술)
1. **MA03 3.7 kW와 5.5 kW** (양식-2 행 54–56, 10LCA01·02·03-AA002)
   - 요구 34.0 kg·m를 × 1.5 ÷ 0.9 하면 기준은 555.3 N·m다.
   - MA03 3.7 kW 100 rpm은 Rev G 556 N·m로 기준을 0.12% 넘는다. NOAH는 5.5 kW(817 N·m)를 골랐다.
   - 최소 토크 여유나 다른 기준(전류, 기동 토크)이 있는가?
2. **MA05 최대 추력** (행 57–62, 11·12·13LAB02·03-AA002)
   - 설계 추력은 46,053.8 kgf × 1.5 = 677.0 kN이다. GECK-Ver.A p.7 MA05 F35 최대 670 kN을 1.04% 넘는다.
   - NOAH는 MA05 22 kW 72.5 rpm을 골랐고 도구는 MA06을 고른다.
   - Rev G 토크 상향 때 최대 추력도 바뀌었는가, 아니면 1% 남짓한 초과를 받아 준 것인가?
3. **출력 설정 %** (행 14, 10LBA01-AA101)
   - 35.85 ÷ 55.10 = 65.06%인데 NOAH는 65%로 적었다. 5% 단위 올림이면 70%다.
   - 0.1%p 안쪽은 내리는 규칙이 있는가, 손으로 고친 것인가?
4. **Rev G 토크표(2024.08.19)가 현행인가?** GECK p.6 토크표와 다르다(conflicts.csv). 베이스 최대 토크(GECK p.7)도 Rev G보다 낮다.
5. **MOV 사이징 관행 확인**: 양식-2에서 찾은 작동시간 여유 10%와 설계 토크 최소 2 kg·m가 NOAH의 정한 규칙인가?
- 같이 보낼 것: 빈 칸 요청 워크북 `output/catalog_status_261130.xlsx`의 "NOAH 기술 요청" 시트(189칸)와 "출처 충돌" 시트(4건).

## 볼트 저장 제안 (볼트는 이 저장소에서 읽기만 한다 → 볼트 세션에서 저장)
- `3_Resources/제품/Noah MA.md`에 "NOAH MOV 사이징 관행"을 더한다.
  - 근거: 견적서 양식-2(NOAH 25-2633) 72개 태그를 Rev G로 재계산(2026-11-24·30). 확인필요(NOAH 질문 중).
  - SF 1.5, 토크 마진 10%(최대 토크 ≥ 토크 × 1.5 ÷ 0.9), 출력 설정 토크는 5% 단위 올림(71/72 일치)
  - rpm은 작동시간 ≤ 요구 상한 × 0.9 가운데 가장 느린 것
  - 토크 × 1.5가 2 kg·m보다 작으면 2 kg·m로 본다(14줄)
  - NOAH가 고른 MA05(행 57–62)는 GECK p.7 최대 추력을 1.04% 넘는다. 토크가 0.08% 모자란 MA02 0.75 kW(행 14)는 고르지 않았다. 이유는 NOAH에 묻는 중이다.
- `Noah MA.md`·`Noah NA.md`·`Noah SA.md`의 "관련 자료"에 도구 경로 `<NOAH>\actuatorSizing`(사이징·검증, 모델 정보 테이블 `data/catalog`)을 적는다.
- `Noah NA.md`: `actuatorSizing/data/sources/noah_torque_tables.md`의 NA 값 몇 칸은 GECK-Ver.A p.18과 다르다. 출처로 쓰지 않는다(GECK p.18과 PDF 텍스트 층이 칸마다 맞는다).

## 다음 — 2단계 (가격과 화면)
- `PriceRepository`, `ico_supplement.csv`(MA·MS·기어박스 키만, 가격 빈 칸), `customer_terms.csv`(기본 배수 1.25)
- `HistoryRepository`: `noah_data.db` so_domestic, 읽기 전용 URI
- `PriceProposal`(ICO, 과거가, 제안가, 최종 단가는 사용자)
- 결과의 `가격` 시트
- Streamlit 탭 1·2·3·5. `SizingSession`만 부른다.
- 멈춤 지점: 화면을 같이 클릭해 본다.
- 남은 빈틈:
  - SA 실선정 정답 사례(정답 CSV에 없다)
  - 기어 조합 벤치마크(4단계)

## 실행
```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m pytest
& $py -X utf8 size.py tests\fixtures\part_turn_project.xlsx --out output\part_turn_result.xlsx
& $py -X utf8 size.py tests\fixtures\ma72_project.xlsx --out output\ma72_result.xlsx
& $py -X utf8 -m tests.benchmark.bench
& $py -X utf8 gaps.py
& $py -X utf8 tools\make_part_turn_fixture.py      # 정답 CSV를 고친 뒤
& $py -X utf8 tools\make_input_template.py         # workbook_schema.py를 고친 뒤
```
