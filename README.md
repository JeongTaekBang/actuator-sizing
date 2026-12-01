# actuator-sizing

NOAH 전동 액추에이터 사이징 → 선정 검증 → 국내 견적서 도구 (Python 재작성, 진행 중).

- 설계: [docs/DESIGN.md](docs/DESIGN.md)
- 진행 메모: [docs/PROGRESS.md](docs/PROGRESS.md)
- 작업 규칙: [CLAUDE.md](CLAUDE.md)
- 옛 Excel·VBA 도구: [legacy/](legacy/)

## 진행 상황
| 단계 | 내용 | 상태 |
|---|---|---|
| 0 | 저장소 정리, 환경 | 끝 |
| 1 | NA·SA·MA 직결: 모델 테이블 → 선정 → 검증 → 결과 시트, 빈 칸 요청 워크북, 벤치마크, 시험 | 끝 (2026-11-30). NOAH 질문 회신 대기 |
| 2 | 가격(ICO 스냅샷·보충표·고객 배수·과거가), Streamlit 화면 | 끝 (2026-11-30) |
| 2.5 | 앱 중심 구조(밸브 엑셀은 가져오기만, 프로젝트 파일), MA + 삼보 웜기어 조합, 산출 근거, 에스제이브이 견적 검증 | 끝 (2026-12-01). NOAH·SJV·삼보 질문 회신 대기 |
| 3 | 데이터시트·국내 견적서 (xlsx·PDF) | 다음 (상업 조건 확인 뒤) |
| 4 | SR·MS, 베벨 기어 조합 | 예정 |
| 5 | 회신으로 빈 칸 채우기 | 계속 |

## 폴더
```
data/catalog/    모델 정보 테이블 (카탈로그 값만, 빈 칸 = 미확인)
data/pricing/    가격 테이블 (ICO 스냅샷, 보충표, 고객 배수)
data/sources/    원자료 메모와 카탈로그 경로
sizing/          도메인·엔진·저장소·출력·서비스(SizingSession)
app/             화면 (Streamlit, SizingSession만 부른다)
tests/           시험(pytest), 벤치마크(tests/benchmark), 고정 데이터(tests/fixtures)
templates/       밸브 데이터 입력 양식 (valve_input.xlsx)
tools/           표·양식·고정 데이터를 만드는 도구
legacy/          옛 VBA 도구
```

## 실행
화면: `run_app.bat`을 두 번 누른다 → http://localhost:8510 (회사 PC 안에서만, 창을 닫으면 멈춘다).
흐름은 AX(RQM) 전동 사이징 툴과 같다: **1 일반 설정**(전원·IP·방폭·계열·SF) → **2 밸브 입력**(엑셀 가져오기) →
사이드바 [사이징 실행] → **3 사이징 결과**(근거·대안) → **4 가격**. 엑셀은 읽기만 하고, 프로젝트는
`%LOCALAPPDATA%\actuator-sizing\projects\`에 자동 저장된다(사이드바에서 열기·내려받기·올리기).

```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m pytest                       # 시험 (Excel이 필요한 시험은 -m excel)
& $py -X utf8 size.py <밸브 데이터.xlsx | 프로젝트.json> [--settings 설정.json] [--out 결과.xlsx]
& $py -X utf8 size.py tests\fixtures\sjv_valves.xlsx --settings tests\fixtures\sjv_settings.json   # 예: 에스제이브이 15대
& $py -X utf8 -m tests.benchmark.bench        # → output/benchmark/report.md
& $py -X utf8 gaps.py                         # → output/catalog_status_YYMMDD.xlsx
```

빈 입력 양식은 `templates/valve_input.xlsx`다(Part-turn·Multi-turn 시트, 필수 열만). 고치려면 `sizing/workbook_schema.py`를
바꾸고 `tools/make_input_template.py`를 다시 돌린다.
