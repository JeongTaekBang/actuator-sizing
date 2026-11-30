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
| 2 | 가격(ICO 스냅샷·보충표·고객 배수·과거가), Streamlit 화면 | 코드 끝 (2026-11-30). 사용자와 같이 클릭해 보기 |
| 3 | 국내 견적서 (xlsx·PDF) | 다음 |
| 4 | SR·MS, 삼보 기어박스 조합 | 예정 |
| 5 | 회신으로 빈 칸 채우기 | 계속 |

## 폴더
```
data/catalog/    모델 정보 테이블 (카탈로그 값만, 빈 칸 = 미확인)
data/pricing/    가격 테이블 (ICO 스냅샷, 보충표, 고객 배수)
data/sources/    원자료 메모와 카탈로그 경로
sizing/          도메인·엔진·저장소·출력·서비스(SizingSession)
app/             화면 (Streamlit, SizingSession만 부른다)
tests/           시험(pytest), 벤치마크(tests/benchmark), 고정 데이터(tests/fixtures)
templates/       입력 양식
tools/           표·양식·고정 데이터를 만드는 도구
legacy/          옛 VBA 도구
```

## 실행
화면: `run_app.bat`을 두 번 누른다 → http://localhost:8510 (회사 PC 안에서만, 창을 닫으면 멈춘다).
연 워크북은 `%LOCALAPPDATA%\actuator-sizing\autosave\`의 사본에서 고치고, 원본은 [원래 파일에 저장]에서만 바뀐다.

```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m pytest                       # 시험 (Excel이 필요한 시험은 -m excel)
& $py -X utf8 size.py <프로젝트 워크북.xlsx> [--out 결과.xlsx]
& $py -X utf8 -m tests.benchmark.bench        # → output/benchmark/report.md
& $py -X utf8 gaps.py                         # → output/catalog_status_YYMMDD.xlsx
```

빈 입력 양식은 `templates/project_input.xlsx`다. 고치려면 `sizing/workbook_schema.py`를 바꾸고 `tools/make_input_template.py`를 다시 돌린다.
