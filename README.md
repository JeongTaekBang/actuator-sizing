# actuator-sizing

NOAH 전동 액추에이터 사이징 → 선정 검증 → 국내 견적서 도구 (Python 재작성, 진행 중).

- 설계: [docs/DESIGN.md](docs/DESIGN.md)
- 작업 규칙: [CLAUDE.md](CLAUDE.md)
- 옛 Excel·VBA 도구: [legacy/](legacy/)

## 진행 상황
| 단계 | 내용 | 상태 |
|---|---|---|
| 0 | 저장소 정리, 환경 | 끝 |
| 1 | NA·SA·MA 직결: 모델 테이블 → 선정 → 검증 → 결과 시트, 빈 칸 요청 워크북, 벤치마크 | 진행 중 (docs/PROGRESS.md) |
| 2 | 가격(ICO 스냅샷·고객 배수·과거가), Streamlit 화면 | 예정 |
| 3 | 국내 견적서 (xlsx·PDF) | 예정 |
| 4 | SR·MS, 삼보 기어박스 조합 | 예정 |
| 5 | 회신으로 빈 칸 채우기 | 계속 |

## 폴더
```
data/catalog/    모델 정보 테이블 (카탈로그 값만, 빈 칸 = 미확인)
data/pricing/    가격 테이블
data/sources/    원자료 메모와 카탈로그 경로
sizing/          도메인·엔진·저장소·출력
tests/           단위 시험, 벤치마크(tests/benchmark), 고정 데이터(tests/fixtures)
templates/       입력 양식, 견적서 양식
legacy/          옛 VBA 도구
```

## 실행 (명령줄)
```powershell
$py = "$env:LOCALAPPDATA\miniconda3\envs\actuator-sizing\python.exe"
& $py -X utf8 -m pytest
& $py -X utf8 size.py <프로젝트 워크북.xlsx>
& $py -X utf8 gaps.py
```
