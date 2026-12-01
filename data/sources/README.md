# 원자료 목록

모델 정보 테이블(`data/catalog/*.csv`)의 `*_source` 열이 가리키는 문서다. 원본은 복사하지 않고 경로만 적는다. 원본은 읽기만 한다.

`<NOAH>` = `C:\Users\Jeongtaek.Bang\OneDrive - Rotork plc\바탕 화면\업무\NOAH ACTUATION`

| 출처 표기 | 문서 | 경로 | 비고 |
|---|---|---|---|
| GECK-Ver.A p.N | NOAH(emico) 종합 카탈로그 (국문), 43쪽 | `<NOAH>\Archived\3PST\야탑 미팅-20251216\111\참고\GECK-Ver.A_종합 카탈로그 (국).pdf` | p.N은 PDF 쪽 번호(인쇄 쪽 번호가 아니다). 텍스트 층이 있지만 순서가 뒤섞여 있어 쪽 이미지로 읽고 텍스트 층으로 대조한다(`tools/verify_geck.py`) |
| NOAH MA TORQUE TABLE Rev G | MA 토크 상향표 2024-08-19 Rev G (230/400V 모터 기준) | `<NOAH>\Archived\3PST\야탑 미팅-20251216\111\24.08.19_MA Series 토크상향 테이블(제출용).xlsx` | `tools/import_ma_revg.py`로 뽑는다. 견적(양식-2 NOAH 25-2633)에 쓰인 값 |
| NOAH_SO_PO_DN.xlsx ICO 시트 | NOAH 2026 관계사 가격표 (모델 × 옵션) | `<NOAH>\NOAH_SO_PO_DN.xlsx` | `tools/import_ico_options.py`가 옵션 가능 여부만 뽑는다. 가격은 2단계에서 스냅샷으로 쓴다 |
| 볼트 … .md | Obsidian 볼트 노트 (브로셔·인증서를 쪽수와 함께 옮겨 둔 것) | `C:\rotork-work\3_Resources\…` | 노트가 인용한 원문 쪽수를 함께 적는다 |
| 견적서 양식-2 | NOAH 견적서 NOAH 25-2633 (Nairyah BOP MOV, 72개 태그) | `<NOAH>\Archived\3PST\노아 견적서 양식\견적서 양식-2.xlsm` | MA 직결 벤치마크의 원본 (`tests/fixtures/`로 뽑는다) |
| 삼보산업 카다로그 2020 p.N | 삼보 기어박스 카탈로그 (스캔본, 208쪽) | `<NOAH>\Archived\3PST\야탑 미팅-20251216\111\삼보산업 카다로그 2020.pdf` | p.194–201 웜기어 기술 데이터 → `gearbox_worm.csv` (2026-12-01, 두 번 옮겨 적기, [기록](sambo_worm_transcription.md)). p.20 M·O·V 선정표에 입력 플랜지와 입력축 보어가 있다. 베벨(p.184–193)은 아직 |

## 이 폴더의 다른 파일
- `noah_torque_tables.md`, `Sambo_Gearbox_Specifications.md`: 옛 VBA 도구가 쓰던 정리본이다. 출처가 적혀 있지 않고, GECK 카탈로그와 다른 칸이 있다(예: NA150 50 Hz 작동시간 md 114초 / 카탈로그 111초, NA060 이상 AC220V 전류). **모델 정보 테이블의 출처로 쓰지 않는다.** 삼보 표는 4단계에서 카탈로그 원문과 대조할 때만 참고한다.
