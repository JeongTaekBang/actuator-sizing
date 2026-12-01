# CLAUDE.md — actuator-sizing

NOAH 전동 액추에이터(part-turn NA·SA·SR, multi-turn MA·MS + 삼보 기어박스)를 사이징하고, 선정을 검증하고, 국내 견적서를 만드는 Python 도구다. 설계 원문은 `docs/DESIGN.md`이고, 구현이 달라지면 그 문서도 같이 고친다. 대화는 한국어로 한다.

## 층 — 바뀌는 이유가 다르면 파일도 다르다

| 층 | 위치 | 규칙 |
|---|---|---|
| ① 입력 | 밸브 데이터 엑셀 (빈 양식 `templates/valve_input.xlsx`, Part-turn·Multi-turn 시트) + 앱 프로젝트 파일(JSON, `%LOCALAPPDATA%\actuator-sizing\projects`) | 엑셀은 가져오기만 하고 다시 쓰지 않는다(2026-12-01 사용자 결정). 일반 설정·줄 편집·고른 모델·단가는 프로젝트 파일에 있다. 결과 워크북은 새 파일로 내보낸다 |
| ② 모델 정보 테이블 | `data/catalog/*.csv` | 카탈로그·제조사 문서 값만 채운다. 모르는 값은 빈 칸 |
| ③ 가격 테이블 | `data/pricing/` | ICO는 스냅샷(원본 해시·날짜)으로만 쓴다 |
| ④ 판단 | `sizing/domain/`, `sizing/engine.py` | 순수 코드. openpyxl·xlwings·sqlite3·pandas를 import하지 않는다(테스트가 막는다) |
| ⑤ 출력 | `sizing/output/`, `templates/` | 내용 객체와 엑셀 렌더러를 나눈다 |
| ⑥ 화면 | `app/` (Streamlit) | `SizingSession`만 부른다. 판단·가격 계산을 넣지 않는다 |

## 데이터 규칙 (틀린 사양 한 줄이 견적 오류가 된다)
- **빈 칸 = 미확인, `N/A` = 해당 없음, `0` = 실제 0.** 셋을 섞지 않는다. 빈 칸을 0이나 추정값으로 바꾸지 않는다.
- CSV는 UTF-8 BOM이다. 읽을 때 `dtype=str, keep_default_na=False, na_values=[""]`로 읽는다. 그래야 NOAH `NA` 계열 코드와 `N/A`가 빈 값이 되지 않는다. 형 변환은 `data/catalog/_schema.csv`를 따른다.
- 출처는 칸 단위다. 열 묶음마다 `*_source` 열을 두고, 문서끼리 다르면 `conflicts.csv`에 적는다.
- 주문 실적에서 얻은 단서는 값 칸에 넣지 않고 `note`에만 적는다.
- kgf 환산은 9.8이다(NOAH 양식과 같다). 상수는 `sizing/domain/quantity.py` 한 곳에만 둔다.
- 계산은 손으로 하지 않고 코드로 한다.

## 판단 규칙의 근거
사이징 규칙은 볼트 `C:\rotork-work`의 노트와 Inside Sales Guide 추출본이 근거다. 클래스·함수 docstring에 노트 이름이나 쪽수를 적는다. 근거가 확인되지 않은 규칙은 `confidence="확인필요"`로 두고, 그 규칙으로 낸 판정은 "충족"이 아니라 "확인필요"가 된다.
- 주로 보는 노트: `3_Resources/제품/기어박스.md`, `Noah NA.md`, `Noah SA.md`, `Noah SR.md`, `Noah MA.md`, `전동 액추에이터.md`, `Noah ICO 가격표와 옵션.md`, `2_Areas/업무프로세스/견적.md`, `사양 검토.md`, `Templates/T-제품.md`

## 쓰기 범위
- 이 폴더(`actuatorSizing`) 안에서만 쓴다.
- 볼트, NOAH ACTUATION의 다른 폴더, `noah_data.db`, `NOAH_SO_PO_DN.xlsx`, `Archived\` 카탈로그는 읽기만 한다. DB는 `sqlite3.connect(Path(p).as_uri() + "?mode=ro", uri=True)`로 연다.

## 환경
- Python: `C:\Users\Jeongtaek.Bang\AppData\Local\miniconda3\envs\actuator-sizing\python.exe` (conda가 PATH에 없다). 한글 출력은 `-X utf8`.
- 테스트: `python -m pytest`. Excel이 필요한 테스트는 `@pytest.mark.excel`이고 기본 실행에서 건너뛴다(`-m excel`로 돌린다).
- PDF 추출(pymupdf·pdfplumber)은 env `rotork-work`로 돌린다. 이 도구의 실행 의존성에 넣지 않는다.
- 패키지를 더할 때는 사용자 승인을 받고 `requirements.txt`에 버전을 고정한다.

## Git
- 커밋은 단계마다 한다. 메시지는 `feat:`, `fix:`, `docs:`, `data:`, `chore:` 형식이고 끝에 세션이 지정한 Co-Authored-By 줄을 붙인다.
- 이 저장소에는 git 사용자 설정이 없다. 커밋할 때 직전 커밋의 작성자를 `-c user.name=… -c user.email=…`로 넘긴다.
- 저장소는 private이다(2026-11-24 확인). 가격·고객 배수·실견적 fixture를 커밋하기 전에 `https://api.github.com/repos/JeongTaekBang/actuator-sizing`가 로그인 없이 404인지 다시 확인한다.
- push는 사용자가 한다.

## legacy/
옛 Excel·VBA v3.0이다. 입력 열과 메시지 문구의 참고로만 본다. 물리 오류(part-turn 밸브에 NA·SA + 기어박스, `legacy/vba/modSizing.bas:486`)와 지어낸 값(가격, 플랜지)은 옮기지 않는다.
