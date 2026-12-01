# 삼보 웜기어 표 옮겨 적기 기록 (`data/catalog/gearbox_worm.csv`)

2026-12-01. SJV(수원 EPC) 견적 검증에 MA + 삼보 웜기어 조합이 필요해서 4단계의 웜기어 표를 먼저 만들었다.

## 원본
- `<NOAH>\Archived\3PST\야탑 미팅-20251216\111\삼보산업 카다로그 2020.pdf` (스캔본 208쪽, 텍스트 층 없음, 읽기만 했다)
- p.194–201 "Worm Gear Actuators / TECHNICAL DATA" 표: Model · Ratio · Max. Output Torque (N·m, ft·lbf) ·
  Mechanical Advantage (±10%) · Max. Input Torque (N·m) · Turns to Close (REV) · Bore Diameter (Stem. Max) ·
  Mounting Flange (ISO5210/1)
- 표마다 Remark: "Ratio & Base specification to be changeable." / "Max Output Torque includes safety factor." /
  "If any request requirement, please contact us any time."
- p.20 M·O·V Type 선정표: 전동 액추에이터용 입력 플랜지(F-10~F-40)와 입력축 최대 지름. 판정에는 쓰지 않는다
  (NOAH 조립 범위). p.202 = SBWG-12·13, p.203–205 = 빈 표, p.206 = 보증, p.207–208 = 사진·뒤표지.

## 방법 (docs/DESIGN.md "스캔본·깨진 PDF 옮겨 적기")
1. pymupdf(env `rotork-work`)로 p.194–208을 150 dpi 이미지로 만들었다. 옮겨 적는 사람은 300–2400 dpi로 잘라 다시 봤다.
2. 서브에이전트 둘(A·B)이 서로의 결과를 보지 않고 30행을 따로 옮겨 적었다.
3. 스크립트로 칸마다 비교했다: **30행 × 9칸, 다른 칸 0** (공백 표기만 달랐다 — `75(20x12)` / `75 (20x12)`).
4. 출력 플랜지 칸의 줄 구조(1줄 = 표준, OPTION 줄 = 옵션)는 p.194–201 플랜지 열을 잘라 붙인 이미지로 직접 읽었다.
5. 두 사람 모두 확인한 일관성: ft·lbf ≈ N·m × 0.7376, 최대 입력 ≈ 최대 출력 ÷ MA (1% 안), Turns = 기어비 ÷ 4.
   이 관계는 `tests/test_catalog.py`가 표에서 다시 본다.

## 옮긴 행과 이름
- 카탈로그 이름 `SBWG-35`(기본) · `SBWG-35-1S`(1단 감속 추가) → NOAH 발주 표기 `SBWG-35M` · `SBWG-35-1SM`.
  `M`은 전동(M·O·V) 조합으로 추정한다 — 삼보 확인 필요(볼트 기어박스.md "확인 필요"에도 있다).
- 크기 BF, 0, 00, 01, 02, 03, 35, 04, 05, 55, 06, 07, 75, 08, 09, 10 × (기본, -1S) = 30행.
  TN·MT·DC·-1SD·-2SD·-2B·-3W 변형은 옮기지 않았다.
- 합쳐진 칸: 최대 출력·보어·플랜지는 크기 묶음 하나, 기어비·MA·최대 입력은 세 줄(기본·TN·MT) 묶음, Turns는 기본·TN 두 줄
  (MT 줄은 제 값이 따로 있다). SBWG-0만 Turns 9 한 칸이 세 줄을 덮는다.
- 괄호 표기 `(F-20)`: SBWG-03(표준), SBWG-35(표준 줄), SBWG-04(옵션 줄). ISO 5211에 없는 크기라 뜻을 삼보에 묻는다.
  표에는 F20으로 넣고 note에 적었다.
- 카탈로그 오기(옮기지 않은 행): p.195 `SBWG-02TM-1S`(02MT-1S의 오기로 보인다), p.200 SBWG-08DC ft·lbf 빈 칸.

## NOAH 견적 BACK DATA와 대조
- `C:\rotork-work\1_Projects\수원 EPC\에스제이브이\견적\Origin_세진밸브 확인 1R_0922.xlsm` '기어박스 BACK DATA' (읽기만 했다)
- NOAH 29행(SBWG-BFM … SBWG-10-1SM)의 기어비·최대 출력·MA·최대 입력·Turns가 카탈로그와 **모두 같다**. 그래서 conflicts.csv에
  넣을 것이 없다. SBWG-10M은 NOAH 목록에 없다.
- NOAH 값은 대조에만 썼다. 표의 값은 카탈로그 값이다(CLAUDE.md 데이터 규칙).

## 빈 칸
- `ip_std`: 기술 데이터 표에 외함 등급이 없다 → 삼보 요청(하늘색). 기어 조합에 IP·방폭 요구가 있으면 ⚠ 확인필요가 된다.
