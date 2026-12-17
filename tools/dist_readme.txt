NOAH MA · MS 전동 액추에이터 + 삼보 기어박스 Sizing & Selection — 검증용 배포판

이 폴더만 있으면 돕니다. 설치할 것은 없습니다 (Python이 runtime 폴더에 들어 있습니다).
버전은 VERSION.txt의 첫 줄입니다.
master\prices.xlsx에 가격(내부 자료)이 들어 있습니다. 이 폴더와 zip을 다른 곳에 전달하지 않습니다.


1. 풀기
   - 풀기 전에 zip 파일을 오른쪽 클릭 → 속성 → "차단 해제"에 표시 → 확인. (실행할 때 보안 경고가 덜 뜹니다)
   - 짧은 경로에 풉니다. 예: C:\actuator-sizing
     바탕 화면 · 문서처럼 OneDrive가 동기화하는 폴더는 피합니다 (경로가 길면 풀리지 않고, 파일이 잠길 수 있습니다).

2. 화면으로 쓰기
   - run_app.bat을 두 번 누릅니다. 검은 창이 뜨고 조금 뒤 브라우저에 http://localhost:8510 이 열립니다.
     브라우저가 열리지 않으면 주소창에 그 주소를 직접 넣습니다.
   - Home → New batch → [Import Excel] 또는 [+ Line]으로 밸브 줄을 넣고 [Match]를 누릅니다.
     줄을 누르면 Input · Result · Alternatives · Configuration · Price 탭이 보입니다. [Datasheet] · [Quotation]으로 엑셀을 받습니다.
   - 끝낼 때는 검은 창을 닫습니다. 이 PC 안에서만 열립니다 (다른 PC에서는 들어올 수 없습니다).

3. 엑셀 한 파일로 쓰기 (화면 없이)
   - templates\valve_input.xlsx를 복사해 Valves 시트에 밸브 줄을 채웁니다. 채운 보기는 templates\example_batch.xlsx입니다.
   - Stroke time을 비우면 Size 1인치(25 mm)당 5초를 요구 시간으로 씁니다. Size는 단위와 함께 적습니다 (DN100 · 100A · 4").
     숫자만 적은 Size와 Globe · Choke 밸브는 작동시간을 비교하지 않습니다.
   - 그 파일을 run_sizing.bat 위에 끌어다 놓습니다. 같은 폴더에 <이름>_datasheet.xlsx가 생깁니다.
     파일 · 폴더 이름에 & 나 쉼표(,)가 있으면 끌어다 놓기로는 읽지 못합니다. 이름을 바꾸거나 화면의 [Import Excel]을 씁니다.

4. 원본 값을 고쳐 볼 때
   - master\sizing.xlsx(액추에이터 · 기어박스 · 플랜지 · 옵션)와 master\prices.xlsx(가격)를 엑셀에서 고치고 저장합니다.
   - 화면의 Data Admin → [Reload]를 누르면 오류 · 경고 · 빈 칸이 보입니다.
   - 빈 칸 = 미확인, N/A = 해당 없음, 0 = 실제 0 입니다.
   - 어느 값이 어느 결과에 쓰이는지, 무엇을 채우면 되는지는 MASTER_GUIDE.html에 있습니다 (두 번 누르면 브라우저로 열립니다).

5. 다른 점을 찾았을 때 보내 주실 것
   - VERSION.txt의 첫 줄
   - 넣은 입력 (입력 엑셀 또는 화면 캡처)
   - 나온 결과 ([Datasheet]로 받은 엑셀 또는 화면 캡처)와 기대한 결과
   - master\를 고쳤다면 고친 엑셀 파일

6. 새 배포판을 받았을 때
   - 옛 폴더를 지우고 새로 풉니다. 만든 배치는 폴더 밖(%LOCALAPPDATA%\actuator-sizing\projects)에 있어 그대로 남습니다.
   - master\를 고쳐 쓰고 있었다면 지우기 전에 그 엑셀을 따로 둡니다.

실행되지 않을 때
   - 검은 창에 찍힌 글을 그대로(화면 캡처) 보내 주세요.
