"""화면 진입점 — `python -X utf8 main.py` → http://localhost:8510 (127.0.0.1에만 연다). 서버가 뜨면 기본 브라우저로 연다.

`run_app.bat`과 `.claude/launch.json`이 이 파일을 띄운다. launch.json(내장 미리보기)은 `--no-browser`를 붙여
사용자 브라우저를 열지 않는다. 화면 시험은 `app.layout.root`를 NiceGUI user_simulation으로 직접 돌린다 (tests/test_app.py).
"""

import sys

from nicegui import ui

from app.layout import TITLE, root

if __name__ in {"__main__", "__mp_main__"}:
    show = "--no-browser" not in sys.argv[1:]
    ui.run(root, host="127.0.0.1", port=8510, title=TITLE, language="ko-KR", reload=False, show=show)
