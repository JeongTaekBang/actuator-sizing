"""화면 진입점 — `python -X utf8 main.py` → http://localhost:8510 (127.0.0.1에만 연다).

`run_app.bat`과 `.claude/launch.json`이 이 파일을 띄운다. 화면 시험은 `app.shell.root`를
NiceGUI user_simulation으로 직접 돌린다 (tests/test_app.py).
"""

from nicegui import ui

from app.shell import TITLE, root

if __name__ in {"__main__", "__mp_main__"}:
    ui.run(root, host="127.0.0.1", port=8510, title=TITLE, language="ko-KR", reload=False, show=False)
