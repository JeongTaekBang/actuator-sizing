"""배포판을 만든다 — 다른 PC에서 zip을 풀고 `run_app.bat`을 누르면 도는 폴더다 (Python을 함께 담는다).

    python -X utf8 tools/make_dist.py            # dist/actuator-sizing-<커밋 날짜>-<커밋>.zip

배포판은 커밋 하나다. 도구 파일(PAYLOAD)은 작업 폴더가 아니라 HEAD에서 뽑는다(`git archive`) — 커밋하지 않은 변경은 담기지 않고,
그런 변경이 있으면 이름을 알린다. Python은 python.org의 내장용(embeddable) 배포본을 `runtime/`에 풀고, 패키지는 지금 env에 깔린
(= 시험이 통과한) 파일을 `runtime/Lib/site-packages`에 그대로 복사한다 — requirements.txt의 `# dev` 윗줄과 그 의존 패키지다.
`runtime/python3xx._pth`가 모듈을 찾는 길을 배포판 폴더 안으로만 한정한다(받는 PC의 다른 Python · 환경 변수를 보지 않는다).
조립은 시스템 임시 폴더에서 하고(OneDrive 밖), 담은 Python으로 스스로 점검한 뒤에만 zip을 쓴다.
원본 안내(HEAD의 `docs/MASTER_GUIDE.md`)는 브라우저로 여는 `MASTER_GUIDE.html`로 바꿔 담고, 끝에 그 배포판의 원본 점검 결과를 붙인다.

Python 판이 바뀌면 python.org가 적은 SHA-256을 EMBED_SHA256에 더한다 — 없는 판은 받지 않고 멈춘다.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import os
import platform
import re
import shutil
import subprocess
import sys
import tarfile
import tempfile
import urllib.request
import zipfile
from collections.abc import Iterable
from datetime import datetime
from importlib import metadata
from pathlib import Path

import markdown2  # nicegui가 함께 까는 패키지다 — 이 도구를 위해 따로 더하지 않았다
from packaging.requirements import Requirement
from packaging.utils import canonicalize_name

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.project import ENV_HOME  # noqa: E402

NAME = "actuator-sizing"  # zip 안의 폴더 이름 · zip 이름의 머리
PAYLOAD = ("app", "sizing", "main.py", "master", "templates", "run_app.bat", "run_sizing.bat")  # HEAD에서 뽑는 것
README = ROOT / "tools" / "dist_readme.txt"  # 받는 사람이 읽는 안내 — 배포판의 README.txt가 된다
GUIDE = "docs/MASTER_GUIDE.md"  # 원본 안내 — 담는 원본 · 정의와 짝이라 HEAD의 것을 MASTER_GUIDE.html로 바꿔 담는다
DIST = ROOT / "dist"
EMBED_URL = "https://www.python.org/ftp/python/{v}/python-{v}-embed-amd64.zip"
# python.org가 적은 값 (www.python.org/api/v2/downloads/release_file — 2026-12-08에 받은 파일과 대조했다)
EMBED_SHA256 = {"3.13.12": "76f238f606250c87c6beac75dccd35ee99070a13490555936abb6cb64ecce3d0"}

# 담은 Python이 스스로 확인한다: 화면 · 명령줄 모듈이 불러지고, 불러온 모듈이 모두 배포판 폴더 안의 파일이다.
PROBE = """
import pathlib, sys
import PIL, nicegui, openpyxl
import app.layout, sizing.cli
root = pathlib.Path(sys.argv[1]).resolve()
files = {m.__name__: getattr(m, "__file__", None) for m in list(sys.modules.values())}
outside = sorted(n for n, f in files.items() if f and root not in pathlib.Path(f).resolve().parents)
assert pathlib.Path(sys.prefix).resolve() == root / "runtime" and not outside, (sys.prefix, outside)
"""

# MASTER_GUIDE.html의 꼴 — 파일 하나로 열린다(바깥 글꼴 · 스크립트 없음). 넓은 창에서는 차례가 왼쪽에 붙어 있다.
GUIDE_STYLE = """
body { margin: 0; font: 15px/1.6 "Malgun Gothic", "Segoe UI", sans-serif; color: #1f2328; }
nav, main { padding: 16px 28px; box-sizing: border-box; }
nav { background: #f6f8fa; font-size: 13px; }
nav ul { margin: 0; padding-left: 16px; list-style: none; }
nav > ul { padding-left: 0; }
nav a { color: #0b57d0; text-decoration: none; }
main { max-width: 1180px; }
h1 { font-size: 24px; } h2 { margin-top: 40px; padding-bottom: 4px; border-bottom: 2px solid #d0d7de; font-size: 20px; }
h3 { margin-top: 28px; font-size: 16px; }
table { border-collapse: collapse; margin: 12px 0; font-size: 14px; }
th, td { border: 1px solid #d0d7de; padding: 5px 9px; vertical-align: top; text-align: left; }
th { background: #f6f8fa; white-space: nowrap; }
code { padding: 1px 4px; border-radius: 3px; background: #eff1f3; font: 13px Consolas, "Malgun Gothic", monospace; }
pre { padding: 12px; overflow-x: auto; background: #f6f8fa; line-height: 1.35; }
pre code { padding: 0; background: none; white-space: pre-wrap; }
.stamp { color: #57606a; font-size: 13px; }
@media (min-width: 1000px) {
  nav { position: fixed; top: 0; bottom: 0; left: 0; width: 260px; overflow-y: auto; }
  main { margin-left: 260px; }
}
@media print { nav { display: none; } main { margin: 0; max-width: none; } }
"""


def git(*args: str) -> str:
    return subprocess.run(["git", *args], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", check=True).stdout.strip()


def runtime_requirements(text: str) -> list[Requirement]:
    """requirements.txt에서 실행에 쓰는 패키지 — `# dev` 줄 위의 것만이다(그 아래는 시험용)."""
    found = []
    for line in text.splitlines():
        if line.strip().lower() == "# dev":
            break
        spec = line.partition("#")[0].strip()
        if spec:
            found.append(Requirement(spec))
    return found


def closure(roots: Iterable[Requirement]) -> dict[str, metadata.Distribution]:
    """roots와 그 의존 패키지 — 이 env에 깔린 배포본을 따라간다(이름 → 배포본). `uvicorn[standard]`처럼 extra를 달고 찾는 의존은
    그 extra의 것까지 따라간다. 이 PC에 맞지 않는 의존(다른 OS · 요구하지 않은 extra)은 따라가지 않는다."""
    found: dict[str, metadata.Distribution] = {}
    seen: set[tuple[str, str]] = set()  # (패키지, extra) — 한 번씩만 따라간다
    todo = list(roots)
    while todo:
        req = todo.pop()
        name = canonicalize_name(req.name)
        if name not in found:
            try:
                found[name] = metadata.distribution(req.name)
            except metadata.PackageNotFoundError:
                raise SystemExit(f"이 env에 {req.name}이(가) 없다 — requirements.txt대로 깔려 있는지 본다") from None
        for extra in ("", *req.extras):
            if (name, extra) in seen:
                continue
            seen.add((name, extra))
            wanted = (Requirement(line) for line in found[name].requires or [])
            todo += [dep for dep in wanted if dep.marker is None or dep.marker.evaluate({"extra": extra})]
    return found


def pth_lines(stdlib_zip: str) -> tuple[str, ...]:
    """담은 Python이 모듈을 찾는 길 — 배포판 폴더(app · sizing) · 표준 라이브러리 zip · runtime · 패키지. 이 넷뿐이다."""
    return ("..", stdlib_zip, ".", "Lib\\site-packages")


def version_stamp() -> str:
    """<커밋 날짜>-<커밋> — 같은 커밋은 같은 이름이다."""
    return f"{git('log', '-1', '--format=%cd', '--date=format:%Y%m%d')}-{git('rev-parse', '--short', 'HEAD')}"


def export_head(folder: Path) -> None:
    """HEAD의 도구 파일을 folder에 푼다 — .gitattributes의 줄 끝 규칙(bat = CRLF)도 따른다."""
    tar = subprocess.run(["git", "archive", "--format=tar", "HEAD", "--", *PAYLOAD], cwd=ROOT, capture_output=True, check=True).stdout
    with tarfile.open(fileobj=io.BytesIO(tar)) as archive:
        archive.extractall(folder, filter="data")


def embedded_python(version: str) -> Path:
    """python.org의 내장용 Python zip — dist/cache에 없으면 받는다. 적어 둔 SHA-256과 다르면 멈춘다."""
    if version not in EMBED_SHA256:
        raise SystemExit(f"Python {version}의 SHA-256이 EMBED_SHA256에 없다 — python.org가 적은 값을 더한 뒤 다시 돌린다")
    url = EMBED_URL.format(v=version)
    path = DIST / "cache" / url.rpartition("/")[2]
    if not path.is_file():
        print(f"받는다: {url}")
        path.parent.mkdir(parents=True, exist_ok=True)
        with urllib.request.urlopen(url, timeout=120) as response:
            path.write_bytes(response.read())
    if hashlib.sha256(path.read_bytes()).hexdigest() != EMBED_SHA256[version]:
        raise SystemExit(f"{path}의 SHA-256이 적어 둔 값과 다르다 — 지우고 다시 받는다")
    return path


def add_runtime(runtime: Path, dists: dict[str, metadata.Distribution]) -> None:
    """runtime/ = 내장용 Python + 찾는 길(._pth) + 패키지. 패키지는 배포본이 깔아 둔 파일(RECORD) 가운데 site-packages 아래의 것만
    그대로 복사한다 — 바깥에 깔린 것(Scripts의 exe)과 __pycache__는 뺀다."""
    with zipfile.ZipFile(embedded_python(platform.python_version())) as archive:
        archive.extractall(runtime)
    [pth] = runtime.glob("python*._pth")
    pth.write_text("\n".join(pth_lines(f"{pth.stem}.zip")) + "\n", encoding="ascii")
    site = runtime / "Lib" / "site-packages"
    for name, dist in dists.items():
        if not dist.files:
            raise SystemExit(f"{name}: 깔린 파일의 목록(RECORD)이 없다 — pip로 깐 패키지만 담을 수 있다")
        for file in dist.files:
            source = Path(str(dist.locate_file(file)))
            if ".." in file.parts or "__pycache__" in file.parts or not source.is_file():
                continue
            target = site.joinpath(*file.parts)
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source, target)


def version_text(stamp: str, dists: dict[str, metadata.Distribution]) -> str:
    packages = sorted((f"  {dist.metadata['Name']} {dist.version}" for dist in dists.values()), key=str.lower)
    return "\n".join([f"{NAME} {stamp}", f"built    {datetime.now():%Y-%m-%d %H:%M}",
                      f"python   {platform.python_version()} (python.org embeddable, amd64)", "packages", *packages]) + "\n"


def guide_html(text: str, stamp: str, report: str) -> str:
    """원본 안내(Markdown) → 브라우저로 여는 한 파일. 끝에 그 배포판의 원본 점검 결과(report = 담은 Python이 낸 `check`의 출력)를
    붙인다 — 문서의 "무엇을 채우면 되나"는 쓴 날의 원본이고, 이 목록은 담긴 원본 그대로다. 임시 폴더의 경로는 `master\\파일`로 줄인다."""
    report = re.sub(r"\([^()]*[\\/](master[\\/][^()\\/]+)\)", r"(\1)", report.strip())
    text += ("\n\n## 이 배포판의 원본 점검 결과\n\n"
             f"{NAME} {stamp}에 담긴 원본을 점검한 결과입니다. 화면의 Data Admin이 보이는 것과 같은 목록이고, 원본을 고치면 달라집니다.\n\n"
             f"```\n{report}\n```\n")
    body = markdown2.markdown(text, extras={"tables": None, "fenced-code-blocks": None, "header-ids": None, "toc": {"depth": 3}})
    return ('<!DOCTYPE html>\n<html lang="ko">\n<head>\n<meta charset="utf-8">\n'
            f"<title>원본 안내 — {NAME} {stamp}</title>\n<style>{GUIDE_STYLE}</style>\n</head>\n<body>\n"
            f'<nav>\n<p class="stamp">{NAME} {stamp}</p>\n{body.toc_html}</nav>\n<main>\n{body}</main>\n</body>\n</html>\n')


def self_check(folder: Path, work: Path) -> str:
    """담은 Python으로 배포판을 돌려 본다 — 받는 PC처럼 Python · conda 환경 변수 없이, PATH에는 Windows 폴더만 두고, 다른 폴더에서.
    LOCALAPPDATA도 빈 폴더로 돌린다 — bat이 이 PC의 conda env로 넘어가 통과하는 일이 없게.
    원본 점검(check) · run_sizing.bat으로 예시 사이징 · 화면 모듈 import(PROBE). 하나라도 실패하면 그 출력과 함께 멈춘다.
    원본 점검의 출력(담긴 원본의 경고 · 빈 칸)을 돌려준다 — 원본 안내의 끝에 붙는다."""
    env = {k: v for k, v in os.environ.items() if not k.upper().startswith(("PYTHON", "CONDA", "ACTUATOR_SIZING"))}
    windows = Path(os.environ.get("SystemRoot", r"C:\Windows"))
    env.update({"PATH": os.pathsep.join([str(windows / "System32"), str(windows)]),
                "LOCALAPPDATA": str(work / "appdata"), ENV_HOME: str(work / "home")})
    python = str(folder / "runtime" / "python.exe")
    sample = work / "in dir" / "example.xlsx"  # 빈칸이 든 다른 폴더의 입력
    sample.parent.mkdir(parents=True)
    shutil.copy(folder / "templates" / "example_batch.xlsx", sample)
    made = sample.with_name("example_datasheet.xlsx")
    steps = (("check", [python, "-X", "utf8", "-m", "sizing", "check"], None),
             ("run_sizing.bat", [str(folder / "run_sizing.bat"), str(sample)], made),  # bat은 pause로 끝나 종료 코드가 뜻이 없다 — 파일로 본다
             ("import", [python, "-X", "utf8", "-c", PROBE, str(folder)], None))
    printed = {}
    for name, command, expected in steps:
        done = subprocess.run(command, cwd=work, env=env, stdin=subprocess.DEVNULL, capture_output=True, timeout=600, check=False)
        failed = not expected.is_file() if expected else done.returncode != 0
        if failed:
            raise SystemExit(f"스스로 점검 실패 — {name}\n" + (done.stdout + done.stderr).decode("utf-8", "replace"))
        printed[name] = done.stdout.decode("utf-8", "replace")
        print(f"  점검 통과: {name}")
    return printed["check"]


def write_zip(folder: Path, target: Path) -> None:
    """folder를 zip으로 — 안에서는 NAME 폴더 아래다. 점검하며 생긴 __pycache__는 담지 않는다."""
    target.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as archive:
        for path in sorted(folder.rglob("*")):
            if path.is_file() and "__pycache__" not in path.parts:
                archive.write(path, Path(NAME, path.relative_to(folder)).as_posix())


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build the distribution zip of the current commit (HEAD) with Python inside.")
    parser.add_argument("--out", type=Path, default=DIST, help="folder for the zip (default: dist/)")
    args = parser.parse_args(argv)
    if sys.platform != "win32" or platform.machine() != "AMD64":
        raise SystemExit("배포판은 64비트 Windows에서 만든다 (담는 패키지가 이 PC의 것이다)")
    roots = runtime_requirements((ROOT / "requirements.txt").read_text(encoding="utf-8"))
    dists = closure(roots)
    for req in roots:
        if not req.specifier.contains(dists[canonicalize_name(req.name)].version):
            raise SystemExit(f"이 env의 {req.name} {dists[canonicalize_name(req.name)].version}이 requirements.txt({req})와 다르다")
    stamp = version_stamp()
    uncommitted = git("status", "--porcelain", "--", *PAYLOAD, GUIDE)
    if uncommitted:
        print(f"주의: 커밋하지 않은 변경은 담기지 않는다 (배포판 = 커밋 {stamp})\n{uncommitted}")
    guide = git("show", f"HEAD:{GUIDE}")
    with tempfile.TemporaryDirectory(prefix=f"{NAME}-dist-", ignore_cleanup_errors=True) as tmp:
        folder = Path(tmp) / NAME
        export_head(folder)
        add_runtime(folder / "runtime", dists)
        (folder / "README.txt").write_text(README.read_text(encoding="utf-8"), encoding="utf-8-sig", newline="\r\n")
        (folder / "VERSION.txt").write_text(version_text(stamp, dists), encoding="utf-8", newline="\r\n")
        print(f"조립: {NAME} {stamp} — Python {platform.python_version()} · 패키지 {len(dists)}개")
        report = self_check(folder, Path(tmp) / "check")
        (folder / "MASTER_GUIDE.html").write_text(guide_html(guide, stamp, report), encoding="utf-8")
        target = args.out / f"{NAME}-{stamp}.zip"
        write_zip(folder, target)
    print(f"{target}  ({target.stat().st_size / 1e6:.1f} MB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
