"""프로젝트(배치) 파일(JSON) — Batch settings · 밸브 줄 · 줄 입력(덮어쓴 값) · 고른 조합 · Product options를 담는다.
결과는 열 때 다시 계산한다.

폴더: `%LOCALAPPDATA%\\actuator-sizing\\projects\\` (OneDrive 밖, 동기화 잠금을 피한다). 같은 폴더 임시 파일 → 바꿔치기.
임시 파일 이름은 쓸 때마다 다르다(같은 배치를 두 곳에서 저장해도 서로의 임시 파일을 덮지 않는다).
연 파일은 같은 파일에 다시 쓴다. 새 프로젝트는 이름에서 파일 이름을 만들고, 이미 있으면 -2, -3 …을 붙인다(덮어쓰지 않는다).
지운 배치는 없애지 않고 그 폴더의 `_deleted`로 옮긴다(목록에서 빠진다 — 탐색기에서 되돌릴 수 있다).
"""

from __future__ import annotations

import json
import os
import re
import tempfile
import time
from collections.abc import Iterable
from dataclasses import asdict, dataclass, field, fields
from datetime import datetime
from pathlib import Path
from typing import Any

from sizing.domain.requirement import SafetyFactor, Settings, Units, ValveLine

FORMAT = "actuator-sizing project"
# v2: 줄 입력(inputs) — v1의 줄 requires_gearbox는 열 때 inputs로 옮긴다. v3: 옵션은 줄마다 더한 것 · 뺀 것(options).
# v4: 고객은 머리말(header["customer"]) 한 곳에만 적는다 — v3까지 따로 적던 customer는 열 때 머리말로 옮긴다
# v5: 줄마다 구성에서 고른 출력 플랜지(flanges) — 옛 파일에는 없다(기본 플랜지다)
VERSION = 5
ENV_HOME = "ACTUATOR_SIZING_HOME"
DELETED_DIR = "_deleted"  # 지운 배치 파일이 가는 곳 (프로젝트 폴더 안)
SLUG_MAX = 80  # 파일 이름에 쓰는 배치 이름의 글자 수 — 더 길면 경로 한도(260자)를 넘어 저장하지 못한다
DEFAULT_NAME = "New batch"  # 이름을 주지 않은 배치 — 이름이 아니라 자리 표시다(견적서 머리말에 싣지 않는다)
PER_LINE = ("inputs", "choices", "options", "handwheels", "flanges")  # Line ID로 묶인 저장 — 줄에 딸린 것을 더하면 여기에 더한다


def home() -> Path:
    """앱 홈 — `%LOCALAPPDATA%\\actuator-sizing`. 환경 변수 `ACTUATOR_SIZING_HOME`이 바꾼다(시험)."""
    return Path(os.environ.get(ENV_HOME) or os.path.join(os.environ.get("LOCALAPPDATA", str(Path.home())), "actuator-sizing"))


def projects_dir() -> Path:
    d = home() / "projects"
    d.mkdir(parents=True, exist_ok=True)
    return d


def settings_to_json(s: Settings) -> dict[str, Any]:
    d = asdict(s)
    d["safety"] = {f"{t}|{duty}": asdict(sf) for (t, duty), sf in s.safety.items()}
    d["option_cards"] = list(s.option_cards)
    d["actuator_ranges"] = list(s.actuator_ranges)
    d["gearbox_ranges"] = list(s.gearbox_ranges)
    return d


def _known(cls: type, d: dict[str, Any]) -> dict[str, Any]:
    """다른 판에서 생긴 · 없어진 필드는 건너뛴다 — 파일 하나 때문에 열기가 깨지지 않게."""
    names = {f.name for f in fields(cls)}
    return {k: v for k, v in d.items() if k in names}


def settings_from_json(d: dict[str, Any]) -> Settings:
    d = _known(Settings, d)
    d["safety"] = {tuple(k.split("|", 1)): SafetyFactor(**_known(SafetyFactor, v)) for k, v in d.get("safety", {}).items()}
    d["units"] = Units(**_known(Units, d.get("units", {})))
    for k in ("option_cards", "actuator_ranges", "gearbox_ranges"):
        d[k] = tuple(d.get(k, ()))
    return Settings(**d)


@dataclass
class Project:
    name: str = DEFAULT_NAME
    header: dict[str, Any] = field(default_factory=dict)  # 견적 머리말 — quote_number · revision · customer · description · assignee …
    settings: Settings = field(default_factory=Settings)
    batch_file: str | None = None
    lines: list[ValveLine] = field(default_factory=list)
    inputs: dict[str, dict[str, Any]] = field(default_factory=dict)  # 줄 → Batch settings를 덮어쓴 값 (LINE_INPUTS)
    batch_issues: list[str] = field(default_factory=list)
    batch_errors: list[str] = field(default_factory=list)  # 엑셀을 고쳐 다시 가져와야 하는 것 — 있으면 [Match]를 막는다
    choices: dict[str, str] = field(default_factory=dict)
    # 줄 → Product options에서 사람이 더한 것 · 뺀 것 {"add": […], "remove": […]} — 자동 옵션은 저장하지 않고 늘 다시 계산한다.
    # v2 파일의 값은 고른 옵션 전체 목록이다(그 목록 그대로 쓴다 — 옵션을 다시 고르면 새 꼴이 된다)
    options: dict[str, Any] = field(default_factory=dict)
    handwheels: dict[str, str] = field(default_factory=dict)
    flanges: dict[str, str] = field(default_factory=dict)  # 줄 → 구성에서 고른 출력 플랜지 (기본 플랜지는 적지 않는다)
    created: str = field(default_factory=lambda: datetime.now().isoformat(timespec="seconds"))
    path: Path | None = field(default=None, compare=False, repr=False)  # 연 파일 · 처음 저장한 파일 (JSON에는 넣지 않는다)
    _saved: str | None = field(default=None, init=False, compare=False, repr=False)  # 마지막으로 쓴 내용 (updated 빼고)

    @property
    def customer(self) -> str | None:
        """고객 — 머리말의 Customer 한 곳에 둔다. 고객 배수(가격) · 화면 · 견적서가 모두 이 값을 쓴다."""
        return self.header.get("customer") or None

    @customer.setter
    def customer(self, value: str | None) -> None:
        self.header = {**self.header, "customer": value or None}

    def forget(self, line_ids: Iterable[str] | None = None, keep: tuple[str, ...] = ()) -> None:
        """줄에 딸린 저장(PER_LINE — 덮어쓴 칸 · 고른 대안 · Product options · 핸들 · 플랜지)을 비운다. line_ids가 없으면 모든 줄.
        keep = 남길 저장: 고른 대안이 바뀌면 덮어쓴 칸은 남고(keep=("inputs",)), 대안을 새로 고르면 그 대안도 남는다."""
        ids = None if line_ids is None else list(line_ids)
        for name in PER_LINE:
            if name in keep:
                continue
            store = getattr(self, name)
            for i in (list(store) if ids is None else ids):
                store.pop(i, None)

    @property
    def slug(self) -> str:
        """파일 이름으로 쓰는 이름 — 길면 앞의 SLUG_MAX자만 쓴다(배치 이름은 파일 안에 그대로다)."""
        return re.sub(r"[^\w가-힣.-]+", "_", self.name).strip("_")[:SLUG_MAX].rstrip("_") or "project"

    def to_json(self) -> dict[str, Any]:
        return {
            "format": FORMAT, "version": VERSION, "name": self.name, "created": self.created,
            "updated": datetime.now().isoformat(timespec="seconds"), "header": self.header,
            "settings": settings_to_json(self.settings), "batch_file": self.batch_file, "lines": [asdict(ln) for ln in self.lines], "inputs": self.inputs,
            "batch_issues": self.batch_issues,
            "batch_errors": self.batch_errors, "choices": self.choices, "options": self.options, "handwheels": self.handwheels,
            "flanges": self.flanges,
        }

    @classmethod
    def from_json(cls, d: dict[str, Any]) -> Project:
        if not isinstance(d, dict) or d.get("format") != FORMAT:
            raise ValueError("actuator-sizing 프로젝트 파일이 아님")
        if int(d.get("version", 1)) > VERSION:
            raise ValueError(f"상위 버전(v{d.get('version')})에서 저장한 프로젝트 파일 — 이 도구의 새 버전 필요")
        inputs = {k: dict(v) for k, v in d.get("inputs", {}).items()}
        for x in d.get("lines", []):  # v1: 줄의 requires_gearbox → 줄 입력
            if x.get("requires_gearbox"):
                inputs.setdefault(str(x["line_id"]), {}).setdefault("requires_gearbox", x["requires_gearbox"])
        header = dict(d.get("header") or {})
        if d.get("customer") and not header.get("customer"):  # v3까지: 고객을 머리말과 따로도 적었다
            header["customer"] = d["customer"]
        return cls(name=d["name"], header=header,
                   settings=settings_from_json(d["settings"]), batch_file=d.get("batch_file"), lines=[ValveLine(**_known(ValveLine, x)) for x in d.get("lines", [])],
                   inputs=inputs,
                   batch_issues=d.get("batch_issues", []), batch_errors=d.get("batch_errors", []),
                   choices=d.get("choices", {}), options={k: _options(v) for k, v in d.get("options", {}).items()},
                   handwheels=d.get("handwheels", {}), flanges=d.get("flanges", {}), created=d.get("created", ""))

    def save(self, folder: Path | None = None) -> Path:
        """연 파일(또는 처음 저장한 파일)에 다시 쓴다. 처음이면 빈 이름을 골라 다른 프로젝트를 덮어쓰지 않는다.
        내용이 지난번에 쓴 것과 같으면 다시 쓰지 않는다 — 서비스가 바뀔 때마다 저장(자동 저장)해도 파일을 덜 건드린다
        (같은 파일을 잇달아 바꿔치기하면 Windows에서 검사 프로그램이 잡고 있는 사이 막힐 수 있다)."""
        folder = Path(folder) if folder else projects_dir()
        if self.path is None or self.path.parent != folder:
            self.path = _free_path(folder, self.slug)
            self._saved = None
        body = self.to_json()
        content = json.dumps({k: v for k, v in body.items() if k != "updated"}, ensure_ascii=False, sort_keys=True)
        if content == self._saved and self.path.exists():
            return self.path
        handle, name = tempfile.mkstemp(dir=self.path.parent, prefix=f"{self.path.stem}.", suffix=".tmp")
        tmp = Path(name)
        try:
            with os.fdopen(handle, "w", encoding="utf-8") as f:
                f.write(json.dumps(body, ensure_ascii=False, indent=1))
            _replace(tmp, self.path)
        except BaseException:
            tmp.unlink(missing_ok=True)  # 바꿔치기가 끝내 막혔다 — 임시 파일을 남기지 않는다
            raise
        self._saved = content
        return self.path

    @classmethod
    def load(cls, path: Path) -> Project:
        """파일을 연다. 열 수 없으면 OSError(읽지 못했다) 또는 ValueError(JSON이 아니다 · 프로젝트 파일이 아니다 · 내용이 맞지 않다)."""
        try:
            project = cls.from_json(json.loads(Path(path).read_text(encoding="utf-8")))
        except (KeyError, TypeError, AttributeError) as err:
            raise ValueError(f"프로젝트 파일의 내용이 올바르지 않음 ({type(err).__name__}: {err})") from err
        project.path = Path(path)
        return project


def _options(stored: Any) -> Any:
    """줄의 Product options — v3는 더한 것 · 뺀 것, v2는 고른 옵션 전체 목록(그대로 둔다)."""
    if isinstance(stored, dict):
        return {"add": sorted(stored.get("add") or []), "remove": sorted(stored.get("remove") or [])}
    return list(stored or [])


def _replace(tmp: Path, path: Path, tries: int = 6) -> None:
    """임시 파일 → 프로젝트 파일 바꿔치기. Windows에서는 검사 프로그램 · 색인이 방금 쓴 파일을 잠깐 잡고 있으면
    바꿔치기가 "액세스가 거부되었습니다"로 막힌다 — 조금 기다렸다 다시 한다(모두 합쳐 1초 남짓). 끝내 막히면 오류를 낸다."""
    for attempt in range(tries):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if attempt == tries - 1:
                raise
            time.sleep(0.05 * (attempt + 1))


def _free_path(folder: Path, stem: str) -> Path:
    """folder/stem.json — 이미 있으면 stem-2.json, stem-3.json … (대소문자를 가리지 않는다)."""
    taken = {p.name.lower() for p in folder.glob("*.json")}
    name, n = f"{stem}.json", 1
    while name.lower() in taken:
        n += 1
        name = f"{stem}-{n}.json"
    return folder / name


def recent_projects() -> list[Path]:
    """프로젝트 폴더의 배치 파일 전부 — 최근에 고친 것부터."""
    return sorted(projects_dir().glob("*.json"), key=modified, reverse=True)


def modified(path: Path) -> float:
    """파일을 고친 때. 목록을 만드는 사이에 없어진 파일은 0(맨 뒤)."""
    try:
        return path.stat().st_mtime
    except OSError:
        return 0.0


def delete_project(path: Path) -> Path:
    """배치 파일을 지운다 — 없애지 않고 프로젝트 폴더의 `_deleted`로 옮기고, 옮긴 곳을 돌려준다.
    거기에 같은 이름이 있으면 -2, -3 …을 붙인다. 프로젝트 폴더의 배치 파일이 아니면 손대지 않고 ValueError."""
    path, folder = Path(path), projects_dir()
    if path.parent.resolve() != folder.resolve() or path.suffix.lower() != ".json" or not path.is_file():
        raise ValueError(f"배치 파일이 아님: {path.name}")
    trash = folder / DELETED_DIR
    trash.mkdir(exist_ok=True)
    target = _free_path(trash, path.stem)
    _replace(path, target)
    return target
