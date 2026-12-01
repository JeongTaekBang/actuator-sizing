"""프로젝트 파일(JSON) — 1단계 설정 · 2단계 줄 · 3단계 고른 조합 · 4단계 구성을 담는다. 결과는 열 때 다시 계산한다.

폴더: `%LOCALAPPDATA%\\actuator-sizing\\projects\\` (OneDrive 밖, 동기화 잠금을 피한다). 같은 폴더 임시 파일 → 바꿔치기.
"""

from __future__ import annotations

import json
import os
import re
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from sizing.domain.requirement import SafetyFactor, Settings, Units, ValveLine
from sizing.master.registry import home

FORMAT = "actuator-sizing project"
VERSION = 1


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


def settings_from_json(d: dict[str, Any]) -> Settings:
    d = dict(d)
    d["safety"] = {tuple(k.split("|", 1)): SafetyFactor(**v) for k, v in d.get("safety", {}).items()}
    d["units"] = Units(**d.get("units", {}))
    for k in ("option_cards", "actuator_ranges", "gearbox_ranges"):
        d[k] = tuple(d.get(k, ()))
    return Settings(**d)


@dataclass
class Project:
    name: str = "새 프로젝트"
    header: dict[str, Any] = field(default_factory=dict)
    customer: str | None = None
    settings: Settings = field(default_factory=Settings)
    settings_applied: bool = False
    batch_file: str | None = None
    lines: list[ValveLine] = field(default_factory=list)
    batch_issues: list[str] = field(default_factory=list)
    batch_errors: list[str] = field(default_factory=list)  # 고쳐서 다시 올려야 하는 것 — 있으면 2단계가 끝나지 않는다
    choices: dict[str, str] = field(default_factory=dict)
    options: dict[str, list[str]] = field(default_factory=dict)
    handwheels: dict[str, str] = field(default_factory=dict)
    configured: bool = False  # 4단계 "구성 확정" — 설정·줄이 바뀌면 다시 확정한다
    created: str = field(default_factory=lambda: datetime.now().isoformat(timespec="seconds"))

    @property
    def slug(self) -> str:
        return re.sub(r"[^\w가-힣.-]+", "_", self.name).strip("_") or "project"

    def to_json(self) -> dict[str, Any]:
        return {
            "format": FORMAT, "version": VERSION, "name": self.name, "created": self.created,
            "updated": datetime.now().isoformat(timespec="seconds"), "header": self.header, "customer": self.customer,
            "settings": settings_to_json(self.settings), "settings_applied": self.settings_applied,
            "batch_file": self.batch_file, "lines": [asdict(ln) for ln in self.lines], "batch_issues": self.batch_issues,
            "batch_errors": self.batch_errors, "choices": self.choices, "options": self.options, "handwheels": self.handwheels, "configured": self.configured,
        }

    @classmethod
    def from_json(cls, d: dict[str, Any]) -> Project:
        if d.get("format") != FORMAT:
            raise ValueError("actuator-sizing 프로젝트 파일이 아니다")
        return cls(name=d["name"], header=d.get("header", {}), customer=d.get("customer"),
                   settings=settings_from_json(d["settings"]), settings_applied=d.get("settings_applied", False),
                   batch_file=d.get("batch_file"), lines=[ValveLine(**x) for x in d.get("lines", [])],
                   batch_issues=d.get("batch_issues", []), batch_errors=d.get("batch_errors", []),
                   choices=d.get("choices", {}), options=d.get("options", {}),
                   handwheels=d.get("handwheels", {}), configured=d.get("configured", False), created=d.get("created", ""))

    def save(self, folder: Path | None = None) -> Path:
        folder = folder or projects_dir()
        path = folder / f"{self.slug}.json"
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.to_json(), ensure_ascii=False, indent=1), encoding="utf-8")
        os.replace(tmp, path)
        return path

    @classmethod
    def load(cls, path: Path) -> Project:
        return cls.from_json(json.loads(Path(path).read_text(encoding="utf-8")))


def recent_projects(limit: int = 10) -> list[Path]:
    return sorted(projects_dir().glob("*.json"), key=lambda p: p.stat().st_mtime, reverse=True)[:limit]
