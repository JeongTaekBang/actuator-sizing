"""응용 서비스 — 화면과 명령줄이 함께 쓰는 입구 (SizingSession).

불러오기 → 사이징 → 독립 검증 → 결과 시트 저장. 판단은 엔진·도메인이 하고, 여기서는 순서만 잇는다.
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from pathlib import Path

from .domain.project import Motion, ValveTag
from .domain.verifier import VerifyResult, verify
from .engine import Selection, SizingEngine
from .output.result_sheets import ResultRow, write_results
from .repository import CatalogRepository, LoadedProject, ProjectWorkbook


def policy_dict(pol) -> dict:
    return {"sf": pol.sf, "torque_margin": pol.torque_margin, "op_time_margin": pol.op_time_margin,
            "min_design_kgm": pol.min_design_kgm, "shortfall_tol": pol.shortfall_tol, "op_time_tol": pol.op_time_tol}


def verifier_input(tag: ValveTag, hz: int) -> dict:
    """도메인 태그 → 독립 검증기가 받는 원래 단위의 숫자 (엔진 계산을 거치지 않는다)."""
    v, r = tag.valve, tag.req
    lo, hi = None, None
    if r.op_time.kind == "max":
        hi = r.op_time.hi
    elif r.op_time.kind == "range":
        lo, hi = r.op_time.lo, r.op_time.hi
    target = r.op_time.lo if r.op_time.kind == "target" else None
    return {
        "tag": tag.tag, "torque_kgm": r.torque.kgm if r.torque else None,
        "thrust_kgf": r.thrust.kgf if r.thrust else None, "lift_mm": v.lift_mm, "pitch_mm": v.stem.pitch_mm,
        "starts": v.stem.starts, "turns": v.turns_given, "op_time_kind": r.op_time.kind,
        "op_time_max_s": hi, "op_time_lo_s": lo, "op_time_target_s": target, "flange": v.flange, "stem_mm": v.stem.size_mm,
        "rising": v.stem.rising, "mode": r.mode, "hz": hz,
    }


@dataclass
class SizingSession:
    path: Path
    repo: CatalogRepository = field(default_factory=CatalogRepository)
    loaded: LoadedProject | None = None
    selections: list[Selection] = field(default_factory=list)
    verifications: dict[int, VerifyResult] = field(default_factory=dict)

    def load(self) -> LoadedProject:
        self.loaded = ProjectWorkbook(self.path).load()
        return self.loaded

    def run(self) -> list[Selection]:
        if self.loaded is None:
            self.load()
        catalog = self.repo.load()
        engine = SizingEngine(catalog)
        proj = self.loaded.project
        self.selections = engine.run(proj, self.loaded.power_for)
        tables = self.repo.raw_tables()
        self.verifications = {}
        for i, s in enumerate(self.selections):
            if s.best is None:
                continue
            pol = proj.policy_for(s.tag.motion)
            pw = self.loaded.power_for(s.tag)
            hz = (pw.hz if pw and pw.hz else None) or proj.hz
            self.verifications[i] = verify(verifier_input(s.tag, hz), s.best.identity(), tables,
                                           policy_dict(pol))
        return self.selections

    def errors_for(self, tag: ValveTag) -> list[str]:
        key = f"{tag.sheet} {tag.line}행"
        return [e for e in (self.loaded.errors if self.loaded else []) if key in e]

    def save(self, out: Path | None = None) -> Path:
        """결과 시트를 쓴다. out이 없으면 같은 파일에 쓴다. 파일이 열려 있으면 PermissionError."""
        import openpyxl
        target = Path(out) if out else self.path
        wb = openpyxl.load_workbook(self.path)
        rows = [ResultRow(s, self.verifications.get(i), self.errors_for(s.tag)) for i, s in enumerate(self.selections)]
        book = self.repo.price_book()
        note = (f"모델 정보 테이블: data/catalog (실행 {dt.date.today().isoformat()}). "
                f"가격표: {book.name} (~{book.valid_to})" if book else "가격표 없음")
        write_results(wb, rows, self.loaded.project, note)
        try:
            wb.save(target)
        except PermissionError:
            raise PermissionError(f"[오류] 파일이 열려 있거나 쓸 수 없다: {target} — 엑셀을 닫거나 --out으로 다른 이름에 저장")
        return target
