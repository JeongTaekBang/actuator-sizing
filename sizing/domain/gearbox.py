"""② 모델 객체 — 삼보 웜기어(SBWG). part-turn 밸브에 multi-turn 액추에이터(MA)를 붙일 때 쓴다.

볼트 `3_Resources/제품/기어박스.md` (출처: Inside Sales Guide (Electric) p.80–81, 86, IW Mk2 datasheet p.7):
- 기계적 이득 MA = 출력 토크 ÷ 입력 토크 (= 기어비 × 효율). 밸브 토크 ÷ MA = 기어박스가 받아야 하는 입력 토크 (전동 p.80)
- part-turn 90°의 입력 회전수 = 기어비 ÷ 4 (전동 p.80). 표는 카탈로그의 Turns to Close 값을 그대로 쓴다
- 입력 토크 한도: 액추에이터 토크가 기어박스 최대 입력을 넘지 않게 고른다 (IW Mk2 p.7, 전동 p.81)
- part-turn 사이징 순서: 밸브 토크로 기어 크기 → MA로 입력 토크, 기어비 ÷ 4로 입력 회전수 → 작동시간으로 rpm (전동 p.86)
표는 삼보산업 카다로그 2020 p.194–201 값만 넣었다(두 번 옮겨 적어 대조, data/sources/sambo_worm_transcription.md).
카탈로그 Remark: 최대 출력 토크에는 안전율이 들어 있고, MA는 ±10%다 — 자동으로 적용하지 않고 설명에만 적는다.
값이 None이면 미확인(빈 칸)이다.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Mapping

from .actuator import MissingField


@dataclass(frozen=True)
class WormGearbox:
    code: str                          # NOAH 발주 표기 (예: SBWG-35-1SM) = 가격 키
    sambo_model: str                   # 삼보 카탈로그 이름 (예: SBWG-35-1S)
    ratio: float | None
    mech_advantage: float | None
    max_input_nm: float | None
    max_output_nm: float | None
    turns_to_close: float | None
    stem_bore_max_mm: float | None
    stem_key: str | None
    flange_std: str | None
    flange_alt: tuple[str, ...]
    ip_std: str | None
    sources: Mapping[str, str]
    note: str = ""
    conflicted: frozenset[str] = frozenset()
    providers: Mapping[str, str] = field(default_factory=dict, compare=False, repr=False)
    table: str = "gearbox_worm"

    @property
    def label(self) -> str:
        return self.code

    @property
    def key(self) -> str:
        return self.code

    @property
    def price_key(self) -> str:
        return self.code

    @property
    def flanges(self) -> tuple[str, ...]:
        """출력 플랜지: 표준 + 옵션 (카탈로그 Mounting Flange 칸)."""
        return tuple(x for x in (self.flange_std,) + tuple(self.flange_alt) if x)

    def missing(self, column: str) -> MissingField:
        return MissingField(self.table, self.code, column, self.providers.get(column, ""))
