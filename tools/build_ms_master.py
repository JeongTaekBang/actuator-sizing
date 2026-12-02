"""NOAH MS 계열을 master/sizing.xlsx에 넣는다 (5단계). 지금은 계열 틀만 넣고 값은 비워 둔다.

사용자 결정 (2026-12-02): MS 값은 NOAH 최신 MS 토크표를 받은 뒤에 넣는다. 새 프로젝트의 기본 계열은 MA만이다.
- 넣는 것: ActuatorRanges의 MS 행. 1단계 Actuator ranges에서 고를 수 있고, 고르면 "값이 아직 없다"를 알린다.
- 넣지 않는 것: Actuators(모델) · ActuatorSpeeds의 MS 행, Options의 MS 가능 여부.
- 지금 있는 문서와 서로 다른 점, NOAH에 요청할 자료: `master/sources/ms/README.md`.
  - GECK-A p.11: MS01만 있다. kW가 없어 ActuatorSpeeds 키(크기 · kW · 상 · Hz · rpm)를 만들 수 없다.
  - NOAH-BACK-2024 TORQUE BACK DATA (2024-02-15): MS01–04 × kW, 60 Hz 회전수만 있다. 상은 적혀 있지 않다.
  - 주문·견적 실적의 단상 0.55 kW · BLDC 0.3/0.5 kW는 두 문서 어디에도 없다.

MS 행이 이미 있으면 건너뛴다. 다시 쓰려면 --force. MS 행만 넣거나 바꾸고 다른 계열 행은 그대로 둔다(tools/master_rows.py).

    python -X utf8 tools/build_ms_master.py [--force] [--master DIR]
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from sizing.master import schema  # noqa: E402
from tools.master_rows import MasterTool, Rows  # noqa: E402

RANGES = [
    {"range": "MS", "name_external": "Noah MS", "turn_type": "Multi-turn",
     "description": "NOAH 소형 다회전 전동 액추에이터 (MS01–MS04). 크기 · 속도 · 베이스 값은 NOAH 최신 MS 토크표를 받은 뒤 넣는다",
     "source": "GECK-A p.11 (ISO 5210 베이스, Thrust · Non-Thrust); NOAH-BACK-2024 TORQUE BACK DATA (MS01–04)",
     "note": "사용자 결정 2026-12-02: 값은 NOAH 회신 뒤. 기본 Actuator ranges에는 넣지 않는다 (master/sources/ms/README.md)"},
]


class MsTool(MasterTool):
    """NOAH MS 계열 틀을 sizing.xlsx ActuatorRanges에 넣는다."""

    def owned(self, sheet: schema.Sheet):
        return (lambda r: r.get("range") == "MS") if sheet.name == schema.ACTUATOR_RANGES.name else None

    def tables(self) -> list[tuple[schema.Sheet, Rows]]:
        return [(schema.ACTUATOR_RANGES, RANGES)]


def main(argv: list[str] | None = None) -> int:
    return MsTool.main(argv, __doc__)


if __name__ == "__main__":
    raise SystemExit(main())
