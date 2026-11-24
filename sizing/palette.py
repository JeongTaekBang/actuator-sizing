"""색 — 엑셀과 화면이 같은 색을 쓰도록 이 한 곳에 둔다 (RGB hex, # 없이)."""
from __future__ import annotations

from .domain.status import Status

# 모델 정보 테이블의 칸 상태 (협업 표시)
FILLED = "FFFFFF"
PROVIDER = {
    "NOAH 기술": "FFF2A8",   # 노랑
    "NOAH 영업": "FFD3A1",   # 주황
    "삼보": "BFE3FF",        # 하늘
    "RCK 내부": "D9D9D9",    # 회색
}
CONFLICT = "FF9B9B"         # 빨강
NOT_APPLICABLE_FONT = "9E9E9E"

# 판정 상태
STATUS = {
    Status.OK: "C6EFCE",
    Status.UNVERIFIED: "FFF2A8",
    Status.CLARIFY: "DDEBF7",
    Status.DEVIATION: "FCE4D6",
    Status.NOT_EVALUABLE: "EDEDED",
    Status.FAIL: "FFC7CE",
}

HEADER_INPUT = "DDEBF7"     # 입력 열
HEADER_RESULT = "E2EFDA"    # 결과 열
HEADER_DECISION = "FFF2CC"  # 결정 열 (사용자가 채운다)
