"""사양 점검표의 행 — 요구와 판정 결과가 같은 이름을 쓴다.

볼트 `Templates/T-제품.md` 속성 표의 20행(구분·항목)을 그대로 옮겼다. 제품 노트의 속성 표,
`사양 검토.md`, 스킬 `spec-analysis`도 같은 행을 쓴다. 이름을 바꾸면 볼트와 어긋나므로 바꾸지 않는다.
"""
from __future__ import annotations

from enum import Enum


class ChecklistRow(Enum):
    VALVE_TYPE = ("밸브", "맞는 밸브")
    TORQUE_THRUST = ("밸브", "토크 / 추력")
    MOUNTING = ("밸브", "마운팅·스템")
    DUTY = ("작동", "Duty")
    OP_TIME = ("작동", "작동시간")
    POWER = ("전원", "전압·상·주파수")
    IP = ("외함", "IP 등급")
    EX = ("외함", "방폭")
    AMBIENT = ("외함", "주위온도")
    REMOTE = ("제어", "원격 개폐 신호")
    ANALOG = ("제어", "아날로그 (4-20mA)")
    FIELDBUS = ("제어", "필드버스·통신")
    FEEDBACK = ("제어", "피드백·릴레이 접점")
    FAILSAFE = ("안전", "Fail-safe / ESD / SIL")
    MANUAL = ("안전", "수동조작")
    GEARBOX = ("기계", "기어박스·연장축·분리설치")
    CABLE = ("결선", "케이블 인입")
    PAINT = ("도장", "사양·색상")
    DOCS = ("문서·검사", "인증서·시험성적서")
    COMMERCIAL = ("상업", "보증·스페어·리드타임")

    def __init__(self, group: str, item: str):
        self.group = group
        self.item = item

    @property
    def label(self) -> str:
        return f"{self.group}: {self.item}"
