"""data/ 아래 CSV를 UTF-8 BOM으로 맞춘다 (엑셀이 한글을 바로 읽게).

UTF-8로 읽히지 않는 파일(한국어 엑셀의 기본 "CSV" 저장 = CP949)은 고치지 않고 알린다.
사용: python -X utf8 tools/normalize_csv.py
"""
from __future__ import annotations

import sys
from pathlib import Path

BOM = b"\xef\xbb\xbf"
ROOT = Path(__file__).resolve().parents[1]


def main() -> int:
    bad = 0
    for p in sorted((ROOT / "data").rglob("*.csv")):
        raw = p.read_bytes()
        body = raw[3:] if raw.startswith(BOM) else raw
        try:
            body.decode("utf-8")
        except UnicodeDecodeError:
            print(f"[오류] UTF-8이 아니다 (CP949로 저장했는지 확인): {p.relative_to(ROOT)}")
            bad += 1
            continue
        if not raw.startswith(BOM):
            p.write_bytes(BOM + body)
            print(f"BOM 추가: {p.relative_to(ROOT)}")
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
