"""NETSCOUT Automation command entry point.

Run from this folder:

    python3 -m netscout --help
"""

from __future__ import annotations

import sys
from pathlib import Path


ROOT = Path(__file__).resolve().parent
for path in (ROOT, ROOT / "src"):
    text = str(path)
    if text not in sys.path:
        sys.path.insert(0, text)
# vendor는 맨 뒤에 붙인다. pip로 설치된 패키지가 있으면 그쪽(보안 패치 반영본)을 우선 사용하고,
# 폐쇄망처럼 설치가 안 된 환경에서만 vendor 패키지로 대체한다.
VENDOR = ROOT / "vendor"
if VENDOR.exists() and str(VENDOR) not in sys.path:
    sys.path.append(str(VENDOR))

from V8.v8_cli import main


if __name__ == "__main__":
    raise SystemExit(main())
