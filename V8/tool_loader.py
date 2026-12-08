"""tools/ 폴더의 스크립트를 CLI 내부 모듈로 불러오는 helper."""

from __future__ import annotations

import importlib.util
import sys
from pathlib import Path
from typing import Any

PROJECT_ROOT = Path(__file__).resolve().parents[1]
TOOLS_DIR = PROJECT_ROOT / "tools"


def load_tool_module(filename: str, module_name: str) -> Any:
    """`tools/<filename>`을 module_name으로 한 번만 로드한다."""
    if module_name in sys.modules:
        return sys.modules[module_name]
    path = TOOLS_DIR / filename
    spec = importlib.util.spec_from_file_location(module_name, path)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Cannot load tool module: {path}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[module_name] = module
    try:
        spec.loader.exec_module(module)
    except Exception:
        sys.modules.pop(module_name, None)
        raise
    return module
