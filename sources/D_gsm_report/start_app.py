# -*- coding: utf-8 -*-
"""Точка входа ASCII (для .bat без кириллицы в командной строке)."""
from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CODE = ROOT / "код"
sys.path.insert(0, str(CODE))

from программа import main  # noqa: E402


if __name__ == "__main__":
    main()
