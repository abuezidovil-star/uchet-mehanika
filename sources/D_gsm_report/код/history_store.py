# -*- coding: utf-8 -*-
"""ИЗМЕНЕНО: история запусков → _служебное/history.json"""
from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

HISTORY_NAME = "history.json"
MAX_ITEMS = 100


def history_path(svc_dir: Path) -> Path:
    return Path(svc_dir) / HISTORY_NAME


def load_history(svc_dir: Path) -> list:
    path = history_path(svc_dir)
    if not path.exists():
        return []
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, list) else []
    except Exception:
        return []


def save_history_entry(svc_dir: Path, **kw) -> list:
    path = history_path(svc_dir)
    items = load_history(svc_dir)
    now = datetime.now()
    items.insert(
        0,
        {
            "date": now.strftime("%d.%m.%Y"),
            "time": now.strftime("%H:%M:%S"),
            "datetime": now.isoformat(timespec="seconds"),
            "file_name": kw.get("file_name", ""),
            "units_count": kw.get("units_count", 0),
            "ok": kw.get("ok", False),
            "errors": kw.get("errors", 0),
            "warnings": kw.get("warnings", 0),
            "period": kw.get("period", ""),
            "gsm": kw.get("gsm", ""),
            "skf": kw.get("skf", ""),
        },
    )
    items = items[:MAX_ITEMS]
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass
    return items
