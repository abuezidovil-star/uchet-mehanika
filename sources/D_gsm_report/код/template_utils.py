# -*- coding: utf-8 -*-
"""ИЗМЕНЕНО: create_from_template — копия бланка из _служебное/бланки."""
from __future__ import annotations

import shutil
from pathlib import Path

from openpyxl import load_workbook


def create_from_template(template_path: Path, out_path: Path, sheet_name: str = "Лист1"):
    template_path = Path(template_path)
    out_path = Path(out_path)
    if not template_path.exists():
        raise FileNotFoundError(f"Шаблон не найден: {template_path}")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        shutil.copyfile(template_path, out_path)
    except Exception as e:
        raise RuntimeError(f"Не удалось скопировать шаблон «{template_path.name}»: {e}") from e
    try:
        wb = load_workbook(out_path)
    except Exception as e:
        raise RuntimeError(f"Не удалось открыть копию шаблона: {e}") from e
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb[wb.sheetnames[0]]
    return wb, ws
