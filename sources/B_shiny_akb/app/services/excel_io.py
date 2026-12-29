"""Чтение Excel любых форматов: .xls / .xlsx / .xlsb."""

from __future__ import annotations

from pathlib import Path
from typing import Any


def read_workbook_sheets(path: Path) -> list[tuple[str, list[list[Any]]]]:
    """Вернуть [(имя_листа, строки_как_списки_ячеек), ...]."""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".xls":
        return _read_xls(path)
    if suffix == ".xlsb":
        return _read_xlsb(path)
    if suffix in (".xlsx", ".xlsm"):
        return _read_xlsx(path)
    # попытка по содержимому
    try:
        return _read_xlsx(path)
    except Exception:
        pass
    try:
        return _read_xls(path)
    except Exception:
        pass
    try:
        return _read_xlsb(path)
    except Exception:
        pass
    raise ValueError(
        f"Не удалось открыть файл «{path.name}».\n"
        "Поддерживаются форматы: .xls, .xlsx, .xlsm, .xlsb"
    )


def _read_xls(path: Path) -> list[tuple[str, list[list[Any]]]]:
    import xlrd

    book = xlrd.open_workbook(str(path))
    result = []
    for sheet in book.sheets():
        rows = []
        for r in range(sheet.nrows):
            rows.append([sheet.cell_value(r, c) for c in range(sheet.ncols)])
        result.append((sheet.name, rows))
    return result


def _read_xlsx(path: Path) -> list[tuple[str, list[list[Any]]]]:
    from openpyxl import load_workbook

    wb = load_workbook(path, data_only=True, read_only=True)
    result = []
    for name in wb.sheetnames:
        ws = wb[name]
        rows = [list(row) for row in ws.iter_rows(values_only=True)]
        result.append((name, rows))
    wb.close()
    return result


def _read_xlsb(path: Path) -> list[tuple[str, list[list[Any]]]]:
    from pyxlsb import open_workbook

    result = []
    with open_workbook(str(path)) as wb:
        for name in wb.sheets:
            with wb.get_sheet(name) as sh:
                rows = []
                for row in sh.rows():
                    rows.append([c.v for c in row])
                result.append((name, rows))
    return result
