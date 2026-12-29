# -*- coding: utf-8 -*-
"""Приём документов: распознать файл, разложить по разделам и дать свод."""

import datetime
import getpass
import hashlib
import os
import shutil

from openpyxl import Workbook, load_workbook

from core import autoload, daily_import, daily_store, glonass, norm
from core import paths as core_paths
from core import refuel_reconcile
from core import repair_orders, report23, routes, tachograph
from core import db as core_db


KIND_OPTIONS = (
    ("auto", "Определить автоматически"),
    ("daily", "Ежедневник ГСМ"),
    ("repair_book", "Заказ-наряды (книга по авто)"),
    ("repair_register", "Наряды (реестр)"),
    ("routes", "Маршруты и километраж"),
    ("tachograph", "Смены тахографа"),
    ("glonass", "ГЛОНАСС"),
    ("report23", "Приложение № 23"),
    ("fuel_cards", "Топливные карты"),
    ("attachment", "Вложение / архив"),
    ("unknown", "Не распознано"),
)

KIND_TITLES = dict(KIND_OPTIONS)

KIND_SECTIONS = {
    "daily": "Ежедневник ГСМ",
    "repair_book": "ТО и ремонты",
    "repair_register": "ТО и ремонты",
    "routes": "Маршруты",
    "tachograph": "Смены",
    "glonass": "ГЛОНАСС",
    "report23": "Приложение № 23",
    "fuel_cards": "Сверка с заправкой",
    "attachment": "Архив входящих",
    "unknown": "Не распознано",
}

_SUPPORTED = (
    ".xlsx",
    ".xlsm",
    ".xls",
    ".xlsb",
    ".csv",
    ".docx",
    ".doc",
    ".pdf",
    ".txt",
    ".jpg",
    ".jpeg",
    ".png",
    ".tif",
    ".tiff",
)


def _clean(value):
    return str(value or "").strip()


def _short(value, limit=42):
    text = _clean(value)
    return text if len(text) <= limit else text[: limit - 1] + "…"


def _archive(conn, path):
    base = os.path.join(
        core_paths.data_dir(), "inbox", "processed",
        datetime.date.today().isoformat(),
    )
    os.makedirs(base, exist_ok=True)
    stamp = datetime.datetime.now().strftime("%H%M%S")
    name = "%s_%s" % (stamp, os.path.basename(path))
    target = os.path.join(base, name)
    counter = 2
    while os.path.exists(target):
        target = os.path.join(base, "%s_%d_%s" % (stamp, counter, os.path.basename(path)))
        counter += 1
    shutil.copy2(path, target)
    return target


def _hash(path):
    digest = hashlib.sha256()
    with open(path, "rb") as file:
        for chunk in iter(lambda: file.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _log(conn, path, kind, section, rows_ok, rows_skipped, warnings, message):
    with core_db.transaction(conn):
        conn.execute(
            "INSERT INTO app_imports "
            "(created_at, filename, sha256, size_bytes, kind, section, "
            " rows_ok, rows_skipped, warnings, user) "
            "VALUES (datetime('now'), ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                os.path.basename(path),
                _hash(path),
                os.path.getsize(path),
                kind,
                section,
                int(rows_ok or 0),
                int(rows_skipped or 0),
                "; ".join(str(item) for item in (warnings or []))[:1000],
                getpass.getuser(),
            ),
        )


def _attachment_section(name):
    text = name.lower()
    if "наряд" in text or "ремонт" in text:
        return "Вложения: ремонты"
    if "путев" in text or "путёв" in text or "пл " in text:
        return "Вложения: путевые листы"
    if "медосмотр" in text or "мед" in text:
        return "Вложения: медосмотры"
    if "тахограф" in text or "смен" in text:
        return "Вложения: смены"
    if "глонасс" in text or "glonass" in text:
        return "Вложения: ГЛОНАСС"
    if "осаго" in text or "диагност" in text or "документ" in text:
        return "Вложения: документы"
    return "Архив входящих"


def _autoload_section(code, title):
    if code in ("gsm_daily_analysis", "gsm_daily_flat", "waybill_journal", "departure_journal"):
        return "Ежедневник ГСМ"
    if code in ("fleet_gsm_journal", "fleet_waybills"):
        return "Ежедневник ГСМ"
    if code in ("vehicles_reference", "drivers_reference", "drivers_plate_map"):
        return "Справочники"
    if code in ("handover_act", "stock_incoming_order"):
        return "Склад"
    if code == "fuel_card_report":
        return "Сверка с заправкой"
    return _clean(title) or "Разное"


def detect(conn, path):
    """Определить тип файла по имени, содержимому и структуре книги."""
    name = os.path.basename(path)
    low = name.lower()
    ext = os.path.splitext(low)[1]
    if ext not in _SUPPORTED:
        return {
            "kind": "unknown",
            "title": KIND_TITLES["unknown"],
            "section": "Не распознано",
            "note": "Формат файла не поддерживается",
        }
    if ext not in (".xlsx", ".xlsm", ".xls", ".xlsb", ".csv"):
        return {
            "kind": "attachment",
            "title": KIND_TITLES["attachment"],
            "section": _attachment_section(name),
            "note": "Будет сохранён в архив входящих",
        }
    try:
        if ext in (".xlsx", ".xlsm") and repair_orders.looks_like_work_order_book(path):
            return {
                "kind": "repair_book",
                "title": KIND_TITLES["repair_book"],
                "section": "ТО и ремонты",
                "note": "Лист на каждый автомобиль",
            }
    except Exception:  # noqa: BLE001
        pass
    if any(word in low for word in ("пути", "километраж", "маршрут")):
        return {
            "kind": "routes",
            "title": KIND_TITLES["routes"],
            "section": "Маршруты",
            "note": "Справочник путей",
        }
    if "тахограф" in low or "смен" in low:
        return {
            "kind": "tachograph",
            "title": KIND_TITLES["tachograph"],
            "section": "Смены",
            "note": "Смены водителей",
        }
    if "глонасс" in low or "glonass" in low:
        return {
            "kind": "glonass",
            "title": KIND_TITLES["glonass"],
            "section": "ГЛОНАСС",
            "note": "Показания ГЛОНАСС",
        }
    if "приложение 23" in low or "приложение № 23" in low or "прилож. 23" in low:
        return {
            "kind": "report23",
            "title": KIND_TITLES["report23"],
            "section": "Приложение № 23",
            "note": "Реквизиты и данные отчёта",
        }
    if ("наряд" in low or "ремонт" in low) and "заказ" not in low:
        return {
            "kind": "repair_register",
            "title": KIND_TITLES["repair_register"],
            "section": "ТО и ремонты",
            "note": "Реестр нарядов",
        }
    try:
        candidates = autoload.sniff(path)
    except Exception:  # noqa: BLE001
        candidates = []
    if candidates:
        first = candidates[0]
        if first.code in ("gsm_daily_analysis", "gsm_daily_flat"):
            return {
                "kind": "daily",
                "title": KIND_TITLES["daily"],
                "section": "Ежедневник ГСМ",
                "note": "Загрузка в ежедневник: машины, дни, ГСМ, пробег",
                "code": first.code,
            }
        return {
            "kind": "autoload",
            "title": first.title,
            "section": _autoload_section(first.code, first.title),
            "note": "Распознано по шапкам: %s" % ", ".join(first.matched[:3]),
            "code": first.code,
        }
    if "топлив" in low or "карт" in low or "заправ" in low:
        try:
            parsed = refuel_reconcile.parse_refuel_file(path)
        except Exception:  # noqa: BLE001
            parsed = None
        if parsed is not None:
            return {
                "kind": "fuel_cards",
                "title": KIND_TITLES["fuel_cards"],
                "section": "Сверка с заправкой",
                "note": "Операций: %d" % parsed["operation_count"],
            }
    return {
        "kind": "unknown",
        "title": KIND_TITLES["unknown"],
        "section": "Не распознано",
        "note": "Тип не определён — выберите вручную или отправьте в архив",
    }


def _result(status, detection, **extra):
    data = {
        "status": status,
        "kind": detection.get("kind", "unknown"),
        "title": detection.get("title", ""),
        "section": detection.get("section", ""),
        "note": detection.get("note", ""),
        "rows_ok": 0,
        "rows_skipped": 0,
        "errors": [],
        "warnings": [],
        "message": "",
        "archived_to": "",
        "changed": 0,
        "inserted": 0,
        "verified": 0,
        "expected": 0,
        "mismatches": 0,
        "months": [],
    }
    data.update(extra)
    return data


_DAILY_FIELDS = (
    "waybill_no",
    "received",
    "mileage",
    "hours",
    "odometer_start",
    "fuel_start",
    "fuel_type",
    "norm_per_100",
)


def _daily_snapshot(conn, months):
    """Снимок строк ежедневника по месяцам для сравнения «до/после»."""
    result = {}
    for year, month in months:
        for row in conn.execute(
            """
            SELECT e.vehicle_id, e.date, e.waybill_no, e.received, e.mileage,
                   e.hours, e.odometer_start, e.fuel_start,
                   e.fuel_type, e.norm_per_100, e.has_data
            FROM daily_entries e
            JOIN daily_months m ON m.id = e.month_id
            WHERE m.year = ? AND m.month = ?
            """,
            (int(year), int(month)),
        ):
            result[(int(row["vehicle_id"]), str(row["date"]))] = {
                key: row[key] for key in row.keys() if key != "vehicle_id"
            }
    return result


def _same_value(left, right):
    if left is None and right is None:
        return True
    if left is None or right is None:
        try:
            return abs(float(left or 0) - float(right or 0)) < 0.01
        except (TypeError, ValueError):
            return False
    try:
        return abs(float(left) - float(right)) < 0.01
    except (TypeError, ValueError):
        return str(left).strip() == str(right).strip()


def _verify_daily(conn, path, months, sheets=None):
    """Сверить файл с тем, что реально лежит в daily_entries."""
    if sheets is None:
        sheets = daily_import.read_workbook(path)
    vehicles = {}
    for row in conn.execute("SELECT id, plate FROM master_vehicles"):
        key = norm.normalize_plate(row["plate"])
        if key:
            vehicles[key] = int(row["id"])
    rows = _daily_snapshot(conn, months)
    expected_filled = 0
    matched = 0
    mismatches = []
    for sheet in sheets:
        vehicle_id = vehicles.get(norm.normalize_plate(sheet.get("plate")))
        for item in sheet["rows"]:
            if not daily_store._has_data(
                item["waybill_no"],
                item["received"],
                item["mileage"],
                item["hours"],
                item["activity"],
            ):
                continue
            expected_filled += 1
            date = item["date"]
            date_text = date.isoformat() if hasattr(date, "isoformat") else str(date)
            current = rows.get((vehicle_id, date_text))
            if current is None:
                mismatches.append(
                    "%s %s: строки нет в базе" % (sheet.get("plate"), date_text)
                )
                continue
            differences = []
            if not current.get("has_data"):
                differences.append("день не отмечен как заполненный")
            for field in _DAILY_FIELDS:
                if not _same_value(item.get(field), current.get(field)):
                    differences.append(
                        "%s: в файле %r, в базе %r"
                        % (field, item.get(field), current.get(field))
                    )
            if differences:
                mismatches.append(
                    "%s %s: %s"
                    % (sheet.get("plate"), date_text, "; ".join(differences[:3]))
                )
            else:
                matched += 1
    in_db = sum(1 for item in rows.values() if item.get("has_data"))
    if in_db != expected_filled:
        mismatches.append(
            "заполненных дней в базе %d, в файле %d" % (in_db, expected_filled)
        )
    return {
        "expected": expected_filled,
        "matched": matched,
        "mismatches": mismatches,
        "in_db": in_db,
    }


def _daily_diff(before, after):
    inserted = changed = 0
    for key in set(before) | set(after):
        if key not in before:
            inserted += 1
        elif key not in after:
            changed += 1
        elif before[key] != after[key]:
            changed += 1
    return inserted, changed


def _rows_status(imported, skipped, errors):
    if errors:
        return "partial"
    if not imported and skipped:
        return "nochange"
    return "ok"


def _process_daily(conn, path, detection, archived, replace=False):
    """Загрузить ежедневник в daily_entries и проверить результат."""
    try:
        sheets = daily_import.read_workbook(path)
    except Exception as exc:  # noqa: BLE001
        _log(
            conn, path, detection.get("title", ""), "Ежедневник ГСМ",
            0, 0, [], str(exc),
        )
        return _result(
            "error", detection, errors=[str(exc)], archived_to=archived,
            message="Не удалось прочитать ежедневник: %s" % exc,
        )
    months = sorted(
        {
            (row["date"].year, row["date"].month)
            for sheet in sheets
            for row in sheet["rows"]
        }
    )
    if not months:
        message = "В книге не найдено ни одного дня с датой."
        _log(conn, path, detection.get("title", ""), "Ежедневник ГСМ", 0, 0, [], message)
        return _result(
            "error", detection, errors=[message], archived_to=archived,
            message=message,
        )
    before = _daily_snapshot(conn, months)
    if not replace:
        busy = []
        for year, month in months:
            row = conn.execute(
                "SELECT id FROM daily_months WHERE year = ? AND month = ?",
                (int(year), int(month)),
            ).fetchone()
            if row is not None:
                count = conn.execute(
                    "SELECT COUNT(*) AS n FROM daily_entries WHERE month_id = ?",
                    (int(row["id"]),),
                ).fetchone()["n"]
                if count:
                    busy.append(daily_store.month_label(year, month))
        if busy:
            return _result(
                "needs_replace", detection, archived_to=archived,
                message="Эти месяцы уже заполнены: %s. Нужна замена."
                % ", ".join(busy),
                months=months,
            )
    try:
        info = daily_import.import_workbook(conn, path, replace=bool(replace))
    except ValueError as exc:
        text = str(exc)
        if "уже заполнены" in text and not replace:
            return _result(
                "needs_replace", detection, archived_to=archived,
                message=text, months=months,
            )
        _log(
            conn, path, detection.get("title", ""), "Ежедневник ГСМ",
            0, 0, [], text,
        )
        return _result(
            "error", detection, errors=[text], archived_to=archived,
            message=text,
        )
    except Exception as exc:  # noqa: BLE001
        _log(
            conn, path, detection.get("title", ""), "Ежедневник ГСМ",
            0, 0, [], str(exc),
        )
        return _result(
            "error", detection, errors=[str(exc)], archived_to=archived,
            message="Ошибка загрузки ежедневника: %s" % exc,
        )
    after = _daily_snapshot(conn, months)
    inserted, changed = _daily_diff(before, after)
    verify = _verify_daily(conn, path, months, sheets=sheets)
    mismatch_count = len(verify["mismatches"])
    if mismatch_count:
        status = "partial"
        message = (
            "Ежедневник загружен, но проверка нашла расхождения: "
            "совпало %d из %d; изменено %d, добавлено %d."
            % (verify["matched"], verify["expected"], changed, inserted)
        )
    elif changed == 0 and inserted == 0:
        status = "nochange"
        message = (
            "Данные в файле совпадают с базой — изменений нет "
            "(проверено %d из %d)."
            % (verify["matched"], verify["expected"])
        )
    else:
        status = "ok"
        message = (
            "Ежедневник загружен: изменено %d, добавлено %d; "
            "проверено %d из %d."
            % (changed, inserted, verify["matched"], verify["expected"])
        )
    _log(
        conn, path, detection.get("title", ""), "Ежедневник ГСМ",
        verify["matched"], mismatch_count,
        verify["mismatches"][:5], message,
    )
    return _result(
        status, detection,
        rows_ok=verify["matched"],
        rows_skipped=mismatch_count,
        errors=verify["mismatches"][:5],
        warnings=verify["mismatches"][:5],
        message=message,
        archived_to=archived,
        changed=changed,
        inserted=inserted,
        verified=verify["matched"],
        expected=verify["expected"],
        mismatches=mismatch_count,
        months=months,
    )


def process(conn, path, kind="auto", replace=False):
    """Обработать один файл и вернуть итог для очереди и свода."""
    detection = detect(conn, path) if kind in (None, "", "auto") else {
        "kind": kind,
        "title": KIND_TITLES.get(kind, kind),
        "section": KIND_SECTIONS.get(kind, ""),
        "note": "Тип выбран вручную",
    }
    if detection["kind"] == "auto":
        detection["kind"] = "unknown"
    archived = ""
    try:
        archived = _archive(conn, path)
    except Exception as exc:  # noqa: BLE001
        archived = ""
    code = detection["kind"]
    if code == "attachment":
        _log(conn, path, detection["title"], detection["section"], 0, 0, [], "В архив")
        return _result(
            "archived", detection, archived_to=archived,
            message="Сохранён в архив входящих; данные не менялись.",
        )
    if code == "unknown":
        _log(conn, path, detection["title"], "Не распознано", 0, 0, [], "Тип не распознан")
        return _result(
            "unrecognized", detection, archived_to=archived,
            message="Тип не распознан — выберите тип вручную или отправьте в архив.",
        )
    try:
        if code == "daily":
            return _process_daily(conn, path, detection, archived, replace=replace)
        if code == "autoload":
            summary = autoload.detect_and_import(conn, path)
            if summary.detection is not None:
                detection["kind"] = "autoload"
                detection["title"] = summary.detection.title
                detection["section"] = _autoload_section(
                    summary.detection.code, summary.detection.title
                )
            rows_ok = sum(int(value or 0) for value in summary.rows.values())
            rows = ", ".join(
                "%s: %s" % (key, value)
                for key, value in sorted(summary.rows.items())
            )
            message = summary.as_text()
            if summary.errors or not summary.detection:
                status = "error"
            elif rows_ok == 0:
                status = "nochange"
                message += "\nИзменений нет: данные не попали ни в одну таблицу."
            else:
                status = "ok"
            _log(
                conn, path, detection["title"], detection["section"],
                rows_ok, 0, summary.warnings + summary.pending,
                message,
            )
            return _result(
                status,
                detection,
                rows_ok=rows_ok,
                errors=list(summary.errors),
                warnings=list(summary.warnings) + list(summary.pending),
                message=message,
                archived_to=archived,
            )
        if code == "repair_book":
            result = repair_orders.import_work_orders(
                conn, path, attach_source=True
            )
            _log(
                conn, path, detection["title"], "ТО и ремонты",
                result["imported"], result["skipped"], result["errors"],
                "Заказ-наряды",
            )
            only_duplicates = not result["imported"] and result["skipped"] and not result["errors"]
            return _result(
                _rows_status(
                    result["imported"], result["skipped"], result["errors"]
                ),
                detection,
                rows_ok=result["imported"],
                rows_skipped=result["skipped"],
                errors=list(result["errors"]),
                message="Загружено нарядов: %d; пропущено: %d."
                % (result["imported"], result["skipped"])
                + (" Изменений нет: все наряды уже были." if only_duplicates else ""),
                archived_to=archived,
            )
        if code == "repair_register":
            result = repair_orders.import_repairs(
                conn, path, attach_source=False
            )
            _log(
                conn, path, detection["title"], "ТО и ремонты",
                result["imported"], result["skipped"], result["errors"],
                "Реестр нарядов",
            )
            only_duplicates = not result["imported"] and result["skipped"] and not result["errors"]
            return _result(
                _rows_status(result["imported"], result["skipped"], result["errors"]),
                detection,
                rows_ok=result["imported"],
                rows_skipped=result["skipped"],
                errors=list(result["errors"]),
                message="Загружено нарядов: %d; пропущено: %d."
                % (result["imported"], result["skipped"])
                + (" Изменений нет: все наряды уже были." if only_duplicates else ""),
                archived_to=archived,
            )
        if code == "routes":
            result = routes.import_routes(conn, path)
            _log(
                conn, path, detection["title"], "Маршруты",
                result["imported"], result["skipped"], result["errors"],
                "Справочник путей",
            )
            only_duplicates = not result["imported"] and result["skipped"] and not result["errors"]
            return _result(
                _rows_status(result["imported"], result["skipped"], result["errors"]),
                detection,
                rows_ok=result["imported"],
                rows_skipped=result["skipped"],
                errors=list(result["errors"]),
                message="Добавлено маршрутов: %d; пропущено: %d."
                % (result["imported"], result["skipped"])
                + (" Изменений нет: все маршруты уже были." if only_duplicates else ""),
                archived_to=archived,
            )
        if code == "tachograph":
            result = tachograph.import_shifts(conn, path)
            _log(
                conn, path, detection["title"], "Смены",
                result["imported"], result["skipped"], result["errors"],
                "Смены тахографа",
            )
            only_duplicates = not result["imported"] and result["skipped"] and not result["errors"]
            return _result(
                _rows_status(result["imported"], result["skipped"], result["errors"]),
                detection,
                rows_ok=result["imported"],
                rows_skipped=result["skipped"],
                errors=list(result["errors"]),
                message="Загружено смен: %d; пропущено: %d."
                % (result["imported"], result["skipped"])
                + (" Изменений нет: все смены уже были." if only_duplicates else ""),
                archived_to=archived,
            )
        if code == "glonass":
            result = glonass.import_readings(conn, path)
            _log(
                conn, path, detection["title"], "ГЛОНАСС",
                result["imported"] + result["updated"], result["skipped"],
                result["errors"], "Показания ГЛОНАСС",
            )
            total = result["imported"] + result["updated"]
            only_duplicates = not total and result["skipped"] and not result["errors"]
            return _result(
                _rows_status(total, result["skipped"], result["errors"]),
                detection,
                rows_ok=result["imported"] + result["updated"],
                rows_skipped=result["skipped"],
                errors=list(result["errors"]),
                message="Добавлено показаний: %d; обновлено: %d; пропущено: %d."
                % (result["imported"], result["updated"], result["skipped"])
                + (" Изменений нет: все показания уже были." if only_duplicates else ""),
                archived_to=archived,
            )
        if code == "report23":
            result = report23.import_metadata(conn, path)
            _log(
                conn, path, detection["title"], "Приложение № 23",
                result["profiles"] + result["records"], 0, result["errors"],
                "Реквизиты и данные Приложения № 23",
            )
            total = result["profiles"] + result["records"]
            return _result(
                _rows_status(total, 0, result["errors"]),
                detection,
                rows_ok=result["profiles"] + result["records"],
                errors=list(result["errors"]),
                message="Профилей: %d; записей: %d."
                % (result["profiles"], result["records"])
                + ("" if total else " Изменений нет."),
                archived_to=archived,
            )
        if code == "fuel_cards":
            parsed = refuel_reconcile.parse_refuel_file(path)
            core_db.set_state(conn, "refuel_card_file", path)
            _log(
                conn, path, detection["title"], "Сверка с заправкой",
                parsed["operation_count"], 0, [], "Файл операций топливных карт",
            )
            return _result(
                "ok", detection,
                rows_ok=parsed["operation_count"],
                message="Файл операций принят: %d операций. Откройте «Сверка с заправкой»."
                % parsed["operation_count"],
                archived_to=archived,
            )
        return _result(
            "unrecognized", detection, archived_to=archived,
            message="Тип не поддерживается.",
        )
    except Exception as exc:  # noqa: BLE001
        _log(
            conn, path, detection.get("title", ""), detection.get("section", ""),
            0, 0, [], str(exc),
        )
        return _result(
            "error", detection, errors=[str(exc)], archived_to=archived,
            message="Ошибка: %s" % exc,
        )


SUMMARY_ROWS = (
    ("master_vehicles", "Машины"),
    ("master_drivers", "Водители"),
    ("master_sections", "Участки"),
    ("daily_entries", "Дни ежедневника (всего)"),
    ("fleet_waybills", "Путевые листы"),
    ("maintenance_records", "Заказ-наряды / ремонты"),
    ("maintenance_attachments", "Вложения к нарядам"),
    ("route_library", "Маршруты"),
    ("route_learning", "Выученные маршруты"),
    ("medical_checks", "Медосмотры"),
    ("pretrip_checks", "Техконтроль"),
    ("driver_shifts", "Смены"),
    ("glonass_readings", "Показания ГЛОНАСС"),
    ("tire_tires", "Шины"),
    ("tire_batteries", "Аккумуляторы"),
    ("tire_equipment", "Инструмент/оборудование"),
    ("parts", "Запчасти"),
    ("compliance_documents", "Документы"),
    ("gsm_uploads", "Загруженные журналы ГСМ"),
)


def summary_counts(conn):
    result = []
    for table, title in SUMMARY_ROWS:
        try:
            count = conn.execute(
                'SELECT COUNT(*) AS n FROM "%s"' % table
            ).fetchone()["n"]
        except Exception:  # noqa: BLE001
            count = 0
        result.append({"table": table, "title": title, "count": int(count)})
    return result


def recent_imports(conn, limit=50):
    return conn.execute(
        "SELECT * FROM app_imports ORDER BY id DESC LIMIT ?",
        (int(limit),),
    ).fetchall()


def export_summary(conn, path):
    """Сохранить свод по базе и журнал загрузок в Excel."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Свод по базе"
    sheet.append(["Показатель", "Количество"])
    for row in summary_counts(conn):
        sheet.append([row["title"], row["count"]])
    sheet.column_dimensions["A"].width = 38
    sheet.column_dimensions["B"].width = 14
    imports = workbook.create_sheet("Загрузки")
    imports.append(
        ["Дата", "Файл", "Тип", "Куда", "Строк", "Пропущено", "Пользователь", "Замечания"]
    )
    for row in recent_imports(conn, limit=200):
        imports.append(
            [
                row["created_at"],
                row["filename"],
                row["kind"],
                row["section"],
                row["rows_ok"],
                row["rows_skipped"],
                row["user"],
                row["warnings"],
            ]
        )
    for column, width in zip("ABCDEFGH", (20, 40, 28, 24, 9, 11, 16, 50)):
        imports.column_dimensions[column].width = width
    workbook.save(path)
    return path


__all__ = [
    "KIND_OPTIONS",
    "KIND_TITLES",
    "detect",
    "process",
    "summary_counts",
    "recent_imports",
    "export_summary",
]
