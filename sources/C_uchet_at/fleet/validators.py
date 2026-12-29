"""Пятнадцать проверок журнала, путевых листов и справочников."""

from __future__ import annotations

import statistics
from dataclasses import dataclass

from fleet.db import display_date, max_daily_km, month_bounds, period_label


KNOWN_FUELS = {
    "аи-92",
    "аи-95",
    "аи-98",
    "аи-80",
    "дт",
    "дизель",
    "дизельное топливо",
    "газ",
    "кпг",
    "суг",
    "метан",
    "пропан",
}


@dataclass(frozen=True)
class Issue:
    check: int
    row: str
    reason: str

    def display_reason(self) -> str:
        if self.check:
            return f"Проверка {self.check}. {self.reason}"
        return self.reason


def _num(value) -> float | None:
    if value is None or value == "":
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _journal(conn):
    return conn.execute(
        """
        SELECT z.id, z.data, z.teh_id, z.vod_id, z.putevoy_list_id,
               z.odometr_nachalo, z.odometr_konec,
               z.toplivo_nachalo, z.toplivo_polucheno, z.toplivo_konec,
               t.gosnomer, t.norma_rashoda, t.tip_topliva, t.model,
               v.fio, v.uchastok AS vod_uchastok,
               p.nomer AS pl_nomer, p.data AS pl_data, p.uchastok AS pl_uchastok
        FROM zhurnal_gsm z
        LEFT JOIN tehnika t ON t.id = z.teh_id
        LEFT JOIN voditeli v ON v.id = z.vod_id
        LEFT JOIN putevye_listy p ON p.id = z.putevoy_list_id
        ORDER BY z.data, z.id
        """
    ).fetchall()


def _journal_label(row) -> str:
    plate = row["gosnomer"] or "без госномера"
    return f"Журнал ГСМ, {display_date(row['data'])}, {plate}"


def _in_month(iso: str, month: tuple[int, int] | None) -> bool:
    if month is None or not iso:
        return True
    year, mon = month
    start, end = month_bounds(year, mon)
    return start <= iso < end


def check_01_odometer(conn, month=None) -> list[Issue]:
    """Одометр кон ≥ одометр нач."""
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        start = _num(row["odometr_nachalo"])
        end = _num(row["odometr_konec"])
        if start is None or end is None:
            issues.append(
                Issue(1, _journal_label(row), "Одометр на начало или на конец не заполнен.")
            )
            continue
        if end + 1e-6 < start:
            issues.append(
                Issue(
                    1,
                    _journal_label(row),
                    f"Одометр на конец ({end:g}) меньше одометра на начало ({start:g}) — откат спидометра.",
                )
            )
    return issues


def check_02_duplicate_pl_date(conn, month=None) -> list[Issue]:
    """Нет дубликатов ПЛ для одного участка и даты."""
    issues = []
    rows = conn.execute(
        """
        SELECT nomer, uchastok, data, COUNT(*) AS c
        FROM putevye_listy
        GROUP BY nomer, uchastok, data
        HAVING c > 1
        """
    ).fetchall()
    for row in rows:
        if not _in_month(row["data"], month):
            continue
        issues.append(
            Issue(
                2,
                f"Путевые листы № {row['nomer']}, участок {row['uchastok']}, {display_date(row['data'])}",
                f"Повтор путевого листа № {row['nomer']} на участке {row['uchastok']} за {display_date(row['data'])}.",
            )
        )
    return issues


def duplicate_waybill_issues(records: list[dict]) -> list[Issue]:
    """Дубликаты внутри загружаемого файла, до записи в базу."""
    seen: dict[tuple, str] = {}
    issues = []
    for rec in records:
        key = (str(rec.get("nomer") or "").strip(), rec.get("uchastok") or "", rec.get("data") or "")
        label = rec.get("_label") or f"№ {key[0]}, {key[1]}, {display_date(key[2])}"
        if key in seen:
            issues.append(
                Issue(
                    2,
                    label,
                    f"Повтор путевого листа № {key[0]} на участке {key[1]} за {display_date(key[2])}.",
                )
            )
        else:
            seen[key] = label
    return issues


def check_03_norm_excess(conn, month=None) -> list[Issue]:
    """Расход топлива не превышает норму более чем на 20%."""
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        start_odo = _num(row["odometr_nachalo"])
        end_odo = _num(row["odometr_konec"])
        norma = _num(row["norma_rashoda"])
        f0 = _num(row["toplivo_nachalo"])
        fin = _num(row["toplivo_polucheno"])
        f1 = _num(row["toplivo_konec"])
        if None in (start_odo, end_odo, norma, f0, fin, f1):
            continue
        probeg = end_odo - start_odo
        if probeg <= 0 or norma <= 0:
            continue
        norma_l = probeg * norma / 100.0
        fakt = f0 + fin - f1
        if fakt > norma_l * 1.2 + 1e-6:
            extra = fakt - norma_l
            issues.append(
                Issue(
                    3,
                    _journal_label(row),
                    (
                        f"Расход топлива {fakt:.2f} л превышает норму {norma_l:.2f} л "
                        f"более чем на 20%. Лишние {extra:.2f} л."
                    ),
                )
            )
    return issues


def check_04_fuel_balance(conn, month=None) -> list[Issue]:
    """Топливо нач + получено − кон ≥ 0."""
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        f0 = _num(row["toplivo_nachalo"])
        fin = _num(row["toplivo_polucheno"])
        f1 = _num(row["toplivo_konec"])
        if None in (f0, fin, f1):
            issues.append(Issue(4, _journal_label(row), "Не хватает значений топлива для расчёта."))
            continue
        value = f0 + fin - f1
        if value < -1e-6:
            issues.append(
                Issue(
                    4,
                    _journal_label(row),
                    f"Топливо нач + получено − кон = {value:.2f} л.",
                )
            )
    return issues


def check_05_plate_exists(conn, month=None) -> list[Issue]:
    """Госномер существует в справочнике техники."""
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        if row["teh_id"] is None or row["gosnomer"] is None:
            issues.append(
                Issue(5, _journal_label(row), "Госномер отсутствует в справочнике техники.")
            )
    for row in conn.execute(
        """
        SELECT id, nomer, data, uchastok FROM putevye_listy
        WHERE teh_id IS NULL OR teh_id NOT IN (SELECT id FROM tehnika)
        """
    ):
        if not _in_month(row["data"], month):
            continue
        issues.append(
            Issue(
                5,
                f"Путевой лист № {row['nomer']}, {display_date(row['data'])}, участок {row['uchastok']}",
                "Госномер отсутствует в справочнике техники.",
            )
        )
    return issues


def check_06_driver_exists(conn, month=None) -> list[Issue]:
    """ФИО существует в справочнике водителей."""
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        if row["vod_id"] is None or row["fio"] is None:
            issues.append(
                Issue(6, _journal_label(row), "ФИО отсутствует в справочнике водителей.")
            )
    for row in conn.execute(
        """
        SELECT id, nomer, data, uchastok FROM putevye_listy
        WHERE vod_id IS NULL OR vod_id NOT IN (SELECT id FROM voditeli)
        """
    ):
        if not _in_month(row["data"], month):
            continue
        issues.append(
            Issue(
                6,
                f"Путевой лист № {row['nomer']}, {display_date(row['data'])}, участок {row['uchastok']}",
                "ФИО отсутствует в справочнике водителей.",
            )
        )
    return issues


def check_07_date_in_month(conn, month=None) -> list[Issue]:
    """Дата входит в загружаемый месяц."""
    issues = []
    for row in _journal(conn):
        iso = row["data"] or ""
        parsed_ok = False
        try:
            from datetime import datetime

            datetime.strptime(iso, "%Y-%m-%d")
            parsed_ok = True
        except ValueError:
            parsed_ok = False
        if not parsed_ok:
            issues.append(Issue(7, _journal_label(row), f"Дата «{iso}» не распознана."))
            continue
        if month is not None and not _in_month(iso, month):
            year, mon = month
            issues.append(
                Issue(
                    7,
                    _journal_label(row),
                    f"Дата {display_date(iso)} не входит в {period_label(year, mon)}.",
                )
            )
    return issues


def check_08_norm_filled(conn, month=None) -> list[Issue]:
    """Норма расхода заполнена."""
    del month
    issues = []
    for row in conn.execute("SELECT gosnomer, norma_rashoda FROM tehnika ORDER BY gosnomer"):
        if row["norma_rashoda"] is None:
            issues.append(
                Issue(
                    8,
                    f"Техника {row['gosnomer']}",
                    "Норма расхода не заполнена.",
                )
            )
    return issues


def check_09_fuel_matches_norm(conn, month=None) -> list[Issue]:
    """Тип топлива совпадает с нормой: при заполненной норме тип из известного перечня."""
    del month
    issues = []
    for row in conn.execute(
        "SELECT gosnomer, norma_rashoda, tip_topliva FROM tehnika ORDER BY gosnomer"
    ):
        if row["norma_rashoda"] is None:
            continue
        tip = (row["tip_topliva"] or "").strip()
        if not tip or tip.casefold() not in KNOWN_FUELS:
            shown = tip or "пусто"
            issues.append(
                Issue(
                    9,
                    f"Техника {row['gosnomer']}",
                    f"Тип топлива «{shown}» не совпадает с нормой расхода.",
                )
            )
    return issues


def check_10_pl_section(conn, month=None) -> list[Issue]:
    """ПЛ привязан к участку водителя."""
    rows = conn.execute(
        """
        SELECT p.nomer, p.data, p.uchastok AS pl_uchastok, v.fio, v.uchastok AS vod_uchastok
        FROM putevye_listy p
        JOIN voditeli v ON v.id = p.vod_id
        ORDER BY p.data, p.nomer
        """
    ).fetchall()
    issues = []
    for row in rows:
        if not _in_month(row["data"], month):
            continue
        if (row["pl_uchastok"] or "") != (row["vod_uchastok"] or ""):
            issues.append(
                Issue(
                    10,
                    f"Путевой лист № {row['nomer']}, {display_date(row['data'])}, {row['fio']}",
                    (
                        f"Путевой лист привязан к участку «{row['pl_uchastok'] or ''}», "
                        f"а водитель числится на участке «{row['vod_uchastok'] or ''}»."
                    ),
                )
            )
    return issues


def _consumption(row) -> float | None:
    f0 = _num(row["toplivo_nachalo"])
    fin = _num(row["toplivo_polucheno"])
    f1 = _num(row["toplivo_konec"])
    if None in (f0, fin, f1):
        return None
    return f0 + fin - f1


def _months_in_journal(conn, month) -> list[tuple[int, int]]:
    if month is not None:
        return [month]
    found = []
    for row in conn.execute("SELECT DISTINCT substr(data, 1, 7) AS ym FROM zhurnal_gsm"):
        text = row["ym"] or ""
        parts = text.split("-")
        if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
            found.append((int(parts[0]), int(parts[1])))
    return found


def check_11_month_fuel_sum(conn, month=None) -> list[Issue]:
    """Сумма топлива по всем машинам за месяц не отрицательная."""
    issues = []
    for year, mon in _months_in_journal(conn, month):
        total = 0.0
        seen = False
        for row in _journal(conn):
            if not _in_month(row["data"], (year, mon)):
                continue
            value = _consumption(row)
            if value is None:
                continue
            total += value
            seen = True
        if seen and total < -1e-6:
            issues.append(
                Issue(
                    11,
                    f"Журнал ГСМ, {period_label(year, mon)}",
                    f"Сумма топлива по всем машинам за месяц отрицательная: {total:.2f} л.",
                )
            )
    return issues


def check_12_sigma(conn, month=None) -> list[Issue]:
    """Средний расход по машине не выходит за 2 сигмы."""
    issues = []
    for year, mon in _months_in_journal(conn, month):
        per_vehicle: dict[str, list[float]] = {}
        for row in _journal(conn):
            if not _in_month(row["data"], (year, mon)):
                continue
            plate = row["gosnomer"]
            if not plate:
                continue
            start_odo = _num(row["odometr_nachalo"])
            end_odo = _num(row["odometr_konec"])
            fakt = _consumption(row)
            if None in (start_odo, end_odo, fakt):
                continue
            probeg = end_odo - start_odo
            if probeg <= 0:
                continue
            bucket = per_vehicle.setdefault(plate, [0.0, 0.0])
            bucket[0] += probeg
            bucket[1] += fakt
        rates = []
        for plate, (km, fuel) in per_vehicle.items():
            if km > 0:
                rates.append((plate, fuel / km * 100.0))
        if len(rates) < 3:
            continue
        values = [rate for _, rate in rates]
        sigma = statistics.pstdev(values)
        if sigma <= 1e-9:
            continue
        mean = statistics.fmean(values)
        for plate, rate in rates:
            if abs(rate - mean) > 2 * sigma + 1e-6:
                issues.append(
                    Issue(
                        12,
                        f"Техника {plate}, {period_label(year, mon)}",
                        (
                            f"Средний расход {rate:.2f} л/100 км выходит за 2 сигмы "
                            f"(среднее {mean:.2f}, σ {sigma:.2f})."
                        ),
                    )
                )
    return issues


def check_13_daily_km(conn, month=None) -> list[Issue]:
    """Пробег за день не превышает 500 км (настраивается)."""
    limit = max_daily_km()
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        start_odo = _num(row["odometr_nachalo"])
        end_odo = _num(row["odometr_konec"])
        if start_odo is None or end_odo is None:
            continue
        probeg = end_odo - start_odo
        if probeg > limit + 1e-6:
            issues.append(
                Issue(
                    13,
                    _journal_label(row),
                    f"Пробег за день {probeg:.1f} км превышает {limit:.0f} км.",
                )
            )
    return issues


def check_14_pl_unique_in_section(conn, month=None) -> list[Issue]:
    """Номер ПЛ уникален в пределах участка."""
    rows = conn.execute(
        """
        SELECT nomer, uchastok, GROUP_CONCAT(data, ',') AS dates, COUNT(*) AS c
        FROM putevye_listy
        GROUP BY nomer, uchastok
        HAVING c > 1
        """
    ).fetchall()
    issues = []
    for row in rows:
        dates = [item for item in (row["dates"] or "").split(",") if item]
        if month is not None and not any(_in_month(item, month) for item in dates):
            continue
        shown = ", ".join(display_date(item) for item in dates)
        issues.append(
            Issue(
                14,
                f"Путевые листы № {row['nomer']}, участок {row['uchastok']}",
                (
                    f"Повтор путевого листа № {row['nomer']} на участке {row['uchastok']}. "
                    f"Номер не уникален в пределах участка (даты: {shown})."
                ),
            )
        )
    return issues


def check_15_pl_date_matches(conn, month=None) -> list[Issue]:
    """Дата ПЛ совпадает с датой в журнале ГСМ."""
    issues = []
    for row in _journal(conn):
        if not _in_month(row["data"], month):
            continue
        if row["putevoy_list_id"] is None or row["pl_data"] is None:
            issues.append(
                Issue(
                    15,
                    _journal_label(row),
                    "Путевой лист не привязан, дату с датой журнала ГСМ сверить нельзя.",
                )
            )
            continue
        if row["pl_data"] != row["data"]:
            issues.append(
                Issue(
                    15,
                    _journal_label(row),
                    (
                        f"Дата путевого листа № {row['pl_nomer']} ({display_date(row['pl_data'])}) "
                        f"не совпадает с датой в журнале ГСМ ({display_date(row['data'])})."
                    ),
                )
            )
    return issues


CHECKS = (
    check_01_odometer,
    check_02_duplicate_pl_date,
    check_03_norm_excess,
    check_04_fuel_balance,
    check_05_plate_exists,
    check_06_driver_exists,
    check_07_date_in_month,
    check_08_norm_filled,
    check_09_fuel_matches_norm,
    check_10_pl_section,
    check_11_month_fuel_sum,
    check_12_sigma,
    check_13_daily_km,
    check_14_pl_unique_in_section,
    check_15_pl_date_matches,
)


def run_all_checks(conn, month=None) -> list[Issue]:
    issues: list[Issue] = []
    for fn in CHECKS:
        issues.extend(fn(conn, month=month))
    issues.sort(key=lambda item: (item.check, item.row, item.reason))
    return issues


def pick_warnings(issues: list[Issue], limit: int = 3) -> list[Issue]:
    priority = {1: 0, 3: 1, 14: 2, 2: 3}

    def rank(item: Issue):
        return (priority.get(item.check, 10 + item.check), item.row)

    return sorted(issues, key=rank)[:limit]
