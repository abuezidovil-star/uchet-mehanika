# -*- coding: utf-8 -*-
"""Каталог приложений регламента (№ 1–26) и единая точка формирования.

Все оригинальные бланки лежат внутри программы: ``templates/appendices``.
Внешние диски (E:) во время работы не нужны.

Модуль не зависит от Qt: его можно использовать из тестов и из фоновых
задач. Формирование каждого приложения возвращает словарь:

    {
        "number": 15,
        "title": "Отчет по расходу ГСМ ...",
        "period": "ноябрь 2026",
        "files": ["...xlsx"],
        "passport": "...docx" | None,
        "tables": [("daily_entries", 558), ...],
        "checks": ["..."],
        "notes": ["..."],
    }

Для приложений, которые формируются по одному файлу на машину/путевой лист
(10, 11, 20), в ``files`` возвращается список всех созданных файлов.
"""

import calendar
import datetime
import os

__all__ = [
    "APPENDICES",
    "AppendixUnavailable",
    "by_number",
    "default_output_root",
    "generate",
    "is_ready",
    "period_label",
    "status_label",
    "template_path",
]

MONTHS_NOMINATIVE = (
    "январь", "февраль", "март", "апрель", "май", "июнь",
    "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь",
)

APP_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TEMPLATES_DIR = os.path.join(APP_ROOT, "templates", "appendices")


class AppendixUnavailable(Exception):
    """Приложение нельзя сформировать из базы (нужен бланк/данные)."""


#: kind: journal | report | waybill | passport | plan | act | order
#: period: month | year
#: status: ready | blank
APPENDICES = [
    {
        "no": 1,
        "title": "Журнал учета проведения технического осмотра и учета неисправностей легковых, грузовых и специальных транспортных средств",
        "short": "Журнал технического осмотра и неисправностей",
        "kind": "journal", "period": "month", "status": "blank",
        "file": "Приложение № 1.docx",
        "group": "Журналы",
        "reason": "В комплекте исходных бланков файл «Приложение № 1.docx» — это текст "
                  "регламента (оглавление), а не бланк журнала. Оригинальный бланк "
                  "журнала технического осмотра не найден; откроется имеющийся файл. "
                  "Если пришлёте бланк — встроим его в программу.",
    },
    {
        "no": 2,
        "title": "Журнал регистрации выхода (возвращения) легковых, грузовых и специальных транспортных средств",
        "short": "Журнал выхода и возвращения ТС",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 2.docx", "group": "Журналы",
        "generator": "docx",
        "note": "Заполняется по путевым листам за месяц: дата, подразделение, водитель, "
                "номер ПЛ, машина, техсостояние, одометр, время.",
        "tables": ["gsm_departures", "waybill_forms", "pretrip_checks", "master_vehicles", "master_drivers"],
    },
    {
        "no": 3,
        "title": "Журнал учета дорожно-транспортных происшествий",
        "short": "Журнал учета ДТП",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 3.docx", "group": "Журналы",
        "generator": "docx",
        "note": "Заполняется по разделу «ДТП и нарушения». Если происшествий нет — "
                "сформируется пустой журнал по оригинальному бланку.",
        "tables": ["incidents", "master_vehicles", "master_drivers"],
    },
    {
        "no": 4,
        "title": "Журнал учета проведения инструктажа с водительским составом по безопасности дорожного движения",
        "short": "Журнал инструктажей по БДД",
        "kind": "journal", "period": "month", "status": "blank",
        "file": "Приложение № 4.docx", "group": "Журналы",
        "reason": "В базе нет данных об инструктажах водителей. Откроется оригинальный "
                  "бланк журнала для заполнения.",
    },
    {
        "no": 5,
        "title": "Акт дефектации на предмет определения характера и объёма ремонтных работ ТС",
        "short": "Акт дефектации",
        "kind": "act", "period": "month", "status": "blank",
        "file": "Приложение № 5.docx", "group": "Бланки",
        "reason": "Акт дефектации — документ комиссии; в базе нет отдельного учёта "
                  "дефектов и состава комиссии. Откроется оригинальный бланк.",
    },
    {
        "no": 6,
        "title": "Журнал учета аккумуляторных батарей",
        "short": "Журнал учета АКБ",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 6.docx", "group": "Журналы",
        "generator": "docx",
        "note": "Заполняется по данным раздела «Шины и АКБ». Если АКБ ещё не "
                "заведены — сформируется пустой журнал по оригинальному бланку.",
        "tables": ["tire_batteries", "tire_battery_installations", "master_vehicles"],
    },
    {
        "no": 7,
        "title": "Журнал учета автомобильных шин",
        "short": "Журнал учета автомобильных шин",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 7.docx", "group": "Журналы",
        "generator": "docx",
        "note": "Заполняется по данным раздела «Шины и АКБ»: марка шины, машина, "
                "год выпуска, дата установки, водитель.",
        "tables": ["tire_tires", "tire_installations", "master_vehicles", "master_drivers"],
    },
    {
        "no": 8,
        "title": "Журнал учета движения путевых листов легковых, грузовых и специальных транспортных средств",
        "short": "Журнал движения путевых листов",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 8.docx", "group": "Журналы",
        "generator": "docx",
        "note": "Заполняется по выданным путевым листам за месяц: номер, дата, "
                "водитель, машина.",
        "tables": ["fleet_waybills", "master_vehicles", "master_drivers"],
    },
    {
        "no": 9,
        "title": "Донесение по учету, наличию и движению горюче-смазочных материалов",
        "short": "Донесение по ГСМ",
        "kind": "report", "period": "month", "status": "ready",
        "file": "Приложение № 9.xlsx", "group": "Отчёты",
        "generator": "xlsx",
        "note": "Формируется по ежедневнику: пробег, моточасы, приход, расход и "
                "остатки топлива по машинам за месяц.",
        "tables": ["daily_entries", "master_vehicles"],
    },
    {
        "no": 10,
        "title": "Путевой лист легкового автомобиля",
        "short": "Путевые листы легковых (Приложение № 10)",
        "kind": "waybill", "period": "month", "status": "ready",
        "file": "Приложение № 10.xlsx", "group": "Путевые листы",
        "generator": "waybill_light",
        "note": "Формируются отдельные файлы по каждому легковому путевому листу "
                "за месяц в папку «Приложение № 10». Если ПЛ за месяц много, "
                "формирование может занять около минуты.",
        "tables": ["waybill_forms", "master_vehicles", "master_drivers"],
    },
    {
        "no": 11,
        "title": "Путевой лист грузового автомобиля",
        "short": "Путевые листы грузовых (Приложение № 11)",
        "kind": "waybill", "period": "month", "status": "ready",
        "file": "Приложение № 11.xlsx", "group": "Путевые листы",
        "generator": "waybill_cargo",
        "note": "Формируются отдельные файлы по грузовым путевым листам за месяц. "
                "Если грузовых ПЛ за период нет — программа сообщит об этом. "
                "Формирование всех ПЛ может занять около минуты.",
        "tables": ["waybill_forms", "master_vehicles", "master_drivers"],
    },
    {
        "no": 12,
        "title": "Комплексный план по предупреждению дорожно-транспортных происшествий на год",
        "short": "План мероприятий по БДД",
        "kind": "plan", "period": "year", "status": "blank",
        "file": "Приложение № 12.doc", "group": "Бланки",
        "reason": "Годовой план составляется вручную; в базе нет данных для его "
                  "автоматического заполнения. Откроется оригинальный бланк.",
    },
    {
        "no": 13,
        "title": "Журнал проведения предрейсовых (послерейсовых) медицинских осмотров водителей",
        "short": "Журнал медосмотров водителей",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 13.docx", "group": "Журналы",
        "generator": "docx",
        "note": "Заполняется по разделу «Медосмотры»: дата, водитель, табельный "
                "номер, результат, медработник.",
        "tables": ["medical_checks", "master_drivers"],
    },
    {
        "no": 14,
        "title": "Журнал учета наличия, движения и расхода моторесурсов автомобильного и специального транспорта",
        "short": "Журнал учета моторесурсов",
        "kind": "journal", "period": "month", "status": "ready",
        "file": "Приложение № 14.xlsx", "group": "Журналы",
        "generator": "xlsx",
        "note": "Формируется по машинам за месяц: пробег, моточасы, техническое "
                "состояние, движение моторесурсов.",
        "tables": ["daily_entries", "master_vehicles", "vehicle_report_info"],
    },
    {
        "no": 15,
        "title": "Отчет по расходу горюче-смазочных материалов на эксплуатацию легковых, грузовых и специальных транспортных средств за период",
        "short": "Отчет по расходу ГСМ за месяц",
        "kind": "report", "period": "month", "status": "ready",
        "file": "Приложение № 15.xlsx", "group": "Отчёты",
        "generator": "xlsx",
        "note": "Месячный отчёт по расходу ГСМ: показания спидометра, пробег, "
                "работа спецоборудования, расход и остатки.",
        "tables": ["daily_entries", "master_vehicles", "vehicle_report_info"],
    },
    {
        "no": 16,
        "title": "Ежедневный отчет о техническом состоянии легковых, грузовых и специальных транспортных средств за период",
        "short": "Приложение № 16 — техсостояние",
        "kind": "report", "period": "month", "status": "ready",
        "file": "Приложение № 16.xlsx", "group": "Отчёты",
        "generator": "appendix16",
        "note": "Коды дней по машинам: 1 — работа в рабочий день, 2 — в выходной, "
                "ВЫХ — выходной, С — списана. Открытый месяц — по сегодняшний день, "
                "закрытый — весь месяц.",
        "tables": ["daily_entries", "daily_vehicles", "master_vehicles"],
    },
    {
        "no": 17,
        "title": "Отчет по ремонту легковых, грузовых и специальных транспортных средств за период",
        "short": "Отчет по ремонту за месяц",
        "kind": "report", "period": "month", "status": "ready",
        "file": "Приложение № 17.xlsx", "group": "Отчёты",
        "generator": "xlsx",
        "note": "Месячный отчёт по ремонтам: причина вывода в ремонт, вид и способ "
                "ремонта, стоимость работ и материалов, пробег.",
        "tables": ["maintenance_records", "master_vehicles", "vehicle_report_info"],
    },
    {
        "no": 18,
        "title": "Расчет износа легковых, грузовых и специальных транспортных средств за год",
        "short": "Расчет износа за год",
        "kind": "report", "period": "year", "status": "blank",
        "file": "Приложение № 18.xlsx", "group": "Отчёты",
        "reason": "Для расчёта износа нужны первоначальная и балансовая стоимость, "
                  "процент износа — этих данных в базе нет. Откроется оригинальный бланк.",
    },
    {
        "no": 19,
        "title": "Приказ о закреплении транспортных средств за водителем",
        "short": "Приказ о закреплении ТС",
        "kind": "order", "period": "year", "status": "blank",
        "file": "Приложение № 19.doc", "group": "Бланки",
        "reason": "Приказ требует реквизитов и подписей; в базе нет данных приказа. "
                  "Откроется оригинальный бланк.",
    },
    {
        "no": 20,
        "title": "Паспорт (формуляр) машины",
        "short": "Паспорт (формуляр) машины",
        "kind": "passport", "period": "year", "status": "ready",
        "file": "Приложение № 20.docx", "group": "Бланки",
        "generator": "app20",
        "note": "Формируется по каждой машине: марка, тип, год, VIN, госномер, "
                "подразделение, собственник, водители. Файлы — в папке «Приложение № 20».",
        "tables": ["master_vehicles", "master_drivers", "master_driver_vehicles", "vehicle_report_info"],
    },
    {
        "no": 21,
        "title": "Журнал учета наличия, движения и технического состояния автономных источников питания",
        "short": "Журнал учета ДЭС (автономных источников питания)",
        "kind": "journal", "period": "year", "status": "blank",
        "file": "Приложение № 21.xlsx", "group": "Журналы",
        "reason": "В базе нет учёта дизельных электростанций и иных автономных "
                  "источников питания. Откроется оригинальный бланк.",
    },
    {
        "no": 22,
        "title": "Отчет для контроля расхода лимитов топлива за период",
        "short": "Отчет по лимитам топлива",
        "kind": "report", "period": "year", "status": "blank",
        "file": "Приложение № 22.xlsx", "group": "Отчёты",
        "reason": "Для отчёта нужны бизнес-план (лимиты) и цены за литр — этих данных "
                  "в базе нет. Откроется оригинальный бланк.",
    },
    {
        "no": 23,
        "title": "Ежедневный отчет по ремонту легковых, грузовых и специальных транспортных средств филиала",
        "short": "Приложение № 23 — ежедневный отчёт по ремонту",
        "kind": "report", "period": "month", "status": "ready",
        "file": "Приложение № 23.xlsx", "group": "Отчёты",
        "generator": "app23",
        "note": "Формируется по выполненным ремонтам за месяц; пробег берётся из "
                "ежедневника на дату начала ремонта.",
        "tables": ["maintenance_records", "daily_entries", "master_vehicles", "vehicle_report_info"],
    },
    {
        "no": 24,
        "title": "Годовой отчет по расходу горюче-смазочных материалов на эксплуатацию легковых, грузовых и специальных транспортных средств",
        "short": "Годовой отчет по расходу ГСМ",
        "kind": "report", "period": "year", "status": "ready",
        "file": "Приложение № 24.xlsx", "group": "Отчёты",
        "generator": "xlsx",
        "note": "Годовой отчёт по расходу ГСМ по данным ежедневника за год.",
        "tables": ["daily_entries", "master_vehicles", "vehicle_report_info"],
    },
    {
        "no": 25,
        "title": "Годовой отчет о техническом состоянии легковых, грузовых и специальных транспортных средств",
        "short": "Годовой отчет о техсостоянии",
        "kind": "report", "period": "year", "status": "ready",
        "file": "Приложение № 25.xlsx", "group": "Отчёты",
        "generator": "xlsx",
        "note": "Годовой отчёт: дни выпуска на линию, ремонта, ТО, НВ, рабочие дни и "
                "% выпуска по машинам.",
        "tables": ["daily_entries", "master_vehicles"],
    },
    {
        "no": 26,
        "title": "Годовой отчет по ремонту легковых, грузовых и специальных транспортных средств",
        "short": "Годовой отчет по ремонту",
        "kind": "report", "period": "year", "status": "ready",
        "file": "Приложение № 26.xlsx", "group": "Отчёты",
        "generator": "xlsx",
        "note": "Годовой отчёт по ремонтам: количество, стоимость, способ ремонта.",
        "tables": ["maintenance_records", "master_vehicles", "vehicle_report_info"],
    },
]

_BY_NUMBER = {item["no"]: item for item in APPENDICES}


def by_number(number):
    number = int(number)
    item = _BY_NUMBER.get(number)
    if item is None:
        raise KeyError("Приложение № %s не найдено" % number)
    return item


def is_ready(number):
    return by_number(number).get("status") == "ready"


def status_label(number):
    item = by_number(number)
    return "готово из базы" if item.get("status") == "ready" else "нужен бланк/данные"


def template_path(number):
    item = by_number(number)
    return os.path.join(TEMPLATES_DIR, item["file"])


def period_label(year, month=None, period="month"):
    year = int(year)
    if period == "year" or month in (None, ""):
        return "%d год" % year
    return "%s %d" % (MONTHS_NOMINATIVE[int(month) - 1], year)


def default_output_root():
    """Папка результатов: Документы\\Учёт механика\\Приложения."""
    try:
        from PyQt5.QtCore import QStandardPaths

        documents = QStandardPaths.writableLocation(
            QStandardPaths.DocumentsLocation
        )
    except Exception:
        documents = ""
    if not documents:
        documents = os.path.join(os.path.expanduser("~"), "Documents")
    return os.path.join(documents, "Учёт механика", "Приложения")


def _report_date_for_month(year, month):
    """Срез Приложения № 16: для текущего месяца — сегодня, для прошедшего — конец."""
    today = datetime.date.today()
    first = datetime.date(int(year), int(month), 1)
    last = datetime.date(int(year), int(month), calendar.monthrange(int(year), int(month))[1])
    if today < first:
        return None
    return min(today, last)


def _waybill_files(conn, year, month, folder, wanted_template):
    """Сформировать путевые листы за месяц; вернуть (files, skipped, total)."""
    from core import waybill_export

    start = "%04d-%02d-01" % (int(year), int(month))
    end = "%04d-%02d-%02d" % (
        int(year), int(month), calendar.monthrange(int(year), int(month))[1]
    )
    rows = conn.execute(
        "SELECT id, vehicle_id, form_date, form_template FROM waybill_forms "
        "WHERE form_date >= ? AND form_date <= ? ORDER BY form_date, id",
        (start, end),
    ).fetchall()
    files = []
    skipped = 0
    seen = 0
    for row in rows:
        kind = (row["form_template"] or "light").lower()
        if kind.startswith("cargo"):
            kind = "cargo"
        else:
            kind = "light"
        if kind != wanted_template:
            continue
        seen += 1
        try:
            path = waybill_export.export_waybill(
                conn, row["vehicle_id"], row["form_date"], folder
            )
        except Exception:
            skipped += 1
            continue
        if path and os.path.isfile(path):
            files.append(path)
    return files, skipped, seen


def generate(
    number,
    year,
    month=None,
    source_path=None,
    conn=None,
    out_dir=None,
    with_passport=True,
):
    """Сформировать приложение из базы. Вернуть словарь с файлами и паспортом."""
    from core import db as core_db

    item = by_number(number)
    number = int(number)
    if item.get("status") != "ready":
        raise AppendixUnavailable(
            item.get("reason") or "Приложение пока нельзя сформировать из базы."
        )
    year = int(year)
    month = int(month) if month not in (None, "") else None
    if item.get("period") == "month" and month is None:
        raise ValueError("Для Приложения № %d выберите месяц." % number)
    if item.get("period") == "year":
        month = None
    period = period_label(year, month, item.get("period") or "month")
    own_conn = conn is None
    if conn is None:
        conn = core_db.connect(source_path or core_db.db_path())
    root = out_dir or os.path.join(default_output_root(), "Приложение № %d" % number)
    os.makedirs(root, exist_ok=True)
    files = []
    tables = []
    checks = []
    notes = []
    generator = item.get("generator")
    try:
        if generator == "xlsx":
            from core import appendix_xlsx

            path = appendix_xlsx.generate(
                number, year, month, source_path=source_path, out_dir=root, conn=conn
            )
            files = [path]
        elif generator == "docx":
            from core import appendix_docx

            path = appendix_docx.generate(
                number, year, month, source_path=source_path, out_dir=root, conn=conn
            )
            files = [path]
        elif generator == "appendix16":
            from core import appendix16_report

            if month is None:
                raise ValueError("Для Приложения № 16 выберите месяц.")
            report_date = _report_date_for_month(year, month)
            if report_date is None:
                raise AppendixUnavailable(
                    "Месяц %s ещё не начался — Приложение № 16 формировать не из чего."
                    % period
                )
            name = "Приложение № 16 за %s %d.xlsx" % (
                MONTHS_NOMINATIVE[month - 1], year
            )
            path = os.path.join(root, name)
            info = appendix16_report.generate_appendix16(
                conn, year, month, path, through_date=report_date
            )
            files = [path]
            checks.append("Машин в отчёте: %d" % int(info.get("vehicles") or 0))
            if info.get("unmatched_plates"):
                notes.append(
                    "Не найдены в реестре Приложения № 16: "
                    + ", ".join(info["unmatched_plates"])
                )
            notes.append("Дата среза: %s" % info.get("report_date", report_date.isoformat()))
        elif generator == "app23":
            from core import report23

            if month is None:
                raise ValueError("Для Приложения № 23 выберите месяц.")
            path = report23.generate(conn, year, month, root)
            files = [path]
        elif generator in ("waybill_light", "waybill_cargo"):
            wanted = "light" if generator == "waybill_light" else "cargo"
            files, skipped, total = _waybill_files(conn, year, month, root, wanted)
            if not files:
                raise AppendixUnavailable(
                    "За %s нет %s путевых листов."
                    % (period, "легковых" if wanted == "light" else "грузовых")
                )
            if skipped:
                notes.append("Не удалось сформировать ПЛ: %d" % skipped)
            checks.append("Путевых листов в отчёте: %d" % len(files))
        elif generator == "app20":
            from core import appendix20

            files = appendix20.generate(conn, root, source_path=source_path)
            if not files:
                raise AppendixUnavailable("В реестре нет машин для паспортов.")
            checks.append("Паспортов сформировано: %d" % len(files))
        else:
            raise AppendixUnavailable("Для этого приложения генератор не подключён.")
    finally:
        pass

    # Количество строк по использованным таблицам — для паспорта отчёта.
    for table in item.get("tables") or []:
        try:
            count = conn.execute("SELECT COUNT(*) FROM %s" % table).fetchone()[0]
            tables.append((table, int(count or 0)))
        except Exception:
            continue
    if not checks:
        checks.append("Файлов сформировано: %d" % len(files))

    passport = None
    if with_passport and files:
        try:
            from core import report_passport

            passport = report_passport.write_passport(
                os.path.join(root, "Паспорт_отчёта_Приложение_№_%d.docx" % number),
                number,
                item["title"],
                period,
                tables=tables,
                checks=checks,
                notes=notes,
                source_path=source_path,
                conn=conn,
            )
        except Exception as exc:  # noqa: BLE001
            notes.append("Паспорт отчёта не создан: %s" % exc)
            passport = None

    result = {
        "number": number,
        "title": item["title"],
        "period": period,
        "files": files,
        "passport": passport,
        "tables": tables,
        "checks": checks,
        "notes": notes,
    }
    if own_conn:
        conn.close()
    return result
