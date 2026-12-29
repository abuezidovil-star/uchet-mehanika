# -*- coding: utf-8 -*-
"""Тесты «Паспорта отчёта»: DOCX по временной базе, личная БД не затрагивается."""

import datetime
import hashlib
import os
import tempfile
import unittest

from docx import Document

from core import backup
from core import db as core_db
from core import paths as core_paths
from core import report_passport
from core.report_passport import PassportError, passport_path, write_passport


_PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_PERSONAL_DB = os.path.join(_PROJECT_ROOT, "data", "uchet.db")


def _sha256(path):
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _fingerprint(path):
    stat = os.stat(path)
    return (stat.st_size, stat.st_mtime_ns, _sha256(path))


def _all_text(document):
    """Весь видимый текст: абзацы, таблицы, колонтитулы."""
    parts = []
    for paragraph in document.paragraphs:
        parts.append(paragraph.text)
    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                parts.append(cell.text)
    for section in document.sections:
        for paragraph in section.header.paragraphs:
            parts.append(paragraph.text)
        for paragraph in section.footer.paragraphs:
            parts.append(paragraph.text)
    return "\n".join(parts)


def _find_table(document, headers):
    """Таблица с точным набором заголовков (первая строка)."""
    expected = list(headers)
    for table in document.tables:
        if not table.rows:
            continue
        head = [cell.text.strip() for cell in table.rows[0].cells]
        if head == expected:
            return table
    return None


def _table_rows(table):
    """Строки таблицы без шапки."""
    return [
        [cell.text.strip() for cell in row.cells] for row in table.rows[1:]
    ]


def _kv_value(document, label):
    """Значение из таблицы «показатель — значение» (2 колонки)."""
    for table in document.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells]
            if len(cells) == 2 and cells[0] == label:
                return cells[1]
    return None


class ReportPassportTest(unittest.TestCase):
    """Паспорт формируется по временной базе; личная база не открывается."""

    def setUp(self):
        self._old_root = os.environ.get("UCHET_ROOT")
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_passport_test_")
        self.tmp = self._tmp.name
        os.environ["UCHET_ROOT"] = self.tmp
        core_paths.set_project_root(self.tmp)
        core_paths.ensure_dirs()
        self.conn = core_db.init_db()
        self.db_path = core_db.db_path()
        self.addCleanup(self._cleanup)

    def _cleanup(self):
        conn = getattr(self, "conn", None)
        if conn is not None:
            try:
                conn.close()
            except Exception:  # noqa: BLE001
                pass
        core_db.close_shared()
        core_paths.set_project_root(None)
        if self._old_root is None:
            os.environ.pop("UCHET_ROOT", None)
        else:
            os.environ["UCHET_ROOT"] = self._old_root
        try:
            self._tmp.cleanup()
        except OSError:
            # WAL-файлы могут ещё держаться обработчиком; каталог временный.
            pass

    # ------------------------------------------------------------------
    # Наполнение временной базы
    # ------------------------------------------------------------------

    def _insert_import(
        self,
        created_at,
        filename,
        kind="daily",
        section="Ежедневник ГСМ",
        rows_ok=1,
        rows_skipped=0,
    ):
        self.conn.execute(
            "INSERT INTO app_imports (created_at, filename, sha256, size_bytes, "
            "kind, section, rows_ok, rows_skipped, warnings, user) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                created_at,
                filename,
                hashlib.sha256(filename.encode("utf-8")).hexdigest(),
                1024,
                kind,
                section,
                int(rows_ok),
                int(rows_skipped),
                "",
                "ivanov",
            ),
        )

    def _insert_action(
        self,
        created_at,
        action,
        target="",
        detail="",
        section="",
        user="ivanov",
    ):
        self.conn.execute(
            "INSERT INTO app_actions (created_at, user, role, section, action, "
            "target, detail, ok) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
            (
                created_at,
                user,
                "механик",
                section,
                action,
                target,
                detail,
                1,
            ),
        )

    def _insert_gsm(
        self,
        filename="Ежедневник ГСМ — ноябрь 2026",
        period="2026-11",
        uploaded_at="2026-12-24T11:11:03",
        kind="daily",
        waybills=137,
        departures=137,
    ):
        upload_id = "daily-%s" % period
        self.conn.execute(
            "INSERT INTO gsm_uploads (id, filename, sha256, period, uploaded_at, "
            "kind, waybill_count, departure_count, warnings) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                upload_id,
                filename,
                hashlib.sha256(
                    (upload_id + "|" + filename).encode("utf-8")
                ).hexdigest(),
                period,
                uploaded_at,
                kind,
                int(waybills),
                int(departures),
                "[]",
            ),
        )

    def _insert_vehicle(self, plate, plate_key):
        self.conn.execute(
            "INSERT INTO master_vehicles (plate, plate_key, brand_model) "
            "VALUES (?, ?, ?)",
            (plate, plate_key, "Lada"),
        )

    def _make_inbox_file(self, relative_name, size=2048, moment=None):
        path = os.path.join(
            self.tmp, "data", "inbox", "processed", relative_name
        )
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "wb") as handle:
            handle.write(b"x" * int(size))
        stamp = (moment or datetime.datetime(2026, 11, 5, 9, 0)).timestamp()
        os.utime(path, (stamp, stamp))
        return path

    def _seed_common(self):
        core_db.set_state(self.conn, "report_user", "Иванов Иван Иванович")
        self._insert_import(
            "2026-11-05 09:15:00",
            "Ежедневник_ГСМ_ноябрь.xlsx",
            kind="daily",
            section="Ежедневник ГСМ",
            rows_ok=137,
            rows_skipped=2,
        )
        self._insert_import(
            "2026-11-06 10:30:00",
            "Заказ-наряды_ноябрь.xlsx",
            kind="repair_book",
            section="ТО и ремонты",
            rows_ok=12,
        )
        self._insert_gsm()
        self._insert_action(
            "2026-11-05 09:20:00",
            "загрузка ежедневника",
            target="Ежедневник_ГСМ_ноябрь.xlsx",
            detail="принято 137 строк",
            section="ГСМ",
        )
        self._insert_action(
            "2026-11-05 09:25:00",
            "формирование отчёта",
            target="ноябрь 2026",
            detail="отчёт сформирован",
            section="Приложение № 16",
        )
        self._insert_vehicle("А001АА 21", "a001aa21")
        self._insert_vehicle("А002АА 21", "a002aa21")
        self._make_inbox_file(
            os.path.join("2026-11-05", "090000_Ежедневник_ГСМ_ноябрь.xlsx")
        )
        self.conn.commit()

    def _write(self, out_path, **overrides):
        params = {
            "appendix_no": 16,
            "title": "Ежедневный отчёт о техническом состоянии транспортных средств",
            "period": "ноябрь 2026",
            "generated_at": datetime.datetime(2026, 12, 29, 19, 40),
        }
        params.update(overrides)
        return write_passport(out_path, **params)

    # ------------------------------------------------------------------
    # Тесты
    # ------------------------------------------------------------------

    def test_xlsx_report_gets_passport_with_sources_checks_and_layout(self):
        self._seed_common()
        self.conn.close()
        before_hash = _sha256(self.db_path)
        out_path = os.path.join(
            self.tmp, "results", "Приложение № 16 ноябрь 2026.xlsx"
        )
        result = write_passport(
            out_path,
            16,
            "Ежедневный отчёт о техническом состоянии транспортных средств",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables=[
                ("master_vehicles", 2),
                ("app_imports", 2),
                ("gsm_uploads", 1),
            ],
            files=[
                {
                    "filename": "Ежедневник_ГСМ_ноябрь.xlsx",
                    "kind": "daily",
                    "section": "Ежедневник ГСМ",
                    "rows_ok": 137,
                    "created_at": "2026-11-05 09:15:00",
                    "source": "app_imports",
                }
            ],
            checks=[
                "Сверено с Приложением № 16 за ноябрь 2026.",
                "Расхождений с ежедневником нет.",
            ],
            notes=[
                "Данные взяты из ежедневника ГСМ.",
                "Отчёт сформирован 29.12.2026.",
            ],
            source_path=self.db_path,
        )
        expected = os.path.join(
            self.tmp,
            "results",
            "Приложение № 16 ноябрь 2026_Паспорт.docx",
        )
        self.assertEqual(os.path.normcase(result), os.path.normcase(expected))
        self.assertTrue(os.path.isfile(result))
        self.assertTrue(result.endswith("_Паспорт.docx"))
        # Чтение паспорта не меняет файл базы (открывается только на чтение).
        self.assertEqual(before_hash, _sha256(self.db_path))

        document = Document(result)
        text = _all_text(document)

        # Заголовок, колонтитул, подпись внизу.
        self.assertEqual(document.paragraphs[0].text, "Паспорт отчёта")
        self.assertEqual(
            document.sections[0].header.paragraphs[0].text,
            "Учёт механика · Паспорт отчёта",
        )
        self.assertEqual(
            document.paragraphs[-1].text,
            "Паспорт сформирован автоматически программой «Учёт механика» "
            "29.12.2026 19:40",
        )

        # 1. Отчёт.
        self.assertIn("№ 16", text)
        self.assertIn(
            "Ежедневный отчёт о техническом состоянии транспортных средств",
            text,
        )
        self.assertEqual(
            _kv_value(document, "Приложение"),
            "№ 16 — Ежедневный отчёт о техническом состоянии "
            "транспортных средств",
        )
        self.assertEqual(_kv_value(document, "Период"), "ноябрь 2026")
        self.assertEqual(
            _kv_value(document, "Дата и время формирования"),
            "29.12.2026 19:40",
        )
        self.assertEqual(
            _kv_value(document, "Сформировал"), "Иванов Иван Иванович"
        )

        # 2. База данных.
        self.assertEqual(
            os.path.normcase(_kv_value(document, "Путь к базе данных")),
            os.path.normcase(self.db_path),
        )
        self.assertRegex(
            _kv_value(document, "Размер файла"), r"^\d+,\d{2} МБ$"
        )
        self.assertRegex(
            _kv_value(document, "Дата изменения"),
            r"^\d{2}\.\d{2}\.\d{4} \d{2}:\d{2}$",
        )
        self.assertEqual(
            _kv_value(document, "Папка резервных копий"),
            os.path.join(self.tmp, "backup"),
        )
        self.assertEqual(
            _kv_value(document, "Резервное копирование"), "не настроено"
        )

        # 3. Использованные данные.
        used_table = _find_table(document, ["Таблица", "Строк"])
        self.assertIsNotNone(used_table)
        self.assertEqual(
            _table_rows(used_table),
            [
                ["master_vehicles", "2"],
                ["app_imports", "2"],
                ["gsm_uploads", "1"],
            ],
        )

        # 4.1. Файлы, переданные явно.
        files_table = _find_table(
            document,
            ["Файл", "Вид / раздел", "Строк", "Загружен", "Источник"],
        )
        self.assertIsNotNone(files_table)
        self.assertEqual(
            _table_rows(files_table),
            [
                [
                    "Ежедневник_ГСМ_ноябрь.xlsx",
                    "daily — Ежедневник ГСМ",
                    "137",
                    "05.11.2026 09:15",
                    "app_imports",
                ]
            ],
        )
        self.assertIn("Список передан при формировании отчёта.", text)

        # 4.2. app_imports: последние 50, свежие первыми.
        imports_table = _find_table(
            document, ["Файл", "Вид", "Раздел", "Строк", "Загружен"]
        )
        self.assertIsNotNone(imports_table)
        self.assertEqual(
            _table_rows(imports_table),
            [
                [
                    "Заказ-наряды_ноябрь.xlsx",
                    "repair_book — Заказ-наряды (книга по авто)",
                    "ТО и ремонты",
                    "12",
                    "06.11.2026 10:30",
                ],
                [
                    "Ежедневник_ГСМ_ноябрь.xlsx",
                    "daily — Ежедневник ГСМ",
                    "Ежедневник ГСМ",
                    "137",
                    "05.11.2026 09:15",
                ],
            ],
        )

        # 4.3. gsm_uploads.
        gsm_table = _find_table(
            document, ["Файл", "Период", "Вид", "ПЛ / выезды", "Загружен"]
        )
        self.assertIsNotNone(gsm_table)
        self.assertEqual(
            _table_rows(gsm_table),
            [
                [
                    "Ежедневник ГСМ — ноябрь 2026",
                    "2026-11",
                    "daily — Ежедневник ГСМ",
                    "137 / 137",
                    "24.12.2026 11:11",
                ]
            ],
        )

        # 4.4. app_actions: последние 20, свежие первыми.
        actions_table = _find_table(
            document,
            [
                "Дата и время",
                "Пользователь",
                "Действие",
                "Раздел",
                "Объект",
                "Подробности",
            ],
        )
        self.assertIsNotNone(actions_table)
        self.assertEqual(
            _table_rows(actions_table),
            [
                [
                    "05.11.2026 09:25",
                    "ivanov",
                    "формирование отчёта",
                    "Приложение № 16",
                    "ноябрь 2026",
                    "отчёт сформирован",
                ],
                [
                    "05.11.2026 09:20",
                    "ivanov",
                    "загрузка ежедневника",
                    "ГСМ",
                    "Ежедневник_ГСМ_ноябрь.xlsx",
                    "принято 137 строк",
                ],
            ],
        )

        # 4.5. Входящие файлы.
        inbox_table = _find_table(document, ["Файл", "Размер", "Изменён"])
        self.assertIsNotNone(inbox_table)
        self.assertEqual(
            _table_rows(inbox_table),
            [
                [
                    os.path.join(
                        "data",
                        "inbox",
                        "processed",
                        "2026-11-05",
                        "090000_Ежедневник_ГСМ_ноябрь.xlsx",
                    ),
                    "2,0 КБ",
                    "05.11.2026 09:00",
                ]
            ],
        )

        # 5. Проверки.
        self.assertIn("Сверено с Приложением № 16 за ноябрь 2026.", text)
        self.assertIn("Расхождений с ежедневником нет.", text)
        self.assertIn(
            "Целостность базы данных: проверка пройдена "
            "(PRAGMA quick_check = ok).",
            text,
        )
        self.assertIn(
            "Таблица «master_vehicles»: 2 строки — совпадает с данными отчёта.",
            text,
        )
        self.assertIn(
            "Таблица «app_imports»: 2 строки — совпадает с данными отчёта.",
            text,
        )
        self.assertIn(
            "Таблица «gsm_uploads»: 1 строка — совпадает с данными отчёта.",
            text,
        )
        self.assertIn(
            "Проверка использованных таблиц: всего 3, совпало 3, "
            "расхождений 0, не сверено 0.",
            text,
        )
        self.assertIn("Расхождений не обнаружено.", text)
        self.assertNotIn("ВНИМАНИЕ", text)

        # 6. Примечания.
        self.assertIn("Данные взяты из ежедневника ГСМ.", text)
        self.assertIn("Отчёт сформирован 29.12.2026.", text)

        # Оформление: A4, поля 1,5–2 см, Segoe UI, брендовый цвет, сетка таблиц.
        section = document.sections[0]
        self.assertAlmostEqual(section.page_width.cm, 21.0, places=1)
        self.assertAlmostEqual(section.page_height.cm, 29.7, places=1)
        for margin in (
            section.left_margin,
            section.right_margin,
            section.top_margin,
            section.bottom_margin,
        ):
            self.assertGreaterEqual(margin.cm, 1.5)
            self.assertLessEqual(margin.cm, 2.0)
        self.assertEqual(document.styles["Normal"].font.name, "Segoe UI")
        self.assertAlmostEqual(
            document.styles["Normal"].font.size.pt, 10.5, places=1
        )
        self.assertEqual(
            str(document.styles["Heading 1"].font.color.rgb), "1B5E45"
        )
        self.assertEqual(
            str(document.styles["Heading 1"].font.name), "Segoe UI"
        )
        body_xml = document.element.xml
        self.assertIn('w:fill="1B5E45"', body_xml)  # заливка шапок таблиц
        self.assertIn("w:tblHeader", body_xml)  # повтор шапки на страницах
        self.assertIn("w:tblBorders", body_xml)  # границы таблиц

    def test_docx_path_conn_and_files_fallback_from_db(self):
        self._seed_common()
        self.conn.commit()
        out = os.path.join(self.tmp, "out", "Паспорт.docx")
        before_changes = self.conn.total_changes
        result = write_passport(
            out,
            "№ 16",
            "Ежедневный отчёт о техническом состоянии транспортных средств",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables={"app_imports": 2, "gsm_uploads": 1},
            notes="Первое примечание.\nВторое примечание.",
            checks="Проверка выполнена вручную.",
            conn=self.conn,
        )
        self.assertEqual(os.path.normcase(result), os.path.normcase(out))
        self.assertTrue(os.path.isfile(out))
        self.assertFalse(result.endswith("_Паспорт.docx"))
        # Переданное соединение не закрыто и не изменено чтением паспорта.
        self.assertEqual(self.conn.total_changes, before_changes)
        self.assertEqual(
            self.conn.execute("SELECT COUNT(*) FROM app_imports").fetchone()[0],
            2,
        )
        document = Document(result)
        text = _all_text(document)

        self.assertNotIn("№ №", text)
        self.assertIn(
            "№ 16 — Ежедневный отчёт о техническом состоянии "
            "транспортных средств",
            text,
        )
        # Путь к базе взят из соединения (PRAGMA database_list).
        self.assertEqual(
            os.path.normcase(_kv_value(document, "Путь к базе данных")),
            os.path.normcase(self.db_path),
        )

        # files=None → список файлов собран из app_imports и gsm_uploads.
        files_table = _find_table(
            document,
            ["Файл", "Вид / раздел", "Строк", "Загружен", "Источник"],
        )
        self.assertIsNotNone(files_table)
        rows = _table_rows(files_table)
        self.assertEqual(
            {row[4] for row in rows}, {"app_imports", "gsm_uploads"}
        )
        self.assertIn(
            [
                "Ежедневник ГСМ — ноябрь 2026",
                "daily — Ежедневник ГСМ · период 2026-11",
                "137",
                "24.12.2026 11:11",
                "gsm_uploads",
            ],
            rows,
        )
        self.assertIn(
            [
                "Ежедневник_ГСМ_ноябрь.xlsx",
                "daily — Ежедневник ГСМ",
                "137",
                "05.11.2026 09:15",
                "app_imports",
            ],
            rows,
        )
        self.assertIn(
            "Список составлен по журналам загрузок базы "
            "(app_imports, gsm_uploads).",
            text,
        )

        # tables словарём.
        used_table = _find_table(document, ["Таблица", "Строк"])
        self.assertEqual(
            _table_rows(used_table),
            [["app_imports", "2"], ["gsm_uploads", "1"]],
        )
        self.assertIn(
            "Таблица «app_imports»: 2 строки — совпадает с данными отчёта.",
            text,
        )
        self.assertIn(
            "Таблица «gsm_uploads»: 1 строка — совпадает с данными отчёта.",
            text,
        )

        # Ивановые notes и checks разбиты на пункты.
        self.assertIn("Первое примечание.", text)
        self.assertIn("Второе примечание.", text)
        self.assertIn("Проверка выполнена вручную.", text)
        self.assertTrue(
            self.conn.execute("SELECT 1").fetchone()
        )

    def test_default_source_path_uses_project_database(self):
        self._seed_common()
        self.conn.close()
        out = os.path.join(self.tmp, "default.xlsx")
        result = write_passport(
            out,
            16,
            "Ежедневный отчёт о техническом состоянии транспортных средств",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables=[("app_imports", 2)],
        )
        self.assertTrue(os.path.isfile(result))
        document = Document(result)
        text = _all_text(document)
        self.assertEqual(
            os.path.normcase(_kv_value(document, "Путь к базе данных")),
            os.path.normcase(self.db_path),
        )
        self.assertIn("Ежедневник_ГСМ_ноябрь.xlsx", text)
        self.assertIn(
            "Таблица «app_imports»: 2 строки — совпадает с данными отчёта.",
            text,
        )

    def test_empty_database_without_tables_checks_and_notes(self):
        out = os.path.join(self.tmp, "report.xlsx")
        result = write_passport(
            out,
            9,
            "Отчёт по ГСМ",
            "октябрь 2026",
            generated_at=datetime.datetime(2026, 11, 10, 8, 5),
            conn=self.conn,
        )
        expected = os.path.join(self.tmp, "report_Паспорт.docx")
        self.assertEqual(os.path.normcase(result), os.path.normcase(expected))
        document = Document(result)
        text = _all_text(document)

        self.assertIn("Паспорт отчёта", text)
        self.assertIn("№ 9", text)
        self.assertIn("октябрь 2026", text)
        self.assertIn("10.11.2026 08:05", text)
        self.assertIsNone(_kv_value(document, "Сформировал"))
        self.assertNotIn("Сформировал", text)
        self.assertEqual(
            _kv_value(document, "Приложение"), "№ 9 — Отчёт по ГСМ"
        )

        # tables не передан — прочерк и пояснение.
        self.assertIn("Список использованных таблиц не передан", text)
        used_table = _find_table(document, ["Таблица", "Строк"])
        self.assertEqual(_table_rows(used_table), [["—", "—"]])
        self.assertIn(
            "Количество записей в использованных таблицах: список таблиц "
            "не передан — сверка не выполнялась.",
            text,
        )
        self.assertIn("Проверки при формировании отчёта не переданы.", text)
        self.assertIn(
            "Целостность базы данных: проверка пройдена "
            "(PRAGMA quick_check = ok).",
            text,
        )
        self.assertIn("Примечаний нет.", text)

        # Пустые журналы и отсутствующая папка входящих.
        self.assertIn("В базе нет записей о загруженных файлах.", text)
        self.assertIn("Записей о загрузках нет.", text)
        self.assertIn("Записей о загрузках ГСМ нет.", text)
        self.assertIn("Действий в журнале нет.", text)
        self.assertIn(
            "Папка обработанных входящих файлов не найдена", text
        )

        final = document.paragraphs[-1].text
        self.assertTrue(
            final.startswith(
                "Паспорт сформирован автоматически программой «Учёт механика»"
            )
        )
        self.assertIn("10.11.2026 08:05", final)

    def test_table_mismatch_missing_and_non_numeric_are_reported(self):
        self._seed_common()
        self.conn.commit()
        out = os.path.join(self.tmp, "mismatch.xlsx")
        result = write_passport(
            out,
            16,
            "Ежедневный отчёт",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables=[
                ("app_imports", 999),
                ("master_vehicles", 2),
                "gsm_uploads",
                ("нет_такой_таблицы", 5),
                ("app_imports", "примерно 2"),
            ],
            conn=self.conn,
        )
        document = Document(result)
        text = _all_text(document)
        used_table = _find_table(document, ["Таблица", "Строк"])
        self.assertEqual(
            _table_rows(used_table),
            [
                ["app_imports", "999"],
                ["master_vehicles", "2"],
                ["gsm_uploads", "1"],
                ["нет_такой_таблицы", "5"],
                ["app_imports", "примерно 2"],
            ],
        )
        self.assertIn(
            "Таблица «app_imports»: в отчёте 999 строк, в базе 2 строки — "
            "РАСХОЖДЕНИЕ.",
            text,
        )
        self.assertIn(
            "Таблица «master_vehicles»: 2 строки — совпадает с данными отчёта.",
            text,
        )
        self.assertIn(
            "Таблица «gsm_uploads»: в базе 1 строка (в отчёте количество "
            "не указано).",
            text,
        )
        self.assertIn(
            "Таблица «нет_такой_таблицы»: в базе не найдена — проверить "
            "количество строк не удалось.",
            text,
        )
        self.assertIn(
            "Таблица «app_imports»: в отчёте указано «примерно 2», в базе "
            "2 строки — сравнить нельзя.",
            text,
        )
        self.assertIn(
            "Проверка использованных таблиц: всего 5, совпало 1, "
            "расхождений 1, не сверено 3.",
            text,
        )
        self.assertIn(
            "ВНИМАНИЕ: обнаружены расхождения или непроверенные таблицы",
            text,
        )
        self.assertNotIn("Расхождений не обнаружено.", text)

    def test_backup_folder_and_last_copies(self):
        self._seed_common()
        external = os.path.join(self.tmp, "Резервные копии")
        backup.save_config(
            self.conn,
            external,
            interval_minutes=30,
            daily_time="00:00",
            auto_enabled=True,
            daily_enabled=True,
        )
        auto_path = os.path.join(external, "auto", "uchet_auto.db")
        daily_path = os.path.join(external, "daily", "uchet_daily.db")
        for path, content in ((auto_path, b"auto"), (daily_path, b"daily")):
            with open(path, "wb") as handle:
                handle.write(content)
        auto_stamp = datetime.datetime(2026, 12, 29, 12, 0).timestamp()
        daily_stamp = datetime.datetime(2026, 12, 29, 0, 5).timestamp()
        os.utime(auto_path, (auto_stamp, auto_stamp))
        os.utime(daily_path, (daily_stamp, daily_stamp))

        out = os.path.join(self.tmp, "backup.xlsx")
        result = write_passport(
            out,
            16,
            "Ежедневный отчёт",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables=[("app_imports", 2)],
            conn=self.conn,
            source_path=self.db_path,
        )
        document = Document(result)
        text = _all_text(document)
        self.assertEqual(
            _kv_value(document, "Папка резервных копий"), external
        )
        self.assertEqual(
            _kv_value(document, "Последняя авто-копия"),
            "29.12.2026 12:00",
        )
        self.assertEqual(
            _kv_value(document, "Последняя дневная копия"),
            "29.12.2026 00:05",
        )
        self.assertNotIn("Резервное копирование", text)

    def test_paths_arguments_and_string_generated_at(self):
        report = os.path.join(self.tmp, "Отчёт за ноябрь.xlsx")
        result = write_passport(
            report, 9, "Отчёт по ГСМ", "ноябрь 2026", conn=self.conn
        )
        expected = os.path.join(self.tmp, "Отчёт за ноябрь_Паспорт.docx")
        self.assertEqual(os.path.normcase(result), os.path.normcase(expected))
        self.assertTrue(os.path.isfile(result))

        # Без расширения.
        bare = os.path.join(self.tmp, "report")
        result = write_passport(
            bare, 9, "Отчёт по ГСМ", "ноябрь 2026", conn=self.conn
        )
        self.assertTrue(result.endswith("report_Паспорт.docx"))
        self.assertTrue(os.path.isfile(result))

        # .DOCX в верхнем регистре — используется как есть.
        upper = os.path.join(self.tmp, "UPPER.DOCX")
        result = write_passport(
            upper, 9, "Отчёт по ГСМ", "ноябрь 2026", conn=self.conn
        )
        self.assertEqual(os.path.normcase(result), os.path.normcase(upper))
        self.assertTrue(os.path.isfile(upper))
        self.assertFalse(
            os.path.exists(os.path.join(self.tmp, "UPPER_Паспорт.docx"))
        )

        self.assertEqual(passport_path(report), expected)
        self.assertEqual(passport_path(upper), upper)

        # Номер приложения строкой «Приложение № 16» не удваивается.
        numbered = os.path.join(self.tmp, "numbered.xlsx")
        result = write_passport(
            numbered,
            "Приложение № 16",
            "Отчёт по ГСМ",
            "ноябрь 2026",
            generated_at="29.12.2026 19:40",
            conn=self.conn,
        )
        text = _all_text(Document(result))
        self.assertIn("№ 16 — Отчёт по ГСМ", text)
        self.assertNotIn("№ №", text)
        self.assertIn("29.12.2026 19:40", text)

        # Неверные аргументы.
        with self.assertRaises(PassportError):
            passport_path(None)
        with self.assertRaises(PassportError):
            passport_path("   ")
        with self.assertRaises(PassportError):
            passport_path(self.tmp)
        target = os.path.join(self.tmp, "errors.xlsx")
        with self.assertRaises(PassportError):
            write_passport(
                target, None, "Отчёт по ГСМ", "ноябрь 2026", conn=self.conn
            )
        with self.assertRaises(PassportError):
            write_passport(
                target, 9, "", "ноябрь 2026", conn=self.conn
            )
        with self.assertRaises(PassportError):
            write_passport(
                target, 9, "Отчёт по ГСМ", "", conn=self.conn
            )
        with self.assertRaises(PassportError):
            write_passport(
                target,
                9,
                "Отчёт по ГСМ",
                "ноябрь 2026",
                generated_at="не дата",
                conn=self.conn,
            )
        with self.assertRaises(PassportError):
            write_passport(
                target,
                9,
                "Отчёт по ГСМ",
                "ноябрь 2026",
                tables=42,
                conn=self.conn,
            )
        with self.assertRaises(PassportError):
            write_passport(
                target,
                9,
                "Отчёт по ГСМ",
                "ноябрь 2026",
                files=42,
                conn=self.conn,
            )
        self.assertFalse(os.path.exists(target))

    def test_missing_and_corrupt_database_are_reported_gracefully(self):
        missing = os.path.join(self.tmp, "нет_базы.db")
        out = os.path.join(self.tmp, "missing.xlsx")
        result = write_passport(
            out,
            9,
            "Отчёт по ГСМ",
            "октябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables=[("gsm_waybills", 5)],
            source_path=missing,
        )
        self.assertTrue(os.path.isfile(result))
        document = Document(result)
        text = _all_text(document)
        self.assertEqual(
            _kv_value(document, "Состояние"), "файл базы данных не найден"
        )
        self.assertEqual(_kv_value(document, "Размер файла"), "—")
        self.assertEqual(_kv_value(document, "Дата изменения"), "—")
        self.assertEqual(
            os.path.normcase(_kv_value(document, "Путь к базе данных")),
            os.path.normcase(missing),
        )
        self.assertIn(
            "Целостность базы данных: проверка не выполнена — "
            "файл базы данных не найден.",
            text,
        )
        self.assertIn(
            "Количество записей в использованных таблицах: проверить "
            "невозможно — база данных недоступна.",
            text,
        )
        self.assertIn(
            "Сведения о загруженных файлах недоступны: "
            "база данных недоступна.",
            text,
        )
        self.assertIn(
            "Данные о загрузках недоступны: база данных недоступна.", text
        )
        self.assertIn(
            "Данные о загрузках ГСМ недоступны: база данных недоступна.",
            text,
        )
        self.assertIn(
            "Журнал действий недоступен: база данных недоступна.", text
        )
        self.assertIn("Паспорт сформирован автоматически", text)

        bad = os.path.join(self.tmp, "битая.db")
        with open(bad, "wb") as handle:
            handle.write(b"this is not a database")
        out2 = os.path.join(self.tmp, "corrupt.xlsx")
        result2 = write_passport(
            out2,
            9,
            "Отчёт по ГСМ",
            "октябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            source_path=bad,
        )
        self.assertTrue(os.path.isfile(result2))
        document2 = Document(result2)
        text2 = _all_text(document2)
        state = _kv_value(document2, "Состояние")
        self.assertTrue(
            state.startswith("не удалось открыть базу данных:"), state
        )
        self.assertIn(
            "Целостность базы данных: проверка не выполнена", text2
        )
        self.assertIn(
            "Количество записей в использованных таблицах: список таблиц "
            "не передан — сверка не выполнялась.",
            text2,
        )

    def test_imports_and_actions_are_limited(self):
        for index in range(55):
            self._insert_import(
                "2026-11-01 10:%02d:00" % index,
                "файл_%02d.xlsx" % index,
                kind="daily",
                section="Ежедневник ГСМ",
                rows_ok=index,
            )
        for index in range(25):
            self._insert_action(
                "2026-11-02 11:%02d:00" % index,
                "действие_%02d" % index,
                target="объект_%02d" % index,
                detail="подробности_%02d" % index,
                section="Раздел",
            )
        self.conn.commit()
        out = os.path.join(self.tmp, "limits.xlsx")
        result = write_passport(
            out,
            9,
            "Отчёт по ГСМ",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            conn=self.conn,
        )
        document = Document(result)
        text = _all_text(document)

        imports_table = _find_table(
            document, ["Файл", "Вид", "Раздел", "Строк", "Загружен"]
        )
        import_rows = _table_rows(imports_table)
        self.assertEqual(len(import_rows), 50)
        self.assertEqual(import_rows[0][0], "файл_54.xlsx")
        self.assertEqual(import_rows[-1][0], "файл_05.xlsx")
        self.assertNotIn(
            "файл_04.xlsx", [row[0] for row in import_rows]
        )

        actions_table = _find_table(
            document,
            [
                "Дата и время",
                "Пользователь",
                "Действие",
                "Раздел",
                "Объект",
                "Подробности",
            ],
        )
        action_rows = _table_rows(actions_table)
        self.assertEqual(len(action_rows), 20)
        self.assertEqual(action_rows[0][2], "действие_24")
        self.assertEqual(action_rows[-1][2], "действие_05")

        files_table = _find_table(
            document,
            ["Файл", "Вид / раздел", "Строк", "Загружен", "Источник"],
        )
        self.assertEqual(len(_table_rows(files_table)), 50)
        self.assertIn(
            "Список составлен по журналам загрузок базы "
            "(app_imports, gsm_uploads).",
            text,
        )

    def test_personal_database_file_is_not_modified(self):
        if not os.path.isfile(_PERSONAL_DB):
            self.skipTest("личная база данных не найдена")
        before = _fingerprint(_PERSONAL_DB)
        self._seed_common()
        self.conn.commit()
        out = os.path.join(self.tmp, "personal_check.xlsx")
        result = write_passport(
            out,
            16,
            "Ежедневный отчёт",
            "ноябрь 2026",
            generated_at=datetime.datetime(2026, 12, 29, 19, 40),
            tables=[("app_imports", 2)],
            conn=self.conn,
        )
        self.assertTrue(os.path.isfile(result))
        after = _fingerprint(_PERSONAL_DB)
        self.assertEqual(before, after)
        # Паспорт работал с временной базой, а не с личной.
        self.assertEqual(
            os.path.normcase(core_db.db_path()),
            os.path.normcase(self.db_path),
        )
        self.assertEqual(report_passport.PROGRAM_NAME, "Учёт механика")


if __name__ == "__main__":
    unittest.main()
