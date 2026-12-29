# -*- coding: utf-8 -*-
"""Приём документов: архив вложений, журнал загрузок и свод."""

import os
import tempfile
import unittest
from unittest import mock

from core import db as core_db
from core import inbox

DECEMBER_DAILY = os.path.join(
    os.path.expanduser("~"), "Desktop", "0.НОВЫЙ ГСМ ежедневный.xlsx"
)


class InboxTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_inbox_test_")
        self.conn = core_db.init_db(os.path.join(self._tmp.name, "uchet.db"))
        self.source_dir = os.path.join(self._tmp.name, "source")
        os.makedirs(self.source_dir)

    def tearDown(self):
        self.conn.close()
        self._tmp.cleanup()

    def test_archive_attachment_and_summary(self):
        path = os.path.join(self.source_dir, "Акт проверки.pdf")
        with open(path, "wb") as file:
            file.write(b"%PDF-1.4 test")
        with mock.patch.object(
            inbox.core_paths, "data_dir", return_value=self._tmp.name
        ):
            detection = inbox.detect(self.conn, path)
            self.assertEqual(detection["kind"], "attachment")
            result = inbox.process(self.conn, path, "auto")
            self.assertEqual(result["status"], "archived")
            self.assertTrue(os.path.isfile(result["archived_to"]))
            self.assertEqual(len(inbox.recent_imports(self.conn)), 1)
            counts = inbox.summary_counts(self.conn)
            self.assertTrue(counts)
            target = os.path.join(self._tmp.name, "summary.xlsx")
            inbox.export_summary(self.conn, target)
            self.assertGreater(os.path.getsize(target), 3000)

    def test_unknown_extension_is_not_imported(self):
        path = os.path.join(self.source_dir, "archive.zip")
        with open(path, "wb") as file:
            file.write(b"PK")
        with mock.patch.object(
            inbox.core_paths, "data_dir", return_value=self._tmp.name
        ):
            detection = inbox.detect(self.conn, path)
            self.assertEqual(detection["kind"], "unknown")
            result = inbox.process(self.conn, path, "auto")
            self.assertEqual(result["status"], "unrecognized")
            self.assertEqual(len(inbox.recent_imports(self.conn)), 1)

    @unittest.skipUnless(
        os.environ.get("UCHET_SLOW_TESTS") == "1"
        and os.path.isfile(DECEMBER_DAILY),
        "медленный тест ежедневника: нужен файл и UCHET_SLOW_TESTS=1",
    )
    def test_daily_import_lands_in_daily_entries(self):
        result = inbox.process(self.conn, DECEMBER_DAILY, "daily")
        self.assertEqual(result["status"], "ok")
        self.assertGreater(result["expected"], 0)
        self.assertEqual(result["verified"], result["expected"])
        self.assertEqual(result["mismatches"], 0)
        self.assertGreater(result["inserted"], 0)
        count = self.conn.execute(
            "SELECT COUNT(*) AS n FROM daily_entries"
        ).fetchone()["n"]
        self.assertGreater(count, 0)


if __name__ == "__main__":
    unittest.main()
