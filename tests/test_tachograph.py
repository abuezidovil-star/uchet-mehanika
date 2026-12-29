# -*- coding: utf-8 -*-
"""Тахограф: загрузка смен и недельный контроль режима труда/отдыха."""

import os
import tempfile
import unittest

from core import assistant, shifts, tachograph
from core import db as core_db


class TachographTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_tacho_test_")
        self.conn = core_db.init_db(os.path.join(self._tmp.name, "uchet.db"))
        self.conn.execute(
            "INSERT INTO master_drivers (name, name_key) VALUES (?, ?)",
            ("Иванов Иван Иванович", "ивановиваниванович"),
        )
        self.driver_id = self.conn.execute(
            "SELECT id FROM master_drivers"
        ).fetchone()["id"]
        self.conn.commit()

    def tearDown(self):
        self.conn.close()
        self._tmp.cleanup()

    def _csv(self, rows):
        path = os.path.join(self._tmp.name, "tacho.csv")
        with open(path, "w", encoding="utf-8-sig") as file:
            file.write(
                "Дата;Водитель;ПЛ №;Начало;Окончание;Вождение, ч;"
                "Отдых, ч;Недельный отдых, ч;Отчёт №;Примечание\n"
            )
            for row in rows:
                file.write(";".join(row) + "\n")
        return path

    def test_shift_fields_and_weekly_control(self):
        for date, driving in (
            ("2026-11-30", 30),
            ("2026-12-01", 27),
        ):
            shifts.save_shift(
                self.conn,
                {
                    "shift_date": date,
                    "driver_id": self.driver_id,
                    "waybill_no": "ПЛ-" + date[-2:],
                    "shift_start": "08:00",
                    "shift_end": "20:00",
                    "driving_hours": driving,
                    "rest_hours": 9,
                    "weekly_rest_hours": 40,
                    "report_no": "T-1",
                    "source": "тахограф",
                },
            )
        rows = shifts.list_shifts(self.conn)
        self.assertEqual(len(rows), 2)
        self.assertTrue(
            any("недельный отдых" in issue for issue in shifts.shift_issues(rows[0]))
        )
        week = shifts.weekly_summary(self.conn)[0]
        self.assertEqual(week["week"], "2026-W49")
        self.assertEqual(week["shifts"], 2)
        self.assertAlmostEqual(week["driving_hours"], 57)
        self.assertTrue(
            any("больше 56" in issue for issue in week["issues"])
        )
        self.assertTrue(
            any("недельный отдых" in issue for issue in week["issues"])
        )
        self.assertTrue(
            shifts.weekly_issues_map(self.conn)
        )

    def test_import_and_duplicates(self):
        path = self._csv(
            [
                [
                    "30.11.2026",
                    "Иванов И.И.",
                    "0413",
                    "08:00",
                    "17:30",
                    "8,5",
                    "9",
                    "42",
                    "T-100",
                    "Импорт",
                ],
                [
                    "30.11.2026",
                    "Иванов И.И.",
                    "0413",
                    "08:00",
                    "17:30",
                    "8,5",
                    "9",
                    "42",
                    "T-100",
                    "",
                ],
                [
                    "30.11.2026",
                    "Неизвестный В.В.",
                    "0414",
                    "08:00",
                    "17:30",
                    "8",
                    "9",
                    "42",
                    "T-101",
                    "",
                ],
            ]
        )
        result = tachograph.import_shifts(self.conn, path)
        self.assertEqual(result["imported"], 1)
        self.assertEqual(result["skipped"], 2)
        self.assertEqual(len(result["errors"]), 1)
        rows = shifts.list_shifts(self.conn)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["source"], "тахограф")
        self.assertEqual(rows[0]["report_no"], "T-100")
        self.assertEqual(rows[0]["driving_hours"], 8.5)
        self.assertEqual(rows[0]["weekly_rest_hours"], 42)
        info = assistant.collect(self.conn)
        self.assertEqual(info["shifts_total"], 1)
        template = os.path.join(self._tmp.name, "template.xlsx")
        tachograph.save_template(self.conn, template)
        self.assertTrue(os.path.isfile(template))


if __name__ == "__main__":
    unittest.main()
