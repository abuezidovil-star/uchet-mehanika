# -*- coding: utf-8 -*-
"""Проверки ГЛОНАСС: показания, оборудование, импорт, API и сравнение."""

import json
import os
import tempfile
import unittest
from unittest import mock

from core import assistant, control_export, glonass, waybills
from core import db as core_db


class GlonassTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_glonass_test_")
        self.conn = core_db.init_db(os.path.join(self._tmp.name, "uchet.db"))
        self.conn.execute(
            "INSERT INTO master_vehicles "
            "(plate, plate_key, brand_model, odometer_current) "
            "VALUES (?, ?, ?, ?)",
            ("А 111 АА 26", "а111аа26", "ГАЗель", 1000),
        )
        self.vehicle_id = self.conn.execute(
            "SELECT id FROM master_vehicles"
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO daily_months (year, month) VALUES (2026, 11)"
        )
        month_id = self.conn.execute(
            "SELECT id FROM daily_months"
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO daily_entries "
            "(month_id, vehicle_id, date, waybill_no, odometer_start, "
            " odometer_end, mileage, actual_consumption, has_data) "
            "VALUES (?, ?, '2026-11-30', '0413', 1000, 1100, 100, 10, 1)",
            (month_id, self.vehicle_id),
        )
        self.conn.commit()

    def tearDown(self):
        self.conn.close()
        self._tmp.cleanup()

    def test_reading_device_and_comparison(self):
        glonass.save_device(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "provider": "Wialon",
                "device_id": "123456",
                "imei": "123456789012345",
                "active": True,
            },
        )
        self.assertEqual(len(glonass.list_devices(self.conn)), 1)
        glonass.save_reading(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "reading_date": "2026-11-30",
                "odometer_km": 1050,
                "fuel_l": 14,
                "source": "ручной",
            },
        )
        reading = glonass.for_waybill(
            self.conn, self.vehicle_id, "2026-11-30"
        )
        self.assertIsNotNone(reading)
        self.assertTrue(reading["issues"])
        self.assertEqual(reading["odo_diff"], -50)
        self.assertEqual(reading["fuel_diff"], 4)
        self.assertTrue(
            self.conn.execute(
                "SELECT has_glonass FROM master_vehicles WHERE id = ?",
                (self.vehicle_id,),
            ).fetchone()["has_glonass"]
        )
        status = glonass.connection_status(self.conn)
        self.assertEqual(status["devices"], 1)
        self.assertEqual(status["readings"], 1)
        self.assertEqual(status["issues"], 1)
        info = assistant.collect(self.conn)
        self.assertEqual(info["glonass_readings"], 1)
        self.assertEqual(info["glonass_issues"], 1)
        rows = waybills.list_waybills(
            self.conn, year=2026, month=11
        )
        self.assertTrue(rows)
        self.assertTrue(
            any("ГЛОНАСС" in issue for issue in rows[0]["issues"])
        )

    def test_import_csv_and_template(self):
        csv_path = os.path.join(self._tmp.name, "glonass.csv")
        with open(csv_path, "w", encoding="utf-8-sig") as file:
            file.write("Дата;Госномер;Пробег, км;Расход, л;Поездки\n")
            file.write("30.11.2026;А 111 АА 26;1100;10;3\n")
            file.write("30.11.2026;Неизвестный;1;1;1\n")
        result = glonass.import_readings(self.conn, csv_path)
        self.assertEqual(result["imported"], 1)
        self.assertEqual(result["skipped"], 1)
        self.assertEqual(len(glonass.list_readings(self.conn)), 1)
        reading = glonass.list_readings(self.conn)[0]
        self.assertEqual(reading["source"], "импорт")
        self.assertEqual(reading["trips"], 3)
        template = os.path.join(self._tmp.name, "template.xlsx")
        glonass.save_template(self.conn, template)
        self.assertTrue(os.path.isfile(template))

    def test_api_sync_and_exports(self):
        glonass.save_settings(
            self.conn,
            {
                "mode": "api",
                "provider": "Wialon",
                "api_url": "https://example.test/api/readings",
                "api_token": "secret",
                "auto_sync": False,
            },
        )
        payload = json.dumps(
            {
                "readings": [
                    {
                        "plate": "А 111 АА 26",
                        "date": "2026-11-30",
                        "odometer_km": 1100,
                        "fuel_l": 10,
                        "trips": 2,
                    }
                ]
            }
        )
        with mock.patch(
            "core.glonass._api_request", return_value=payload
        ):
            result = glonass.sync(
                self.conn, "2026-11-01", "2026-11-30"
            )
        self.assertEqual(result["imported"], 1)
        self.assertEqual(glonass.list_readings(self.conn)[0]["source"], "API")
        self.assertEqual(glonass.list_readings(self.conn)[0]["issues"], [])
        readings_path = control_export.export_glonass_readings(
            self.conn, self._tmp.name
        )
        devices_path = control_export.export_glonass_devices(
            self.conn, self._tmp.name
        )
        self.assertTrue(os.path.isfile(readings_path))
        self.assertTrue(os.path.isfile(devices_path))


if __name__ == "__main__":
    unittest.main()
