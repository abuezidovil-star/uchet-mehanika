# -*- coding: utf-8 -*-
"""Проверки выпуска: связка ежедневника, журналов и печатной формы."""

import datetime
import os
import tempfile
import unittest

from core import bulk_release, control
from core import db as core_db
from core import norm
from core import waybill_export, waybills
from core import daily_store as store


class WaybillTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_waybill_test_")
        self.conn = core_db.init_db(os.path.join(self._tmp.name, "uchet.db"))
        today = datetime.date.today().isoformat()
        self.conn.execute(
            "INSERT INTO master_vehicles "
            "(id, plate, plate_key, brand_model, inventory_no, "
            " odometer_current) VALUES (1, ?, ?, ?, ?, ?)",
            (
                "А 111 АА 26",
                norm.normalize_plate("А 111 АА 26"),
                "ГАЗель",
                "111",
                1000,
            ),
        )
        self.conn.execute(
            "INSERT INTO master_drivers "
            "(id, name, name_key, license_no) VALUES (1, ?, ?, ?)",
            ("Иванов И. И.", norm.normalize_name("Иванов И. И."), "9912 345678"),
        )
        self.conn.execute(
            "INSERT INTO daily_months (id, year, month, status) "
            "VALUES (1, 2026, 11, 'open')"
        )
        self.conn.execute(
            "INSERT INTO daily_vehicles (vehicle_id, sheet_name) "
            "VALUES (1, 'А 111 АА 26')"
        )
        self.conn.execute(
            "INSERT INTO daily_entries "
            "(month_id, vehicle_id, date, waybill_no, odometer_start, "
            " odometer_end, mileage, has_data, activity) "
            "VALUES (1, 1, '2026-11-30', '0413', 1000, 1100, 100, 1, 'Работа')"
        )
        self.conn.execute(
            "INSERT INTO fleet_waybills "
            "(nomer, data, uchastok, teh_id, vod_id) "
            "VALUES ('0413', '2026-11-30', 'Участок 1', 1, 1)"
        )
        self.conn.commit()
        self.today = today

    def tearDown(self):
        self.conn.close()
        self._tmp.cleanup()

    def _add_checks(self, waybill_no="0413"):
        control.save_pretrip(
            self.conn,
            {
                "vehicle_id": 1,
                "driver_id": 1,
                "check_date": "2026-11-30",
                "check_time": "07:30",
                "waybill_no": waybill_no,
                "odometer": 1000,
                "result": "допущен",
                "inspector": "Петров П. П.",
                "checklist": list(control.PRETRIP_ITEMS),
            },
        )
        control.save_medical(
            self.conn,
            {
                "driver_id": 1,
                "check_date": "2026-11-30",
                "check_time": "07:20",
                "kind": "предрейсовый",
                "result": "допущен",
                "waybill_no": waybill_no,
                "medical_worker": "Сидорова С. С.",
            },
        )

    def _add_documents(self):
        future = (
            datetime.date.today() + datetime.timedelta(days=100)
        ).isoformat()
        for kind in ("ОСАГО", "Диагностическая карта"):
            control.save_document(
                self.conn,
                {
                    "entity_type": "vehicle",
                    "entity_id": 1,
                    "kind": kind,
                    "number": "V-1",
                    "expiry_date": future,
                },
            )
        for kind in ("Водительское удостоверение", "Медицинская справка"):
            control.save_document(
                self.conn,
                {
                    "entity_type": "driver",
                    "entity_id": 1,
                    "kind": kind,
                    "number": "D-1",
                    "expiry_date": future,
                },
            )

    def test_waybill_binds_daily_journals_and_documents(self):
        self._add_checks()
        self._add_documents()
        rows = waybills.list_waybills(self.conn, year=2026, month=11)
        self.assertEqual(len(rows), 1)
        item = rows[0]
        self.assertEqual(item["waybill_no"], "0413")
        self.assertEqual(item["driver_name"], "Иванов И. И.")
        self.assertEqual(item["driver_source"], "реестр")
        self.assertEqual(item["tech_result"], "допущен")
        self.assertEqual(item["med_result"], "допущен")
        self.assertEqual(item["readiness"], "Готов")
        control.delete_pretrip(self.conn, item["pretrip"]["id"])
        item = waybills.get_waybill(self.conn, 1, "2026-11-30")
        self.assertEqual(item["readiness"], "Не готов")
        self.assertIn("нет техконтроля", item["issues"])

    def test_form_saves_and_exports(self):
        self._add_checks()
        self._add_documents()
        values = {
            "driver_id": 1,
            "transport_kind": "Перевозка грузов",
            "route": "База — объект — база",
            "task": "Доставка материалов",
            "departure_time": "08:00",
            "return_time": "17:30",
            "notes": "Проверено",
        }
        waybills.save_form(self.conn, 1, "2026-11-30", values)
        item = waybills.get_waybill(self.conn, 1, "2026-11-30")
        self.assertEqual(item["form"]["route"], "База — объект — база")
        self.assertEqual(item["form"]["departure_time"], "08:00")
        folder = os.path.join(self._tmp.name, "waybills")
        path = waybill_export.export_waybill(self.conn, 1, "2026-11-30", folder)
        self.assertTrue(os.path.isfile(path), path)
        self.assertIn("Путевой лист", os.path.basename(path))
        self.assertGreater(os.path.getsize(path), 3000)
        from openpyxl import load_workbook

        workbook = load_workbook(path)
        self.assertIn("Лицевая сторона", workbook.sheetnames)
        sheet = workbook["Лицевая сторона"]
        self.assertEqual(sheet["BO9"].value, "0413")
        self.assertIn("Иванов И. И.", sheet["I20"].value)
        self.assertIn("ГАЗель", sheet["V17"].value)
        self.assertIn("Медосмотр: допущен", sheet["A35"].value)
        self.assertIn("ГЛОНАСС: нет", sheet["A35"].value)

        control.set_vehicle_glonass(self.conn, 1, True)
        values["form_template"] = "cargo"
        waybills.save_form(self.conn, 1, "2026-11-30", values)
        self.assertTrue(
            waybills.get_waybill(self.conn, 1, "2026-11-30")["has_glonass"]
        )
        cargo_path = waybill_export.export_waybill(
            self.conn, 1, "2026-11-30", os.path.join(self._tmp.name, "cargo")
        )
        cargo = load_workbook(cargo_path)["стр1"]
        self.assertEqual(cargo["CW7"].value, "0413")
        self.assertIn("Иванов И. И.", cargo["I20"].value)
        self.assertEqual(cargo["A54"].value, "допущен")
        self.assertIn("исправен", cargo["BE47"].value)
        self.assertIn("ГЛОНАСС: установлен", cargo["A36"].value)

    def test_daily_waybill_change_and_odometer_sync(self):
        self._add_checks()
        self.conn.execute(
            "INSERT INTO daily_entries "
            "(month_id, vehicle_id, date, waybill_no, odometer_start, "
            " odometer_end, mileage, has_data, activity) "
            "VALUES (1, 1, '2026-11-29', '0412', 1000, 1100, 100, 1, 'Работа')"
        )
        self.conn.commit()
        entry = self.conn.execute(
            "SELECT id FROM daily_entries WHERE date = '2026-11-30'"
        ).fetchone()
        store.update_entry(
            self.conn,
            entry["id"],
            waybill_no="0999",
            odometer_start=1100,
            mileage=100,
        )
        rows = waybills.list_waybills(self.conn, year=2026, month=11)
        numbers = sorted(row["waybill_no"] for row in rows)
        self.assertIn("0999", numbers)
        self.assertNotIn("0413", numbers)
        master = self.conn.execute(
            "SELECT odometer_current FROM master_vehicles WHERE id = 1"
        ).fetchone()
        self.assertEqual(master["odometer_current"], 1200)

    def test_release_and_problem(self):
        self._add_checks()
        self._add_documents()
        waybills.save_form(
            self.conn,
            1,
            "2026-11-30",
            {"driver_id": 1, "transport_kind": "Перевозка грузов"},
        )
        waybills.release_waybill(self.conn, 1, "2026-11-30", "mechanic")
        item = waybills.get_waybill(self.conn, 1, "2026-11-30")
        self.assertEqual(item["release_status"], "выпущен")
        self.assertTrue(item["released_at"])
        self.assertEqual(item["released_by"], "mechanic")
        waybills.set_release_problem(
            self.conn, 1, "2026-11-30", "нет огнетушителя", "mechanic"
        )
        item = waybills.get_waybill(self.conn, 1, "2026-11-30")
        self.assertEqual(item["release_status"], "проблема")
        self.assertEqual(item["release_problem"], "нет огнетушителя")
        self.assertEqual(item["released_at"], "")
        waybills.set_release_problem(
            self.conn, 1, "2026-11-30", "", "mechanic"
        )
        self.assertEqual(
            waybills.get_waybill(self.conn, 1, "2026-11-30")["release_status"],
            "",
        )

    def test_bulk_medical_tech_and_release(self):
        result = bulk_release.prepare_and_release(
            self.conn,
            2026,
            11,
            med_worker="Сидорова С. С.",
            med_organization="Медпункт",
            inspector="Петров П. П.",
        )
        self.assertEqual(result["med_created"], 1)
        self.assertEqual(result["tech_created"], 1)
        self.assertEqual(result["released"], 1)
        self.assertEqual(result["errors"], [])
        item = waybills.get_waybill(self.conn, 1, "2026-11-30")
        self.assertEqual(item["med_result"], "допущен")
        self.assertEqual(item["tech_result"], "допущен")
        self.assertEqual(item["release_status"], "выпущен")
        self.assertEqual(len(control.list_medical(self.conn)), 1)
        self.assertEqual(len(control.list_pretrip(self.conn)), 1)
        again = bulk_release.prepare_and_release(
            self.conn,
            2026,
            11,
            med_worker="Сидорова С. С.",
            med_organization="Медпункт",
            inspector="Петров П. П.",
        )
        self.assertEqual(again["med_created"], 0)
        self.assertEqual(again["tech_created"], 0)
        self.assertEqual(again["med_existing"], 1)
        self.assertEqual(again["tech_existing"], 1)
        self.assertEqual(again["already_released"], 1)
        self.assertEqual(again["released"], 0)
        self.assertEqual(len(control.list_medical(self.conn)), 1)
        self.assertEqual(len(control.list_pretrip(self.conn)), 1)

    def test_medical_does_not_leak_to_another_waybill(self):
        self.conn.execute(
            "INSERT INTO master_vehicles "
            "(id, plate, plate_key, brand_model, odometer_current) "
            "VALUES (2, ?, ?, ?, ?)",
            (
                "В 222 ВВ 26",
                norm.normalize_plate("В 222 ВВ 26"),
                "Соболь",
                500,
            ),
        )
        self.conn.execute(
            "INSERT INTO daily_entries "
            "(month_id, vehicle_id, date, waybill_no, odometer_start, "
            " odometer_end, mileage, has_data, activity) "
            "VALUES (1, 2, '2026-11-30', '0414', 500, 550, 50, 1, 'Работа')"
        )
        self.conn.execute(
            "INSERT INTO fleet_waybills "
            "(nomer, data, uchastok, teh_id, vod_id) "
            "VALUES ('0414', '2026-11-30', 'Участок 2', 2, 1)"
        )
        self.conn.commit()
        self._add_checks("0413")
        rows = waybills.list_waybills(self.conn, year=2026, month=11)
        by_number = {row["waybill_no"]: row for row in rows}
        self.assertEqual(by_number["0413"]["med_result"], "допущен")
        self.assertEqual(by_number["0414"]["med_result"], "")

    def test_open_incident_and_tire_wear_are_warnings(self):
        self._add_checks()
        self._add_documents()
        control.save_incident(
            self.conn,
            {
                "incident_date": "2026-11-30",
                "kind": "ДТП",
                "vehicle_id": 1,
                "driver_id": 1,
                "status": "открыто",
            },
        )
        self.conn.execute(
            "INSERT INTO tire_tires "
            "(unique_code, model, warranty_km, status, current_vehicle_id) "
            "VALUES ('T-1', 'Шина', 1000, 'на машине', 1)"
        )
        tire_id = self.conn.execute(
            "SELECT id FROM tire_tires"
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO tire_installations "
            "(tire_id, vehicle_id, install_date, install_odometer) "
            "VALUES (?, 1, '2026-01-01', 0)",
            (tire_id,),
        )
        self.conn.commit()
        item = waybills.get_waybill(self.conn, 1, "2026-11-30")
        self.assertEqual(item["readiness"], "Готов с замечаниями")
        text = "; ".join(item["issues"])
        self.assertIn("открыто: ДТП", text)
        self.assertIn("шины", text)


if __name__ == "__main__":
    unittest.main()
