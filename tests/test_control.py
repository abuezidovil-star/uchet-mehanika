# -*- coding: utf-8 -*-
"""Проверки ТО, предрейсового контроля, медосмотров и сроков документов."""

import datetime
import os
import tempfile
import unittest

from core import control
from core import control_export
from core import db as core_db
from core import shifts
from core import vehicle_wear


class ControlTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_control_test_")
        self.conn = core_db.init_db(os.path.join(self._tmp.name, "uchet.db"))
        today = datetime.date.today().isoformat()
        self.conn.execute(
            "INSERT INTO master_vehicles "
            "(plate, plate_key, brand_model, odometer_current) "
            "VALUES (?, ?, ?, ?)",
            ("А 111 АА 26", "а111аа26", "ГАЗель", 10000),
        )
        self.vehicle_id = self.conn.execute(
            "SELECT id FROM master_vehicles WHERE plate_key = ?",
            ("а111аа26",),
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO master_drivers (name, name_key, section, section_key) "
            "VALUES (?, ?, ?, ?)",
            ("Иванов И. И.", "иванов и. и.", "Участок 1", "участок 1"),
        )
        self.driver_id = self.conn.execute(
            "SELECT id FROM master_drivers WHERE name_key = ?",
            ("иванов и. и.",),
        ).fetchone()["id"]
        self.today = today
        self.conn.commit()

    def tearDown(self):
        self.conn.close()
        self._tmp.cleanup()

    def _add_record(self, service_type, date, odometer, status="выполнено"):
        control.save_record(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "record_date": date,
                "odometer": odometer,
                "service_type": service_type,
                "status": status,
                "work": "Работы",
            },
        )

    def test_plan_uses_norms_and_completed_records(self):
        control.save_norm(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "service_type": "ТО-1",
                "interval_km": 10000,
                "interval_months": 12,
            },
        )
        self._add_record("ТО-1", self.today, 10000)
        self._add_record("ТО-1", self.today, 99999, status="заявка")
        plan = control.maintenance_plan(self.conn)
        self.assertEqual(len(plan), 1)
        item = plan[0]
        self.assertEqual(item["due_km"], 20000)
        self.assertEqual(item["status"], "в плане")
        self.assertEqual(item["km_left"], 10000)
        self.assertEqual(
            self.conn.execute(
                "SELECT odometer_current FROM master_vehicles WHERE id = ?",
                (self.vehicle_id,),
            ).fetchone()[0],
            10000,
        )

    def test_overdue_and_no_history(self):
        control.save_norm(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "service_type": "Сезонное ТО",
                "interval_km": 0,
                "interval_months": 1,
            },
        )
        self._add_record("Сезонное ТО", "2024-01-01", 10000)
        control.save_norm(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "service_type": "ТО-2",
                "interval_km": 20000,
                "interval_months": 24,
            },
        )
        plan = control.maintenance_plan(self.conn)
        by_type = {row["service_type"]: row for row in plan}
        self.assertEqual(by_type["Сезонное ТО"]["status"], "просрочено")
        self.assertEqual(by_type["ТО-2"]["status"], "нет истории")

    def test_pretrip_medical_and_documents(self):
        control.save_pretrip(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "check_date": self.today,
                "check_time": "07:30",
                "driver_id": self.driver_id,
                "odometer": 10000,
                "waybill_no": "ПЛ-1",
                "result": "допущен",
                "inspector": "Петров П. П.",
                "checklist": list(control.PRETRIP_ITEMS),
            },
        )
        control.save_medical(
            self.conn,
            {
                "driver_id": self.driver_id,
                "check_date": self.today,
                "check_time": "07:20",
                "kind": "предрейсовый",
                "result": "допущен",
                "waybill_no": "ПЛ-1",
                "medical_worker": "Сидорова С. С.",
            },
        )
        future = (
            datetime.date.today() + datetime.timedelta(days=10)
        ).isoformat()
        past = (
            datetime.date.today() - datetime.timedelta(days=1)
        ).isoformat()
        control.save_document(
            self.conn,
            {
                "entity_type": "vehicle",
                "entity_id": self.vehicle_id,
                "kind": "ОСАГО",
                "number": "123",
                "expiry_date": future,
            },
        )
        control.save_document(
            self.conn,
            {
                "entity_type": "driver",
                "entity_id": self.driver_id,
                "kind": "Медицинская справка",
                "number": "456",
                "expiry_date": past,
            },
        )
        pretrip = control.list_pretrip(self.conn)
        self.assertEqual(len(pretrip), 1)
        self.assertEqual(pretrip[0]["driver_name"], "Иванов И. И.")
        self.assertEqual(pretrip[0]["waybill_no"], "ПЛ-1")
        medical = control.list_medical(self.conn)
        self.assertEqual(len(medical), 1)
        self.assertEqual(medical[0]["medical_worker"], "Сидорова С. С.")
        documents = control.list_documents(self.conn)
        self.assertEqual(len(documents), 2)
        statuses = {
            row["kind"]: row["status"] for row in documents
        }
        self.assertEqual(statuses["ОСАГО"], "скоро")
        self.assertEqual(statuses["Медицинская справка"], "просрочено")

    def test_workbook_exports(self):
        control.save_norm(
            self.conn,
            {
                "vehicle_id": self.vehicle_id,
                "service_type": "ТО-1",
                "interval_km": 10000,
                "interval_months": 12,
            },
        )
        self._add_record("ТО-1", self.today, 10000)
        exporters = (
            control_export.export_pretrip,
            control_export.export_medical,
            control_export.export_plan,
            control_export.export_history,
            control_export.export_documents,
        )
        for exporter in exporters:
            path = exporter(self.conn, self._tmp.name)
            self.assertTrue(os.path.isfile(path), path)
            self.assertGreater(os.path.getsize(path), 1000)

    def test_incidents(self):
        control.save_incident(
            self.conn,
            {
                "incident_date": self.today,
                "incident_time": "12:30",
                "vehicle_id": self.vehicle_id,
                "driver_id": self.driver_id,
                "kind": "ДТП",
                "place": "Трасса",
                "circumstances": "Столкновение",
                "damage": "Передний бампер",
                "status": "открыто",
            },
        )
        rows = control.list_incidents(self.conn)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["plate"], "А 111 АА 26")
        path = control_export.export_incidents(self.conn, self._tmp.name)
        self.assertTrue(os.path.isfile(path))

    def test_vehicle_wear(self):
        today = datetime.date.today()
        past = (today - datetime.timedelta(days=365 * 5)).isoformat()
        self.conn.execute(
            "INSERT INTO tire_tires "
            "(unique_code, model, warranty_km, status, current_vehicle_id) "
            "VALUES ('T-1', 'Шина', 10000, 'на машине', ?)",
            (self.vehicle_id,),
        )
        tire_id = self.conn.execute(
            "SELECT id FROM tire_tires"
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO tire_installations "
            "(tire_id, vehicle_id, install_date, install_odometer) "
            "VALUES (?, ?, ?, ?)",
            (tire_id, self.vehicle_id, past, 0),
        )
        self.conn.execute(
            "INSERT INTO tire_batteries "
            "(unique_code, purchase_date, status, current_vehicle_id) "
            "VALUES ('B-1', ?, 'на машине', ?)",
            (past, self.vehicle_id),
        )
        battery_id = self.conn.execute(
            "SELECT id FROM tire_batteries"
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO tire_battery_installations "
            "(battery_id, vehicle_id, install_date, install_odometer) "
            "VALUES (?, ?, ?, ?)",
            (battery_id, self.vehicle_id, past, 0),
        )
        self.conn.commit()
        issues = vehicle_wear.vehicle_wear_issues(self.conn, self.vehicle_id)
        text = " ".join(item[1] for item in issues)
        self.assertIn("шины", text)
        self.assertIn("АКБ", text)

    def test_shifts_and_export(self):
        shifts.save_shift(
            self.conn,
            {
                "shift_date": self.today,
                "driver_id": self.driver_id,
                "waybill_no": "ПЛ-1",
                "shift_start": "07:00",
                "shift_end": "20:00",
                "driving_hours": 10.5,
                "rest_hours": 8,
            },
        )
        rows = shifts.list_shifts(self.conn)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["driver_name"], "Иванов И. И.")
        issues = shifts.shift_issues(rows[0])
        self.assertTrue(any("вождение" in item for item in issues))
        self.assertTrue(any("отдых" in item for item in issues))
        path = control_export.export_shifts(self.conn, self._tmp.name)
        self.assertTrue(os.path.isfile(path))


if __name__ == "__main__":
    unittest.main()
