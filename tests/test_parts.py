# -*- coding: utf-8 -*-
"""Проверки склада запчастей и связи с ремонтами."""

import os
import tempfile
import unittest

from core import assistant, control_export, parts
from core import db as core_db


class PartsTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_parts_test_")
        self.conn = core_db.init_db(os.path.join(self._tmp.name, "uchet.db"))
        parts.save_part(
            self.conn,
            {
                "code": "M-001",
                "name": "Масло моторное",
                "unit": "л",
                "min_qty": 5,
                "price": 750,
            },
        )
        self.part_id = parts.list_parts(self.conn)[0]["id"]

    def tearDown(self):
        self.conn.close()
        self._tmp.cleanup()

    def _move(self, kind, qty, **extra):
        data = {
            "part_id": self.part_id,
            "movement_date": "2026-11-30",
            "kind": kind,
            "qty": qty,
            "price": 750,
        }
        data.update(extra)
        return parts.save_movement(self.conn, data)

    def test_stock_low_and_validation(self):
        item = parts.list_parts(self.conn)[0]
        self.assertTrue(item["low"])
        self.assertEqual(item["stock"], 0)
        self._move("приход", 10)
        item = parts.list_parts(self.conn)[0]
        self.assertFalse(item["low"])
        self.assertEqual(item["stock"], 10)
        self._move("расход", 6)
        item = parts.list_parts(self.conn)[0]
        self.assertTrue(item["low"])
        self.assertEqual(item["stock"], 4)
        with self.assertRaises(ValueError):
            self._move("расход", 5)
        with self.assertRaises(ValueError):
            self._move("списание", 5)

    def test_movements_export_and_low_stock(self):
        self._move("приход", 10, document_no="НАКЛ-1")
        self._move("расход", 2, document_no="ТРЕБ-1")
        rows = parts.list_movements(self.conn)
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[0]["part_name"], "Масло моторное")
        path = control_export.export_parts_stock(
            self.conn, self._tmp.name
        )
        self.assertTrue(os.path.isfile(path))
        path = control_export.export_part_movements(
            self.conn, self._tmp.name
        )
        self.assertTrue(os.path.isfile(path))
        info = assistant.collect(self.conn)
        self.assertEqual(info["parts_total"], 1)
        self.assertEqual(info["parts_low"], 0)

    def test_movement_linked_to_repair(self):
        self.conn.execute(
            "INSERT INTO master_vehicles "
            "(plate, plate_key, brand_model, odometer_current) "
            "VALUES (?, ?, ?, ?)",
            ("А 111 АА 26", "а111аа26", "ГАЗель", 1000),
        )
        vehicle_id = self.conn.execute(
            "SELECT id FROM master_vehicles"
        ).fetchone()["id"]
        self.conn.execute(
            "INSERT INTO maintenance_records "
            "(vehicle_id, record_date, odometer, service_type, status) "
            "VALUES (?, '2026-11-30', 1000, 'ТО-1', 'выполнено')",
            (vehicle_id,),
        )
        record_id = self.conn.execute(
            "SELECT id FROM maintenance_records"
        ).fetchone()["id"]
        self.conn.commit()
        self._move(
            "приход",
            10,
            vehicle_id=vehicle_id,
            maintenance_record_id=record_id,
        )
        row = parts.list_movements(self.conn)[0]
        self.assertEqual(row["plate"], "А 111 АА 26")
        self.assertEqual(row["record_type"], "ТО-1")
        self.assertEqual(row["vehicle_id"], vehicle_id)


if __name__ == "__main__":
    unittest.main()
