# -*- coding: utf-8 -*-
"""Каталог приложений: 26 бланков внутри программы и формирование из базы."""

import os
import shutil
import tempfile
import unittest

from docx import Document
from openpyxl import load_workbook

from core import appendices_catalog as catalog
from core import appendix20
from core import db as core_db


def _personal_db():
    base = os.environ.get("LOCALAPPDATA", "")
    path = os.path.join(base, "UchetATGSM-Personal", "data", "uchet.db")
    if not os.path.isfile(path):
        raise unittest.SkipTest("Нет личной базы для проверки приложений")
    return path


class AppendicesCatalogTest(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix="uchet_app_catalog_")
        self.root = self._tmp.name
        self.db_path = os.path.join(self.root, "uchet.db")
        shutil.copy2(_personal_db(), self.db_path)
        self.conn = core_db.connect(self.db_path)
        self.out = os.path.join(self.root, "out")

    def tearDown(self):
        try:
            self.conn.close()
        except Exception:
            pass
        self._tmp.cleanup()

    def test_catalog_has_26_bundled_templates(self):
        self.assertEqual(len(catalog.APPENDICES), 26)
        self.assertEqual(
            sorted(item["no"] for item in catalog.APPENDICES), list(range(1, 27))
        )
        for item in catalog.APPENDICES:
            path = catalog.template_path(item["no"])
            self.assertTrue(
                os.path.isfile(path), "нет встроенного бланка: %s" % path
            )
        ready = [item["no"] for item in catalog.APPENDICES if item["status"] == "ready"]
        self.assertIn(16, ready)
        self.assertIn(23, ready)
        self.assertIn(15, ready)
        self.assertTrue(catalog.is_ready(16))
        self.assertFalse(catalog.is_ready(18))

    def test_blank_appendix_reports_reason(self):
        with self.assertRaises(catalog.AppendixUnavailable) as ctx:
            catalog.generate(18, 2026, None, conn=self.conn, out_dir=self.out)
        self.assertIn("износа", str(ctx.exception))

    def test_appendix16_and_23_generate(self):
        res16 = catalog.generate(
            16, 2026, 11, conn=self.conn, out_dir=os.path.join(self.out, "16"),
            with_passport=False,
        )
        self.assertEqual(len(res16["files"]), 1)
        self.assertTrue(os.path.isfile(res16["files"][0]))
        wb = load_workbook(res16["files"][0], data_only=True)
        ws = wb.active
        self.assertIn("30.11 2026", str(ws["A14"].value))
        self.assertTrue(str(ws.cell(20, 8).value or "").strip())
        wb.close()

        res23 = catalog.generate(
            23, 2026, 11, conn=self.conn, out_dir=os.path.join(self.out, "23"),
            with_passport=False,
        )
        self.assertTrue(os.path.isfile(res23["files"][0]))
        wb = load_workbook(res23["files"][0], data_only=True)
        self.assertIn("ремонту", str(wb.active["A10"].value).lower())
        wb.close()

    def test_appendix20_passports(self):
        files = appendix20.generate(self.conn, os.path.join(self.out, "20"))
        self.assertEqual(len(files), 18)
        doc = Document(files[0])
        text = "\n".join(p.text for p in doc.paragraphs)
        self.assertIn("ПАСПОРТ", text)
        self.assertIn("Марка, модель ТС", text)
        self.assertNotIn("Марка, модель ТС  ______", text)
        # В таблице водителей должна появиться хотя бы одна запись.
        driver_tables = [
            t for t in doc.tables
            if t.rows and len(t.rows[0].cells) > 1
            and "Фамилия, инициалы" in t.rows[0].cells[1].text
        ]
        self.assertTrue(driver_tables)
        self.assertTrue(any(t.rows[2].cells[1].text.strip() for t in driver_tables))

    def test_appendix10_waybills_light(self):
        # Ускоряем тест: оставляем два путевых листа за ноябрь.
        self.conn.execute(
            "DELETE FROM waybill_forms WHERE id NOT IN "
            "(SELECT id FROM waybill_forms WHERE form_date LIKE '2026-11-%' "
            "ORDER BY id LIMIT 2)"
        )
        self.conn.commit()
        res = catalog.generate(
            10, 2026, 11, conn=self.conn, out_dir=os.path.join(self.out, "10"),
            with_passport=False,
        )
        self.assertEqual(len(res["files"]), 2)
        wb = load_workbook(res["files"][0], data_only=True)
        self.assertTrue(wb.sheetnames)
        wb.close()


if __name__ == "__main__":
    unittest.main()
