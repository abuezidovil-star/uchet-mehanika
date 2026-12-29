# -*- coding: utf-8 -*-
"""Проверка правил Приложения № 16."""

import unittest

from core.appendix16 import default_code


class Appendix16RulesTest(unittest.TestCase):
    def test_no_record_weekday(self):
        self.assertEqual(default_code(False, True), "")

    def test_no_record_weekend(self):
        self.assertEqual(default_code(False, False), "ВЫХ")

    def test_record_workday(self):
        self.assertEqual(default_code(True, True), "1")

    def test_record_on_weekend(self):
        self.assertEqual(default_code(True, False), "2")


if __name__ == "__main__":
    unittest.main()
