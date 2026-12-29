# -*- coding: utf-8 -*-
"""Проверка производственного календаря 2026–2027."""

import datetime
import unittest

from core.production_calendar import is_workday
from core.appendix16 import code_for_day


class ProductionCalendarTest(unittest.TestCase):
    def _year_days(self, year):
        days = []
        for month in range(1, 13):
            day = datetime.date(year, month, 1)
            while day.month == month:
                days.append(day)
                day += datetime.timedelta(days=1)
        return days

    def test_2026_workday_count(self):
        days = self._year_days(2026)
        self.assertEqual(sum(1 for day in days if is_workday(day)), 247)

    def test_2027_workday_count(self):
        days = self._year_days(2027)
        self.assertEqual(sum(1 for day in days if is_workday(day)), 247)

    def test_working_saturday_2027(self):
        self.assertTrue(is_workday(datetime.date(2027, 2, 20)))
        self.assertFalse(is_workday(datetime.date(2027, 2, 22)))

    def test_holidays(self):
        self.assertFalse(is_workday(datetime.date(2026, 1, 9)))
        self.assertFalse(is_workday(datetime.date(2027, 5, 10)))

    def test_appendix16_day_code(self):
        self.assertEqual(code_for_day(True, "2027-02-20"), "1")
        self.assertEqual(code_for_day(True, "2027-02-21"), "2")
        self.assertEqual(code_for_day(True, "2027-02-24"), "1")
        self.assertEqual(code_for_day(False, "2027-02-24"), "")
        self.assertEqual(code_for_day(False, "2027-02-21"), "ВЫХ")


if __name__ == "__main__":
    unittest.main()
