"""Smoke tests for expense storage."""

import importlib
import os
import tempfile
import unittest
from datetime import date

import storage


class StorageTests(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        os.environ["EXCEL_FILE"] = os.path.join(self.tmpdir, "test.xlsx")
        importlib.reload(storage)

    def test_save_and_stats(self):
        storage.save_expense("Еда", 500)
        storage.save_expense("Транспорт", 200)

        today = date.today()
        stats = storage.get_month_stats(today.year, today.month)
        self.assertEqual(stats["total"], 700)
        self.assertEqual(stats["count"], 2)

    def test_budget_tracking(self):
        storage.save_expense("Еда", 800)
        storage.set_category_budget("Еда", 1000)

        status = storage.get_budget_status("Еда")
        self.assertEqual(status["remaining"], 200)

    def test_quick_parse_pattern(self):
        from bot import parse_quick_expense

        self.assertEqual(parse_quick_expense("еда 500"), ("еда", 500))
        self.assertEqual(parse_quick_expense("500 кофе"), ("кофе", 500))
        self.assertIsNone(parse_quick_expense("привет"))


if __name__ == "__main__":
    unittest.main()
