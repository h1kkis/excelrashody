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

    def test_monthly_sheets(self):
        from datetime import date
        from openpyxl import load_workbook

        storage.save_expense("Еда", 500, expense_date=date(2026, 6, 15))
        storage.save_expense("Дом", 1000, expense_date=date(2026, 7, 2))

        workbook = load_workbook(os.environ["EXCEL_FILE"])
        self.assertEqual(workbook.sheetnames, ["06.2026", "07.2026"])

        june_stats = storage.get_month_stats(2026, 6)
        july_stats = storage.get_month_stats(2026, 7)
        self.assertEqual(june_stats["total"], 500)
        self.assertEqual(july_stats["total"], 1000)

    def test_legacy_workbook_migration(self):
        from datetime import date
        from openpyxl import Workbook, load_workbook

        legacy_path = os.path.join(self.tmpdir, "legacy.xlsx")
        workbook = Workbook()
        sheet = workbook.active
        storage.setup_sheet(sheet)
        storage.write_headers(sheet)
        storage.write_expense_to_sheet(
            sheet,
            {"date": date(2026, 5, 10), "category": "Еда", "amount": 300},
            row=2,
        )
        workbook.save(legacy_path)

        os.environ["EXCEL_FILE"] = legacy_path
        importlib.reload(storage)

        stats = storage.get_month_stats(2026, 5)
        self.assertEqual(stats["total"], 300)

        migrated = load_workbook(legacy_path)
        self.assertIn("05.2026", migrated.sheetnames)

    def test_quick_parse_pattern(self):
        from bot import parse_quick_expense

        self.assertEqual(parse_quick_expense("еда 500"), ("еда", 500))
        self.assertEqual(parse_quick_expense("500 кофе"), ("кофе", 500))
        self.assertIsNone(parse_quick_expense("привет"))


if __name__ == "__main__":
    unittest.main()
