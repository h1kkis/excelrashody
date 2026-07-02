from calendar import monthrange
from collections import defaultdict
from datetime import date, datetime
import json
import os
import re
import tempfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, Side

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
EXCEL_FILE = os.path.join(BASE_DIR, os.getenv("EXCEL_FILE", "Расходы.xlsx"))
PENDING_FILE = os.path.join(BASE_DIR, "pending_expenses.json")
BUDGETS_FILE = os.path.join(BASE_DIR, "budgets.json")
EXPORTS_DIR = os.path.join(BASE_DIR, "exports")
HEADER_LABELS = ("Дата", "Категория", "Сумма")
HEADER_ROW = 1

THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

MONTH_PATTERN = re.compile(r"^(\d{1,2})[.\-/](\d{4})$")


class ExcelLockedError(PermissionError):
    pass


def apply_border(cell):
    cell.border = THIN_BORDER


def parse_cell_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return None


def parse_month_text(text):
    match = MONTH_PATTERN.match(text.strip())
    if not match:
        return None

    month = int(match.group(1))
    year = int(match.group(2))
    if month < 1 or month > 12:
        return None
    return year, month


def month_key(year, month):
    return f"{year:04d}-{month:02d}"


def format_month(year, month):
    return f"{month:02d}.{year}"


def get_data_start_row(sheet):
    if sheet.cell(row=HEADER_ROW, column=1).value == HEADER_LABELS[0]:
        return HEADER_ROW + 1
    return HEADER_ROW


def row_is_empty(sheet, row):
    return all(sheet.cell(row=row, column=col).value is None for col in range(1, 4))


def clear_row(sheet, row):
    for col in range(1, 4):
        sheet.cell(row=row, column=col).value = None


def find_first_empty_row(sheet):
    row = get_data_start_row(sheet)
    while not row_is_empty(sheet, row):
        row += 1
    return row


def find_last_filled_row(sheet):
    last_row = None
    row = get_data_start_row(sheet)
    while row <= sheet.max_row:
        if not row_is_empty(sheet, row):
            last_row = row
        row += 1
    return last_row


def setup_sheet(sheet):
    sheet.column_dimensions["A"].width = 14
    sheet.column_dimensions["B"].width = 20
    sheet.column_dimensions["C"].width = 10


def write_headers(sheet):
    for col, label in enumerate(HEADER_LABELS, start=1):
        cell = sheet.cell(row=HEADER_ROW, column=col)
        cell.value = label
        cell.font = Font(bold=True)
        apply_border(cell)


def clear_all_data(sheet):
    for row in range(1, sheet.max_row + 1):
        for col in range(1, sheet.max_column + 1):
            sheet.cell(row=row, column=col).value = None


def get_workbook():
    if os.path.exists(EXCEL_FILE):
        workbook = load_workbook(EXCEL_FILE)
        sheet = workbook.active
        setup_sheet(sheet)
    else:
        workbook = Workbook()
        sheet = workbook.active
        setup_sheet(sheet)
        write_headers(sheet)
    return workbook, sheet


def save_workbook_safe(workbook, path):
    directory = os.path.dirname(path) or "."
    os.makedirs(directory, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(suffix=".xlsx", dir=directory)
    os.close(fd)

    try:
        workbook.save(temp_path)
        os.replace(temp_path, path)
    except PermissionError:
        if os.path.exists(temp_path):
            os.remove(temp_path)
        raise ExcelLockedError(
            f"Не удалось сохранить файл. Закройте «{os.path.basename(path)}» в Excel."
        )


def load_pending():
    if not os.path.exists(PENDING_FILE):
        return []

    with open(PENDING_FILE, encoding="utf-8") as file:
        data = json.load(file)

    return data if isinstance(data, list) else []


def save_pending(expenses):
    with open(PENDING_FILE, "w", encoding="utf-8") as file:
        json.dump(expenses, file, ensure_ascii=False, indent=2)


def load_budgets():
    if not os.path.exists(BUDGETS_FILE):
        return {}

    with open(BUDGETS_FILE, encoding="utf-8") as file:
        data = json.load(file)

    return data if isinstance(data, dict) else {}


def save_budgets(data):
    with open(BUDGETS_FILE, "w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)


def expense_to_dict(category, amount, expense_date=None):
    expense_date = expense_date or date.today()
    return {
        "category": category.strip(),
        "amount": int(amount),
        "date": expense_date.isoformat(),
    }


def dict_to_expense(data):
    return {
        "category": data["category"],
        "amount": int(data["amount"]),
        "date": date.fromisoformat(data["date"]),
    }


def read_row_as_expense(sheet, row):
    amount_value = sheet.cell(row=row, column=3).value
    if amount_value is None:
        return None

    return {
        "date": parse_cell_date(sheet.cell(row=row, column=1).value) or date.today(),
        "category": str(sheet.cell(row=row, column=2).value or "").strip(),
        "amount": int(amount_value),
    }


def read_all_expenses(include_pending=True):
    expenses = []

    if os.path.exists(EXCEL_FILE):
        workbook, sheet = get_workbook()
        row = get_data_start_row(sheet)
        while row <= sheet.max_row:
            if not row_is_empty(sheet, row):
                expense = read_row_as_expense(sheet, row)
                if expense and expense["category"]:
                    expenses.append(expense)
            row += 1

    if include_pending:
        for item in load_pending():
            expenses.append(dict_to_expense(item))

    expenses.sort(key=lambda item: (item["date"], item["category"], item["amount"]))
    return expenses


def write_expense_to_sheet(sheet, expense, row=None):
    if row is None:
        row = find_first_empty_row(sheet)

    date_cell = sheet.cell(row=row, column=1)
    date_cell.value = expense["date"]
    date_cell.number_format = "DD.MM.YYYY"
    apply_border(date_cell)

    category_cell = sheet.cell(row=row, column=2)
    category_cell.value = expense["category"]
    apply_border(category_cell)

    amount_cell = sheet.cell(row=row, column=3)
    amount_cell.value = expense["amount"]
    amount_cell.number_format = "#,##0"
    apply_border(amount_cell)


def flush_pending():
    pending = load_pending()
    if not pending:
        return 0

    workbook, sheet = get_workbook()
    for item in pending:
        write_expense_to_sheet(sheet, dict_to_expense(item))

    save_workbook_safe(workbook, EXCEL_FILE)
    save_pending([])
    return len(pending)


def pending_count():
    return len(load_pending())


def save_expense(category, amount, expense_date=None):
    expense = expense_to_dict(category, amount, expense_date)

    try:
        flush_pending()
        workbook, sheet = get_workbook()
        write_expense_to_sheet(sheet, dict_to_expense(expense))
        save_workbook_safe(workbook, EXCEL_FILE)
    except ExcelLockedError:
        pending = load_pending()
        pending.append(expense)
        save_pending(pending)
        raise

    return dict_to_expense(expense)


def delete_last_expense():
    pending = load_pending()
    if pending:
        removed = pending.pop()
        save_pending(pending)
        return dict_to_expense(removed)

    workbook, sheet = get_workbook()
    last_row = find_last_filled_row(sheet)
    if last_row is None:
        return None

    expense = read_row_as_expense(sheet, last_row)
    clear_row(sheet, last_row)
    save_workbook_safe(workbook, EXCEL_FILE)
    return expense


def reset_excel_file():
    workbook, sheet = get_workbook()
    clear_all_data(sheet)
    setup_sheet(sheet)
    write_headers(sheet)
    save_workbook_safe(workbook, EXCEL_FILE)
    save_pending([])


def get_month_stats(year, month, include_pending=True):
    expenses = [
        expense
        for expense in read_all_expenses(include_pending=include_pending)
        if expense["date"].year == year and expense["date"].month == month
    ]
    by_category = defaultdict(int)
    total = 0

    for expense in expenses:
        total += expense["amount"]
        by_category[expense["category"]] += expense["amount"]

    return {
        "year": year,
        "month": month,
        "total": total,
        "count": len(expenses),
        "by_category": dict(sorted(by_category.items(), key=lambda item: item[1], reverse=True)),
    }


def set_category_budget(category, amount, year=None, month=None):
    today = date.today()
    year = year or today.year
    month = month or today.month
    key = month_key(year, month)

    budgets = load_budgets()
    budgets.setdefault(key, {})
    budgets[key][category.strip()] = int(amount)
    save_budgets(budgets)
    return year, month, category.strip(), int(amount)


def get_month_budgets(year, month):
    return load_budgets().get(month_key(year, month), {})


def get_budget_status(category, year=None, month=None):
    today = date.today()
    year = year or today.year
    month = month or today.month
    budgets = get_month_budgets(year, month)
    limit = budgets.get(category.strip())
    if limit is None:
        return None

    stats = get_month_stats(year, month)
    spent = stats["by_category"].get(category.strip(), 0)
    return {
        "category": category.strip(),
        "spent": spent,
        "limit": limit,
        "remaining": limit - spent,
        "year": year,
        "month": month,
    }


def export_month(year, month):
    expenses = [
        expense
        for expense in read_all_expenses(include_pending=True)
        if expense["date"].year == year and expense["date"].month == month
    ]

    if not expenses:
        return None

    os.makedirs(EXPORTS_DIR, exist_ok=True)
    export_path = os.path.join(EXPORTS_DIR, f"Расходы_{month_key(year, month)}.xlsx")

    workbook = Workbook()
    sheet = workbook.active
    setup_sheet(sheet)
    write_headers(sheet)

    for expense in expenses:
        write_expense_to_sheet(sheet, expense)

    save_workbook_safe(workbook, export_path)
    return export_path
