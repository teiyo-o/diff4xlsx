"""Create the sample files. Everything in them is made up.

Each pair comes with the exact list of planted changes, which the tests compare with
what diff4xlsx finds. Run: python samples/make_samples.py
"""

from __future__ import annotations

import csv
import re
import sys
from datetime import date, datetime
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
import xlsxwriter
from openpyxl.utils import column_index_from_string

HERE = Path(__file__).parent
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]

# (sheet, kind, cell) for every planted change, without recalculated results.
EXPECTED = {
    "budget": {
        ("Budget", "value_changed", "D5"),  # Marketing in March: 4,000 -> 4,500
        ("Budget", "row_added", "Row 7"),  # Training, inserted in the middle
        ("Budget", "row_removed", "Row 8"),  # Travel
        ("Budget", "formula_replaced", "D13"),  # the March total was typed over
        ("Summary", "value_changed", "B4"),  # the approver
    },
    "employees": {
        ("Employees", "value_changed", "C4"),  # moved to another department
        ("Employees", "value_changed", "E7"),  # raise
        ("Employees", "row_removed", "Row 9"),  # left the company
        ("Employees", "row_added", "Row 12"),  # new hire
        ("Employees", "missing_from_total", "Row 12"),  # whom the total doesn't count
    },
    "price_list": {
        ("Prices", "rows_reordered", ""),  # sorted by price
        ("Prices", "column_renamed", "D"),  # Qty -> In stock
        ("Prices", "column_added", "F"),  # Supplier
        ("Prices", "value_changed", "C4"),  # Office chair: 129 -> 139
        ("Prices", "number_as_text", "C9"),  # USB hub: 24.5 -> "24.50"
        ("Old prices", "sheet_removed", ""),
    },
}


def makeAll(folder: Path) -> None:
    folder.mkdir(parents=True, exist_ok=True)
    for version in ("old", "new"):
        is_new = version == "new"
        _budget(folder / f"budget_{version}.xlsx", is_new)
        _employees(folder / f"employees_{version}.xlsx", is_new)
        _priceList(folder / f"price_list_{version}.xlsx", is_new)
        # The same tables in other formats. The .ods files were converted by LibreOffice.
        employees, budget = folder / f"employees_{version}.xlsx", folder / f"budget_{version}.xlsx"
        for suffix, delimiter in ((".csv", ","), (".tsv", "\t"), (".txt", ";")):
            _saveAsText(employees, employees.with_suffix(suffix), delimiter)

        _saveAsXml(budget, budget.with_suffix(".xml"))


def _saveAsText(source: Path, path: Path, delimiter: str) -> None:
    sheet = openpyxl.load_workbook(source, data_only=True).active
    with open(path, "w", encoding="utf-8", newline="") as file:
        for row in sheet.iter_rows(values_only=True):
            row = [v.date().isoformat() if isinstance(v, datetime) else v for v in row]
            csv.writer(file, delimiter=delimiter, lineterminator="\n").writerow(row)


def _saveAsXml(source: Path, path: Path) -> None:
    """Write the older XML format of Excel, where formulas count from their own cell."""

    def relative(match, row, col):
        across, down = column_index_from_string(match[1]) - col, int(match[2]) - row
        return f"R{f'[{down}]' if down else ''}C{f'[{across}]' if across else ''}"

    formulas, results = openpyxl.load_workbook(source), openpyxl.load_workbook(source, data_only=True)
    lines = ['<?xml version="1.0"?>', '<?mso-application progid="Excel.Sheet"?>',
             '<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"',
             ' xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">']
    for sheet in formulas:
        lines += [f' <Worksheet ss:Name="{escape(sheet.title)}">', "  <Table>"]
        for cells in sheet.iter_rows():
            lines.append(f'   <Row ss:Index="{cells[0].row}">')
            for cell in cells:
                value = results[sheet.title][cell.coordinate].value
                if value is None:
                    continue

                formula = ""
                if cell.data_type == "f":
                    text = re.sub(
                        r"\b([A-Z]+)(\d+)\b", lambda m: relative(m, cell.row, cell.column), cell.value
                    )
                    formula = f' ss:Formula="{escape(text)}"'

                kind = "String" if isinstance(value, str) else "Number"
                lines.append(f'    <Cell ss:Index="{cell.column}"{formula}>'
                             f'<Data ss:Type="{kind}">{escape(str(value))}</Data></Cell>')

            lines.append("   </Row>")

        lines += ["  </Table>", " </Worksheet>"]

    path.write_text("\n".join([*lines, "</Workbook>", ""]), encoding="utf-8")


class Book:
    """A workbook with the few formats the samples need."""

    def __init__(self, path: Path):
        self.book = xlsxwriter.Workbook(str(path))
        self.title = self.book.add_format({"bold": True, "font_size": 14})
        self.head = self.book.add_format({"bold": True, "bg_color": "#D9E5E8", "bottom": 1})
        self.money = self.book.add_format({"num_format": "#,##0"})
        self.price = self.book.add_format({"num_format": "#,##0.00"})
        self.bold = self.book.add_format({"bold": True, "num_format": "#,##0", "top": 1})
        self.date = self.book.add_format({"num_format": "yyyy-mm-dd"})

    def sheet(self, name: str):
        sheet = self.book.add_worksheet(name)
        sheet.set_column(0, 0, 20)
        sheet.set_column(1, 8, 13)

        return sheet


def _budget(path: Path, is_new: bool) -> None:
    lines = {
        "Rent": [8000] * 6,
        "Marketing": [4000, 4000, 4000, 4500, 4500, 5000],
        "Software": [1250, 1250, 1300, 1300, 1300, 1400],
        "Insurance": [600] * 6,
        "Travel": [1200, 900, 1500, 1100, 2000, 1800],
        "Utilities": [710, 690, 640, 520, 430, 410],
        "Office supplies": [300, 250, 320, 280, 310, 290],
        "Consulting": [2500, 0, 2500, 0, 2500, 0],
        "Phone": [180] * 6,
    }
    order = list(lines)
    if is_new:
        lines["Marketing"][2] = 4500
        lines["Training"] = [800, 0, 800, 0, 0, 1600]
        order.insert(3, "Training")
        order.remove("Travel")

    b = Book(path)
    sheet = b.sheet("Budget")
    sheet.write("A1", "Office budget, first half of the year", b.title)
    sheet.write_row("A3", ["Category", *MONTHS, "Total"], b.head)
    row = 3
    for name in order:
        sheet.write(row, 0, name)
        sheet.write_row(row, 1, lines[name], b.money)
        sheet.write_formula(row, 7, f"=SUM(B{row + 1}:G{row + 1})", b.money, sum(lines[name]))
        row += 1

    sheet.write(row, 0, "Total", b.bold)
    grand = 0
    for index in range(6):
        column = "BCDEFG"[index]
        total = sum(lines[name][index] for name in order)
        if is_new and index == 2:
            total = 21300
            sheet.write_number(row, index + 1, total, b.bold)
        else:
            sheet.write_formula(row, index + 1, f"=SUM({column}4:{column}{row})", b.bold, total)

        grand += total

    sheet.write_formula(row, 7, f"=SUM(B{row + 1}:G{row + 1})", b.bold, grand)

    summary = b.sheet("Summary")
    summary.write_row("A1", ["Item", "Value"], b.head)
    summary.write("A2", "Total spend")
    summary.write_formula("B2", f"=Budget!H{row + 1}", b.money, grand)
    summary.write("A3", "Average per month")
    summary.write_formula("B3", "=B2/6", b.money, grand / 6)
    summary.write("A4", "Approved by")
    summary.write("B4", "Finance director" if is_new else "Office manager")
    b.book.close()


def _employees(path: Path, is_new: bool) -> None:
    people = [
        [1001, "Ada Sample", "Finance", date(2019, 3, 4), 58000],
        [1002, "Ben Example", "Sales", date(2020, 6, 15), 49500],
        [1003, "Cleo Placeholder", "Sales", date(2018, 1, 8), 61000],
        [1004, "Dan Fictional", "IT", date(2021, 9, 1), 55000],
        [1005, "Eva Invented", "HR", date(2017, 11, 20), 53000],
        [1006, "Finn Madeup", "IT", date(2022, 2, 14), 47000],
        [1007, "Gia Pretend", "Sales", date(2020, 6, 15), 50500],
        [1008, "Hugo Mockup", "Finance", date(2016, 5, 2), 72000],
        [1009, "Iris Dummy", "HR", date(2023, 4, 3), 44000],
        [1010, "Jon Testcase", "Sales", date(2015, 8, 24), 68000],
        [1011, "Kim Specimen", "IT", date(2024, 1, 15), 46000],
    ]
    end = 12  # last row that the total counts
    if is_new:
        people[2][2] = "Marketing"
        people[5][4] = 51000
        people = [p for p in people if p[0] != 1008]
        people.append([1012, "Lea Standin", "Finance", date(2026, 10, 1), 57000])
        end = 11

    b = Book(path)
    sheet = b.sheet("Employees")
    sheet.write_row("A1", ["Employee ID", "Name", "Department", "Start date", "Salary"], b.head)
    row = 1
    counted = 0
    for person in people:
        sheet.write_row(row, 0, person[:3])
        sheet.write_datetime(row, 3, person[3], b.date)
        sheet.write_number(row, 4, person[4], b.money)
        row += 1
        if row <= end:
            counted += person[4]

    sheet.write(row, 0, "Total payroll", b.bold)
    sheet.write_formula(row, 4, f"=SUM(E2:E{end})", b.bold, counted)
    b.book.close()


def _priceList(path: Path, is_new: bool) -> None:
    items = [
        ["SKU-101", "Desk lamp", 34.9, 120],
        ["SKU-102", "Office chair", 129, 40],
        ["SKU-103", "Standing desk", 449, 15],
        ["SKU-104", "Monitor arm", 89.5, 60],
        ["SKU-105", "USB hub", 24.5, 200],
        ["SKU-106", "Whiteboard", 75, 25],
        ["SKU-107", "Paper shredder", 99, 18],
        ["SKU-108", "Label printer", 159, 22],
    ]
    if is_new:
        items[1][2] = 139
        items.sort(key=lambda item: -item[2])

    b = Book(path)
    sheet = b.sheet("Prices")
    header = ["SKU", "Product", "Price", "In stock" if is_new else "Qty", "Stock value"]
    sheet.write_row("A1", header + (["Supplier"] if is_new else []), b.head)
    for row, (sku, name, price, stock) in enumerate(items, 1):
        sheet.write_row(row, 0, [sku, name])
        if is_new and sku == "SKU-105":
            sheet.write_string(row, 2, "24.50")
        else:
            sheet.write_number(row, 2, price, b.price)

        sheet.write_number(row, 3, stock)
        sheet.write_formula(row, 4, f"=C{row + 1}*D{row + 1}", b.price, price * stock)
        if is_new:
            sheet.write(row, 5, "Northwind Demo" if row % 2 else "Sample Supply Co")

    if not is_new:
        old = b.sheet("Old prices")
        old.write_row("A1", ["SKU", "Price in 2024"], b.head)
        for row, item in enumerate(items, 1):
            old.write_row(row, 0, [item[0], round(item[2] * 0.9, 2)])

    b.book.close()


if __name__ == "__main__":
    makeAll(Path(sys.argv[1]) if len(sys.argv) > 1 else HERE)
