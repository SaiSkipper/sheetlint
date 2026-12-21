"""Builds examples/quarterly-budget.xlsx: a small budget with the kinds of mistakes people make.

Run it, then open and save the file in Excel or LibreOffice so the results are calculated:

    python examples/make_example.py
    soffice --headless --convert-to xlsx --outdir examples examples/quarterly-budget.xlsx
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

wb = Workbook()
sales = wb.active
sales.title = "Sales"
sales.append(["Product", "Units", "Price", "Revenue", "Revenue + VAT"])
rows = [
    ("Desk", 12, 140),
    ("Chair", 30, 65),
    ("Lamp", "45", 22),  # units typed as text
    ("Shelf", 8, 95),
    ("Monitor", 15, 180),
    ("Cable", 120, 4),
]
for i, (product, units, price) in enumerate(rows, start=2):
    sales.append([product, units, price, f"=B{i}*C{i}", f"=D{i}*1.16"])  # VAT rate written into the formula
sales["D5"] = 760  # a formula typed over with a number
sales["D6"] = "=B6*C6+50"  # one formula changed by hand
sales["A9"] = "Total"
sales["B9"] = "=SUM(B2:B7)"
sales["D9"] = "=SUM(D2:D6)"  # stops one row short
sales["E9"] = "=SUM(E2:E7)"
for cell in ("A1", "B1", "C1", "D1", "E1", "A9"):
    sales[cell].font = Font(bold=True)

costs = wb.create_sheet("Costs")
costs.append(["Item", "Monthly", "Quarter"])
for i, (item, monthly) in enumerate([("Rent", 900), ("Salaries", 5200), ("Internet", 45), ("Marketing", 0)], start=2):
    costs.append([item, monthly, f"=B{i}*3"])
costs["A7"] = "Share of revenue"
costs["B7"] = "=C3/Sales!D9"
costs["A8"] = "Marketing per unit"
costs["B8"] = "=C5/B5"  # Marketing is 0: #DIV/0!
costs["A9"] = "Marketing share"
costs["B9"] = "=B8/Summary!B4"  # passes the error on

summary = wb.create_sheet("Summary")
summary["A2"] = "Revenue"
summary["B2"] = "=Sales!D9"
summary["A3"] = "Costs"
summary["B3"] = "=SUM(Costs!C2:C5)+B5"
summary["A4"] = "Profit"
summary["B4"] = "=B2-B3"
summary["A5"] = "Bonus pool (10% of profit)"
summary["B5"] = "=B4*0.1"  # profit depends on the bonus, the bonus on the profit: a loop

old = wb.create_sheet("Old rates")
old.sheet_state = "hidden"
old["A1"] = 1.15

wb.save(Path(__file__).with_name("quarterly-budget.xlsx"))
