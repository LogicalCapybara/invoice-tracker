# Copyright (c) 2026 James Stewart (LogicalCapybara). All rights reserved. See LICENSE.
"""Builds invoice-tracker.xlsx with made-up customers."""
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import banner

LAST = 300  # last row with formulas
BLUE = PatternFill("solid", fgColor="1240E0")
PALE = PatternFill("solid", fgColor="EEF2FF")
MONEY = "$#,##0.00"

COLUMNS = [("Invoice", 10), ("Customer", 26), ("Job", 26), ("Sent", 14), ("Due", 14), ("Amount", 12),
           ("Paid so far", 12), ("Still owed", 12), ("Status", 12), ("Days late", 10)]

# invoice, customer, job, days since sent, days to pay, amount, paid
SAMPLES = [
    ("1001", "Sample: R. Miller", "Brake pads, front", 45, 30, 240, 240),
    ("1002", "Sample: Oak St Church", "Van oil change", 40, 30, 72, 0),
    ("1003", "Sample: J. Pruitt", "Battery and test", 21, 14, 210, 100),
    ("1004", "Sample: Valley Farms", "Truck AC repair", 12, 30, 385, 0),
    ("1005", "Sample: T. Boone", "Tire rotation", 3, 30, 40, 40),
]


def fill_invoices(ws):
    ws.append([name for name, _ in COLUMNS])
    for cell, (_, width) in zip(ws[1], COLUMNS):
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = BLUE
        cell.alignment = Alignment(vertical="center")
        ws.column_dimensions[cell.column_letter].width = width
    ws.row_dimensions[1].height = 26

    for number, customer, job, age, terms, amount, paid in SAMPLES:
        sent = date.today() - timedelta(days=age)
        ws.append([number, customer, job, sent, sent + timedelta(days=terms), amount, paid])

    for r in range(2, LAST + 1):
        ws[f"H{r}"] = f'=IF(F{r}="","",F{r}-G{r})'
        ws[f"I{r}"] = (f'=IF(F{r}="","",IF(H{r}<=0,"Paid",IF(AND(E{r}<>"",E{r}<TODAY()),"Late",'
                       f'IF(G{r}>0,"Part paid","Waiting"))))')
        ws[f"J{r}"] = f'=IF(I{r}="Late",TODAY()-E{r},"")'
        for col in "DE":
            ws[f"{col}{r}"].number_format = "mmm d, yyyy"
        for col in "FGH":
            ws[f"{col}{r}"].number_format = MONEY

    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:J{LAST}"
    late = FormulaRule(formula=['$I2="Late"'], fill=PatternFill("solid", bgColor="FFD9D6"))
    paid = FormulaRule(formula=['$I2="Paid"'], font=Font(color="6B7280"))
    for rule in (late, paid):
        ws.conditional_formatting.add(f"A2:J{LAST}", rule)
    numbers = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                             showErrorMessage=True, error="Type a number, like 125.50")
    numbers.add(f"F2:G{LAST}")
    ws.add_data_validation(numbers)


def fill_summary(ws):
    ws["A1"] = "Who owes me money?"
    ws["A1"].font = Font(size=22, bold=True)
    totals = [
        ("Still owed in total", f"=SUM(Invoices!H2:H{LAST})", MONEY),
        ("Late right now", f'=SUMIF(Invoices!I2:I{LAST},"Late",Invoices!H2:H{LAST})', MONEY),
        ("Late invoices", f'=COUNTIF(Invoices!I2:I{LAST},"Late")', "0"),
        ("Longest wait past due, in days", f"=MAX(0,Invoices!J2:J{LAST})", "0"),
        ("Collected so far", f"=SUM(Invoices!G2:G{LAST})", MONEY),
    ]
    for r, (label, formula, number_format) in enumerate(totals, 3):
        ws[f"A{r}"], ws[f"B{r}"] = label, formula
        ws[f"A{r}"].fill = ws[f"B{r}"].fill = PALE
        ws[f"B{r}"].font = Font(bold=True, size=14)
        ws[f"B{r}"].number_format = number_format
        ws.row_dimensions[r].height = 26
    ws["A9"] = "Add one row per invoice on the Invoices tab. Status and days late fill in on their own."
    ws["A10"] = (f"The customers are made up. Delete their first seven columns to start. "
                 f"Room for {LAST - 1} invoices. This isn't tax advice.")
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 18
    ws.sheet_view.showGridLines = False


def main():
    banner.show("invoice-tracker: who owes me money?")
    wb = Workbook()
    wb.properties.creator = "James Stewart"
    wb.active.title = "Summary"
    fill_summary(wb.active)
    fill_invoices(wb.create_sheet("Invoices"))
    out = Path(__file__).with_name("invoice-tracker.xlsx")
    wb.save(out)
    print(f"Saved {out.name}")


if __name__ == "__main__":
    main()
