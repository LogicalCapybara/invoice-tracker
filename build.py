# Copyright (c) 2026 James Stewart (DevSlade). All rights reserved. See LICENSE.
"""Builds invoice-tracker.xlsx with made-up customers. Run: python build.py"""
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

import banner

banner.show("invoice-tracker: who owes me money?")

LAST = 300
BLUE, PALE = PatternFill("solid", fgColor="1240E0"), PatternFill("solid", fgColor="EEF2FF")
wb = Workbook()
home, inv = wb.active, wb.create_sheet("Invoices")
home.title = "Summary"

heads = ["Invoice", "Customer", "Job", "Sent", "Due", "Amount", "Paid so far", "Still owed", "Status", "Days late"]
inv.append(heads)
t = date.today()
sample = [("1001", "Sample: R. Miller", "Brake pads, front", 45, 240, 240), ("1002", "Sample: Oak St Church", "Van oil change", 40, 72, 0),
          ("1003", "Sample: J. Pruitt", "Battery and test", 21, 210, 100), ("1004", "Sample: Valley Farms", "Truck AC repair", 12, 385, 0),
          ("1005", "Sample: T. Boone", "Tire rotation", 3, 40, 40)]
for i, (n, c, j, ago, amt, paid) in enumerate(sample, 2):
    sent = t - timedelta(days=ago)
    for col, v in enumerate((n, c, j, sent, sent + timedelta(days=30 if n != "1003" else 14), amt, paid), 1):
        inv.cell(i, col, v)
for r in range(2, LAST + 1):
    inv.cell(r, 8, f'=IF(F{r}="","",F{r}-G{r})')
    inv.cell(r, 9, f'=IF(F{r}="","",IF(H{r}<=0,"Paid",IF(AND(E{r}<>"",E{r}<TODAY()),"Late",IF(G{r}>0,"Part paid","Waiting"))))')
    inv.cell(r, 10, f'=IF(I{r}="Late",TODAY()-E{r},"")')
    for c in (4, 5):
        inv.cell(r, c).number_format = "mmm d, yyyy"
    for c in (6, 7, 8):
        inv.cell(r, c).number_format = "$#,##0.00"
for c in inv[1]:
    c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFF"), BLUE, Alignment(vertical="center")
inv.row_dimensions[1].height = 26
for col, w in zip("ABCDEFGHIJ", (10, 26, 26, 14, 14, 12, 12, 12, 12, 10)):
    inv.column_dimensions[col].width = w
inv.freeze_panes = "C2"
inv.auto_filter.ref = f"A1:J{LAST}"
rng = f"A2:J{LAST}"
inv.conditional_formatting.add(rng, FormulaRule(formula=['$I2="Late"'], fill=PatternFill("solid", bgColor="FFD9D6")))
inv.conditional_formatting.add(rng, FormulaRule(formula=['$I2="Paid"'], font=Font(color="6B7280")))
dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", showErrorMessage=True, error="Type a number, like 125.50")
inv.add_data_validation(dv)
dv.add(f"F2:G{LAST}")

home["A1"] = "Who owes me money?"
home["A1"].font = Font(size=22, bold=True)
rows = [("Still owed in total", f"=SUM(Invoices!H2:H{LAST})", "$#,##0.00"), ("Late right now", f'=SUMIF(Invoices!I2:I{LAST},"Late",Invoices!H2:H{LAST})', "$#,##0.00"),
        ("Late invoices", f'=COUNTIF(Invoices!I2:I{LAST},"Late")', "0"), ("Longest wait past due, in days", f"=MAX(0,Invoices!J2:J{LAST})", "0"),
        ("Collected so far", f"=SUM(Invoices!G2:G{LAST})", "$#,##0.00")]
for i, (label, f, fmt) in enumerate(rows, 3):
    a, b = home.cell(i, 1, label), home.cell(i, 2, f)
    b.number_format, b.font, a.fill, b.fill = fmt, Font(bold=True, size=14), PALE, PALE
    home.row_dimensions[i].height = 26
home["A9"] = "Add one row per invoice on the Invoices tab. Status and days late fill in on their own."
home["A10"] = f"The customers are made up. Delete their first seven columns to start. Room for {LAST - 1} invoices. This isn't tax advice."
home.column_dimensions["A"].width, home.column_dimensions["B"].width = 36, 18
for ws in (home, inv):
    ws.sheet_view.showGridLines = ws is inv
wb.properties.creator = "James Stewart"
out = Path(__file__).with_name("invoice-tracker.xlsx")
wb.save(out)
print(f"Saved {out.name}")
