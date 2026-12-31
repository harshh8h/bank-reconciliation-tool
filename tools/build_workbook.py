"""Builds excel/Bank_Reconciliation_Tool.xlsx from the two CSV files.

The workbook is the Excel version of src/reconcile.py: the same two lists,
a column that checks each line against the other side with COUNTIFS, and a
reconciliation sheet built from SUMIF and SUMIFS.

Run from the project folder:

    python3 tools/build_workbook.py
"""

import csv
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
CASH_BOOK = ROOT / "data" / "cash_book.csv"
STATEMENT = ROOT / "data" / "bank_statement.csv"
OUT = ROOT / "excel" / "Bank_Reconciliation_Tool.xlsx"

CASH_OPENING = 3250.00
BANK_OPENING = 3250.00

MONEY = '#,##0.00;(#,##0.00)'
DATE = 'DD/MM/YYYY'

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
SECTION_FONT = Font(bold=True, size=11, color="1F3864")
TITLE_FONT = Font(bold=True, size=14, color="1F3864")
INPUT_FONT = Font(color="0000CC")
TOTAL_FONT = Font(bold=True)
THIN_TOP = Border(top=Side(style="thin", color="808080"))
BOX = Border(top=Side(style="thin", color="404040"),
             bottom=Side(style="double", color="404040"))


def read_csv(path):
    """Read one of the CSV files into a list of rows."""
    rows = []
    with open(path, newline="", encoding="utf-8") as handle:
        for row in csv.DictReader(handle):
            rows.append(row)
    return rows


def write_list_sheet(sheet, rows, columns, match_column, other_sheet):
    """Write a list sheet with the COUNTIFS check in the last column."""
    sheet.append(columns)
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")

    for row in rows:
        values = []
        for c in columns:
            if c == "amount":
                values.append(float(row[c]))
            else:
                values.append(row[c])
        sheet.append(values)

    last = sheet.max_row
    for r in range(2, last + 1):
        date_cell = sheet.cell(row=r, column=1)
        date_cell.value = datetime.strptime(date_cell.value, "%Y-%m-%d")
        date_cell.number_format = DATE
        sheet.cell(row=r, column=4).number_format = MONEY

    # The check: is this line on the other side, with the same reference and
    # the same amount? COUNTIFS counts the rows that meet both tests.
    if other_sheet == "Bank Statement":
        other_ref, other_amt = "C", "D"
        other_last = 16
        my_ref = "B"
    else:
        other_ref, other_amt = "B", "D"
        other_last = 15
        my_ref = "C"

    other_ref_range = "'{}'!${}$2:${}${}".format(other_sheet, other_ref, other_ref, other_last)
    other_amt_range = "'{}'!${}$2:${}${}".format(other_sheet, other_amt, other_amt, other_last)

    for r in range(2, last + 1):
        formula = (
            '=IF(COUNTIFS({refs},${myref}{r},{amts},$D{r})>0,"Yes","No")'
        ).format(refs=other_ref_range, amts=other_amt_range, myref=my_ref, r=r)
        sheet.cell(row=r, column=5).value = formula

    widths = {"A": 12, "B": 12, "C": 34, "D": 13, "E": 14}
    for letter, width in widths.items():
        sheet.column_dimensions[letter].width = width
    sheet.freeze_panes = "A2"


def build():
    cash_book = read_csv(CASH_BOOK)
    statement = read_csv(STATEMENT)

    wb = Workbook()

    intro = wb.active
    intro.title = "How to use"
    intro["A1"] = "Bank reconciliation tool"
    intro["A1"].font = TITLE_FONT
    lines = [
        "",
        "This workbook checks a cash book against a bank statement and shows",
        "whether the two agree at the end of the month.",
        "",
        "1. Cash Book and Bank Statement hold the two lists. Column E checks each",
        "   line against the other side with COUNTIFS. Yes means it was found.",
        "2. Reconciliation adds up both sides and adjusts for the items that are",
        "   only on one side. If the two adjusted balances match, the month agrees.",
        "3. Try breaking it: change one amount in the Cash Book by 10.00 and watch",
        "   the difference appear at the bottom of the Reconciliation sheet.",
        "",
        "Blue numbers are the opening balances. You can change those too.",
    ]
    for i, text in enumerate(lines, start=2):
        intro.cell(row=i, column=1, value=text)
    intro.column_dimensions["A"].width = 95

    cb = wb.create_sheet("Cash Book")
    write_list_sheet(cb, cash_book, ["date", "reference", "description", "amount"],
                     "E", "Bank Statement")

    bs = wb.create_sheet("Bank Statement")
    write_list_sheet(bs, statement, ["date", "description", "reference", "amount"],
                     "E", "Cash Book")

    rec = wb.create_sheet("Reconciliation")
    rec["A1"] = "Bank Reconciliation - December 2026"
    rec["A1"].font = TITLE_FONT
    rec["A3"] = "Cash book"
    rec["A3"].font = SECTION_FONT

    rows = [
        (4, "Opening balance per cash book", CASH_OPENING, None),
        (5, "Add: receipts in the month", "=SUMIF('Cash Book'!$D$2:$D$15,\">0\")", None),
        (6, "Less: payments in the month", "=-SUMIF('Cash Book'!$D$2:$D$15,\"<0\")", None),
        (7, "Closing balance per cash book", "=B4+B5-B6", "total"),
    ]
    for row, label, value, style in rows:
        rec.cell(row=row, column=1, value=label)
        cell = rec.cell(row=row, column=2, value=value)
        cell.number_format = MONEY
        if style == "total":
            rec.cell(row=row, column=1).font = TOTAL_FONT
            cell.font = TOTAL_FONT
            rec.cell(row=row, column=1).border = THIN_TOP
            cell.border = THIN_TOP

    rec["A9"] = "Items in the bank statement that are not in the cash book yet"
    rec["A9"].font = SECTION_FONT
    rows = [
        (10, "Add: receipts in the bank, not in the cash book",
         "=SUMIFS('Bank Statement'!$D$2:$D$16,'Bank Statement'!$E$2:$E$16,\"No\",'Bank Statement'!$D$2:$D$16,\">0\")"),
        (11, "Less: payments in the bank, not in the cash book",
         "=-SUMIFS('Bank Statement'!$D$2:$D$16,'Bank Statement'!$E$2:$E$16,\"No\",'Bank Statement'!$D$2:$D$16,\"<0\")"),
        (12, "Adjusted cash book balance", "=B7+B10-B11"),
    ]
    for row, label, value in rows:
        rec.cell(row=row, column=1, value=label)
        cell = rec.cell(row=row, column=2, value=value)
        cell.number_format = MONEY
    rec["A12"].font = TOTAL_FONT
    rec["B12"].font = TOTAL_FONT
    rec["A12"].border = THIN_TOP
    rec["B12"].border = THIN_TOP

    rec["A14"] = "Bank statement"
    rec["A14"].font = SECTION_FONT
    rows = [
        (15, "Opening balance per bank statement", BANK_OPENING),
        (16, "Add: receipts on the statement", "=SUMIF('Bank Statement'!$D$2:$D$16,\">0\")"),
        (17, "Less: payments on the statement", "=-SUMIF('Bank Statement'!$D$2:$D$16,\"<0\")"),
        (18, "Closing balance per bank statement", "=B15+B16-B17"),
    ]
    for row, label, value in rows:
        rec.cell(row=row, column=1, value=label)
        cell = rec.cell(row=row, column=2, value=value)
        cell.number_format = MONEY
    rec["B15"].font = INPUT_FONT
    rec["A18"].font = TOTAL_FONT
    rec["B18"].font = TOTAL_FONT
    rec["A18"].border = THIN_TOP
    rec["B18"].border = THIN_TOP

    rec["A20"] = "Items in the cash book that have not reached the bank yet"
    rec["A20"].font = SECTION_FONT
    rows = [
        (21, "Less: cheques written, not yet presented",
         "=-SUMIFS('Cash Book'!$D$2:$D$15,'Cash Book'!$E$2:$E$15,\"No\",'Cash Book'!$D$2:$D$15,\"<0\")"),
        (22, "Add: lodgements made, not yet credited",
         "=SUMIFS('Cash Book'!$D$2:$D$15,'Cash Book'!$E$2:$E$15,\"No\",'Cash Book'!$D$2:$D$15,\">0\")"),
        (23, "Adjusted bank balance", "=B18-B21+B22"),
    ]
    for row, label, value in rows:
        rec.cell(row=row, column=1, value=label)
        cell = rec.cell(row=row, column=2, value=value)
        cell.number_format = MONEY
    rec["A23"].font = TOTAL_FONT
    rec["B23"].font = TOTAL_FONT
    rec["A23"].border = BOX
    rec["B23"].border = BOX

    rec["A25"] = "Difference"
    rec["B25"] = "=ROUND(B12-B23,2)"
    rec["B25"].number_format = MONEY
    rec["A26"] = "Status"
    rec["B26"] = '=IF(ABS(B25)<0.005,"Agrees","Does not agree - check the exceptions")'
    rec["A26"].font = TOTAL_FONT

    rec["A28"] = "Controls"
    rec["A28"].font = SECTION_FONT
    rec["A29"] = "Lines in the cash book not on the statement"
    rec["B29"] = '=COUNTIF(\'Cash Book\'!$E$2:$E$15,"No")'
    rec["A30"] = "Lines on the statement not in the cash book"
    rec["B30"] = '=COUNTIF(\'Bank Statement\'!$E$2:$E$16,"No")'

    rec.column_dimensions["A"].width = 50
    rec.column_dimensions["B"].width = 16

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    build()
