"""Builds excel/Bank_Reconciliation_Tool.xlsx from the two CSV files.

The workbook is the Excel version of src/reconcile.py: the same two lists,
two check columns on each (matched on reference and amount, then reference
only), and a reconciliation sheet built from SUMIF and SUMIFS.

Run from the project folder:

    python3 tools/build_workbook.py
"""

import csv
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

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


def write_list_sheet(sheet, rows, columns, other_sheet):
    """Write a list sheet with the two check columns.

    Column E asks: is there a line on the other side with this reference AND
    this amount? Column F asks only about the reference. A line that is No in
    E but Yes in F has the same reference with a different amount, which is a
    mistake, not a timing difference.
    """
    sheet.append(columns + ["Matched on reference and amount?", "Reference found on the other side?"])
    for cell in sheet[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)

    for row in rows:
        values = []
        for c in columns:
            values.append(float(row[c]) if c == "amount" else row[c])
        sheet.append(values)

    last = sheet.max_row
    for r in range(2, last + 1):
        date_cell = sheet.cell(row=r, column=1)
        date_cell.value = datetime.strptime(date_cell.value, "%Y-%m-%d")
        date_cell.number_format = DATE
        sheet.cell(row=r, column=4).number_format = MONEY

    if other_sheet == "Bank Statement":
        other_ref, other_amt, other_last, my_ref = "C", "D", 16, "B"
    else:
        other_ref, other_amt, other_last, my_ref = "B", "D", 15, "C"

    refs = "'{}'!${}$2:${}${}".format(other_sheet, other_ref, other_ref, other_last)
    amts = "'{}'!${}$2:${}${}".format(other_sheet, other_amt, other_amt, other_last)

    for r in range(2, last + 1):
        sheet.cell(row=r, column=5).value = (
            '=IF(COUNTIFS({refs},${myref}{r},{amts},$D{r})>0,"Yes","No")'
        ).format(refs=refs, amts=amts, myref=my_ref, r=r)
        sheet.cell(row=r, column=6).value = (
            '=IF(COUNTIF({refs},${myref}{r})>0,"Yes","No")'
        ).format(refs=refs, myref=my_ref, r=r)

    widths = {"A": 12, "B": 14, "C": 38, "D": 14, "E": 20, "F": 22}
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
        "1. Cash Book and Bank Statement hold the two lists. Column E checks",
        "   reference and amount together. Column F checks the reference only.",
        "2. Reconciliation adds both sides up and adjusts for the items that are",
        "   only on one side. If the two adjusted balances match, the month agrees.",
        "3. Try breaking it: change one amount in the Cash Book and watch the",
        "   difference appear at the bottom of the Reconciliation sheet. Then put",
        "   it back and watch the difference go away.",
        "",
        "Blue numbers are the opening balances. You can change those too.",
    ]
    for i, text in enumerate(lines, start=2):
        intro.cell(row=i, column=1, value=text)
    intro.column_dimensions["A"].width = 95

    cb = wb.create_sheet("Cash Book")
    write_list_sheet(cb, cash_book, ["date", "reference", "description", "amount"], "Bank Statement")

    bs = wb.create_sheet("Bank Statement")
    write_list_sheet(bs, statement, ["date", "description", "reference", "amount"], "Cash Book")

    rec = wb.create_sheet("Reconciliation")
    rec["A1"] = "Bank Reconciliation - December 2026"
    rec["A1"].font = TITLE_FONT

    def label(row, text, bold=False, top=False):
        cell = rec.cell(row=row, column=1, value=text)
        if bold:
            cell.font = TOTAL_FONT
        if top:
            cell.border = THIN_TOP

    def amount(row, value, bold=False, top=False, fmt=MONEY):
        cell = rec.cell(row=row, column=2, value=value)
        cell.number_format = fmt
        if bold:
            cell.font = TOTAL_FONT
        if top:
            cell.border = THIN_TOP
        return cell

    rec["A3"] = "Cash book"
    rec["A3"].font = SECTION_FONT
    label(4, "Opening balance per cash book")
    amount(4, CASH_OPENING).font = INPUT_FONT
    label(5, "Add: receipts in the month")
    amount(5, "=SUMIF('Cash Book'!$D$2:$D$15,\">0\")")
    label(6, "Less: payments in the month")
    amount(6, "=-SUMIF('Cash Book'!$D$2:$D$15,\"<0\")")
    label(7, "Closing balance per cash book", bold=True, top=True)
    amount(7, "=B4+B5-B6", bold=True, top=True)

    rec["A9"] = "Items in the bank statement that are not in the cash book yet"
    rec["A9"].font = SECTION_FONT
    bank_only = "'Bank Statement'!$D$2:$D$16,'Bank Statement'!$E$2:$E$16,\"No\",'Bank Statement'!$F$2:$F$16,\"No\""
    label(10, "Add: receipts in the bank, not in the cash book")
    amount(10, "=SUMIFS({r},{c},\">0\")".format(r=bank_only, c="'Bank Statement'!$D$2:$D$16"))
    label(11, "Less: payments in the bank, not in the cash book")
    amount(11, "=-SUMIFS({r},{c},\"<0\")".format(r=bank_only, c="'Bank Statement'!$D$2:$D$16"))
    label(12, "Adjusted cash book balance", bold=True, top=True)
    amount(12, "=B7+B10-B11", bold=True, top=True)

    rec["A14"] = "Bank statement"
    rec["A14"].font = SECTION_FONT
    label(15, "Opening balance per bank statement")
    amount(15, BANK_OPENING).font = INPUT_FONT
    label(16, "Add: receipts on the statement")
    amount(16, "=SUMIF('Bank Statement'!$D$2:$D$16,\">0\")")
    label(17, "Less: payments on the statement")
    amount(17, "=-SUMIF('Bank Statement'!$D$2:$D$16,\"<0\")")
    label(18, "Closing balance per bank statement", bold=True, top=True)
    amount(18, "=B15+B16-B17", bold=True, top=True)

    rec["A20"] = "Items in the cash book that have not reached the bank yet"
    rec["A20"].font = SECTION_FONT
    cash_only = "'Cash Book'!$D$2:$D$15,'Cash Book'!$E$2:$E$15,\"No\",'Cash Book'!$F$2:$F$15,\"No\""
    label(21, "Less: cheques written, not yet presented")
    amount(21, "=-SUMIFS({r},{c},\"<0\")".format(r=cash_only, c="'Cash Book'!$D$2:$D$15"))
    label(22, "Add: lodgements made, not yet credited")
    amount(22, "=SUMIFS({r},{c},\">0\")".format(r=cash_only, c="'Cash Book'!$D$2:$D$15"))
    label(23, "Adjusted bank balance", bold=True, top=True)
    amount(23, "=B18-B21+B22", bold=True, top=True)

    rec["A25"] = "Same reference, different amount (a mistake, not timing)"
    rec["A25"].font = SECTION_FONT
    label(26, "Difference on those lines, cash book less statement")
    mismatch = ("'Cash Book'!$D$2:$D$15,'Cash Book'!$E$2:$E$15,\"No\",'Cash Book'!$F$2:$F$15,\"Yes\"")
    mismatch_b = ("'Bank Statement'!$D$2:$D$16,'Bank Statement'!$E$2:$E$16,\"No\",'Bank Statement'!$F$2:$F$16,\"Yes\"")
    amount(26, "=SUMIFS({a})-SUMIFS({b})".format(a=mismatch, b=mismatch_b))

    label(28, "Difference", bold=True)
    amount(28, "=ROUND(B12-B23,2)", bold=True)
    label(29, "Status", bold=True)
    rec["B29"] = '=IF(ABS(B28)<0.005,"Agrees","Does not agree - check the exceptions")'

    rec["A31"] = "Controls"
    rec["A31"].font = SECTION_FONT
    label(32, "Lines in the cash book not on the statement at all")
    rec["B32"] = '=COUNTIFS(\'Cash Book\'!$E$2:$E$15,"No",\'Cash Book\'!$F$2:$F$15,"No")'
    label(33, "Lines on the statement not in the cash book at all")
    rec["B33"] = '=COUNTIFS(\'Bank Statement\'!$E$2:$E$16,"No",\'Bank Statement\'!$F$2:$F$16,"No")'
    label(34, "Lines with the same reference, different amount")
    rec["B34"] = ('=COUNTIFS(\'Cash Book\'!$E$2:$E$15,"No",\'Cash Book\'!$F$2:$F$15,"Yes")'
                  ' +COUNTIFS(\'Bank Statement\'!$E$2:$E$16,"No",\'Bank Statement\'!$F$2:$F$16,"Yes")')

    rec.column_dimensions["A"].width = 52
    rec.column_dimensions["B"].width = 18

    # Print setup: landscape, one page wide, so the PDF and the screenshot in
    # the README show a whole sheet instead of spilling columns onto extra pages.
    for sheet in wb.worksheets:
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth = 1
        sheet.page_setup.fitToHeight = 0
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    rec.page_setup.fitToHeight = 1

    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    build()
