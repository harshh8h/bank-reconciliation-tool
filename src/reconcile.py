"""Bank reconciliation tool.

Compares a cash book export with a bank statement export, finds the lines
that do not match, and builds the reconciliation statement that shows
whether the two agree.

Usage:

    python3 src/reconcile.py data/cash_book.csv data/bank_statement.csv 3250.00 3250.00

The last two numbers are the opening balances: the cash book first, then
the bank statement. Money in is a positive amount, money out is negative.

Exit code is 0 when the reconciliation agrees and 1 when it does not, so
the script can be used in an automated check.
"""

import csv
import sys
from datetime import datetime

# How many days apart a cash book line and a bank statement line can be and
# still count as the same transaction. A cheque normally clears within a few
# days, so anything inside this window is treated as timing, not an error.
DAY_TOLERANCE = 5


def read_lines(path):
    """Read a CSV file and return a list of rows as dictionaries."""
    rows = []
    with open(path, newline="", encoding="utf-8") as handle:
        for row in csv.DictReader(handle):
            row["date"] = datetime.strptime(row["date"].strip(), "%Y-%m-%d").date()
            row["amount"] = round(float(row["amount"]), 2)
            row["reference"] = row["reference"].strip()
            row["description"] = row["description"].strip()
            rows.append(row)
    return rows


def money(value):
    """Format a number the way an accountant writes it: (1,000.00) is minus."""
    if value < 0:
        return "(" + format(abs(value), ",.2f") + ")"
    return format(value, ",.2f")


def totals(rows):
    """Return (money in, money out) for a list of lines."""
    money_in = sum(row["amount"] for row in rows if row["amount"] > 0)
    money_out = sum(-row["amount"] for row in rows if row["amount"] < 0)
    return round(money_in, 2), round(money_out, 2)


def match_lines(cash_book, statement, day_tolerance=DAY_TOLERANCE):
    """Match cash book lines to bank statement lines.

    Reference first, because two different cheques can be for the same
    amount. Then amount plus a date window, because a cheque often clears
    a few days after it was written.

    Returns four things: the pairs that agree, the pairs where the reference
    matches but the amount does not, the cash book lines with no match, and
    the bank statement lines with no match.
    """
    matched = []
    amount_differs = []
    cash_used = [False] * len(cash_book)
    bank_used = [False] * len(statement)

    # Pass 1: same reference.
    for i, cb in enumerate(cash_book):
        if not cb["reference"]:
            continue
        for j, bs in enumerate(statement):
            if bank_used[j] or bs["reference"] != cb["reference"]:
                continue
            if abs(cb["amount"] - bs["amount"]) < 0.005:
                matched.append((i, j))
            else:
                amount_differs.append((i, j))
            cash_used[i] = True
            bank_used[j] = True
            break

    # Pass 2: same amount, dates close together.
    for i, cb in enumerate(cash_book):
        if cash_used[i]:
            continue
        for j, bs in enumerate(statement):
            if bank_used[j]:
                continue
            days_apart = abs((cb["date"] - bs["date"]).days)
            if abs(cb["amount"] - bs["amount"]) < 0.005 and days_apart <= day_tolerance:
                matched.append((i, j))
                cash_used[i] = True
                bank_used[j] = True
                break

    cash_only = [i for i, used in enumerate(cash_used) if not used]
    bank_only = [j for j, used in enumerate(bank_used) if not used]
    return matched, amount_differs, cash_only, bank_only


def find_duplicates(cash_book, matched, cash_only):
    """Cash book lines that repeat a line which already matched.

    A payment entered twice looks exactly like this: one copy matches the
    bank, the other copy is left over.
    """
    seen = set()
    for i, _ in matched:
        seen.add((cash_book[i]["reference"], cash_book[i]["amount"]))
    duplicates = []
    for i in cash_only:
        if (cash_book[i]["reference"], cash_book[i]["amount"]) in seen:
            duplicates.append(i)
    return duplicates


def build_reconciliation(cash_book, statement, cash_only, bank_only,
                         cash_opening, bank_opening):
    """Work out the two adjusted balances."""
    cash_in, cash_out = totals(cash_book)
    bank_in, bank_out = totals(statement)

    cash_closing = round(cash_opening + cash_in - cash_out, 2)
    bank_closing = round(bank_opening + bank_in - bank_out, 2)

    # Money that reached the bank but is not in the cash book yet.
    bank_only_in = round(sum(statement[j]["amount"] for j in bank_only
                             if statement[j]["amount"] > 0), 2)
    bank_only_out = round(sum(-statement[j]["amount"] for j in bank_only
                              if statement[j]["amount"] < 0), 2)

    # Money recorded in the cash book that has not reached the bank yet.
    unpresented = round(sum(-cash_book[i]["amount"] for i in cash_only
                            if cash_book[i]["amount"] < 0), 2)
    outstanding = round(sum(cash_book[i]["amount"] for i in cash_only
                            if cash_book[i]["amount"] > 0), 2)

    adjusted_cash_book = round(cash_closing + bank_only_in - bank_only_out, 2)
    adjusted_bank = round(bank_closing - unpresented + outstanding, 2)

    return {
        "cash_closing": cash_closing,
        "bank_closing": bank_closing,
        "bank_only_in": bank_only_in,
        "bank_only_out": bank_only_out,
        "unpresented": unpresented,
        "outstanding": outstanding,
        "adjusted_cash_book": adjusted_cash_book,
        "adjusted_bank": adjusted_bank,
        "difference": round(adjusted_cash_book - adjusted_bank, 2),
    }


def print_report(cash_book, statement, matched, amount_differs,
                 cash_only, bank_only, duplicates, result,
                 cash_opening, bank_opening):
    """Print the whole reconciliation to the screen."""
    print("BANK RECONCILIATION")
    print("=" * 66)
    print("Cash book lines:      " + str(len(cash_book)))
    print("Bank statement lines: " + str(len(statement)))
    print("Matched:              " + str(len(matched)))
    print()

    print("IN THE BANK STATEMENT BUT NOT IN THE CASH BOOK (" + str(len(bank_only)) + ")")
    if not bank_only:
        print("  none")
    for j in bank_only:
        line = statement[j]
        print("  " + str(line["date"]) + "  " + line["reference"].ljust(10)
              + line["description"][:34].ljust(36) + money(line["amount"]).rjust(12))
    print()

    print("IN THE CASH BOOK BUT NOT IN THE BANK STATEMENT (" + str(len(cash_only)) + ")")
    if not cash_only:
        print("  none")
    for i in cash_only:
        line = cash_book[i]
        print("  " + str(line["date"]) + "  " + line["reference"].ljust(10)
              + line["description"][:34].ljust(36) + money(line["amount"]).rjust(12))
    print()

    if amount_differs:
        print("SAME REFERENCE, DIFFERENT AMOUNT (" + str(len(amount_differs)) + ")")
        for i, j in amount_differs:
            out_by = round(cash_book[i]["amount"] - statement[j]["amount"], 2)
            print("  " + cash_book[i]["reference"] + ": cash book "
                  + money(cash_book[i]["amount"]) + ", bank statement "
                  + money(statement[j]["amount"]) + ", out by " + money(out_by))
        print()

    if duplicates:
        print("POSSIBLE DUPLICATE ENTRIES IN THE CASH BOOK (" + str(len(duplicates)) + ")")
        for i in duplicates:
            line = cash_book[i]
            print("  " + str(line["date"]) + "  " + line["reference"] + "  "
                  + money(line["amount"]) + "  " + line["description"][:34])
        print()

    print("RECONCILIATION")
    print("-" * 66)
    print("Balance per cash book".ljust(46) + money(result["cash_closing"]).rjust(18))
    print("Add: receipts in the bank, not in the cash book".ljust(46)
          + money(result["bank_only_in"]).rjust(18))
    print("Less: payments in the bank, not in the cash book".ljust(46)
          + money(-result["bank_only_out"]).rjust(18))
    print("= Adjusted cash book balance".ljust(46)
          + money(result["adjusted_cash_book"]).rjust(18))
    print()
    print("Balance per bank statement".ljust(46) + money(result["bank_closing"]).rjust(18))
    print("Less: cheques written, not yet presented".ljust(46)
          + money(-result["unpresented"]).rjust(18))
    print("Add: lodgements made, not yet credited".ljust(46)
          + money(result["outstanding"]).rjust(18))
    print("= Adjusted bank balance".ljust(46)
          + money(result["adjusted_bank"]).rjust(18))
    print("-" * 66)

    if abs(result["difference"]) < 0.005:
        print("RESULT: agrees. The two adjusted balances are the same.")
    else:
        print("RESULT: does not agree. Unexplained difference "
              + money(result["difference"]))
        if amount_differs or duplicates:
            print("Some of that difference is not timing. Check the items listed above.")


def main(argv):
    if len(argv) != 5:
        print(__doc__)
        return 2

    cash_book = read_lines(argv[1])
    statement = read_lines(argv[2])
    cash_opening = float(argv[3])
    bank_opening = float(argv[4])

    matched, amount_differs, cash_only, bank_only = match_lines(cash_book, statement)
    duplicates = find_duplicates(cash_book, matched, cash_only)
    result = build_reconciliation(cash_book, statement, cash_only, bank_only,
                                  cash_opening, bank_opening)

    print_report(cash_book, statement, matched, amount_differs, cash_only,
                 bank_only, duplicates, result, cash_opening, bank_opening)

    return 0 if abs(result["difference"]) < 0.005 else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv))
