# Bank reconciliation tool

Takes a cash book export and a bank statement export for the same month, matches them line by line, and produces the reconciliation statement that shows whether the two agree.

Two versions of the same logic:

- **Excel** workbook, formulas only, no macros: `excel/Bank_Reconciliation_Tool.xlsx`
- **Python** script, standard library only, nothing to install: `src/reconcile.py`

![Reconciliation sheet](docs/reconciliation-sheet.png)

## Why this exists

Month end in most finance teams starts here. The cash book says one balance, the bank says another, and somebody has to prove why. There are only four reasons the two ever differ:

1. **Timing, payments:** a cheque written in the cash book that has not cleared the bank yet.
2. **Timing, receipts:** a lodgement made that has not been credited yet.
3. **Only the bank knows:** charges, interest, direct debits, a customer paying straight into the account.
4. **Mistakes:** the wrong amount, the wrong account, or the same entry made twice.

A reconciliation is finished when the two *adjusted* balances are equal. Anything left over is a difference to explain, not to force to zero.

## What is in the repo

```
data/          two sample months, fictional, as CSV
excel/         the Excel version, with live formulas
src/           the Python version
tools/         the script that builds the Excel workbook from the CSVs
docs/          a screenshot of the finished reconciliation
```

## Quick start

Excel: open `excel/Bank_Reconciliation_Tool.xlsx`. The Cash Book and Bank Statement sheets carry two checks per line: column E asks whether the other side has a line with the same reference and the same amount, and column F asks only about the reference. The Reconciliation sheet adds both sides up with `SUMIF` and `SUMIFS` and adjusts only for the lines that are on one side and nowhere on the other. Change any amount and the difference at the bottom changes with it; put it back and the difference goes away.

Python:

```
python3 src/reconcile.py data/cash_book.csv data/bank_statement.csv 3250.00 3250.00
```

The last two numbers are the opening balances, cash book first, then the bank statement. Money in is positive, money out is negative. The script exits 0 when the month agrees and 1 when it does not, so it can be used as a check.

## The sample month: December 2026

| | |
|---|---|
| Balance per cash book | 3,122.10 |
| Add: receipts in the bank, not in the cash book | 532.60 |
| Less: payments in the bank, not in the cash book | (180.00) |
| **Adjusted cash book balance** | **3,474.70** |
| Balance per bank statement | 3,666.10 |
| Less: cheques written, not yet presented | (831.40) |
| Add: lodgements made, not yet credited | 640.00 |
| **Adjusted bank balance** | **3,474.70** |

Four items were on the statement but not in the cash book: a customer paying an invoice straight into the account, bank charges, an insurance direct debit, and interest. Three were in the cash book but not yet at the bank: two unpresented cheques and one lodgement made on 23 December.

## A month that does not agree: January 2027

`data/cash_book_errors.csv` and `data/bank_statement_errors.csv` are a second month with real errors in it, not just timing:

- invoice INV2001 is 540.00 in the cash book and 450.00 on the statement, out by 90.00
- cheque CHQ2004 for 288.00 was entered twice in the cash book

The tool reports a difference of 90.00 and lists the duplicate as a separate exception. Fix the amount and the next difference appears, which is how a real reconciliation behaves.

## How the matching works

Both versions separate timing from mistakes, because the two need different answers: timing clears itself, a mistake needs correcting.

In Excel, a line is a timing item only when its reference appears nowhere on the other side. If the reference is found but the amount is different, the line goes into a separate "same reference, different amount" figure, which is the difference that will not clear on its own.

The Python script follows the same logic and prints every exception line by line, with a duplicate check on top:

1. **Same reference first.** Two different cheques can be for the same amount, so a shared reference is the stronger evidence.
2. **Then same amount, dates within five days.** A cheque normally clears within a few days, so this catches the timing items that have no useful reference.
3. **Whatever is left over is an exception.** It is printed with its date, reference and amount so a person can look at it.
4. **Then a duplicate check, in the Python version only.** If an unmatched cash book line repeats a reference and amount that already matched, it is flagged as a possible double entry.

## Limits

- One account, one currency, one month at a time.
- No partial payments or one payment covering several invoices.
- It flags corrections, it does not post them. The judgement stays with the person doing the reconciliation.
- The five day matching window is a judgement call. Too wide and it hides errors, too narrow and it flags good matches.
- The Excel version does not look for duplicate entries. That check is in the Python script only.
- Neither version tries to work out which account an entry should have gone to. It tells you what does not match, not why.

## What I took from building it

The matching is the easy part. Deciding whether a difference is timing, a bank item, or a mistake is the actual work, and the tool only helps if it shows its evidence: which line, which amount, which reference. That is also the part an interviewer asks about.
