"""`Getting Started` - twenty minutes, then the counter can open.

Written for the person who will actually use this: whoever is
sitting at the uniform counter on the first morning of term with a
queue in front of them. Not a feature list - an order of work.
"""

from __future__ import annotations

from ..config import (BALANCE_NOTE, Config, DEPOSIT_NOTE, DISCLAIMER,
                      DUPLICATE_NOTE, HONESTY_NOTE, Palette,
                      PRIVACY_NOTE, RECEIPT_NOTE, STOCK_NOTE)
from ..layout import Registry
from ..writer import SheetWriter

NAME = "Getting Started"
LAST_COL = 9


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.accent)

    s.banner("Getting Started",
             "Twenty minutes of setting up, then the counter can "
             "open.",
             LAST_COL)
    s.set_col(0, 0, 4)
    s.set_col(1, 1, 30)
    s.set_col(2, LAST_COL, 15)

    row = 4
    row = s.note(
        row,
        "This workbook replaces the uniform register, the receipt "
        "book and the cash sheet with one file. White cells are "
        "yours to type in. Everything shaded is a formula and is "
        "locked - the password is on the listing page you "
        "downloaded this from, and you only need it if you want to "
        "change the calculations themselves.",
        LAST_COL, height=44)
    row += 1

    # ------------------------------------------------- first hour --
    row = s.section(row, "Set it up once", LAST_COL)
    row = s.bullets(row, [
        "1.  Settings & Lists - put your school's name, address and "
        "phone number in. They print at the top of every receipt "
        "and every report.",
        "2.  Settings & Lists - check the class names and sections "
        "against your own. 'Class 1' to 'Class 10' and sections A "
        "to E are a starting point, not a rule.",
        "3.  Price List - type the sale price for every size you "
        "sell. This is the only place in the workbook a price is "
        "typed, and every sale reads it.",
        "4.  Price List - put the cost price in too. It is what "
        "the stock valuation and the margin column use, and nobody "
        "outside the office ever sees it.",
        "5.  Inventory - type the opening stock for each size: what "
        "is physically on the shelf today. Type it once. After "
        "that, deliveries go on the Stock Receipts tab.",
        "6.  Settings & Lists - set the low stock level, the chase "
        "window and the cash limit to numbers that mean something "
        "at your school.",
    ], LAST_COL)
    row += 1

    # ------------------------------------------------ every sale --
    row = s.section(row, "Every sale, at the counter", LAST_COL)
    row = s.bullets(row, [
        "Go to Sales Entry and fill in the first blank row: date, "
        "student name, class, section, size, quantity.",
        "The sale price appears by itself. Do not type over it - if "
        "it is wrong, the Price List is wrong.",
        "Type what the family hands over in 'Amount received'. If "
        "they pay nothing today, leave it at zero.",
        "Choose Cash or Online. For an online payment, paste the "
        "transaction reference - the reconciliation tab reads it.",
        "The balance, the status and the colour all appear on "
        "their own. Green is paid, yellow is part paid, red is "
        "owing or overpaid.",
        "To give the parent a receipt: go to Print Receipt, pick "
        "the Sale ID, press Ctrl+P.",
    ], LAST_COL)
    row += 1

    # ------------------------------------------ the second payment --
    row = s.section(row, "When a family comes back to pay",
                    LAST_COL)
    row = s.note(row, BALANCE_NOTE, LAST_COL, height=44)
    row += 1
    row = s.bullets(row, [
        "Do NOT edit the original sale. It records what happened on "
        "the day it happened, and changing it rewrites the daily "
        "report for that day.",
        "Go to Payment History and add a row: today's date, the "
        "Sale ID from their receipt, the amount, cash or online.",
        "The balance on the sale closes itself, and today's "
        "collection report picks the money up on today.",
        "Can't find their Sale ID? Student Search - type the name, "
        "the class and the section, and every purchase they have "
        "made is listed with its ID.",
    ], LAST_COL)
    row += 1

    # ------------------------------------------------ end of day --
    row = s.section(row, "At the end of the day", LAST_COL)
    row = s.bullets(row, [
        "Daily Summary - set the date at the top. It shows the "
        "day's sales, the day's collection, the cash and online "
        "split, and what should be in the drawer.",
        "Print the collection report at the bottom of that page and "
        "sign it with whoever takes the money.",
        "Deposit Register - add a row for the money you hand over: "
        "the date, a reference, how much cash, which account.",
        "Cash Reconciliation - count the box, type the figure, and "
        "the difference line tells you whether it agrees.",
    ], LAST_COL)
    row += 1

    # -------------------------------------------------- every week --
    row = s.section(row, "Once a week", LAST_COL)
    row = s.bullets(row, [
        "Pending Payments - print the reminder list and give the "
        "class-wise sections to the class teachers.",
        "Inventory - look at the red and amber rows and order what "
        "is running out. The suggested quantity is a starting "
        "point.",
        "Dashboard - the 'What needs doing' table at the bottom "
        "counts everything the workbook thinks needs attention, "
        "tab by tab.",
        "Audit Trail - check that every concession and correction "
        "made this week has a reason written next to it.",
    ], LAST_COL)
    row += 1

    # ------------------------------------------------- the tabs ----
    row = s.section(row, "What each tab is for", LAST_COL)
    s.table_head(row, 0, ["", "Tab", "What it does"],
                 widths=[4, 24, 76])
    head = row
    tabs = [
        ("Dashboard", "Everything on one screen. Nothing typed."),
        ("Getting Started", "This page."),
        ("Settings & Lists", "Your school, your thresholds, your "
                             "drop-down lists."),
        ("Sales Entry", "The main sheet. One row per uniform sold."),
        ("Payment History", "Later payments, refunds and "
                            "corrections against a sale."),
        ("Price List", "The price of every size. The only place a "
                       "price is typed."),
        ("Daily Summary", "One day, with a printable collection "
                          "report."),
        ("Print Receipt", "A receipt for one sale, ready to print."),
        ("Student Search", "Find a child; see what they bought and "
                           "what they owe."),
        ("Student Statement", "A printable account for one "
                              "student."),
        ("Pending Payments", "The reminder list, oldest balance "
                             "first."),
        ("Deposit Register", "Money handed to the office or banked. "
                             "Never counted as sales."),
        ("Cash Reconciliation", "Collected against banked against "
                                "counted."),
        ("Inventory", "Stock by size, calculated not typed."),
        ("Stock Receipts", "Deliveries in, write-offs out, "
                           "corrections."),
        ("Sales Reports", "Size-wise, class-wise, month by month."),
        ("Audit Trail", "Every correction, with its reason."),
    ]
    for n, (tab, what) in enumerate(tabs):
        line = head + 1 + n
        s.write(line, 1, tab, fmts.chrome("label_bold"))
        s.merge(line, 2, LAST_COL, what, fmts.chrome("note"))
    row = head + len(tabs) + 2

    # ------------------------------------------- google sheets ----
    row = s.section(row, "Using this in Google Sheets", LAST_COL)
    row = s.bullets(row, [
        "File > Import > Upload, and choose 'Replace spreadsheet'. "
        "Every formula in this workbook is one Google Sheets "
        "understands - there are no dynamic arrays, no XLOOKUP and "
        "no macros anywhere in it.",
        "The drop-downs, the conditional colours and the named "
        "ranges all come across. The sheet protection does not: "
        "Google handles protection differently, so re-apply it with "
        "Data > Protect sheets and ranges if you need it.",
        "Print ranges survive the import. The daily report, the "
        "receipt, the statement and the pending list all still "
        "print on one page.",
        "Everything stays the same size - no feature in this file "
        "depends on a desktop version of Excel.",
    ], LAST_COL)
    row += 1

    # ---------------------------------------------- the honest bit --
    row = s.section(row, "What this workbook does not do", LAST_COL)
    row = s.note(row, HONESTY_NOTE, LAST_COL, height=50)
    row += 1
    row = s.note(row, DEPOSIT_NOTE, LAST_COL, height=50)
    row += 1
    row = s.note(row, STOCK_NOTE, LAST_COL, height=52)
    row += 1
    row = s.note(row, DUPLICATE_NOTE, LAST_COL, height=42)
    row += 1
    row = s.note(row, RECEIPT_NOTE, LAST_COL, height=42)
    row += 1
    row = s.note(row, PRIVACY_NOTE, LAST_COL, height=50)
    row += 1
    row = s.note(row, DISCLAIMER, LAST_COL, height=50)
    row += 1

    row = s.section(row, "If something looks wrong", LAST_COL)
    row = s.bullets(row, [
        "A sale with no price: the size is blank, or that size has "
        "no price on the Price List.",
        "A payment that changed nothing: the Sale ID does not "
        "match. The Student column on Payment History will say so.",
        "Stock that disagrees with the shelf: a delivery has not "
        "been entered. Add it on Stock Receipts - do not adjust the "
        "opening figure.",
        "A daily total that looks too low: instalments are counted "
        "on the day they arrive, not the day of the sale. Both "
        "figures are on the Daily Summary.",
        "A red cell you do not understand: read the 'What needs "
        "doing' column at the end of that row. It is written in "
        "plain words.",
    ], LAST_COL)

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
