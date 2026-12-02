"""`Cash Reconciliation` - does the drawer match the sheet?

Three numbers have to agree at the end of a week and almost never
do on the first try: what was collected, what was banked, and what
is physically in the cash box. This page sets them side by side and
says where the difference is.

The online half is the same question asked of the bank: every
transfer and wallet payment recorded here, grouped by channel, to be
read against a statement. Nothing on this page talks to a bank - it
is a worksheet for a person doing the checking, which is the only
honest thing a spreadsheet can be.
"""

from __future__ import annotations

from ..config import (Config, DEPOSIT_NOTE, HONESTY_NOTE,
                      MAX_ROWS_SHOWN, ONLINE_CHANNELS, Palette)
from ..layout import Registry
from ..writer import SheetWriter

NAME = "Cash Reconciliation"
LAST_COL = 8
DEPOSIT_ROWS = MAX_ROWS_SHOWN


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME, tab_color=Palette.deep)

    s.banner("Cash Reconciliation",
             "Collected, banked, and what should still be in the "
             "box - with the difference spelled out.",
             LAST_COL)
    s.set_col(0, 0, 38)
    s.set_col(1, 1, 17)
    s.set_col(2, LAST_COL, 17)

    row = 4
    row = s.field(row, "Count the cash box", 0, style="money",
                  name="CashCounted", help_col=4,
                  help_text="Type what is physically in the drawer "
                            "right now. The line below tells you "
                            "whether it matches.")
    row += 1
    row = s.note(
        row,
        "Everything else on this page is counted from the "
        "registers. The only number you type is the one above - "
        "what you actually counted - because that is the only fact "
        "a spreadsheet cannot work out for itself.",
        LAST_COL, height=30)
    row += 1

    cash_in = ("SUM(SaleCashAtTill)+SUMIFS(PayCash,PayIsMoney,1)")
    cash_out = "SUM(DepCash)"
    online_in = ("SUM(SaleOnlineAtTill)+SUMIFS(PayOnline,PayIsMoney,1)")

    # ------------------------------------------------ cash column --
    row = s.section(row, "Cash", LAST_COL)
    s.table_head(row, 0, ["Line", "Amount", "What it is"],
                 widths=[38, 17, 52])
    head = row
    cash_lines = [
        ("Cash taken at the counter with sales",
         "=ROUND(SUM(SaleCashAtTill),2)",
         "Sales Entry, rows marked Cash"),
        ("Cash taken as later instalments",
         "=ROUND(SUMIFS(PayCash,PayIsMoney,1),2)",
         "Payment History, cash rows - concessions excluded"),
        ("Total cash collected", f"=ROUND({cash_in},2)",
         "Everything that should have gone into the box"),
        ("Cash deposited or handed over", f"=ROUND({cash_out},2)",
         "Deposit Register, cash column"),
        ("Cash that should be in the box",
         f"=ROUND({cash_in}-{cash_out},2)",
         "Collected less deposited"),
        ("Cash counted", "=ROUND(CashCounted,2)",
         "What you typed at the top of this page"),
    ]
    for n, (label, formula, meaning) in enumerate(cash_lines):
        line = head + 1 + n
        style = ("label_bold" if label.startswith("Total")
                 or label.startswith("Cash that") else "label")
        s.write(line, 0, label, fmts.chrome(style))
        s.formula(line, 1, formula, fmts.calc("money"))
        s.write(line, 2, meaning, fmts.chrome("note"))
    gap = head + len(cash_lines) + 1
    s.write(gap, 0, "Difference", fmts.chrome("total_label"))
    s.formula(gap, 1,
              f"=ROUND(CashCounted-({cash_in}-{cash_out}),2)",
              fmts.chrome("total_value"))
    s.write(gap, 2,
            "Positive means more cash than the sheet expects; "
            "negative means less. Either way, find it before you "
            "bank.", fmts.chrome("note"))
    s.cf(f"B{gap + 1}",
         {"type": "cell", "criteria": "!=", "value": 0,
          "fmt": "bad"})
    s.cf(f"B{gap + 1}",
         {"type": "cell", "criteria": "=", "value": 0,
          "fmt": "good"})
    row = gap + 2

    s.write(row, 0, "Cash limit for the counter",
            fmts.chrome("label"))
    s.formula(row, 1, "=CashLimit", fmts.calc("money"))
    s.write(row, 2,
            "From the Settings tab. Undeposited cash above this is "
            "flagged red on the dashboard.", fmts.chrome("note"))
    row += 1
    s.write(row, 0, "Over the limit by", fmts.chrome("label"))
    s.formula(row, 1,
              f"=ROUND(MAX(0,{cash_in}-{cash_out}-CashLimit),2)",
              fmts.calc("money"))
    s.write(row, 2, "Bank it.", fmts.chrome("note"))
    s.cf(f"B{row + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    row += 2

    # ---------------------------------------------- online column --
    row = s.section(row, "Online", LAST_COL)
    row = s.note(
        row,
        "Online money is usually in an account the moment it is "
        "paid, so there is normally nothing to deposit. What this "
        "section is for is the other check: that every online "
        "payment recorded here can be found on the statement, with "
        "a reference against it.",
        LAST_COL, height=34)
    row += 1
    s.table_head(row, 0,
                 ["Channel", "Payments", "Amount", "With reference",
                  "Missing reference"],
                 widths=[28, 13, 17, 16, 18])
    head = row
    for n, channel in enumerate(ONLINE_CHANNELS):
        line = head + 1 + n
        key = f'"{channel}"'
        s.write(line, 0, channel, fmts.calc("text"))
        s.formula(line, 1,
                  f"=COUNTIFS(SaleOnlineVia,{key})+"
                  f"COUNTIFS(PayOnlineVia,{key})",
                  fmts.calc("int"))
        s.formula(line, 2,
                  f"=ROUND(SUMIFS(SaleOnlineAtTill,SaleOnlineVia,"
                  f"{key})+SUMIFS(PayOnline,PayOnlineVia,{key},"
                  f"PayIsMoney,1),2)", fmts.calc("money"))
        s.formula(line, 3,
                  f'=COUNTIFS(SaleOnlineVia,{key},SaleTxnId,"<>")+'
                  f'COUNTIFS(PayOnlineVia,{key},PayTxnId,"<>")',
                  fmts.calc("int"))
        s.formula(line, 4,
                  f'=COUNTIFS(SaleOnlineVia,{key},SaleTxnId,"")+'
                  f'COUNTIFS(PayOnlineVia,{key},PayTxnId,"")',
                  fmts.calc("int"))
    last = head + len(ONLINE_CHANNELS)
    s.calc_row(last + 1, 0,
               ["All channels",
                '=COUNTIFS(SaleMethod,"Online")+'
                'COUNTIFS(PayMethod,"Online")',
                "=ROUND(SUM(SaleOnlineAtTill)+"
                "SUMIFS(PayOnline,PayIsMoney,1),2)",
                '=COUNTIFS(SaleMethod,"Online",SaleTxnId,"<>")+'
                'COUNTIFS(PayMethod,"Online",PayTxnId,"<>")',
                '=COUNTIFS(SaleMethod,"Online",SaleTxnId,"")+'
                'COUNTIFS(PayMethod,"Online",PayTxnId,"")'],
               styles=["total_label", "int", "money", "int", "int"])
    s.cf(f"E{head + 2}:E{last + 2}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    row = last + 3

    s.write(row, 0, "Online collected, all time",
            fmts.chrome("label_bold"))
    s.formula(row, 1, f"=ROUND({online_in},2)", fmts.calc("money"))
    s.write(row, 2,
            "Sales and later instalments together.",
            fmts.chrome("note"))
    row += 1
    s.write(row, 0, "Online moved between accounts",
            fmts.chrome("label"))
    s.formula(row, 1, "=ROUND(SUM(DepOnline),2)", fmts.calc("money"))
    s.write(row, 2,
            "Deposit Register, online column. Zero is the normal "
            "answer.", fmts.chrome("note"))
    row += 2

    # --------------------------------------------- deposit history --
    row = s.section(row, "Recent deposits", LAST_COL)
    s.table_head(row, 0,
                 ["Date", "Reference", "Type", "Cash", "Online",
                  "Total", "Account", "Verified"],
                 widths=[13, 20, 12, 15, 15, 15, 22, 11])
    head = row
    for n in range(1, DEPOSIT_ROWS + 1):
        line = head + n
        # newest first: rank n counts deposits dated after this one
        match = f"MATCH({n},DepRecentRank,0)"
        s.formula(line, 0, f'=IFERROR(INDEX(DepDate,{match}),"")',
                  fmts.calc("date"))
        for col, name in [(1, "DepReference"), (2, "DepType")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text"))
        for col, name in [(3, "DepCash"), (4, "DepOnline"),
                          (5, "DepTotal")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})*1,"")',
                      fmts.calc("money"))
        s.formula(line, 6,
                  f'=IFERROR(INDEX(DepAccount,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 7,
                  f'=IFERROR(INDEX(DepVerified,{match})&"","")',
                  fmts.calc("flag"))
    last = head + DEPOSIT_ROWS
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "text", "criteria": "containing", "value": "No",
          "fmt": "warn"})
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "text", "criteria": "containing", "value": "Yes",
          "fmt": "good"})
    s.calc_row(last + 1, 0,
               ["All deposits", "", "", "=ROUND(SUM(DepCash),2)",
                "=ROUND(SUM(DepOnline),2)",
                "=ROUND(SUM(DepTotal),2)", "",
                '=COUNTIFS(DepIsVerified,0)&" unverified"'],
               styles=["total_label", "text", "text", "money",
                       "money", "money", "text", "text"])
    row = last + 3

    # ------------------------------------------- the whole picture --
    row = s.section(row, "Collection against banking, all time",
                    LAST_COL)
    s.table_head(row, 0, ["Line", "Amount", "What it means"],
                 widths=[38, 17, 52])
    head = row
    overall = [
        ("Total sales value", "=ROUND(SUM(SaleValue),2)",
         "What was charged. Not money in hand."),
        ("Total collected", "=ROUND(SUM(SalePaidTotal),2)",
         "What families have actually paid"),
        ("Still owed", "=ROUND(SUM(SaleOwed),2)",
         "The gap, and the reason the pending list exists"),
        ("Credit owed back", "=ROUND(SUM(SaleCredit),2)",
         "Overpayments held"),
        ("Total banked", "=ROUND(SUM(DepTotal),2)",
         "Deposits only - never added to sales"),
        ("Cash still at the counter",
         f"=ROUND({cash_in}-{cash_out},2)",
         "Should be in the box"),
        ("Collection rate",
         '=IFERROR(ROUND(SUM(SalePaidTotal)/SUM(SaleValue),4),"")',
         "Against the target on the Settings tab"),
    ]
    for n, (label, formula, meaning) in enumerate(overall):
        line = head + 1 + n
        style = "percent0" if label == "Collection rate" else "money"
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1, formula, fmts.calc(style))
        s.write(line, 2, meaning, fmts.chrome("note"))
    row = head + len(overall) + 2

    row = s.note(row, DEPOSIT_NOTE, LAST_COL, height=46)
    row += 1
    row = s.note(row, HONESTY_NOTE, LAST_COL, height=46)

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
