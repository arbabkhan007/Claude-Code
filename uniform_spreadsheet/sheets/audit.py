"""`Audit Trail` - every correction, in the order it happened.

Nothing in this workbook is ever quietly overwritten. A mistyped
amount is corrected with a new row on the Payment History tab; a
stock count that does not match the shelf is corrected with a new
row on the Stock Receipts tab. Both carry a date, a reason and the
name of whoever did it.

This page collects all of them in one list. It exists so that the
question "who changed this and why" has an answer six months later,
which is the only thing that makes a correction trustworthy rather
than suspicious.
"""

from __future__ import annotations

from ..config import Config, MAX_ROWS_SHOWN, Palette
from ..layout import Registry
from ..writer import SheetWriter

NAME = "Audit Trail"
LAST_COL = 8
MONEY_ROWS = MAX_ROWS_SHOWN + 6
STOCK_ROWS = MAX_ROWS_SHOWN


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME, tab_color=Palette.ink)

    s.banner("Audit Trail",
             "Refunds, concessions, corrections and stock "
             "adjustments - every one of them, with a reason.",
             LAST_COL)
    s.set_col(0, 0, 6)
    s.set_col(1, 1, 14)
    for column in range(2, LAST_COL + 1):
        s.set_col(column, column, 17)

    row = 4
    row = s.note(
        row,
        "Nothing on this page is typed. It gathers the rows that "
        "changed something after the fact: Payment History entries "
        "that are not plain payments, and Stock Receipts rows that "
        "are corrections or write-offs. If a row is here, somebody "
        "deliberately made it.",
        LAST_COL, height=32)
    row += 1

    # ------------------------------------------------- the summary --
    row = s.section(row, "Adjustments at a glance", LAST_COL)
    s.kpi(row, 0, "Refunds",
          '=COUNTIFS(PayType,"Refund")', "int",
          note="Money paid back out")
    s.kpi(row, 2, "Refunded",
          '=ROUND(-SUMIFS(PaySigned,PayType,"Refund"),2)', "money")
    s.kpi(row, 4, "Concessions and discounts",
          '=COUNTIFS(PayType,"Concession")+'
          'COUNTIFS(PayType,"Discount")', "int",
          note="Balance reduced, no money moved")
    row = s.kpi(row, 6, "Value conceded",
                '=ROUND(-SUMIFS(PaySigned,PayType,"Concession")-'
                'SUMIFS(PaySigned,PayType,"Discount"),2)', "money")
    row += 1

    s.kpi(row, 0, "Corrections",
          '=COUNTIFS(PayType,"Correction")', "int",
          note="Entries put right")
    s.kpi(row, 2, "Write offs",
          '=COUNTIFS(PayType,"Write off")', "int")
    s.kpi(row, 4, "Stock corrections",
          '=COUNTIFS(RecMoveType,"Stock correction")', "int")
    row = s.kpi(row, 6, "Stock written off",
                '=SUMIFS(RecOut,RecMoveType,'
                '"Damaged - written off")', "int",
                note="Sets")
    row += 1

    s.kpi(row, 0, "Adjustments with no reason given",
          '=COUNTIFS(PayType,"<>Payment",PayReason,"")+'
          'COUNTIFS(RecMoveType,"Stock correction",RecReason,"")',
          "int", note="Each of these needs a sentence")
    row = s.kpi(row, 2, "Duplicate references flagged",
                '=COUNTIF(SaleAlert,"Duplicate -*")+'
                'COUNTIF(PayAlert,"Duplicate -*")+'
                'COUNTIF(DepAlert,"Duplicate -*")+'
                'COUNTIF(RecAlert,"Duplicate -*")', "int",
                note="Look before deleting anything")
    s.cf(f"A{row - 1}:B{row}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    row += 2

    # -------------------------------------------- money adjustments --
    row = s.section(row, "Money adjustments", LAST_COL)
    s.table_head(row, 0,
                 ["#", "Date", "Payment ID", "Against sale",
                  "Student", "Type", "Amount", "Reason",
                  "Recorded by"],
                 widths=[5, 13, 13, 13, 22, 15, 14, 24, 18])
    head = row
    for n in range(1, MONEY_ROWS + 1):
        line = head + n
        match = f"MATCH({n},PayAdjustRank,0)"
        s.formula(line, 0, f'=IF(COUNTIF(PayAdjustRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1, f'=IFERROR(INDEX(PayDate,{match}),"")',
                  fmts.calc("date"))
        for col, name in [(2, "PayId"), (3, "PaySale")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("id"))
        for col, name in [(4, "PayStudent"), (5, "PayType")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text"))
        s.formula(line, 6,
                  f'=IFERROR(INDEX(PaySigned,{match})*1,"")',
                  fmts.calc("money"))
        for col, name in [(7, "PayReason"), (8, "PayReceivedBy")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text"))
    last = head + MONEY_ROWS
    s.cf(f"G{head + 2}:G{last + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "warn"})
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "blanks", "fmt": "bad"})
    row = last + 2
    row = s.note(
        row,
        "A blank reason is coloured red. An adjustment without an "
        "explanation is the one that causes an argument later, and "
        "it takes six words to prevent.",
        LAST_COL, height=28)
    row += 1

    # -------------------------------------------- stock adjustments --
    row = s.section(row, "Stock adjustments", LAST_COL)
    s.table_head(row, 0,
                 ["#", "Date", "Receipt ID", "Size", "Movement",
                  "In", "Out", "Reason", "Checked in by"],
                 widths=[5, 13, 13, 9, 20, 9, 9, 24, 18])
    head = row
    for n in range(1, STOCK_ROWS + 1):
        line = head + n
        match = f"MATCH({n},RecAdjustRank,0)"
        s.formula(line, 0, f'=IF(COUNTIF(RecAdjustRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1, f'=IFERROR(INDEX(RecDate,{match}),"")',
                  fmts.calc("date"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX(RecId,{match})&"","")',
                  fmts.calc("id"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX(RecSize,{match})*1,"")',
                  fmts.calc("int"))
        s.formula(line, 4,
                  f'=IFERROR(INDEX(RecMoveType,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 5,
                  f'=IFERROR(INDEX(RecIn,{match})*1,"")',
                  fmts.calc("int"))
        s.formula(line, 6,
                  f'=IFERROR(INDEX(RecOut,{match})*1,"")',
                  fmts.calc("int"))
        s.formula(line, 7,
                  f'=IFERROR(INDEX(RecReason,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 8,
                  f'=IFERROR(INDEX(RecReceivedBy,{match})&"","")',
                  fmts.calc("text"))
    last = head + STOCK_ROWS
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "blanks", "fmt": "bad"})
    row = last + 2

    # ----------------------------------------------- the principles --
    row = s.section(row, "How corrections are meant to work",
                    LAST_COL)
    row = s.bullets(row, [
        "A wrong amount is corrected with a new Payment History row "
        "of type 'Correction', not by editing the original. The "
        "original stays, the fix stays, and both are dated.",
        "A sale entered twice is not deleted silently - check the "
        "duplicate warning on the Sales Entry tab first, then "
        "record a correction that cancels the money, and put the "
        "reason in the remarks of both rows.",
        "Stock that does not match the shelf is corrected on the "
        "Stock Receipts tab with movement type 'Stock correction'. "
        "There is nowhere on the Inventory tab to type over a "
        "count, which is deliberate.",
        "A concession for a hardship case is a 'Concession' row, "
        "not a change to the price. The Price List is what the "
        "uniform costs; what one family was asked to pay is a "
        "decision, and decisions belong in the audit trail.",
        "Nobody should be deleting rows to tidy up. A blank row is "
        "free; a deleted row is a gap in the serial numbers that "
        "somebody will ask about.",
    ], LAST_COL)
    row += 1

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
