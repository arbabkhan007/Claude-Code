"""`Student Statement` - one page to hand to a parent.

Set the student on the Student Search tab and this page is their
statement: every uniform bought, every payment made against it, and
one number at the bottom saying what is owed or what is held in
credit.

It is written to be read by somebody who has never seen a
spreadsheet. No jargon, no hidden columns, no abbreviations - just
dates, items, amounts and a sentence at the end explaining what to
do next.
"""

from __future__ import annotations

from ..config import (Config, Palette, PRIVACY_NOTE, RECEIPT_NOTE,
                      STATEMENT_LINES)
from ..layout import Registry
from ..writer import SheetWriter

NAME = "Student Statement"
LAST_COL = 7


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.primary_light)

    key = ('UPPER(TRIM(StatementStudent))&"|"&TRIM(StatementClass)'
           '&"|"&TRIM(StatementSection)')
    owed = f"SUMIFS(SaleOwed,SaleStudentKey,{key})"
    credit = f"SUMIFS(SaleCredit,SaleStudentKey,{key})"

    s.banner("Student Statement",
             "A printable account for one student. Set the name on "
             "the Student Search tab.",
             LAST_COL)
    s.set_col(0, 0, 8)
    s.set_col(1, 1, 30)
    s.set_col(2, 2, 12)
    s.set_col(3, LAST_COL, 16)

    row = 4
    row = s.note(
        row,
        "This page follows the student set on the Student Search "
        "tab. Change the name there and this statement changes with "
        "it. Nothing on this page is typed, so it cannot disagree "
        "with the register behind it.",
        LAST_COL, height=30)
    row += 1

    print_top = row
    s.merge(row, 0, LAST_COL, "=SchoolName",
            fmts.chrome("print_title"))
    row += 1
    s.merge(row, 0, LAST_COL,
            '=SchoolAddress&", "&SchoolCity&"   |   "&SchoolPhone',
            fmts.chrome("note"))
    row += 1
    s.merge(row, 0, LAST_COL, '="UNIFORM ACCOUNT STATEMENT"',
            fmts.chrome("print_sub"))
    row += 2

    s.write(row, 0, "Student", fmts.chrome("form_label"))
    s.merge(row, 1, 3,
            '=IF(StatementStudent="","(set the name on the Student '
            'Search tab)",StatementStudent)',
            fmts.chrome("form_value"))
    s.write(row, 4, "Statement date", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL, '=TEXT(TodayDate,"d mmmm yyyy")',
            fmts.chrome("form_value"))
    row += 1
    s.write(row, 0, "Class", fmts.chrome("form_label"))
    s.merge(row, 1, 3,
            '=IF(StatementClass="","",StatementClass&'
            'IF(StatementSection=""," "," - ")&StatementSection)',
            fmts.chrome("form_value"))
    s.write(row, 4, "Session", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL, "=SessionName",
            fmts.chrome("form_value"))
    row += 2

    # ------------------------------------------------ the purchases --
    s.merge(row, 0, LAST_COL, "Uniform purchased",
            fmts.chrome("subsection"))
    row += 1
    s.table_head(row, 0,
                 ["#", "Item", "Date", "Size", "Qty", "Price",
                  "Paid", "Balance"],
                 widths=[5, 30, 13, 8, 7, 14, 14, 14])
    head = row
    for n in range(1, STATEMENT_LINES + 1):
        line = head + n
        match = f"MATCH({n},SaleStatementRow,0)"
        s.formula(line, 0,
                  f'=IF(COUNTIF(SaleStatementRow,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1,
                  f'=IF(COUNTIF(SaleStatementRow,{n})=0,"",ItemName)',
                  fmts.calc("text"))
        s.formula(line, 2, f'=IFERROR(INDEX(SaleDate,{match}),"")',
                  fmts.calc("date"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX(SaleSize,{match})*1,"")',
                  fmts.calc("int"))
        s.formula(line, 4,
                  f'=IFERROR(INDEX(SaleQty,{match})*1,"")',
                  fmts.calc("int"))
        for col, name in [(5, "SaleValue"), (6, "SalePaidTotal"),
                          (7, "SaleBalance")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})*1,"")',
                      fmts.calc("money"))
    last = head + STATEMENT_LINES
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "warn"})
    s.calc_row(last + 1, 0,
               ["", "Total purchased", "", "",
                f'=IF(StatementStudent="","",'
                f'SUMIFS(SaleQty,SaleStudentKey,{key}))',
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SaleValue,SaleStudentKey,{key}),2))',
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SalePaidTotal,SaleStudentKey,{key}),'
                f'2))',
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SaleBalance,SaleStudentKey,{key}),2))'],
               styles=["text", "total_label", "text", "text", "int",
                       "money", "money", "money"])
    row = last + 3

    # ------------------------------------------------- the payments --
    s.merge(row, 0, LAST_COL, "Payments received",
            fmts.chrome("subsection"))
    row += 1
    s.table_head(row, 0,
                 ["#", "What it was for", "Date", "Type", "Method",
                  "Reference", "Amount"],
                 widths=[5, 30, 13, 14, 12, 18, 14])
    head = row
    for n in range(1, STATEMENT_LINES + 1):
        line = head + n
        match = f"MATCH({n},PayStatementRow,0)"
        s.formula(line, 0,
                  f'=IF(COUNTIF(PayStatementRow,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1,
                  f'=IFERROR("Payment against "&INDEX(PaySale,'
                  f'{match}),"")', fmts.calc("text"))
        s.formula(line, 2, f'=IFERROR(INDEX(PayDate,{match}),"")',
                  fmts.calc("date"))
        for col, name in [(3, "PayType"), (4, "PayMethod"),
                          (5, "PayTxnId")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text"))
        s.formula(line, 6,
                  f'=IFERROR(INDEX(PaySigned,{match})*1,"")',
                  fmts.calc("money"))
    last = head + STATEMENT_LINES
    s.calc_row(last + 1, 0,
               ["", "Paid at the counter with the sale", "", "", "",
                "",
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SaleReceived,SaleStudentKey,{key}),'
                f'2))'],
               styles=["text", "label", "text", "text", "text",
                       "text", "money"])
    s.calc_row(last + 2, 0,
               ["", "Paid afterwards", "", "", "", "",
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SalePaidLater,SaleStudentKey,{key}),'
                f'2))'],
               styles=["text", "label", "text", "text", "text",
                       "text", "money"])
    s.calc_row(last + 3, 0,
               ["", "Total paid", "", "", "", "",
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SalePaidTotal,SaleStudentKey,{key}),'
                f'2))'],
               styles=["text", "total_label", "text", "text", "text",
                       "text", "money"])
    row = last + 5

    # -------------------------------------------------- the outcome --
    balance_row = row
    s.merge(row, 0, 4, '="Amount due"', fmts.chrome("total_label"))
    s.merge(row, 5, LAST_COL,
            f'=IF(StatementStudent="","",'
            f'ROUND(SUMIFS(SaleBalance,SaleStudentKey,{key}),2))',
            fmts.chrome("total_value"))
    s.cf(f"F{balance_row + 1}:H{balance_row + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    s.cf(f"F{balance_row + 1}:H{balance_row + 1}",
         {"type": "cell", "criteria": "<", "value": 0,
          "fmt": "warn"})
    row += 2

    s.merge(row, 0, LAST_COL,
            f'=IF(StatementStudent="","",'
            f'IF({owed}>RoundingTolerance,'
            f'"An amount of "&CurrencySign&" "&'
            f'TEXT({owed},"#,##0.00")&'
            '" is outstanding on this account. Please settle it at '
            'the uniform counter during school hours.",'
            f'IF({credit}>OverpayTolerance,'
            f'"This account is in credit by "&CurrencySign&" "&'
            f'TEXT({credit},"#,##0.00")&'
            '". The amount is refundable at the accounts office or '
            'may be set against a future purchase.",'
            '"This account is settled in full. Thank you.")))',
            fmts.chrome("note_box"))
    s.row_height(row, 34)
    row += 2

    s.write(row, 0, "Issued by", fmts.chrome("form_label"))
    s.merge(row, 1, 3, "=InChargeName", fmts.chrome("form_value"))
    s.write(row, 4, "Signature", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL, None, fmts.chrome("form_line"))
    row += 2
    s.merge(row, 0, LAST_COL, RECEIPT_NOTE, fmts.chrome("note"))
    s.row_height(row, 30)
    print_bottom = row
    row += 2

    row = s.note(row, PRIVACY_NOTE, LAST_COL, height=44)

    s.ws.print_area(print_top, 0, print_bottom, LAST_COL)
    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
