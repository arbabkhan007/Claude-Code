"""`Pending Payments` - who owes what, oldest first.

The reminder list. Every sale with a balance, sorted by how long it
has been outstanding, with the class and section next to it so the
list can be cut up and given to class teachers. Print it on a Monday
and the week's chasing is done.

Overpayments get their own short list underneath, because money the
school owes back is a different job from money the school is owed,
and putting them in one list is how a credit gets quietly forgotten.
"""

from __future__ import annotations

from ..config import (BALANCE_NOTE, Config, MAX_ROWS_SHOWN, Palette,
                      PRIVACY_NOTE)
from ..layout import Registry
from ..writer import SheetWriter

NAME = "Pending Payments"
LAST_COL = 9
CHASE_ROWS = 99                  # reminder list shows up to 99 families
CREDIT_ROWS = 6


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.primary)

    s.banner("Pending Payments",
             "Every outstanding balance, oldest first, ready to "
             "print and hand out.",
             LAST_COL)
    s.set_col(0, 0, 6)
    s.set_col(1, 1, 14)
    s.set_col(2, 2, 26)
    for column in range(3, LAST_COL + 1):
        s.set_col(column, column, 14)

    row = 4
    row = s.note(
        row,
        "This page is built from the Sales Entry tab and updates "
        "itself. The order is by how long the money has been owed, "
        "so the top of the list is where to start - not the biggest "
        "amount, the oldest one.",
        LAST_COL, height=30)
    row += 1

    # ------------------------------------------------- the summary --
    row = s.section(row, "What is outstanding", LAST_COL)
    s.kpi(row, 0, "Total owed", "=ROUND(SUM(SaleOwed),2)", "money",
          note="Across every unsettled sale")
    s.kpi(row, 2, "Families to chase", "=SUM(SaleIsPending)", "int",
          note="Sales with a balance")
    s.kpi(row, 4, "Past the chase window", "=SUM(SaleChase)", "int",
          note="Older than your setting on Settings")
    s.kpi(row, 6, "Owed over 30 days",
          '=ROUND(SUMIFS(SaleOwed,SaleDaysOpen,">30"),2)', "money")
    row = s.kpi(row, 8, "Oldest balance",
                "=IF(SUM(SaleOwed)<=0,0,"
                "SUMPRODUCT(MAX((SaleOwed>0)*SaleDaysOpen)))", "int",
                note="Days")
    row += 1

    s.kpi(row, 0, "Unpaid in full",
          '=COUNTIFS(SaleStatus,"Unpaid")', "int",
          note="Nothing received at all")
    s.kpi(row, 2, "Part paid",
          '=COUNTIFS(SaleStatus,"Partly paid")', "int")
    s.kpi(row, 4, "Owed 1-7 days",
          '=ROUND(SUMIFS(SaleOwed,SaleDaysOpen,">0",'
          'SaleDaysOpen,"<=7"),2)', "money")
    s.kpi(row, 6, "Owed 8-30 days",
          '=ROUND(SUMIFS(SaleOwed,SaleDaysOpen,">7",'
          'SaleDaysOpen,"<=30"),2)', "money")
    row = s.kpi(row, 8, "Credit to refund",
                "=ROUND(SUM(SaleCredit),2)", "money",
                note="Owed back to families")
    row += 2

    # -------------------------------------------- by class --------
    row = s.section(row, "Outstanding by class", LAST_COL)
    s.table_head(row, 0,
                 ["Class", "Sales pending", "Amount owed",
                  "Oldest (days)", "Credit held"],
                 widths=[20, 15, 16, 15, 16])
    head = row
    from ..config import CLASSES
    for n, class_name in enumerate(CLASSES):
        line = head + 1 + n
        key = f'"{class_name}"'
        s.write(line, 0, class_name, fmts.calc("text"))
        s.formula(line, 1,
                  f"=COUNTIFS(SaleClass,{key},SaleIsPending,1)",
                  fmts.calc("int"))
        s.formula(line, 2,
                  f"=ROUND(SUMIFS(SaleOwed,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 3,
                  f"=IF(SUMIFS(SaleOwed,SaleClass,{key})<=0,0,"
                  f"SUMPRODUCT(MAX((SaleClass={key})*(SaleOwed>0)*"
                  f"SaleDaysOpen)))", fmts.calc("int"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SaleCredit,SaleClass,{key}),2)",
                  fmts.calc("money"))
    last = head + len(CLASSES)
    s.calc_row(last + 1, 0,
               ["All classes", "=SUM(SaleIsPending)",
                "=ROUND(SUM(SaleOwed),2)",
                "=IF(SUM(SaleOwed)<=0,0,"
                "SUMPRODUCT(MAX((SaleOwed>0)*SaleDaysOpen)))",
                "=ROUND(SUM(SaleCredit),2)"],
               styles=["total_label", "int", "money", "int",
                       "money"])
    s.cf(f"C{head + 2}:C{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "warn"})
    s.cf(f"D{head + 2}:D{last + 1}",
         {"type": "cell", "criteria": ">", "value": "ChaseAfterDays",
          "fmt": "bad"})
    row = last + 3

    # --------------------------------------------- the chase list --
    row = s.section(row, "The reminder list", LAST_COL)
    print_top = row
    s.merge(row, 0, LAST_COL, "=SchoolName",
            fmts.chrome("print_title"))
    row += 1
    s.merge(row, 0, LAST_COL,
            '="Outstanding uniform payments as at "&'
            'TEXT(TodayDate,"d mmmm yyyy")&"   |   Session "&'
            'SessionName', fmts.chrome("print_sub"))
    row += 2

    s.table_head(row, 0,
                 ["#", "Sale ID", "Student", "Class", "Sold on",
                  "Days", "Sale price", "Received", "Still owed",
                  "Remarks"],
                 widths=[5, 12, 26, 13, 13, 8, 14, 14, 14, 24])
    head = row
    for n in range(1, CHASE_ROWS + 1):
        line = head + n
        match = f"MATCH({n},SaleDaysRank,0)"
        s.formula(line, 0, f'=IF(COUNTIF(SaleDaysRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1,
                  f'=IFERROR(INDEX(SaleId,{match})&"","")',
                  fmts.calc("id"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX(SaleStudent,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX(SaleClassKey,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 4, f'=IFERROR(INDEX(SaleDate,{match}),"")',
                  fmts.calc("date"))
        s.formula(line, 5,
                  f'=IFERROR(INDEX(SaleDaysOpen,{match})*1,"")',
                  fmts.calc("int"))
        for col, name in [(6, "SaleValue"), (7, "SalePaidTotal"),
                          (8, "SaleOwed")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})*1,"")',
                      fmts.calc("money"))
        s.formula(line, 9,
                  f'=IFERROR(INDEX(SaleRemarks,{match})&"","")',
                  fmts.calc("wrap"))
    last = head + CHASE_ROWS
    s.cf(f"F{head + 2}:F{last + 1}",
         {"type": "cell", "criteria": ">", "value": "ChaseAfterDays",
          "fmt": "bad"})
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "warn"})
    s.calc_row(last + 1, 0,
               ["", "", "Total outstanding", "", "",
                "=SUM(SaleIsPending)", "", "",
                "=ROUND(SUM(SaleOwed),2)", ""],
               styles=["text", "text", "total_label", "text", "text",
                       "int", "text", "text", "money", "text"])
    s.merge(last + 2, 0, LAST_COL,
            '=IF(SUM(SaleChase)>' + str(CHASE_ROWS) + ','
            '"Only the first ' + str(CHASE_ROWS) + ' of "&SUM(SaleChase)&'
            '" families past the chase setting are shown here. '
            'The Sales Entry tab has every open balance.",'
            '"All "&SUM(SaleChase)&" families past the chase setting '
            'are on this list.")',
            fmts.chrome("note"))
    row = last + 3

    s.merge(row, 0, LAST_COL,
            "Please settle outstanding uniform payments at the "
            "school office. Bring this slip or quote the Sale ID.",
            fmts.chrome("note"))
    row += 1
    s.write(row, 0, "Prepared by", fmts.chrome("form_label"))
    s.merge(row, 1, 3, "=InChargeName", fmts.chrome("form_value"))
    s.write(row, 5, "Date", fmts.chrome("form_label"))
    s.merge(row, 6, LAST_COL, '=TEXT(TodayDate,"d mmmm yyyy")',
            fmts.chrome("form_value"))
    print_bottom = row
    row += 2

    # ------------------------------------------------ the credits --
    row = s.section(row, "Overpayments to refund", LAST_COL)
    row = s.note(row, BALANCE_NOTE, LAST_COL, height=44)
    row += 1
    s.table_head(row, 0,
                 ["#", "Sale ID", "Student", "Class", "Sold on",
                  "Sale price", "Received", "Credit"],
                 widths=[5, 12, 26, 13, 13, 14, 14, 14])
    head = row
    for n in range(1, CREDIT_ROWS + 1):
        line = head + n
        pick = f"MATCH({n},SaleCreditRank,0)"
        s.formula(line, 0,
                  f'=IF(COUNTIF(SaleCreditRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1,
                  f'=IFERROR(INDEX(SaleId,{pick})&"","")',
                  fmts.calc("id"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX(SaleStudent,{pick})&"","")',
                  fmts.calc("text"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX(SaleClassKey,{pick})&"","")',
                  fmts.calc("text"))
        s.formula(line, 4, f'=IFERROR(INDEX(SaleDate,{pick}),"")',
                  fmts.calc("date"))
        for col, name in [(5, "SaleValue"), (6, "SalePaidTotal"),
                          (7, "SaleCredit")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{pick})*1,"")',
                      fmts.calc("money"))
    last = head + CREDIT_ROWS
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "warn"})
    s.calc_row(last + 1, 0,
               ["", "", "Total credit held", "", "", "", "",
                "=ROUND(SUM(SaleCredit),2)"],
               styles=["text", "text", "total_label", "text", "text",
                       "text", "text", "money"])
    row = last + 3

    row = s.note(row, PRIVACY_NOTE, LAST_COL, height=44)

    s.ws.print_area(print_top, 0, print_bottom, LAST_COL)
    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
