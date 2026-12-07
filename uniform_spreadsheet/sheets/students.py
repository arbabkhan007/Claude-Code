"""`Student Search` - find a child, see everything they have bought.

There is no student master list in this workbook, and that is on
purpose: the uniform counter should not be made to maintain a second
copy of the school register. A student is a name, a class and a
section, which is what gets written on the sale anyway.

Type a name at the top - or just a class, or just a section - and
the page answers the three questions that get asked at the counter:
what has this family bought, what have they paid, and what do they
still owe. The filters underneath do the same thing across the whole
school, which is how you find every unpaid balance in Class 7-B
without reading a thousand rows.
"""

from __future__ import annotations

from ..config import Config, MAX_ROWS_SHOWN, Palette, PRIVACY_NOTE
from ..layout import Registry
from ..writer import SheetWriter, list_from

NAME = "Student Search"
LAST_COL = 9
FOUND_ROWS = MAX_ROWS_SHOWN
FILTER_ROWS = MAX_ROWS_SHOWN + 6


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.primary)

    s.banner("Student Search",
             "One student, their whole purchase history, and what "
             "the family still owes.",
             LAST_COL)
    s.set_col(0, 0, 26)
    s.set_col(1, 2, 20)
    for column in range(3, LAST_COL + 1):
        s.set_col(column, column, 15)

    row = 4
    row = s.field(row, "Student name", None, name="StatementStudent",
                  value_end=5, help_col=7,
                  help_text="Type the name exactly as it was entered "
                            "on the sale. Capitals do not matter.")
    row = s.field(row, "Class", None, name="StatementClass",
                  validate=list_from("ClassList"), help_col=7,
                  help_text="Name, class and section together "
                            "identify a student - two children "
                            "really can share a name.")
    row = s.field(row, "Section", None, name="StatementSection",
                  validate=list_from("SectionList"), help_col=7)
    row += 1
    row = s.note(
        row,
        "The three boxes above are also what the printable Student "
        "Statement reads, so setting them here sets that too. Leave "
        "them blank and the summary below shows nothing - the "
        "filtered list further down is the one that works across "
        "the whole school.",
        LAST_COL, height=32)
    row += 1

    key = ('UPPER(TRIM(StatementStudent))&"|"&TRIM(StatementClass)'
           '&"|"&TRIM(StatementSection)')

    # --------------------------------------------- their position ---
    row = s.section(row, "What this family has bought", LAST_COL)
    s.kpi(row, 0, "Purchases",
          f'=IF(StatementStudent="","",'
          f'COUNTIFS(SaleStudentKey,{key}))', "int",
          note="Sales rows against this student")
    s.kpi(row, 2, "Sets bought",
          f'=IF(StatementStudent="","",'
          f'SUMIFS(SaleQty,SaleStudentKey,{key}))', "int")
    s.kpi(row, 4, "Charged",
          f'=IF(StatementStudent="","",'
          f'ROUND(SUMIFS(SaleValue,SaleStudentKey,{key}),2))',
          "money")
    s.kpi(row, 6, "Paid",
          f'=IF(StatementStudent="","",'
          f'ROUND(SUMIFS(SalePaidTotal,SaleStudentKey,{key}),2))',
          "money")
    row = s.kpi(row, 8, "Owing",
                f'=IF(StatementStudent="","",'
                f'ROUND(SUMIFS(SaleOwed,SaleStudentKey,{key}),2))',
                "money", note="Red means money is due")
    s.cf(f"I{row - 1}:J{row}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    row += 1

    s.kpi(row, 0, "Credit held",
          f'=IF(StatementStudent="","",'
          f'ROUND(SUMIFS(SaleCredit,SaleStudentKey,{key}),2))',
          "money", note="Overpaid - refundable")
    s.kpi(row, 2, "Unpaid sales",
          f'=IF(StatementStudent="","",'
          f'SUMIFS(SaleIsPending,SaleStudentKey,{key}))', "int")
    s.kpi(row, 4, "First purchase",
          f'=IF(StatementStudent="","",'
          f'IF(COUNTIFS(SaleStudentKey,{key})=0,"",'
          f'SUMPRODUCT(MIN((SaleStudentKey={key})*SaleDateNum+'
          f'(1-(SaleStudentKey={key}))*2958465))))', "date")
    s.kpi(row, 6, "Last purchase",
          f'=IF(StatementStudent="","",'
          f'IF(COUNTIFS(SaleStudentKey,{key})=0,"",'
          f'SUMPRODUCT(MAX((SaleStudentKey={key})*SaleDateNum))))',
          "date")
    row = s.kpi(row, 8, "Oldest balance",
                f'=IF(StatementStudent="","",'
                f'IF(SUMIFS(SaleOwed,SaleStudentKey,{key})<=0,0,'
                f'SUMPRODUCT(MAX((SaleStudentKey={key})*'
                f'(SaleOwed>0)*SaleDaysOpen))))', "int",
                note="Days the oldest unpaid sale has run")
    row += 2

    # ------------------------------------------ their purchases -----
    row = s.section(row, "Their purchases", LAST_COL)
    s.table_head(row, 0,
                 ["#", "Date", "Sale ID", "Size", "Qty",
                  "Sale price", "Received", "Balance", "Status",
                  "Remarks"],
                 widths=[5, 13, 12, 8, 7, 14, 14, 13, 14, 26])
    head = row
    for n in range(1, FOUND_ROWS + 1):
        line = head + n
        match = f"MATCH({n},SaleStatementRow,0)"
        s.formula(line, 0,
                  f'=IF(COUNTIF(SaleStatementRow,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1,
                  f'=IFERROR(INDEX(SaleDate,{match}),"")',
                  fmts.calc("date"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX(SaleId,{match})&"","")',
                  fmts.calc("id"))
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
        s.formula(line, 8,
                  f'=IFERROR(INDEX(SaleStatus,{match})&"","")',
                  fmts.calc("status"))
        s.formula(line, 9,
                  f'=IFERROR(INDEX(SaleRemarks,{match})&"","")',
                  fmts.calc("wrap"))
    last = head + FOUND_ROWS
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    s.cf(f"H{head + 2}:H{last + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "warn"})
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "text", "criteria": "containing",
          "value": "Fully paid", "fmt": "good"})
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "text", "criteria": "containing", "value": "Unpaid",
          "fmt": "bad"})
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "text", "criteria": "containing",
          "value": "Partly", "fmt": "warn"})
    row = last + 2

    # ---------------------------------------- their later payments --
    row = s.subsection(row, "Payments made after the sale", LAST_COL)
    s.table_head(row, 0,
                 ["#", "Date", "Payment ID", "Against sale", "Type",
                  "Amount", "Method", "Reference", "Reason"],
                 widths=[5, 13, 13, 13, 14, 14, 11, 16, 22])
    head = row
    for n in range(1, FOUND_ROWS + 1):
        line = head + n
        match = f"MATCH({n},PayStatementRow,0)"
        s.formula(line, 0,
                  f'=IF(COUNTIF(PayStatementRow,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1, f'=IFERROR(INDEX(PayDate,{match}),"")',
                  fmts.calc("date"))
        for col, name in [(2, "PayId"), (3, "PaySale"),
                          (4, "PayType")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text" if col == 4 else "id"))
        s.formula(line, 5,
                  f'=IFERROR(INDEX(PaySigned,{match})*1,"")',
                  fmts.calc("money"))
        for col, name in [(6, "PayMethod"), (7, "PayTxnId"),
                          (8, "PayReason")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text"))
    row = head + FOUND_ROWS + 2

    # ------------------------------------------------- the filters --
    row = s.section(row, "Find students across the school", LAST_COL)
    row = s.note(
        row,
        "Three filters, any combination, all optional. Leave one "
        "blank and it matches everything. This is how you get 'every "
        "unpaid balance in Class 7' or 'every size 38 sold to "
        "section B' without reading the register.",
        LAST_COL, height=32)
    row += 1
    row = s.field(row, "Class", None, name="FilterClass",
                  validate=list_from("ClassList"), help_col=5,
                  help_text="Blank means every class.")
    row = s.field(row, "Section", None, name="FilterSection",
                  validate=list_from("SectionList"), help_col=5,
                  help_text="Blank means every section.")
    row = s.field(row, "Payment status", None, name="FilterStatus",
                  validate=list_from("StatusList"), help_col=5,
                  help_text="Paid, partly paid, unpaid or overpaid. "
                            "Blank means all of them.")
    row = s.field(row, "Size", None, style="int", name="FilterSize",
                  validate=list_from("SizeList"), help_col=5,
                  help_text="Blank means every size.")
    row += 1

    # the hidden rank lives on the Sales Entry sheet; here we just
    # count the matches so the user knows whether the list is full
    s.kpi(row, 0, "Sales matching",
          "=SUM(SaleFilterMatch)", "int",
          note=f"Showing the first {FILTER_ROWS}")
    s.kpi(row, 2, "Sets",
          "=SUMPRODUCT(SaleFilterMatch,SaleQty)", "int")
    s.kpi(row, 4, "Charged",
          "=ROUND(SUMPRODUCT(SaleFilterMatch,SaleValue),2)", "money")
    s.kpi(row, 6, "Received",
          "=ROUND(SUMPRODUCT(SaleFilterMatch,SalePaidTotal),2)",
          "money")
    row = s.kpi(row, 8, "Still owed",
                "=ROUND(SUMPRODUCT(SaleFilterMatch,SaleOwed),2)",
                "money")
    row += 1

    s.table_head(row, 0,
                 ["#", "Date", "Sale ID", "Student", "Class",
                  "Size", "Sale price", "Received", "Balance",
                  "Status"],
                 widths=[5, 13, 12, 24, 12, 8, 14, 14, 13, 14])
    head = row
    for n in range(1, FILTER_ROWS + 1):
        line = head + n
        match = f"MATCH({n},SaleFilterRank,0)"
        s.formula(line, 0,
                  f'=IF(COUNTIF(SaleFilterRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        s.formula(line, 1, f'=IFERROR(INDEX(SaleDate,{match}),"")',
                  fmts.calc("date"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX(SaleId,{match})&"","")',
                  fmts.calc("id"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX(SaleStudent,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 4,
                  f'=IFERROR(INDEX(SaleClassKey,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 5,
                  f'=IFERROR(INDEX(SaleSize,{match})*1,"")',
                  fmts.calc("int"))
        for col, name in [(6, "SaleValue"), (7, "SalePaidTotal"),
                          (8, "SaleBalance")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})*1,"")',
                      fmts.calc("money"))
        s.formula(line, 9,
                  f'=IFERROR(INDEX(SaleStatus,{match})&"","")',
                  fmts.calc("status"))
    last = head + FILTER_ROWS
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    s.cf(f"J{head + 2}:J{last + 1}",
         {"type": "text", "criteria": "containing",
          "value": "Fully paid", "fmt": "good"})
    s.cf(f"J{head + 2}:J{last + 1}",
         {"type": "text", "criteria": "containing", "value": "Unpaid",
          "fmt": "bad"})
    row = last + 2

    row = s.note(row, PRIVACY_NOTE, LAST_COL, height=44)

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
