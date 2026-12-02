"""`Daily Summary` - one day, closed off properly.

Change the date at the top and the whole page follows: what was
sold, what was collected, how it split between cash and online, what
is still owed from that day's sales, and - the part that matters at
five o'clock - what should be in the drawer.

The printable report at the bottom is the sheet the cashier signs.
It lists every sale of the day, every instalment collected against
an older sale, and the reconciliation line underneath. Print range
is already set: Ctrl+P gives you one clean page.
"""

from __future__ import annotations

from ..config import Config, DEPOSIT_NOTE, Palette, REPORT_LINES
from ..layout import Registry
from ..writer import SheetWriter, date_check

NAME = "Daily Summary"
LAST_COL = 9


def _sales(value: str) -> str:
    return f"SUMIFS({value},SaleDateNum,ReportDate)"


def _pays(value: str) -> str:
    return f"SUMIFS({value},PayDateNum,ReportDate)"


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.primary_mid)

    s.banner("Daily Summary",
             "Pick a date. Everything below it - sales, collection, "
             "cash, online, outstanding - is that day only.",
             LAST_COL)
    s.set_col(0, 0, 30)
    s.set_col(1, 1, 16)
    for column in range(2, LAST_COL + 1):
        s.set_col(column, column, 15)

    row = 4
    row = s.field(row, "Date to report on", cfg.today, style="date",
                  name="ReportDate", validate=date_check(),
                  help_col=5,
                  help_text="The only cell you change on this page. "
                            "Everything else is counted from the "
                            "registers.")
    row += 1
    row = s.note(
        row,
        "A day has two kinds of money in it: uniforms sold today, "
        "and instalments collected today against uniforms sold "
        "earlier. Both are counted below, and they are shown "
        "separately because only the first is a sale.",
        LAST_COL, height=32)
    row += 1

    # ---------------------------------------------------- the day ----
    row = s.section(row, "That day in six numbers", LAST_COL)
    s.kpi(row, 0, "Uniforms sold", f"={_sales('SaleQty')}", "int",
          note="Counted in sets")
    s.kpi(row, 2, "Sales value",
          f"=ROUND({_sales('SaleValue')},2)", "money",
          note="Charged that day")
    s.kpi(row, 4, "Amount received",
          f"=ROUND({_sales('SaleReceived')}+"
          f"{_pays('PayCollected')},2)", "money",
          note="Including instalments on older sales")
    s.kpi(row, 6, "Cash",
          f"=ROUND({_sales('SaleCashAtTill')}+"
          "SUMIFS(PayCash,PayDateNum,ReportDate,PayIsMoney,1),2)",
          "money")
    row = s.kpi(row, 8, "Online",
                f"=ROUND({_sales('SaleOnlineAtTill')}+"
                "SUMIFS(PayOnline,PayDateNum,ReportDate,PayIsMoney,1)"
                ",2)", "money")
    row += 1

    s.kpi(row, 0, "Outstanding from that day",
          f"=ROUND({_sales('SaleOwed')},2)", "money",
          note="Sold that day and still unpaid")
    s.kpi(row, 2, "Overpayments",
          f"=ROUND({_sales('SaleCredit')},2)", "money",
          note="Credit owed back to families")
    s.kpi(row, 4, "Fully paid",
          '=COUNTIFS(SaleDateNum,ReportDate,SaleStatus,"Fully paid")',
          "int", note="Sales settled in full")
    s.kpi(row, 6, "Still pending",
          "=SUMIFS(SaleIsPending,SaleDateNum,ReportDate)", "int",
          note="Sales with a balance")
    row = s.kpi(row, 8, "Sales entered",
                "=COUNTIFS(SaleDateNum,ReportDate)", "int",
                note="Rows, not sets")
    row += 2

    # -------------------------------------------------- the split ----
    row = s.section(row, "How the money came in", LAST_COL)
    s.table_head(row, 0,
                 ["Source", "Cash", "Online", "Total", "Share"],
                 widths=[32, 15, 15, 15, 12])
    head = row
    lines = [
        ("Paid at the counter with the sale",
         f"={_sales('SaleCashAtTill')}",
         f"={_sales('SaleOnlineAtTill')}"),
        ("Instalments on earlier sales",
         "=SUMIFS(PayCash,PayDateNum,ReportDate,PayIsMoney,1)",
         "=SUMIFS(PayOnline,PayDateNum,ReportDate,PayIsMoney,1)"),
    ]
    for n, (label, cash, online) in enumerate(lines):
        line = head + 1 + n
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1, cash, fmts.calc("money"))
        s.formula(line, 2, online, fmts.calc("money"))
        s.formula(line, 3,
                  f"=ROUND($B{line + 1}+$C{line + 1},2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f'=IFERROR(ROUND($D{line + 1}/'
                  f'SUM($D${head + 2}:$D${head + 3}),4),"")',
                  fmts.calc("percent"))
    total = head + 3
    s.calc_row(total, 0,
               ["Collected that day",
                f"=ROUND(SUM($B${head + 2}:$B${head + 3}),2)",
                f"=ROUND(SUM($C${head + 2}:$C${head + 3}),2)",
                f"=ROUND(SUM($D${head + 2}:$D${head + 3}),2)", ""],
               styles=["total_label", "money", "money", "money",
                       "text"])
    row = total + 2

    # ------------------------------------------- concessions etc -----
    row = s.subsection(row, "Adjustments recorded that day", LAST_COL)
    s.table_head(row, 0,
                 ["Kind", "Rows", "Amount", "Counts as money?"],
                 widths=[28, 10, 15, 20])
    head = row
    kinds = [("Refunds", "Refund", "No - money went back out"),
             ("Discounts", "Discount", "No - never collected"),
             ("Concessions", "Concession", "No - never collected"),
             ("Write offs", "Write off", "No - written off"),
             ("Corrections", "Correction", "Yes - a fixed entry")]
    for n, (label, kind, meaning) in enumerate(kinds):
        line = head + 1 + n
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1,
                  f'=COUNTIFS(PayDateNum,ReportDate,PayType,'
                  f'"{kind}")', fmts.calc("int"))
        s.formula(line, 2,
                  f'=ROUND(SUMIFS(PaySigned,PayDateNum,ReportDate,'
                  f'PayType,"{kind}"),2)', fmts.calc("money"))
        s.write(line, 3, meaning, fmts.chrome("note"))
    row = head + len(kinds) + 2
    row = s.note(
        row,
        "A concession or a discount reduces what a family owes "
        "without any money changing hands, so it closes a balance "
        "but never appears in the cash or online totals. That is why "
        "the collected figure above and the balance movement below "
        "can legitimately differ.",
        LAST_COL, height=34)
    row += 1

    # ------------------------------------------- reconciliation ------
    row = s.section(row, "End of day reconciliation", LAST_COL)
    s.table_head(row, 0, ["Line", "Amount", "Where it comes from"],
                 widths=[34, 16, 50])
    head = row
    recon = [
        ("Cash collected that day",
         f"=ROUND({_sales('SaleCashAtTill')}+"
         "SUMIFS(PayCash,PayDateNum,ReportDate,PayIsMoney,1),2)",
         "Sales Entry and Payment History, cash rows"),
        ("Cash deposited that day",
         "=ROUND(SUMIFS(DepCash,DepDateNum,ReportDate),2)",
         "Deposit Register"),
        ("Cash left with the cashier",
         f"=ROUND({_sales('SaleCashAtTill')}+"
         "SUMIFS(PayCash,PayDateNum,ReportDate,PayIsMoney,1)-"
         "SUMIFS(DepCash,DepDateNum,ReportDate),2)",
         "Collected less deposited - this should be in the drawer"),
        ("Online collected that day",
         f"=ROUND({_sales('SaleOnlineAtTill')}+"
         "SUMIFS(PayOnline,PayDateNum,ReportDate,PayIsMoney,1),2)",
         "Transfers and wallet payments"),
        ("Online deposited / moved",
         "=ROUND(SUMIFS(DepOnline,DepDateNum,ReportDate),2)",
         "Usually zero - it was already in the account"),
        ("Total banked that day",
         "=ROUND(SUMIFS(DepTotal,DepDateNum,ReportDate),2)",
         "Every deposit row dated that day"),
    ]
    for n, (label, formula, source) in enumerate(recon):
        line = head + 1 + n
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1, formula, fmts.calc("money"))
        s.write(line, 2, source, fmts.chrome("note"))
    drawer = head + 3
    s.cf(f"B{drawer + 1}",
         {"type": "cell", "criteria": ">", "value": "CashLimit",
          "fmt": "bad"})
    s.cf(f"B{drawer + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "bad"})
    row = head + len(recon) + 2
    row = s.note(row, DEPOSIT_NOTE, LAST_COL, height=46)
    row += 1

    # --------------------------------------------- printable report --
    row = s.section(row, "Printable daily collection report",
                    LAST_COL)
    row = s.note(
        row,
        "This is the page to print and sign. It lists every sale of "
        "the chosen day and every instalment collected against an "
        "older one. The print range is already set - Ctrl+P and it "
        "comes out on one sheet.",
        LAST_COL, height=30)
    row += 1

    print_top = row
    s.merge(row, 0, LAST_COL, "=SchoolName", fmts.chrome("print_title"))
    row += 1
    s.merge(row, 0, LAST_COL,
            '="Daily uniform collection report - "&'
            'TEXT(ReportDate,"dddd d mmmm yyyy")',
            fmts.chrome("print_sub"))
    row += 1
    s.merge(row, 0, LAST_COL,
            '="Session "&SessionName&"   |   Prepared "&'
            'TEXT(TodayDate,"d mmm yyyy")&"   |   Uniform in-charge: "'
            '&InChargeName', fmts.chrome("note"))
    row += 2

    s.table_head(row, 0,
                 ["#", "Sale ID", "Student", "Class", "Size",
                  "Sale price", "Received", "Balance", "Method",
                  "Status"],
                 widths=[5, 12, 24, 11, 8, 13, 13, 13, 11, 13])
    head = row
    for n in range(1, REPORT_LINES + 1):
        line = head + n
        match = f"MATCH({n},SaleDayRank,0)"
        s.formula(line, 0, f'=IF(COUNTIF(SaleDayRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        for col, (name, style) in enumerate([
                ("SaleId", "id"), ("SaleStudent", "text"),
                ("SaleClass", "text")], start=1):
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc(style))
        s.formula(line, 4,
                  f'=IFERROR(INDEX(SaleSize,{match})*1,"")',
                  fmts.calc("int"))
        for col, name in [(5, "SaleValue"), (6, "SalePaidTotal"),
                          (7, "SaleBalance")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})*1,"")',
                      fmts.calc("money"))
        s.formula(line, 8,
                  f'=IFERROR(INDEX(SaleMethod,{match})&"","")',
                  fmts.calc("text"))
        s.formula(line, 9,
                  f'=IFERROR(INDEX(SaleStatus,{match})&"","")',
                  fmts.calc("status"))
    last_line = head + REPORT_LINES
    s.cf(f"H{head + 2}:H{last_line + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "warn"})
    s.cf(f"H{head + 2}:H{last_line + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "bad"})
    s.cf(f"J{head + 2}:J{last_line + 1}",
         {"type": "text", "criteria": "containing",
          "value": "Fully paid", "fmt": "good"})
    s.cf(f"J{head + 2}:J{last_line + 1}",
         {"type": "text", "criteria": "containing", "value": "Unpaid",
          "fmt": "bad"})
    s.cf(f"J{head + 2}:J{last_line + 1}",
         {"type": "text", "criteria": "containing",
          "value": "Partly", "fmt": "warn"})

    total_line = last_line + 1
    s.calc_row(total_line, 0,
               ["", "", "Sales that day", "",
                f"={_sales('SaleQty')}",
                f"=ROUND({_sales('SaleValue')},2)",
                f"=ROUND({_sales('SaleReceived')},2)",
                f"=ROUND({_sales('SaleOwed')}-"
                f"{_sales('SaleCredit')},2)", "", ""],
               styles=["text", "text", "total_label", "text", "int",
                       "money", "money", "money", "text", "text"])
    row = total_line + 2

    s.merge(row, 0, LAST_COL,
            "Instalments collected today against earlier sales",
            fmts.chrome("subsection"))
    row += 1
    s.table_head(row, 0,
                 ["#", "Payment ID", "Student", "Class", "Sale ID",
                  "Amount", "Method", "Reference", "Taken by",
                  "Balance now"],
                 widths=[5, 12, 24, 11, 12, 13, 11, 16, 16, 13])
    head = row
    pay_lines = max(6, REPORT_LINES // 2)
    for n in range(1, pay_lines + 1):
        line = head + n
        match = f"MATCH({n},PayDayRank,0)"
        s.formula(line, 0, f'=IF(COUNTIF(PayDayRank,{n})=0,"",{n})',
                  fmts.chrome("line_number"))
        for col, (name, style) in enumerate([
                ("PayId", "id"), ("PayStudent", "text"),
                ("PayClass", "text"), ("PaySale", "id")], start=1):
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc(style))
        s.formula(line, 5,
                  f'=IFERROR(INDEX(PaySigned,{match})*1,"")',
                  fmts.calc("money"))
        for col, name in [(6, "PayMethod"), (7, "PayTxnId"),
                          (8, "PayReceivedBy")]:
            s.formula(line, col,
                      f'=IFERROR(INDEX({name},{match})&"","")',
                      fmts.calc("text"))
        s.formula(line, 9,
                  f'=IFERROR(INDEX(PayBalanceAfter,{match})*1,"")',
                  fmts.calc("money"))
    last_pay = head + pay_lines
    s.calc_row(last_pay + 1, 0,
               ["", "", "Instalments that day", "", "",
                f"=ROUND({_pays('PayCollected')},2)", "", "", "", ""],
               styles=["text", "text", "total_label", "text", "text",
                       "money", "text", "text", "text", "text"])
    row = last_pay + 3

    # ---- the signature block ------------------------------------
    s.merge(row, 0, 4,
            '="Total collected: "&CurrencySign&" "&'
            f'TEXT(ROUND({_sales("SaleReceived")}+'
            f'{_pays("PayCollected")},2),"#,##0.00")',
            fmts.chrome("total_value"))
    s.merge(row, 5, LAST_COL,
            '="Cash to hand over: "&CurrencySign&" "&'
            f'TEXT(ROUND({_sales("SaleCashAtTill")}+'
            'SUMIFS(PayCash,PayDateNum,ReportDate,PayIsMoney,1)-'
            'SUMIFS(DepCash,DepDateNum,ReportDate),2),"#,##0.00")',
            fmts.chrome("total_value"))
    row += 2
    s.write(row, 0, "Counted by", fmts.chrome("form_label"))
    s.merge(row, 1, 3, None, fmts.chrome("form_line"))
    s.write(row, 5, "Received by", fmts.chrome("form_label"))
    s.merge(row, 6, LAST_COL, None, fmts.chrome("form_line"))
    row += 2
    s.write(row, 0, "Signature", fmts.chrome("form_label"))
    s.merge(row, 1, 3, None, fmts.chrome("form_line"))
    s.write(row, 5, "Signature", fmts.chrome("form_label"))
    s.merge(row, 6, LAST_COL, None, fmts.chrome("form_line"))
    row += 2
    s.merge(row, 0, LAST_COL,
            "Figures counted from the Sales Entry, Payment History "
            "and Deposit Register tabs of this workbook. This is an "
            "internal collection record, not a receipt and not an "
            "audited statement.",
            fmts.chrome("note"))
    print_bottom = row

    s.ws.print_area(print_top, 0, print_bottom, LAST_COL)

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
