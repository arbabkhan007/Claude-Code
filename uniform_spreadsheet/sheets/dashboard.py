"""`Dashboard` - the one screen the principal asks to see.

Six numbers across the top answer the questions that get asked at the
uniform counter: how much have we sold, how much have we actually
collected, how much of that was cash, how much came online, how much
is still owed, and how many sets have gone out of the door.

Everything below them is the same money looked at from a different
angle - by day, by size, by class, paid against pending, collected
against banked. Nothing on this page is typed. Every figure traces
back to a row somebody entered on one of the register tabs, which is
why the page is worth trusting.
"""

from __future__ import annotations

from ..config import Config, DEPOSIT_NOTE, Palette
from ..layout import Registry
from ..writer import SheetWriter

NAME = "Dashboard"
LAST_COL = 11
TREND_DAYS = 10
LIST_ROWS = 9

#: Number, amount and date input columns. Text typed or pasted into one of
#: these is counted on the Dashboard, because the workbook cannot add it up.
TEXT_CHECK_NAMES = [
    "SaleDate", "SaleQtyTyped", "SaleReceived",
    "PayDate", "PayAmount",
    "DepDate", "DepCash", "DepOnline",
    "RecDate", "RecOrdered", "RecIn", "RecOut", "RecUnitCost",
    "PriceSale", "PriceCost", "StockOpening",
]


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME, tab_color=Palette.deep)

    s.banner(cfg.school.name or "School Uniform Sales",
             "Sales, collection, outstanding balances, banking and "
             "stock - the whole counter on one screen.",
             LAST_COL)
    s.set_col(0, 0, 24)
    for column in range(1, LAST_COL + 1):
        s.set_col(column, column, 14)

    row = 4
    row = s.note(
        row,
        "Nothing on this page is typed. Every number is counted from "
        "the Sales Entry, Payment History, Deposit Register and "
        "Stock tabs, so it is right the moment the last row was "
        "entered and wrong the moment somebody stops entering them.",
        LAST_COL, height=32)
    row += 1

    # ------------------------------------------------- the six cards --
    row = s.section(row, "Where the money stands", LAST_COL)
    s.kpi(row, 0, "Total sales", "=ROUND(SUM(SaleValue),2)", "money",
          note="Everything charged, paid or not")
    s.kpi(row, 2, "Total received",
          "=ROUND(SUM(SalePaidTotal),2)", "money",
          note="Counter payments plus later ones")
    s.kpi(row, 4, "Cash collection",
          "=ROUND(SUM(SaleCashAtTill)+SUMIFS(PayCash,PayIsMoney,1),2)",
          "money", note="Notes and coin, all time")
    s.kpi(row, 6, "Online collection",
          "=ROUND(SUM(SaleOnlineAtTill)+"
          "SUMIFS(PayOnline,PayIsMoney,1),2)",
          "money", note="Transfers and wallets")
    s.kpi(row, 8, "Pending payments", "=ROUND(SUM(SaleOwed),2)",
          "money", note="Still owed by families")
    row = s.kpi(row, 10, "Uniforms sold", "=SUM(SaleQty)", "int",
                note="Counted in sets, not in rows")
    row += 1

    # ------------------------------------------------- second row ----
    s.kpi(row, 0, "Collection rate",
          '=IFERROR(ROUND(SUM(SalePaidTotal)/SUM(SaleValue),4),"")',
          "percent0", note="Target is on the Settings tab")
    s.kpi(row, 2, "Overpaid / credit",
          "=ROUND(SUM(SaleCredit),2)", "money",
          note="Owed back to families")
    s.kpi(row, 4, "Undeposited cash",
          "=ROUND(SUM(SaleCashAtTill)+SUMIFS(PayCash,PayIsMoney,1)-"
          "SUM(DepCash),2)", "money",
          note="Collected in cash, not yet banked")
    s.kpi(row, 6, "Banked to date", "=ROUND(SUM(DepTotal),2)",
          "money", note="Cash and transfers into accounts")
    s.kpi(row, 8, "Sets in stock", "=SUM(StockRemaining)", "int",
          note="Across every size")
    row = s.kpi(row, 10, "Stock value", "=ROUND(SUM(StockValue),2)",
                "money", note="At cost price")
    row += 1

    row = s.note(
        row,
        "Total sales and total received are two different questions "
        "and the gap between them is the pending figure. Banked is a "
        "third question again: it is money that has moved, not money "
        "that has arrived, and it is never added to sales anywhere "
        "in this workbook.",
        LAST_COL, height=32)
    row += 1

    # ---------------------------------------------------- today ------
    row = s.section(row, "Today", LAST_COL)
    s.kpi(row, 0, "Sold today",
          "=SUMIFS(SaleQty,SaleDateNum,TodayDate)", "int")
    s.kpi(row, 2, "Sales value today",
          "=ROUND(SUMIFS(SaleValue,SaleDateNum,TodayDate),2)",
          "money")
    s.kpi(row, 4, "Collected today",
          "=ROUND(SUMIFS(SaleReceived,SaleDateNum,TodayDate)+"
          "SUMIFS(PayCollected,PayDateNum,TodayDate),2)", "money",
          note="Including instalments on older sales")
    s.kpi(row, 6, "Cash today",
          "=ROUND(SUMIFS(SaleCashAtTill,SaleDateNum,TodayDate)+"
          "SUMIFS(PayCash,PayDateNum,TodayDate,PayIsMoney,1),2)",
          "money")
    s.kpi(row, 8, "Online today",
          "=ROUND(SUMIFS(SaleOnlineAtTill,SaleDateNum,TodayDate)+"
          "SUMIFS(PayOnline,PayDateNum,TodayDate,PayIsMoney,1),2)",
          "money")
    row = s.kpi(row, 10, "Banked today",
                "=ROUND(SUMIFS(DepTotal,DepDateNum,TodayDate),2)",
                "money")
    row += 2

    # ------------------------------------------------ cash vs online --
    row = s.section(row, "Cash against online", LAST_COL)
    s.table_head(row, 0,
                 ["Method", "Collected", "Share", "Deposited",
                  "Still at the counter"],
                 widths=[24, 15, 11, 15, 19])
    head = row
    s.formula(head + 1, 0, '="Cash"', fmts.calc("text"))
    s.formula(head + 1, 1,
              "=ROUND(SUM(SaleCashAtTill)+SUMIFS(PayCash,PayIsMoney,1)"
              ",2)", fmts.calc("money"))
    s.formula(head + 1, 2,
              f'=IFERROR(ROUND($B{head + 2}/'
              f'($B{head + 2}+$B{head + 3}),4),"")',
              fmts.calc("percent"))
    s.formula(head + 1, 3, "=ROUND(SUM(DepCash),2)",
              fmts.calc("money"))
    s.formula(head + 1, 4,
              f"=ROUND($B{head + 2}-$D{head + 2},2)",
              fmts.calc("money"))
    s.formula(head + 2, 0, '="Online"', fmts.calc("text"))
    s.formula(head + 2, 1,
              "=ROUND(SUM(SaleOnlineAtTill)+"
              "SUMIFS(PayOnline,PayIsMoney,1),2)", fmts.calc("money"))
    s.formula(head + 2, 2,
              f'=IFERROR(ROUND($B{head + 3}/'
              f'($B{head + 2}+$B{head + 3}),4),"")',
              fmts.calc("percent"))
    s.formula(head + 2, 3, "=ROUND(SUM(DepOnline),2)",
              fmts.calc("money"))
    s.formula(head + 2, 4,
              f"=ROUND($B{head + 3}-$D{head + 3},2)",
              fmts.calc("money"))
    s.calc_row(head + 3, 0,
               ["Total",
                f"=ROUND($B{head + 2}+$B{head + 3},2)",
                "", f"=ROUND($D{head + 2}+$D{head + 3},2)",
                f"=ROUND($E{head + 2}+$E{head + 3},2)"],
               styles=["total_label", "money", "text", "money",
                       "money"])
    s.cf(f"E{head + 2}:E{head + 4}",
         {"type": "cell", "criteria": ">", "value": "CashLimit",
          "fmt": "bad"})
    row = head + 5
    row = s.note(
        row,
        "'Still at the counter' is collected less deposited. For "
        "cash it is what should physically be in the drawer; for "
        "online it is usually meaningless unless your school moves "
        "money between accounts, because the money is already in "
        "one. The red line is the cash limit from the Settings tab.",
        LAST_COL, height=38)
    row += 1

    # --------------------------------------------------- daily trend --
    row = s.section(row, "The last ten days", LAST_COL)
    s.table_head(row, 0,
                 ["Day", "Sets", "Sales value", "Collected", "Cash",
                  "Online", "Banked", "Still owed from that day"],
                 widths=[16, 9, 14, 14, 13, 13, 13, 22])
    head = row
    for n in range(TREND_DAYS):
        line = head + 1 + n
        day = f"(TodayDate-{TREND_DAYS - 1 - n})"
        s.formula(line, 0, f"={day}", fmts.calc("date"))
        s.formula(line, 1, f"=SUMIFS(SaleQty,SaleDateNum,{day})",
                  fmts.calc("int"))
        s.formula(line, 2,
                  f"=ROUND(SUMIFS(SaleValue,SaleDateNum,{day}),2)",
                  fmts.calc("money"))
        s.formula(line, 3,
                  f"=ROUND(SUMIFS(SaleReceived,SaleDateNum,{day})+"
                  f"SUMIFS(PayCollected,PayDateNum,{day}),2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SaleCashAtTill,SaleDateNum,{day})+"
                  f"SUMIFS(PayCash,PayDateNum,{day},PayIsMoney,1),2)",
                  fmts.calc("money"))
        s.formula(line, 5,
                  f"=ROUND(SUMIFS(SaleOnlineAtTill,SaleDateNum,{day})"
                  f"+SUMIFS(PayOnline,PayDateNum,{day},PayIsMoney,1)"
                  ",2)", fmts.calc("money"))
        s.formula(line, 6,
                  f"=ROUND(SUMIFS(DepTotal,DepDateNum,{day}),2)",
                  fmts.calc("money"))
        s.formula(line, 7,
                  f"=ROUND(SUMIFS(SaleOwed,SaleDateNum,{day}),2)",
                  fmts.calc("money"))
    s.cf(f"C{head + 2}:C{head + 1 + TREND_DAYS}",
         {"type": "data_bar", "bar_color": Palette.primary_light})
    s.cf(f"H{head + 2}:H{head + 1 + TREND_DAYS}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "warn"})
    row = head + TREND_DAYS + 2

    # ----------------------------------------------------- by size ----
    row = s.section(row, "Which sizes sell", LAST_COL)
    s.table_head(row, 0,
                 ["Size", "Sets sold", "Share", "Sales value",
                  "In stock", "Status"],
                 widths=[10, 12, 11, 15, 11, 16])
    head = row
    for n in range(1, LIST_ROWS + 1):
        line = head + n
        idx = (f'IFERROR(MATCH({n},PriceSoldRank,0),0)')
        s.formula(line, 0,
                  f'=IFERROR(INDEX(PriceSize,MATCH({n},'
                  f'PriceSoldRank,0))*1,"")', fmts.calc("int"))
        s.formula(line, 1,
                  f'=IFERROR(INDEX(PriceSoldQty,MATCH({n},'
                  f'PriceSoldRank,0))*1,"")', fmts.calc("int"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX(PriceSharePct,MATCH({n},'
                  f'PriceSoldRank,0))*1,"")', fmts.calc("percent"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX(PriceRevenue,MATCH({n},'
                  f'PriceSoldRank,0))*1,"")', fmts.calc("money"))
        s.formula(line, 4,
                  f'=IFERROR(INDEX(PriceInStock,MATCH({n},'
                  f'PriceSoldRank,0))*1,"")', fmts.calc("int"))
        s.formula(line, 5,
                  f'=IF({idx}=0,"",IFERROR(INDEX(StockStatus,'
                  f'MATCH(INDEX(PriceSize,MATCH({n},PriceSoldRank,0)),'
                  f'StockSize,0))&"",""))', fmts.calc("status"))
    s.cf(f"B{head + 2}:B{head + 1 + LIST_ROWS}",
         {"type": "data_bar", "bar_color": Palette.primary_light})
    s.cf(f"F{head + 2}:F{head + 1 + LIST_ROWS}",
         {"type": "text", "criteria": "containing",
          "value": "Out of stock", "fmt": "bad"})
    s.cf(f"F{head + 2}:F{head + 1 + LIST_ROWS}",
         {"type": "text", "criteria": "containing", "value": "Low",
          "fmt": "warn"})
    row = head + LIST_ROWS + 2

    # ---------------------------------------------------- by class ----
    row = s.section(row, "Which classes buy", LAST_COL)
    s.table_head(row, 0,
                 ["Class", "Sets sold", "Sales value", "Received",
                  "Still owed", "Students pending"],
                 widths=[16, 12, 15, 15, 14, 18])
    head = row
    from ..config import CLASSES
    shown = CLASSES[:LIST_ROWS + 3]
    for n, class_name in enumerate(shown):
        line = head + 1 + n
        key = f'"{class_name}"'
        s.write(line, 0, class_name, fmts.calc("text"))
        s.formula(line, 1, f"=SUMIFS(SaleQty,SaleClass,{key})",
                  fmts.calc("int"))
        s.formula(line, 2,
                  f"=ROUND(SUMIFS(SaleValue,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 3,
                  f"=ROUND(SUMIFS(SalePaidTotal,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SaleOwed,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 5,
                  f'=COUNTIFS(SaleClass,{key},SaleIsPending,1)',
                  fmts.calc("int"))
    last = head + len(shown)
    s.calc_row(last + 1, 0,
               ["All classes", "=SUM(SaleQty)",
                "=ROUND(SUM(SaleValue),2)",
                "=ROUND(SUM(SalePaidTotal),2)",
                "=ROUND(SUM(SaleOwed),2)",
                "=SUM(SaleIsPending)"],
               styles=["total_label", "int", "money", "money",
                       "money", "int"])
    s.cf(f"E{head + 2}:E{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "warn"})
    row = last + 3

    # ----------------------------------------------- paid vs pending --
    row = s.section(row, "Paid against pending", LAST_COL)
    s.table_head(row, 0,
                 ["Payment status", "Sales", "Sets", "Sales value",
                  "Received", "Balance"],
                 widths=[18, 10, 10, 15, 15, 14])
    head = row
    statuses = ["Fully paid", "Partly paid", "Unpaid", "Overpaid"]
    for n, status in enumerate(statuses):
        line = head + 1 + n
        key = f'"{status}"'
        s.write(line, 0, status, fmts.calc("status"))
        s.formula(line, 1, f"=COUNTIFS(SaleStatus,{key})",
                  fmts.calc("int"))
        s.formula(line, 2, f"=SUMIFS(SaleQty,SaleStatus,{key})",
                  fmts.calc("int"))
        s.formula(line, 3,
                  f"=ROUND(SUMIFS(SaleValue,SaleStatus,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SalePaidTotal,SaleStatus,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 5,
                  f"=ROUND(SUMIFS(SaleBalance,SaleStatus,{key}),2)",
                  fmts.calc("money"))
    s.cf(f"A{head + 2}:A{head + 5}",
         {"type": "text", "criteria": "containing",
          "value": "Fully paid", "fmt": "good"})
    s.cf(f"A{head + 2}:A{head + 5}",
         {"type": "text", "criteria": "containing",
          "value": "Partly", "fmt": "warn"})
    s.cf(f"A{head + 2}:A{head + 5}",
         {"type": "text", "criteria": "containing",
          "value": "Unpaid", "fmt": "bad"})
    s.cf(f"A{head + 2}:A{head + 5}",
         {"type": "text", "criteria": "containing",
          "value": "Overpaid", "fmt": "bad"})
    row = head + 6

    # ------------------------------------------- collection vs banked --
    row = s.section(row, "Collected against banked", LAST_COL)
    pairs = [
        ("Collected at the counter, all time",
         "=ROUND(SUM(SaleReceived)+SUMIFS(PayCollected,PayIsMoney,1)"
         ",2)",
         "Every rupee that came in, from sales and later payments"),
        ("Of which cash",
         "=ROUND(SUM(SaleCashAtTill)+SUMIFS(PayCash,PayIsMoney,1),2)",
         "Notes and coin"),
        ("Of which online",
         "=ROUND(SUM(SaleOnlineAtTill)+"
         "SUMIFS(PayOnline,PayIsMoney,1),2)",
         "Already in an account when it arrived"),
        ("Cash deposited", "=ROUND(SUM(DepCash),2)",
         "From the Deposit Register"),
        ("Online moved between accounts", "=ROUND(SUM(DepOnline),2)",
         "Usually zero, and that is fine"),
        ("Cash still with the cashier",
         "=ROUND(SUM(SaleCashAtTill)+SUMIFS(PayCash,PayIsMoney,1)-"
         "SUM(DepCash),2)",
         "Should match the drawer. Count it."),
        ("Deposits not yet verified",
         '=ROUND(SUMIFS(DepTotal,DepIsVerified,0),2)',
         "Banked but not yet seen on a statement"),
    ]
    head = row
    s.table_head(head, 0, ["Line", "Amount", "What it means"],
                 widths=[34, 16, 46])
    for n, (label, formula, meaning) in enumerate(pairs):
        line = head + 1 + n
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1, formula, fmts.calc("money"))
        s.write(line, 2, meaning, fmts.chrome("note"))
    row = head + len(pairs) + 2
    row = s.note(row, DEPOSIT_NOTE, LAST_COL, height=46)
    row += 1

    # ------------------------------------------------- what to do ----
    row = s.section(row, "What needs doing", LAST_COL)
    s.table_head(row, 0,
                 ["Where", "Urgent", "Chase", "Order", "Check",
                  "Duplicates"],
                 widths=[24, 12, 12, 12, 12, 14])
    head = row
    registers = [
        ("Sales Entry", "SaleAlert"),
        ("Payment History", "PayAlert"),
        ("Deposit Register", "DepAlert"),
        ("Inventory", "StockAlert"),
        ("Stock Receipts", "RecAlert"),
        ("Price List", "PriceAlert"),
    ]
    for n, (label, alert) in enumerate(registers):
        line = head + 1 + n
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1, f'=COUNTIF({alert},"Urgent -*")',
                  fmts.calc("int"))
        s.formula(line, 2,
                  f'=COUNTIF({alert},"Chase -*")+'
                  f'COUNTIF({alert},"Overdue -*")+'
                  f'COUNTIF({alert},"Pending -*")', fmts.calc("int"))
        s.formula(line, 3,
                  f'=COUNTIF({alert},"Order -*")+'
                  f'COUNTIF({alert},"Out of stock -*")',
                  fmts.calc("int"))
        s.formula(line, 4,
                  f'=COUNTIF({alert},"Check -*")+'
                  f'COUNTIF({alert},"Add -*")+'
                  f'COUNTIF({alert},"Missing -*")+'
                  f'COUNTIF({alert},"Confirm -*")', fmts.calc("int"))
        s.formula(line, 5, f'=COUNTIF({alert},"Duplicate -*")',
                  fmts.calc("int"))
    # Text typed or pasted into a number or date cell. The workbook cannot
    # add it up, so it counts as zero (or "Not a date") until retyped.
    line = head + 1 + len(registers)
    s.write(line, 0, "Typed as text", fmts.chrome("label"))
    s.formula(line, 4,
              "=" + "+".join(f"COUNTA({name})-COUNT({name})"
                             for name in TEXT_CHECK_NAMES),
              fmts.calc("int"))
    last = line
    s.cf(f"B{head + 2}:F{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "warn"})
    s.cf(f"B{head + 2}:B{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0,
          "fmt": "bad"})
    row = last + 2
    row = s.note(
        row,
        "Every count here is a filter away: open the tab named in "
        "the first column, filter its 'What needs doing' column on "
        "the same word, and you are looking at exactly these rows. "
        "'Typed as text' counts words typed or pasted into a number or "
        "date column - retype those cells as numbers or dates, or the "
        "sale, payment or stock row they belong to is not counted.",
        LAST_COL, height=28)

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
