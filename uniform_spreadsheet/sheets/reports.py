"""`Sales Reports` - size by size, class by class, month by month.

The three cuts of the data that get asked for at a management
meeting, on one page: which sizes move, which classes buy, and how
each month compared with the one before. Everything is counted from
the Sales Entry tab, so none of it can disagree with the register.

The size table is the one to read before placing an order. The class
table is the one to read before chasing payments.
"""

from __future__ import annotations

from ..config import CLASSES, Config, MONTH_NAMES, Palette, SECTIONS
from ..layout import Registry, col_letter
from ..writer import SheetWriter

NAME = "Sales Reports"
LAST_COL = 10


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.primary_mid)

    s.banner("Sales Reports",
             "Size-wise, class-wise and month-by-month - counted "
             "from the register, never typed.",
             LAST_COL)
    s.set_col(0, 0, 22)
    for column in range(1, LAST_COL + 1):
        s.set_col(column, column, 14)

    row = 4
    row = s.note(
        row,
        "Every figure here is a count of rows on the Sales Entry "
        "tab. If a number looks wrong, filter that tab the same way "
        "and the rows behind it are in front of you.",
        LAST_COL, height=28)
    row += 1

    # --------------------------------------------------- size-wise --
    row = s.section(row, "Size-wise sales", LAST_COL)
    s.table_head(row, 0,
                 ["Size", "Fits", "Sets sold", "Share", "Sales value",
                  "Received", "Owed", "Price", "In stock",
                  "Weeks cover", "Status"],
                 widths=[9, 18, 11, 10, 15, 15, 13, 12, 11, 13, 15])
    head = row
    sizes = cfg.sizes()
    for n, size in enumerate(sizes):
        line = head + 1 + n
        s.write(line, 0, size, fmts.calc("int"))
        s.formula(line, 1,
                  f'=IFERROR(INDEX(PriceFits,MATCH({size},'
                  f'PriceSize,0))&"","")', fmts.calc("text"))
        s.formula(line, 2, f"=SUMIFS(SaleQty,SaleSize,{size})",
                  fmts.calc("int"))
        s.formula(line, 3,
                  f'=IFERROR(ROUND(SUMIFS(SaleQty,SaleSize,{size})/'
                  f'SUM(SaleQty),4),"")', fmts.calc("percent"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SaleValue,SaleSize,{size}),2)",
                  fmts.calc("money"))
        s.formula(line, 5,
                  f"=ROUND(SUMIFS(SalePaidTotal,SaleSize,{size}),2)",
                  fmts.calc("money"))
        s.formula(line, 6,
                  f"=ROUND(SUMIFS(SaleOwed,SaleSize,{size}),2)",
                  fmts.calc("money"))
        s.formula(line, 7,
                  f'=IFERROR(INDEX(PriceSale,MATCH({size},'
                  f'PriceSize,0))*1,"")', fmts.calc("money"))
        s.formula(line, 8,
                  f'=IFERROR(INDEX(StockRemaining,MATCH({size},'
                  f'StockSize,0))*1,"")', fmts.calc("int"))
        s.formula(line, 9,
                  f'=IFERROR(INDEX(StockWeeksCover,MATCH({size},'
                  f'StockSize,0))*1,"")', fmts.calc("number1"))
        s.formula(line, 10,
                  f'=IFERROR(INDEX(StockStatus,MATCH({size},'
                  f'StockSize,0))&"","")', fmts.calc("status"))
    last = head + len(sizes)
    s.calc_row(last + 1, 0,
               ["All sizes", "", "=SUM(SaleQty)", "",
                "=ROUND(SUM(SaleValue),2)",
                "=ROUND(SUM(SalePaidTotal),2)",
                "=ROUND(SUM(SaleOwed),2)", "",
                "=SUM(StockRemaining)", "", ""],
               styles=["total_label", "text", "int", "text", "money",
                       "money", "money", "text", "int", "text",
                       "text"])
    s.cf(f"C{head + 2}:C{last + 1}",
         {"type": "data_bar", "bar_color": Palette.primary_light})
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "cell", "criteria": "<=", "value": "LowStockLevel",
          "fmt": "warn"})
    s.cf(f"I{head + 2}:I{last + 1}",
         {"type": "cell", "criteria": "<=", "value": 0,
          "fmt": "bad"})
    row = last + 3

    # -------------------------------------------------- class-wise --
    row = s.section(row, "Class-wise sales", LAST_COL)
    s.table_head(row, 0,
                 ["Class", "Students served", "Sets sold",
                  "Sales value", "Received", "Owed", "Credit",
                  "Fully paid", "Pending", "Collection rate"],
                 widths=[16, 16, 11, 15, 15, 14, 13, 12, 11, 15])
    head = row
    for n, class_name in enumerate(CLASSES):
        line = head + 1 + n
        key = f'"{class_name}"'
        s.write(line, 0, class_name, fmts.calc("text"))
        s.formula(line, 1, f"=COUNTIFS(SaleClass,{key})",
                  fmts.calc("int"),)
        s.formula(line, 2, f"=SUMIFS(SaleQty,SaleClass,{key})",
                  fmts.calc("int"))
        s.formula(line, 3,
                  f"=ROUND(SUMIFS(SaleValue,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SalePaidTotal,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 5,
                  f"=ROUND(SUMIFS(SaleOwed,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 6,
                  f"=ROUND(SUMIFS(SaleCredit,SaleClass,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 7,
                  f'=COUNTIFS(SaleClass,{key},SaleStatus,'
                  f'"Fully paid")', fmts.calc("int"))
        s.formula(line, 8,
                  f"=COUNTIFS(SaleClass,{key},SaleIsPending,1)",
                  fmts.calc("int"))
        s.formula(line, 9,
                  f'=IFERROR(ROUND(SUMIFS(SalePaidTotal,SaleClass,'
                  f'{key})/SUMIFS(SaleValue,SaleClass,{key}),4),"")',
                  fmts.calc("percent"))
    last = head + len(CLASSES)
    s.calc_row(last + 1, 0,
               ["All classes", "=COUNTIF(SaleDateNum,\">0\")",
                "=SUM(SaleQty)", "=ROUND(SUM(SaleValue),2)",
                "=ROUND(SUM(SalePaidTotal),2)",
                "=ROUND(SUM(SaleOwed),2)",
                "=ROUND(SUM(SaleCredit),2)",
                '=COUNTIFS(SaleStatus,"Fully paid")',
                "=SUM(SaleIsPending)",
                '=IFERROR(ROUND(SUM(SalePaidTotal)/SUM(SaleValue),4)'
                ',"")'],
               styles=["total_label", "int", "int", "money", "money",
                       "money", "money", "int", "int", "percent"])
    s.cf(f"F{head + 2}:F{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "warn"})
    s.cf(f"J{head + 2}:J{last + 1}",
         {"type": "cell", "criteria": "<", "value":
          "TargetCollection", "fmt": "warn"})
    row = last + 3

    # ------------------------------------------------ section-wise --
    row = s.subsection(row, "By section", LAST_COL)
    s.table_head(row, 0,
                 ["Section", "Sales", "Sets sold", "Sales value",
                  "Received", "Owed"],
                 widths=[18, 12, 12, 16, 16, 14])
    head = row
    for n, section in enumerate(SECTIONS):
        line = head + 1 + n
        key = f'"{section}"'
        s.write(line, 0, section, fmts.calc("text"))
        s.formula(line, 1, f"=COUNTIFS(SaleSection,{key})",
                  fmts.calc("int"))
        s.formula(line, 2, f"=SUMIFS(SaleQty,SaleSection,{key})",
                  fmts.calc("int"))
        s.formula(line, 3,
                  f"=ROUND(SUMIFS(SaleValue,SaleSection,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SalePaidTotal,SaleSection,{key}),"
                  f"2)", fmts.calc("money"))
        s.formula(line, 5,
                  f"=ROUND(SUMIFS(SaleOwed,SaleSection,{key}),2)",
                  fmts.calc("money"))
    row = head + len(SECTIONS) + 2

    # ------------------------------------------------- month by month --
    row = s.section(row, "Month by month", LAST_COL)
    s.table_head(row, 0,
                 ["Month", "Sets sold", "Sales value", "Collected",
                  "Cash", "Online", "Banked", "Owed at month end",
                  "Adjustments"],
                 widths=[14, 12, 15, 15, 14, 14, 14, 18, 14])
    head = row
    for n, month_name in enumerate(MONTH_NAMES):
        line = head + 1 + n
        key = f'TEXT(DATE(ReportYear,{n + 1},1),"yyyy-mm")'
        s.write(line, 0, month_name, fmts.calc("text"))
        s.formula(line, 1, f"=SUMIFS(SaleQty,SaleMonth,{key})",
                  fmts.calc("int"))
        s.formula(line, 2,
                  f"=ROUND(SUMIFS(SaleValue,SaleMonth,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 3,
                  f"=ROUND(SUMIFS(SaleReceived,SaleMonth,{key})+"
                  f"SUMIFS(PayCollected,PayMonth,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 4,
                  f"=ROUND(SUMIFS(SaleCashAtTill,SaleMonth,{key})+"
                  f"SUMIFS(PayCash,PayMonth,{key},PayIsMoney,1),2)",
                  fmts.calc("money"))
        s.formula(line, 5,
                  f"=ROUND(SUMIFS(SaleOnlineAtTill,SaleMonth,{key})+"
                  f"SUMIFS(PayOnline,PayMonth,{key},PayIsMoney,1),2)",
                  fmts.calc("money"))
        s.formula(line, 6,
                  f"=ROUND(SUMIFS(DepTotal,DepMonth,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 7,
                  f"=ROUND(SUMIFS(SaleOwed,SaleMonth,{key}),2)",
                  fmts.calc("money"))
        s.formula(line, 8,
                  f'=ROUND(SUMIFS(PaySigned,PayMonth,{key})-'
                  f'SUMIFS(PayCollected,PayMonth,{key}),2)',
                  fmts.calc("money"))
    last = head + len(MONTH_NAMES)
    s.calc_row(last + 1, 0,
               ["The year", "=SUM(SaleQty)",
                "=ROUND(SUM(SaleValue),2)",
                "=ROUND(SUM(SaleReceived)+"
                "SUMIFS(PayCollected,PayIsMoney,1),2)",
                "=ROUND(SUM(SaleCashAtTill)+"
                "SUMIFS(PayCash,PayIsMoney,1),2)",
                "=ROUND(SUM(SaleOnlineAtTill)+"
                "SUMIFS(PayOnline,PayIsMoney,1),2)",
                "=ROUND(SUM(DepTotal),2)",
                "=ROUND(SUM(SaleOwed),2)",
                "=ROUND(SUM(PaySigned)-"
                "SUMIFS(PayCollected,PayIsMoney,1),2)"],
               styles=["total_label", "int", "money", "money",
                       "money", "money", "money", "money", "money"])
    s.cf(f"C{head + 2}:C{last + 1}",
         {"type": "data_bar", "bar_color": Palette.primary_light})
    row = last + 2
    row = s.note(
        row,
        "The months run on the reporting year set on the Settings "
        "tab. 'Adjustments' is the part of the month's balance "
        "movement that was not money - concessions, discounts and "
        "write-offs - which is why collected and balance movement "
        "differ.",
        LAST_COL, height=32)
    row += 1

    # ------------------------------------------------ against target --
    row = s.section(row, "Against the year's targets", LAST_COL)
    s.table_head(row, 0,
                 ["Measure", "Target", "Actual", "Difference",
                  "Of target"],
                 widths=[28, 16, 16, 16, 14])
    head = row
    targets = [
        ("Sets sold", "=TargetSets", "=SUM(SaleQty)", "int"),
        ("Sales value", "=TargetRevenue",
         "=ROUND(SUM(SaleValue),2)", "money"),
        ("Collected", "=ROUND(TargetRevenue*TargetCollection,2)",
         "=ROUND(SUM(SalePaidTotal),2)", "money"),
    ]
    for n, (label, target, actual, style) in enumerate(targets):
        line = head + 1 + n
        s.write(line, 0, label, fmts.chrome("label"))
        s.formula(line, 1, target, fmts.calc(style))
        s.formula(line, 2, actual, fmts.calc(style))
        s.formula(line, 3,
                  f"=ROUND($C{line + 1}-$B{line + 1},2)",
                  fmts.calc(style))
        s.formula(line, 4,
                  f'=IFERROR(ROUND($C{line + 1}/$B{line + 1},4),"")',
                  fmts.calc("percent0"))
    last = head + len(targets)
    s.cf(f"D{head + 2}:D{last + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "warn"})
    s.cf(f"D{head + 2}:D{last + 1}",
         {"type": "cell", "criteria": ">=", "value": 0,
          "fmt": "good"})
    row = last + 2

    # ------------------------------------------------ enrolment gap --
    # Premium addition (not in the source document): the class table
    # above says how many students were served; this one asks how many
    # the school expects, so the counter can see how many are still to
    # be fitted before the next delivery. The enrolment column is the
    # only typed figure on the page.
    row = row + 1
    row = s.section(row, "Class enrolment gap - students still to fit "
                    "(premium)", LAST_COL)
    s.note(row, "Type the expected number of students in each class in "
           "the cream column. Students served is counted from Sales "
           "Entry. Leave a class blank until its enrolment is known.",
           LAST_COL)
    row += 1
    s.table_head(row, 0,
                 ["Class", "Expected students (type in)",
                  "Students served", "Still to fit", "Fitted"],
                 widths=[16, 22, 16, 14, 12])
    head = row
    for n, class_name in enumerate(CLASSES):
        line = head + 1 + n
        excel = line + 1
        key = f'"{class_name}"'
        s.write(line, 0, class_name, fmts.calc("text"))
        s.write(line, 1, None, fmts.input("int"))
        s.formula(line, 2, f"=COUNTIFS(SaleClass,{key})",
                  fmts.calc("int"))
        s.formula(line, 3,
                  f'=IF(N($B{excel})=0,"",MAX(0,$B{excel}-$C{excel}))',
                  fmts.calc("int"))
        s.formula(line, 4,
                  f'=IF(N($B{excel})=0,"",ROUND($C{excel}/$B{excel},4))',
                  fmts.calc("percent0"))
    last = head + len(CLASSES)
    first_data = head + 2
    b_rng = f"$B${first_data}:$B${last + 1}"
    c_rng = f"$C${first_data}:$C${last + 1}"
    d_rng = f"$D${first_data}:$D${last + 1}"
    # the totals only cover classes whose enrolment has been typed in,
    # so a class with no figure cannot drag the fitted rate down
    s.calc_row(last + 1, 0,
               ["All classes (typed-in classes)",
                f"=SUM({b_rng})",
                f'=SUMIFS({c_rng},{b_rng},"<>")',
                f'=IF(COUNT({b_rng})=0,"",SUM({d_rng}))',
                f'=IF(COUNT({b_rng})=0,"",ROUND(SUMIFS({c_rng},{b_rng},'
                f'"<>")/SUM({b_rng}),4))'],
               styles=["total_label", "int", "int", "int", "percent0"])
    s.cf(f"D{first_data}:D{last + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "warn"})
    row = last + 3

    # ------------------------------------------------ class by size --
    # Premium addition (not in the source document): which sizes each
    # class has actually bought, so the next order can be split by class
    # as well as by total. Counted from Sales Entry; nothing typed.
    row = s.section(row, "Class by size - sets sold (premium)", LAST_COL)
    sizes = cfg.sizes()
    s.table_head(row, 0,
                 ["Class"] + [str(size) for size in sizes] + ["Total"],
                 widths=[16] + [9] * len(sizes) + [10])
    head = row
    for n, class_name in enumerate(CLASSES):
        line = head + 1 + n
        excel = line + 1
        key = f'"{class_name}"'
        s.write(line, 0, class_name, fmts.calc("text"))
        for i, size in enumerate(sizes):
            s.formula(line, 1 + i,
                      f"=SUMIFS(SaleQty,SaleClass,{key},SaleSize,{size})",
                      fmts.calc("int"))
        total_col = 1 + len(sizes)
        s.formula(line, total_col,
                  f"=SUM(B{excel}:{col_letter(total_col - 1)}{excel})",
                  fmts.calc("int"))
    last = head + len(CLASSES)
    first_data = head + 2
    totals = ["All classes"]
    for i in range(len(sizes) + 1):
        letter = col_letter(1 + i)
        totals.append(f"=SUM({letter}{first_data}:{letter}{last + 1})")
    s.calc_row(last + 1, 0, totals,
               styles=["total_label"] + ["int"] * (len(sizes) + 1))
    s.cf(f"B{first_data}:{col_letter(len(sizes))}{last + 1}",
         {"type": "cell", "criteria": "=", "value": 0, "fmt": "muted"})
    row = last + 3

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
