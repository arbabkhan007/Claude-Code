"""`Settings & Lists` - every number and every list the workbook runs on.

Nothing here assumes a Pakistani school, a rupee, or a particular way
of running a uniform counter. The currency sign, the class names, the
sections, the payment channels, the stock warning levels, the chase
window and the banking deadline are all set here, once, and every
other tab follows.

Four of them are worth a second look before you start.

The rounding tolerance decides when a balance of two rupees counts as
settled. Set it to zero and your pending list will fill up with small
change nobody intends to collect.

The overpayment tolerance does the same at the other end, and should
usually stay at zero: a parent who has paid too much is owed money,
and that is worth seeing.

The low stock level drives every ordering warning in the workbook. A
school that reorders in forties wants a different number from one
that reorders in tens.

The ID prefixes decide what your Sale IDs look like. Change them
before you have entered two hundred sales, not after.
"""

from __future__ import annotations

import datetime as _dt
from typing import List, Tuple

from ..config import (ADJUSTMENT_REASONS, BANK_ACCOUNTS, BALANCE_NOTE,
                      CLASSES, CURRENCIES, DEPOSIT_NOTE, DEPOSIT_TYPES,
                      DISCLAIMER, DUPLICATE_NOTE, ENTRY_TYPES,
                      HONESTY_NOTE, ID_PREFIX_FIELDS, MONTH_NAMES,
                      ONLINE_CHANNELS, PAYMENT_METHODS,
                      PAYMENT_STATUSES, PRIVACY_NOTE, RECEIPT_NOTE,
                      SALE_CHANNELS, SECTIONS, SIZE_TABLE, STAFF,
                      STOCK_MOVE_TYPES, STOCK_NOTE, STOCK_STATUSES,
                      SUPPLIERS, WEEKDAYS, YES_NO, Config, Palette)
from ..layout import Registry, col_letter, dynamic_name, quote_sheet
from ..writer import SheetWriter, list_from, number_check, yes_no

NAME = "Settings & Lists"
LAST_COL = 11

#: name -> values. Every fixed drop-down in the workbook comes from here.
LISTS: List[Tuple[str, List[str]]] = [
    ("YesNoList", list(YES_NO)),
    ("ClassList", list(CLASSES)),
    ("SectionList", list(SECTIONS)),
    ("MethodList", list(PAYMENT_METHODS)),
    ("OnlineChannelList", list(ONLINE_CHANNELS)),
    ("StatusList", list(PAYMENT_STATUSES)),
    ("EntryTypeList", list(ENTRY_TYPES)),
    ("DepositTypeList", list(DEPOSIT_TYPES)),
    ("AccountList", list(BANK_ACCOUNTS)),
    ("StaffList", list(STAFF)),
    ("SupplierList", list(SUPPLIERS)),
    ("MoveTypeList", list(STOCK_MOVE_TYPES)),
    ("StockStatusList", list(STOCK_STATUSES)),
    ("ChannelList", list(SALE_CHANNELS)),
    ("ReasonList", list(ADJUSTMENT_REASONS)),
    ("WeekdayList", list(WEEKDAYS)),
    ("MonthNameList", list(MONTH_NAMES)),
    ("CurrencyList", [code for _sign, code in CURRENCIES]),
]


def _month_keys(today: _dt.date, back: int = 18,
                ahead: int = 18) -> List[str]:
    """`yyyy-mm` keys around today - what every monthly total groups on."""
    start = today.year * 12 + today.month - 1 - back
    return [f"{(start + n) // 12:04d}-{(start + n) % 12 + 1:02d}"
            for n in range(back + ahead + 1)]


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME, tab_color=Palette.ink)
    sheet_ref = quote_sheet(NAME)

    s.banner("Settings & Lists",
             "Your school, your prices, your rules, your lists. Set "
             "these once and every other tab follows.",
             LAST_COL)
    s.set_col(0, 0, 3)
    s.set_col(1, 2, 30)
    s.set_col(3, 3, 18)
    s.set_col(4, LAST_COL, 17)

    row = 4
    row = s.note(
        row,
        "White cells are yours to change; everything else is locked "
        "and calculated. Nothing here assumes a country, a currency "
        "or a size of school - put your own class names, your own "
        "sections and your own thresholds in, and the rest of the "
        "workbook follows.",
        LAST_COL, height=34)
    row += 1

    # -------------------------------------------------------- school --
    row = s.section(row, "Your school", LAST_COL)
    row = s.field(row, "School name", cfg.school.name,
                  name="SchoolName", value_end=5, help_col=7,
                  help_text="Printed at the top of every receipt, "
                            "statement and daily report.")
    row = s.field(row, "Head of school", cfg.school.head,
                  name="HeadName", value_end=5, help_col=7)
    row = s.field(row, "Uniform in-charge", cfg.school.incharge,
                  name="InChargeName", value_end=5, help_col=7,
                  help_text="Who runs the uniform counter. Their "
                            "name goes on the receipt.")
    row = s.field(row, "Phone", cfg.school.phone, name="SchoolPhone",
                  value_end=5, help_col=7)
    row = s.field(row, "Email", cfg.school.email, name="SchoolEmail",
                  value_end=5, help_col=7)
    row = s.field(row, "Address", cfg.school.address_1,
                  name="SchoolAddress", value_end=5, help_col=7)
    row = s.field(row, "Address line 2", cfg.school.address_2,
                  value_end=5, help_col=7)
    row = s.field(row, "City", cfg.school.city, name="SchoolCity",
                  value_end=5, help_col=7)
    row = s.field(row, "Province / region", cfg.school.region,
                  value_end=5, help_col=7)
    row = s.field(row, "Postal code", cfg.school.postcode)
    row = s.field(row, "Country", cfg.school.country, value_end=5,
                  help_col=7)
    row = s.field(row, "Registration number", cfg.school.registration,
                  value_end=5, help_col=7,
                  help_text="Shown on the printable receipt, if your "
                            "board requires it.")
    row = s.field(row, "Academic session", cfg.school.session,
                  name="SessionName", value_end=5, help_col=7,
                  help_text="'2026-27'. Printed on receipts and "
                            "statements so a parent knows which year "
                            "they are looking at.")
    row = s.field(row, "What is being sold", "Sports uniform set",
                  name="ItemName", value_end=5, help_col=7,
                  help_text="The item description on the receipt. "
                            "Change it if you sell something else "
                            "the same way.")
    row = s.field(row, "Currency symbol", cfg.currency,
                  name="CurrencySign",
                  help_text="Shown on screen. The cell formats "
                            "follow the symbol you build the file "
                            "with.")
    row = s.field(row, "Currency code", cfg.currency_code,
                  validate=list_from("CurrencyList"))
    row = s.field(row, "Today", None, style="date", name="TodayDate",
                  mode="calc", formula="=TODAY()",
                  help_text="Live. Everything that says 'overdue', "
                            "'days owing' or 'this week' reads this "
                            "one cell.")
    row = s.field(row, "Reporting year", cfg.report_year, style="int",
                  name="ReportYear", validate=number_check(2000, 2100),
                  help_text="The year the Monthly and Annual reports "
                            "cover.")
    row = s.field(row, "Year starts", None, style="date",
                  name="YearStart", mode="calc",
                  formula="=DATE(ReportYear,1,1)")
    row = s.field(row, "Year ends", None, style="date",
                  name="YearEnd", mode="calc",
                  formula="=DATE(ReportYear,12,31)")
    row = s.field(row, "This month", None, style="text",
                  name="ThisMonthKey", mode="calc",
                  formula='=TEXT(TODAY(),"yyyy-mm")',
                  help_text="The month key every monthly total "
                            "groups on.")
    row += 1

    # ------------------------------------------------ money handling --
    row = s.section(row, "How payments are treated", LAST_COL)
    row = s.note(row, BALANCE_NOTE, LAST_COL, height=46)
    row += 1
    row = s.field(row, "Rounding tolerance", cfg.rounding_tolerance,
                  style="money", name="RoundingTolerance",
                  validate=number_check(0, 10000),
                  help_text="A balance smaller than this counts as "
                            "fully paid. Set it to zero and the "
                            "pending list fills with small change; "
                            "set it too high and real debts "
                            "disappear.")
    row = s.field(row, "Overpayment tolerance", cfg.overpay_tolerance,
                  style="money", name="OverpayTolerance",
                  validate=number_check(0, 10000),
                  help_text="Overpayment ignored before a sale is "
                            "called 'Overpaid'. Best left at zero - "
                            "money owed back to a family is worth "
                            "seeing.")
    row = s.field(row, "Chase a balance after", cfg.chase_pending_days,
                  style="int", name="ChaseAfterDays",
                  validate=number_check(0, 365),
                  help_text="Days before an unpaid balance appears "
                            "on the reminder list.")
    row = s.field(row, "Statement covers", cfg.statement_days,
                  style="int", name="StatementDays",
                  validate=number_check(1, 3650),
                  help_text="How many days back a student statement "
                            "looks by default.")
    row = s.field(row, "Lowest believable price", cfg.sale_price_floor,
                  style="money", name="PriceFloor",
                  validate=number_check(0, 1000000),
                  help_text="A sale below this is flagged for "
                            "checking - usually a missing price "
                            "rather than a real giveaway.")
    row = s.field(row, "Most sets in one sale", cfg.max_quantity,
                  style="int", name="MaxQuantity",
                  validate=number_check(1, 500),
                  help_text="A guard against a stray keystroke "
                            "turning 2 into 22.")
    row += 1

    # ---------------------------------------------- cash and deposits --
    row = s.section(row, "Cash handling and banking", LAST_COL)
    row = s.note(row, DEPOSIT_NOTE, LAST_COL, height=52)
    row += 1
    row = s.field(row, "Cash the counter may hold",
                  cfg.cash_limit_in_hand, style="money",
                  name="CashLimit", validate=number_check(0, 10000000),
                  help_text="Undeposited cash above this is flagged "
                            "on the dashboard and the reconciliation "
                            "tab. It is a safety limit, not an "
                            "accounting rule.")
    row = s.field(row, "Bank takings within", cfg.deposit_within_days,
                  style="int", name="DepositWithinDays",
                  validate=number_check(0, 60),
                  help_text="Days between taking money and getting "
                            "it into an account. Deposits slower "
                            "than this are flagged.")
    row = s.field(row, "Online needs a deposit row?", "No",
                  name="OnlineNeedsDeposit", validate=yes_no(),
                  help_text="Most schools answer No: money paid "
                            "online is already in the account. "
                            "Answer Yes only if you move it between "
                            "accounts and want that tracked.")
    row += 1

    # ------------------------------------------------------ the stock --
    row = s.section(row, "Stock warnings", LAST_COL)
    row = s.note(row, STOCK_NOTE, LAST_COL, height=52)
    row += 1
    row = s.field(row, "Low stock level", cfg.low_stock_level,
                  style="int", name="LowStockLevel",
                  validate=number_check(0, 10000),
                  help_text="A size at or below this is amber and "
                            "appears on the ordering list.")
    row = s.field(row, "Critical stock level",
                  cfg.critical_stock_level, style="int",
                  name="CriticalStockLevel",
                  validate=number_check(0, 10000),
                  help_text="Nearly gone. Should be below the low "
                            "stock level.")
    row = s.field(row, "Suggested order quantity",
                  cfg.reorder_quantity, style="int",
                  name="ReorderQuantity",
                  validate=number_check(1, 100000),
                  help_text="The smallest top-up the Inventory tab "
                            "will suggest.")
    row += 1

    # -------------------------------------------------------- targets --
    row = s.section(row, "Targets for the year", LAST_COL)
    row = s.field(row, "Sets to sell", cfg.target_sets_year,
                  style="int", name="TargetSets",
                  validate=number_check(0, 1000000),
                  help_text="Used on the dashboard and the annual "
                            "summary. A guess is better than "
                            "nothing.")
    row = s.field(row, "Sales value target", cfg.target_revenue_year,
                  style="money", name="TargetRevenue",
                  validate=number_check(0, 1000000000))
    row = s.field(row, "Collection rate target",
                  cfg.target_collection_rate, style="percent",
                  name="TargetCollection",
                  validate=number_check(0, 1),
                  help_text="What share of the sales value you "
                            "expect to actually collect. 95% is a "
                            "realistic school figure; 100% is not.")
    row += 1

    # ------------------------------------------------- the selectors --
    row = s.section(row, "Report selectors", LAST_COL)
    row = s.note(
        row,
        "These are the cells the reports read. You can set them "
        "here, but it is easier to set them on the report itself - "
        "the Daily Summary, the printable receipt and the student "
        "statement each have their own selector box at the top, and "
        "they all write back to these same cells.",
        LAST_COL, height=38)
    row += 1
    row = s.field(row, "Report date", cfg.today, style="date",
                  name="ReportDate",
                  help_text="The day the Daily Summary and the "
                            "printable daily report cover.")
    row = s.field(row, "Report month", cfg.today.strftime("%Y-%m"),
                  name="ReportMonth", validate=list_from("MonthKeyList"),
                  help_text="The month the monthly report covers, as "
                            "yyyy-mm.")
    row = s.field(row, "Receipt for sale", "", name="PrintSale",
                  validate=list_from("SaleIDList"),
                  help_text="The Sale ID the printable receipt is "
                            "set to.")
    row = s.field(row, "Statement - student", "",
                  name="StatementStudent",
                  help_text="The student whose statement and history "
                            "the search tab shows. Type the name as "
                            "it appears on the sale.")
    row = s.field(row, "Statement - class", "", name="StatementClass",
                  validate=list_from("ClassList"))
    row = s.field(row, "Statement - section", "",
                  name="StatementSection",
                  validate=list_from("SectionList"))
    row = s.field(row, "Search - class filter", "",
                  name="FilterClass", validate=list_from("ClassList"),
                  help_text="Leave blank for every class.")
    row = s.field(row, "Search - section filter", "",
                  name="FilterSection",
                  validate=list_from("SectionList"),
                  help_text="Leave blank for every section.")
    row = s.field(row, "Search - status filter", "",
                  name="FilterStatus", validate=list_from("StatusList"),
                  help_text="Paid, partly paid, unpaid or overpaid. "
                            "Blank shows all of them.")
    row = s.field(row, "Search - size filter", "", style="int",
                  name="FilterSize", validate=list_from("SizeList"),
                  help_text="Leave blank for every size.")
    row += 1

    # ------------------------------------------------------- prefixes --
    row = s.section(row, "ID prefixes", LAST_COL)
    row = s.note(
        row,
        "The letters in front of every automatic ID. The Sale ID "
        "matters most - it is the number on the parent's receipt and "
        "the key every later payment points at. Change these before "
        "you have entered two hundred sales, not after: rows already "
        "entered keep the ID they were given.",
        LAST_COL, height=44)
    row += 1
    half = (len(ID_PREFIX_FIELDS) + 1) // 2
    top = row
    for index, (label, default, name, _digits, hint) in enumerate(
            ID_PREFIX_FIELDS):
        column = 0 if index < half else 4
        line = top + (index if index < half else index - half)
        s.write(line, column + 1, label, fmts.chrome("label_bold"))
        s.write(line, column + 2, default, fmts.input("text"))
        s.write(line, column + 3, hint, fmts.chrome("note"))
        book.define_name(
            name, f"={sheet_ref}!${col_letter(column + 2)}${line + 1}")
    row = top + half + 1

    # ------------------------------------------------- size reference --
    row = s.section(row, "Size guide", LAST_COL)
    row = s.note(
        row,
        "A reminder of which size usually fits which class. The "
        "prices themselves are NOT here - they live on the Price "
        "List tab, which is the only place in the workbook a price "
        "is typed.",
        LAST_COL, height=32)
    row += 1
    guide_head = row
    s.table_head(guide_head, 1, ["Size", "Usually fits"],
                 widths=[12, 30])
    first_guide = guide_head + 1
    from ..config import SIZE_FITS
    for index, (size, _price, _cost, _stock) in enumerate(SIZE_TABLE):
        line = first_guide + index
        s.write(line, 1, size, fmts.calc("int"))
        s.write(line, 2, SIZE_FITS.get(size, ""), fmts.calc("text"))
    row = first_guide + len(SIZE_TABLE) + 1

    # ---------------------------------------------------------- lists --
    row = s.section(row, "Drop-down lists", LAST_COL)
    row = s.note(
        row,
        "Add new entries directly under the last one in a column - "
        "every list has room to grow and blank rows are ignored. Do "
        "not delete a whole column: a drop-down pointing at a "
        "missing list stops working. The class names, the sections "
        "and the staff names are yours to rename - what is here is "
        "only a starting point.",
        LAST_COL, height=44)
    row += 1

    per_row = 4
    spare = 6
    top = row
    column = 0
    tallest = 0
    for index, (name, values) in enumerate(LISTS):
        if index and index % per_row == 0:
            top += tallest + 2
            column = 0
            tallest = 0
        s.write(top, column, name.replace("List", ""),
                fmts.chrome("header"))
        s.set_col(column, column, 28)
        for offset, value in enumerate(values):
            s.write(top + 1 + offset, column, value, fmts.input("text"))
        for offset in range(len(values), len(values) + spare):
            s.write(top + 1 + offset, column, None, fmts.input("text"))
        first = top + 2
        last = top + 1 + len(values) + spare
        book.define_name(
            name,
            f"={sheet_ref}!${col_letter(column)}${first}:"
            f"${col_letter(column)}${last}")
        tallest = max(tallest, len(values) + spare)
        column += 3
    row = top + tallest + 3

    # ----------------------------------------------------- month keys --
    row = s.section(row, "Month keys", LAST_COL)
    row = s.note(
        row,
        "The months the reports pick from, in plain yyyy-mm text so "
        "that every monthly total in the workbook groups on exactly "
        "the same thing.",
        LAST_COL, height=28)
    row += 1
    keys = _month_keys(cfg.today)
    s.write(row, 0, "Month", fmts.chrome("header"))
    s.set_col(0, 0, 14)
    for offset, key in enumerate(keys):
        s.write(row + 1 + offset, 0, key, fmts.input("text"))
    book.define_name(
        "MonthKeyList",
        f"={sheet_ref}!$A${row + 2}:$A${row + 1 + len(keys)}")
    book.define_name(
        "MonthKeys",
        dynamic_name(NAME, "A", row + 2, row + 1 + len(keys)))
    row = row + len(keys) + 2

    row = s.note(row, DEPOSIT_NOTE, LAST_COL, height=56)
    row += 1
    row = s.note(row, BALANCE_NOTE, LAST_COL, height=50)
    row += 1
    row = s.note(row, STOCK_NOTE, LAST_COL, height=56)
    row += 1
    row = s.note(row, DUPLICATE_NOTE, LAST_COL, height=44)
    row += 1
    row = s.note(row, RECEIPT_NOTE, LAST_COL, height=44)
    row += 1
    row = s.note(row, HONESTY_NOTE, LAST_COL, height=56)
    row += 1
    row = s.note(row, PRIVACY_NOTE, LAST_COL, height=56)
    row += 1
    row = s.note(row, DISCLAIMER, LAST_COL, height=56)

    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
