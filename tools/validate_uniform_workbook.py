"""Static checks on a generated School Uniform Sales Manager.

Run it with any Python that has openpyxl installed::

    python tools/validate_uniform_workbook.py output/uniform.xlsx

It never opens Excel - it parses the XML and reports anything that
would break for a buyer: unresolved template tokens, formulas pointing
at the wrong sheet, defined names that do not exist, missing sheet
protection, formula cells that are not locked, input cells that are,
and - the ones that matter most here - the four decisions this product
is not allowed to get wrong.

Those four, each checked against the real formulas rather than against
a promise in the documentation:

* a sale price is looked up from the Price List, never typed, so
  changing a price on one tab changes it everywhere;
* a balance counts later payments from the Payment History sheet, so a
  second instalment closes a sale without anybody editing the first;
* an overpayment comes out as a negative balance and is reported as a
  credit, never clipped to zero and never hidden;
* a deposit is a transfer, not income: no total anywhere in the
  workbook adds a deposit row to a sales row, because that is how the
  same money gets counted twice;
* stock on hand is opening plus receipts minus sales, derived on every
  size, with nowhere to type over it.

It also scans every string in the file for claims the product must not
make - a bank connection, a payment gateway, an SMS reminder, an
automatic sync with a school management system - and checks that the
honest notes about what it does not do are actually present.
"""

from __future__ import annotations

import os
import re
import sys
import zipfile
from collections import Counter, defaultdict

try:
    import openpyxl
except ImportError:                                   # pragma: no cover
    print("openpyxl is required: pip install openpyxl")
    raise SystemExit(2)

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from uniform_spreadsheet.build import (                # noqa: E402
    SHEET_ORDER as EXPECTED_SHEETS)

FUNCTION_RE = re.compile(r"\b([A-Z][A-Z0-9\.]{1,})\s*\(")
NAME_RE = re.compile(r"(?<![A-Za-z0-9_.!$\"])([A-Za-z_][A-Za-z0-9_.]{2,})"
                     r"(?![A-Za-z0-9_.(!])")
#: a column letter with no row number - almost always a missing {r}
BARE_COL_RE = re.compile(r"(?<![A-Za-z0-9_.!$\"])([A-Z]{1,3})"
                         r"(?![A-Za-z0-9_.(!$:])")

KNOWN_FUNCTIONS = {
    "IF", "IFERROR", "SUM", "SUMIF", "SUMIFS", "COUNT", "COUNTA", "COUNTIF",
    "COUNTIFS", "AVERAGE", "AVERAGEIF", "AVERAGEIFS", "MAX", "MIN", "ROUND",
    "ROUNDUP", "ROUNDDOWN", "INDEX", "MATCH", "OFFSET", "TEXT", "VALUE",
    "LEFT", "RIGHT", "MID", "LEN", "TRIM", "UPPER", "LOWER", "PROPER",
    "CONCATENATE", "TODAY", "NOW", "DATE", "DAY", "MONTH", "YEAR", "WEEKDAY",
    "WEEKNUM", "EOMONTH", "EDATE", "DATEDIF", "DAYS", "NETWORKDAYS", "HOUR",
    "MINUTE", "TIME", "SUMPRODUCT", "LARGE", "SMALL", "RANK", "ABS", "AND",
    "OR", "NOT", "ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISNA", "NA",
    "CHOOSE", "VLOOKUP", "HLOOKUP", "LOOKUP", "SUBSTITUTE", "REPT",
    "MEDIAN", "STDEV", "FLOOR", "CEILING", "INT", "MOD", "SIGN", "RAND",
    "SEARCH", "FIND", "EXACT", "N", "T", "TRUE", "FALSE", "ROW", "ROWS",
    "COLUMN", "COLUMNS", "YEARFRAC", "INDIRECT", "ADDRESS", "CELL",
    "SUBTOTAL", "TRANSPOSE", "PRODUCT", "POWER", "SQRT", "COUNTBLANK",
    "ISERR", "ISLOGICAL", "ISREF", "TYPE", "NUMBERVALUE", "DATEVALUE",
    "TIMEVALUE", "WORKDAY", "FREQUENCY", "PERCENTILE",
}

#: functions that do not exist in Excel 2010 / Google Sheets
MODERN_ONLY = {
    "XLOOKUP", "IFS", "MAXIFS", "MINIFS", "TEXTJOIN", "CONCAT", "SWITCH",
    "LET", "LAMBDA", "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE",
    "TEXTSPLIT", "AGGREGATE", "IFNA",
}


def _colnum(ref: str) -> tuple:
    match = re.match(r"([A-Z]+)(\d+)", ref)
    letters, row = match.group(1), int(match.group(2))
    num = 0
    for char in letters:
        num = num * 26 + (ord(char) - 64)
    return num, row


def check_raw_xml(path: str) -> list:
    """Overlapping merges and stray hyperlinks - Excel calls these corrupt."""
    found = []
    with zipfile.ZipFile(path) as zf:
        book = zf.read("xl/workbook.xml").decode()
        sheets = re.findall(r'<sheet name="([^"]+)"[^>]*r:id="rId(\d+)"',
                            book)
        sheet_names = {name for name, _ in sheets}
        for name, rid in sheets:
            try:
                xml = zf.read(f"xl/worksheets/sheet{rid}.xml").decode()
            except KeyError:
                continue
            merges = re.findall(r'<mergeCell ref="([^"]+)"/>', xml)
            boxes = []
            for ref in merges:
                start, _, end = ref.partition(":")
                end = end or start
                c1, r1 = _colnum(start)
                c2, r2 = _colnum(end)
                boxes.append((c1, r1, c2, r2, ref))
            for i, a in enumerate(boxes):
                for b in boxes[i + 1:]:
                    if (a[0] <= b[2] and b[0] <= a[2]
                            and a[1] <= b[3] and b[1] <= a[3]):
                        found.append(f"{name}: merges overlap "
                                     f"{a[4]} / {b[4]}")
            for location in re.findall(
                    r'<hyperlink ref="[^"]+" location="([^"]+)"', xml):
                target = location.split("!")[0].strip("'").replace("''", "'")
                if target not in sheet_names:
                    found.append(f"{name}: hyperlink points at missing "
                                 f"sheet '{target}'")
            for link in re.findall(r'<hyperlink ref="([^"]+)"', xml):
                lc, lr = _colnum(link)
                for c1, r1, c2, r2, ref in boxes:
                    if (c1 <= lc <= c2 and r1 <= lr <= r2
                            and (lc, lr) != (c1, r1)):
                        found.append(f"{name}: hyperlink {link} is inside "
                                     f"merged range {ref}")
    return found


def paren_depth(formula: str) -> int:
    """Open brackets minus closing ones, ignoring anything inside text.

    Excel escapes a quote inside a string by doubling it, so `""` is not
    the end of the string. Deeply nested IF() chains built by string
    concatenation are the one bug this whole file exists to catch: Excel
    and openpyxl both accept a short formula silently, and the buyer
    sees the damage.
    """
    depth = 0
    in_text = False
    i = 0
    while i < len(formula):
        char = formula[i]
        if in_text:
            if char == '"':
                if i + 1 < len(formula) and formula[i + 1] == '"':
                    i += 1
                else:
                    in_text = False
        elif char == '"':
            in_text = True
        elif char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        i += 1
    return depth


#: divisions that really are meant to read `a + b/c`.  Each one is the
#: formula with its numbers blanked out, so one entry covers the whole
#: column.
PRECEDENCE_OK = {
    # nothing here yet: every `a + b/c` on this workbook is bracketed
    # in the source, which is the honest fix rather than a waiver
}

#: Dividing by one of these is a unit conversion, not a mis-bracket.
#: A wedding timeline is built as `ceremony_time + minutes/1440` -
#: a date serial plus a fraction of a day - and bracketing it as
#: `(ceremony_time + minutes)/1440` would be the actual bug.
TIME_DIVISOR_RE = re.compile(r"/(?:1440|86400|24|60)\b")


def _top_level(text, wanted):
    """Positions of `wanted` characters outside brackets and strings."""
    out = []
    depth = 0
    in_text = False
    i = 0
    while i < len(text):
        char = text[i]
        if in_text:
            if char == '"':
                if i + 1 < len(text) and text[i + 1] == '"':
                    i += 1
                else:
                    in_text = False
        elif char == '"':
            in_text = True
        elif char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif depth == 0 and char in wanted:
            before = text[i - 1] if i else ""
            if char != "/" and (before == "" or before in "(,*/+-^<>=&"):
                # a leading sign, not an operator between two values
                i += 1
                continue
            out.append(i)
        i += 1
    return out


def _arguments(formula):
    """Every comma separated argument, at every bracket depth."""
    starts = {0: 0}
    depth = 0
    in_text = False
    i = 0
    while i < len(formula):
        char = formula[i]
        if in_text:
            if char == '"':
                if i + 1 < len(formula) and formula[i + 1] == '"':
                    i += 1
                else:
                    in_text = False
        elif char == '"':
            in_text = True
        elif char == "(":
            depth += 1
            starts[depth] = i + 1
        elif char == ")":
            yield formula[starts.get(depth, 0):i]
            depth -= 1
        elif char == ",":
            yield formula[starts.get(depth, 0):i]
            starts[depth] = i + 1
        i += 1
    yield formula[starts.get(0, 0):]


#: `1-x/y` is the complement of a ratio - an on-time rate, a stock
#: accuracy score, a discount depth. `(1-x)/y` is not a thing anybody
#: means by it.
COMPLEMENT_RE = re.compile(r"(?:^|[(,=<>&*+-])\s*\d+(?:\.\d+)?$")
#: the divisor after a `/`, so `a/n + b/n` - two terms averaged over
#: the same window - can be told apart from `(a+b)/n`
DIVISOR_RE = re.compile(r"[A-Za-z_][A-Za-z0-9_.!$']*|\d+(?:\.\d+)?")


def precedence_slip(formula):
    """`a+b/c` at the top level of a division - almost always a bug."""
    body = re.sub(r'"[^"]*"', '""', formula)
    for match in re.finditer(r"/", body):
        if TIME_DIVISOR_RE.match(body[match.start():]):
            continue
        divisor = DIVISOR_RE.match(body[match.start() + 1:])
        divisor = divisor.group(0) if divisor else ""
        i, depth = match.start() - 1, 0
        while i >= 0:
            ch = body[i]
            if ch == ")":
                depth += 1
            elif ch == "(":
                if depth == 0:
                    break
                depth -= 1
            elif depth == 0 and ch in "+-" and i > 0 and \
                    body[i - 1] not in "(,*/+-<>=&":
                left = body[:i]
                if ch == "-" and COMPLEMENT_RE.search(left):
                    break
                if ch == "+" and divisor and \
                        left.rstrip().endswith("/" + divisor):
                    break
                return body[max(0, i - 25):match.start() + 12]
            i -= 1
    return ""


RANGE_RE = re.compile(
    r"^(?:(?:'[^']+'|[A-Za-z0-9_.]+)!)?"
    r"\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)$")


def _span(text: str):
    """(rows, columns) of an A1 range, or None if it is not one."""
    match = RANGE_RE.match(text.strip())
    if not match:
        return None
    c1, r1, c2, r2 = match.groups()

    def num(letters):
        value = 0
        for char in letters:
            value = value * 26 + (ord(char) - 64)
        return value
    return (abs(int(r2) - int(r1)) + 1, abs(num(c2) - num(c1)) + 1)


def _calls(formula: str, names):
    """Yield (function, [argument, ...]) for every call in *formula*."""
    depth = 0
    in_text = False
    stack = []
    i = 0
    while i < len(formula):
        char = formula[i]
        if in_text:
            if char == '"':
                if i + 1 < len(formula) and formula[i + 1] == '"':
                    i += 1
                else:
                    in_text = False
        elif char == '"':
            in_text = True
        elif char == "(":
            head = re.search(r"([A-Z][A-Z0-9\.]*)$", formula[:i])
            stack.append([head.group(1) if head else "", i + 1, [], depth])
            depth += 1
        elif char == ")":
            depth -= 1
            if stack:
                name, start, args, _ = stack.pop()
                args.append(formula[start:i])
                if name in names:
                    yield name, args
                if stack:
                    stack[-1][1] = stack[-1][1]
        elif char == "," and stack and depth == stack[-1][3] + 1:
            frame = stack[-1]
            frame[2].append(formula[frame[1]:i])
            frame[1] = i + 1
        i += 1


def ragged_criteria(formula: str) -> str:
    """COUNTIFS/SUMIFS whose ranges are not all the same shape.

    Excel answers #VALUE! the moment two criteria ranges differ in
    size, and it is an easy mistake to make when one of them is a
    running range that grows row by row.
    """
    for name, args in _calls(formula, ("COUNTIFS", "SUMIFS",
                                       "AVERAGEIFS")):
        first = 1 if name in ("SUMIFS", "AVERAGEIFS") else 0
        ranges = [args[0]] if first else []
        ranges += args[first::2]
        spans = {}
        for text in ranges:
            span = _span(text)
            if span:
                spans.setdefault(span, text)
        if len(spans) > 1:
            return f"{name}: " + " vs ".join(sorted(spans.values()))
    return ""


def collapsed_criteria(formula: str) -> str:
    """A COUNTIFS/SUMIFS criteria *range* that carries its own test.

    A criterion is two arguments - the range, then the thing it is
    compared against.  Writing it as one argument::

        COUNTIFS(prop, "PRP-01", scores="Yes")

    leaves the function an odd number of arguments and makes Excel
    answer #VALUE! on every row.  It reads perfectly naturally, which
    is exactly why it is worth a check: `SUMPRODUCT((range="Yes")*..)`
    really is written that way, so the habit carries over.
    """
    for name, args in _calls(formula, ("COUNTIFS", "SUMIFS",
                                       "AVERAGEIFS")):
        first = 1 if name in ("SUMIFS", "AVERAGEIFS") else 0
        if (len(args) - first) % 2:
            return f"{name}: odd number of range/criteria arguments"
        for text in args[first::2]:
            stripped = re.sub(r'"[^"]*"', '""', text)
            if re.search(r"[<>=]", stripped):
                return f"{name}: criteria range carries a test -> {text}"
    return ""


#: input cells that ship with a formula in them as a helpful default -
#: the buyer is meant to be able to type a fixed value straight over it

#: value cells that are deliberately left unlocked even though a
#: formula sits in them - the buyer is meant to type over the top
SEEDED_INPUTS = {
    "Daily Summary!D5",                   # the day being reported on
    "Student Search!D5",                  # the student being looked up
    "Student Search!D6",                  # their class
    "Student Search!D7",                  # their section
    "Print Receipt!D5",                   # the sale being printed
    "Cash Reconciliation!D5",             # the cash actually counted
}

#: Every link below is a formula in row 5 of a register.  Together
#: they are the product: break one and a buyer gets a blank cell
#: instead of an answer, with nothing to tell them why.
#:
#: Two keys hold the workbook together.  The Sale ID is what a later
#: payment points at, which is how a part payment in July and the
#: balance in September end up on the same sale instead of
#: overwriting each other.  The size is what a sale points at, which
#: is how a price typed once on the Price List reaches every tab.
#: Most of what follows is those two decisions checked in both
#: directions.
#:
#: Every entry was read off the real formula, not guessed.  A guessed
#: chain check is worse than none: it fails on a correct product and
#: teaches you to ignore the tool.
CHAIN_CHECKS = [
    # ---- the sale, the hub everything else joins to ---------------
    ("Sales Entry", "id", ("text", "SalePrefix")),
    ("Sales Entry", "unit_price", ("sheet", "Price List")),
    ("Sales Entry", "sale_value", ("column", "Sales Entry",
                                   "unit_price")),
    ("Sales Entry", "paid_later", ("sheet", "Payment History")),
    ("Sales Entry", "paid_total", ("column", "Sales Entry",
                                   "paid_later")),
    ("Sales Entry", "balance", ("column", "Sales Entry",
                                "paid_total")),
    ("Sales Entry", "status", ("text", "RoundingTolerance")),
    ("Sales Entry", "owed", ("column", "Sales Entry", "balance")),
    ("Sales Entry", "credit", ("column", "Sales Entry", "balance")),
    ("Sales Entry", "days_open", ("text", "TodayDate")),
    ("Sales Entry", "chase", ("text", "ChaseAfterDays")),
    ("Sales Entry", "student_key", ("column", "Sales Entry",
                                    "student")),
    ("Sales Entry", "student_owed", ("column", "Sales Entry",
                                     "student_key")),
    ("Sales Entry", "dup_sale", ("column", "Sales Entry",
                                 "date_num")),
    ("Sales Entry", "cash_total", ("sheet", "Payment History")),
    ("Sales Entry", "online_total", ("sheet", "Payment History")),
    ("Sales Entry", "day_rank", ("text", "ReportDate")),
    ("Sales Entry", "receipt_match", ("text", "PrintSale")),
    ("Sales Entry", "statement_match", ("text", "StatementStudent")),
    ("Sales Entry", "filter_match", ("text", "FilterClass")),

    # ---- the later payments, pointed at a sale --------------------
    ("Payment History", "id", ("text", "PaymentPrefix")),
    ("Payment History", "student_name", ("sheet", "Sales Entry")),
    ("Payment History", "class_name", ("sheet", "Sales Entry")),
    ("Payment History", "signed", ("column", "Payment History",
                                   "direction")),
    ("Payment History", "direction", ("column", "Payment History",
                                      "entry_type")),
    ("Payment History", "cash_amount", ("column", "Payment History",
                                        "is_money")),
    ("Payment History", "online_amount", ("column", "Payment History",
                                          "is_money")),
    ("Payment History", "collected", ("column", "Payment History",
                                      "cash_amount")),
    ("Payment History", "balance_after", ("sheet", "Sales Entry")),
    ("Payment History", "sale_status", ("sheet", "Sales Entry")),
    ("Payment History", "sale_key", ("column", "Payment History",
                                     "sale_seq")),
    ("Payment History", "adjust_rank", ("column", "Payment History",
                                        "is_adjust")),
    ("Payment History", "dup_txn", ("sheet", "Sales Entry")),

    # ---- the price list, the only place a price is typed ----------
    ("Price List", "margin_value", ("column", "Price List",
                                    "cost_price")),
    ("Price List", "sold_qty", ("sheet", "Sales Entry")),
    ("Price List", "revenue", ("sheet", "Sales Entry")),
    ("Price List", "margin_total", ("column", "Price List",
                                    "cost_total")),
    ("Price List", "in_stock", ("sheet", "Inventory")),
    ("Price List", "is_low", ("text", "LowStockLevel")),

    # ---- the deposits, kept apart from the sales ------------------
    ("Deposit Register", "id", ("text", "DepositPrefix")),
    ("Deposit Register", "total", ("column", "Deposit Register",
                                   "cash_amount")),
    ("Deposit Register", "days_late", ("column", "Deposit Register",
                                       "covers_to")),
    ("Deposit Register", "status", ("text", "TodayDate")),
    ("Deposit Register", "recent_rank", ("column", "Deposit Register",
                                         "date_num")),

    # ---- the stock, derived on every size -------------------------
    ("Inventory", "size", ("sheet", "Price List")),
    ("Inventory", "received", ("sheet", "Stock Receipts")),
    ("Inventory", "written_off", ("sheet", "Stock Receipts")),
    ("Inventory", "sold", ("sheet", "Sales Entry")),
    ("Inventory", "remaining", ("column", "Inventory", "opening")),
    ("Inventory", "status", ("text", "LowStockLevel")),
    ("Inventory", "cost_price", ("sheet", "Price List")),
    ("Inventory", "stock_value", ("column", "Inventory",
                                  "remaining")),
    ("Inventory", "sold_30", ("sheet", "Sales Entry")),
    ("Inventory", "reorder_qty", ("text", "ReorderQuantity")),
    ("Inventory", "on_order", ("sheet", "Stock Receipts")),
    ("Inventory", "last_receipt_num", ("sheet", "Stock Receipts")),

    # ---- the deliveries -------------------------------------------
    ("Stock Receipts", "id", ("text", "ReceiptPrefix")),
    ("Stock Receipts", "net_qty", ("column", "Stock Receipts",
                                   "in_qty")),
    ("Stock Receipts", "line_cost", ("column", "Stock Receipts",
                                     "unit_cost")),
    ("Stock Receipts", "short_qty", ("column", "Stock Receipts",
                                     "ordered_qty")),
    ("Stock Receipts", "is_open", ("column", "Stock Receipts",
                                   "short_qty")),
    ("Stock Receipts", "standard_cost", ("sheet", "Price List")),
    ("Stock Receipts", "cost_gap", ("column", "Stock Receipts",
                                    "standard_cost")),
    ("Stock Receipts", "adjust_rank", ("column", "Stock Receipts",
                                       "is_adjust")),
]

PAGE_FORMULAS = [
    ("TodayDate", "settings: the live date every alert reads"),
    ("YearStart", "settings: the first day of the reporting year"),
    ("YearEnd", "settings: the last day of the reporting year"),
    ("ThisMonthKey", "settings: the month key the reports group on"),
]

#: cells a buyer has to be able to type in
PAGE_INPUTS = [
    ("SchoolName", "settings: the school name on every printout"),
    ("HeadName", "settings: the head of school"),
    ("InChargeName", "settings: who runs the uniform counter"),
    ("SchoolPhone", "settings: the number on the receipt"),
    ("SchoolEmail", "settings: the address on the receipt"),
    ("SchoolAddress", "settings: the address on the receipt"),
    ("SchoolCity", "settings: the town"),
    ("SessionName", "settings: the academic session"),
    ("ItemName", "settings: what is being sold"),
    ("CurrencySign", "settings: the currency symbol"),
    ("ReportYear", "settings: the year the reports cover"),
    ("RoundingTolerance",
     "settings: when a balance counts as settled"),
    ("OverpayTolerance", "settings: when a sale counts as overpaid"),
    ("ChaseAfterDays", "settings: when a balance needs chasing"),
    ("StatementDays", "settings: how far back a statement looks"),
    ("PriceFloor", "settings: the lowest believable sale price"),
    ("MaxQuantity", "settings: the most sets in one sale"),
    ("CashLimit", "settings: how much cash the counter may hold"),
    ("DepositWithinDays", "settings: the banking deadline"),
    ("OnlineNeedsDeposit",
     "settings: whether online money needs a deposit row"),
    ("LowStockLevel", "settings: when a size warns"),
    ("CriticalStockLevel", "settings: when a size is nearly gone"),
    ("ReorderQuantity", "settings: the suggested top-up"),
    ("TargetSets", "settings: the sets-sold target"),
    ("TargetRevenue", "settings: the sales value target"),
    ("TargetCollection", "settings: the collection rate target"),
    ("SalePrefix", "settings: the Sale ID prefix"),
    ("PaymentPrefix", "settings: the Payment ID prefix"),
    ("DepositPrefix", "settings: the Deposit ID prefix"),
    ("ReceiptPrefix", "settings: the stock receipt ID prefix"),
    ("ReportDate", "daily summary: the day being reported on"),
    ("ReportMonth", "settings: the month the reports cover"),
    ("PrintSale", "print receipt: the sale being printed"),
    ("StatementStudent", "student search: the student being looked up"),
    ("StatementClass", "student search: their class"),
    ("StatementSection", "student search: their section"),
    ("FilterClass", "student search: the class filter"),
    ("FilterSection", "student search: the section filter"),
    ("FilterStatus", "student search: the payment status filter"),
    ("FilterSize", "student search: the size filter"),
    ("CashCounted", "cash reconciliation: what was counted"),
]

#: every drop down in the workbook reads one of these - a missing one
#: means a blank list and a column nobody can fill in
REQUIRED_LIST_NAMES = [
    "SaleIDList", "SizeList", "YesNoList", "ClassList",
    "SectionList", "MethodList", "OnlineChannelList", "StatusList",
    "EntryTypeList", "DepositTypeList", "AccountList", "StaffList",
    "SupplierList", "MoveTypeList", "StockStatusList", "ChannelList",
    "ReasonList", "WeekdayList", "MonthNameList", "MonthKeyList",
    "CurrencyList",
]


def _name_target(wb, name):
    """The one cell a defined name points at, or None."""
    defn = wb.defined_names.get(name)
    if defn is None:
        for ws in wb.worksheets:
            if name in ws.defined_names:
                defn = ws.defined_names[name]
                break
    if defn is None:
        return None
    try:
        sheet, ref = next(defn.destinations)
    except (StopIteration, Exception):          # noqa: B902
        return None
    if sheet not in wb.sheetnames or ":" in ref:
        return None
    return wb[sheet][ref.replace("$", "")]


def check_pages(wb, problems: list, notes: list) -> None:
    """The summary pages, checked through their defined names."""
    live = 0
    for name, what in PAGE_FORMULAS:
        cell = _name_target(wb, name)
        if cell is None:
            problems.append(f"{name} is missing - {what}")
            continue
        value = cell.value
        if not (isinstance(value, str) and value.startswith("=")):
            problems.append(f"{name} no longer holds a formula - {what}")
            continue
        if cell.protection and not cell.protection.locked:
            problems.append(f"{name} is a formula but is unlocked - {what}")
            continue
        live += 1
    typed = 0
    for name, what in PAGE_INPUTS:
        cell = _name_target(wb, name)
        if cell is None:
            problems.append(f"{name} is missing - {what}")
            continue
        if cell.protection and cell.protection.locked:
            problems.append(f"{name} is locked, so nobody can change it "
                            f"- {what}")
            continue
        typed += 1
    notes.append(f"summary pages: {live} live formulas, "
                 f"{typed} typeable inputs verified")


def _specs():
    """Every register specification, keyed by sheet name."""
    from uniform_spreadsheet.build import REGISTER_MODULES
    from uniform_spreadsheet.config import Config
    cfg = Config()
    return {module.NAME: module.spec(cfg) for module in REGISTER_MODULES}


def check_chain(wb, problems: list, notes: list) -> None:
    """The five workflows only hold while every one of these does.

    Every one of them is a formula in row 5 of a register, so the check
    is cheap: find the column by its key in the specification, read the
    formula, and make sure it still mentions the thing it depends on.
    """
    specs = _specs()
    checked = 0
    for sheet_name, key, expect in CHAIN_CHECKS:
        spec = specs.get(sheet_name)
        if spec is None or sheet_name not in wb.sheetnames:
            problems.append(f"missing register {sheet_name}")
            continue
        try:
            column = spec.index(key) + 1
        except Exception:
            problems.append(f"{sheet_name}: column '{key}' has gone")
            continue
        formula = wb[sheet_name].cell(row=5, column=column).value
        if not isinstance(formula, str) or not formula.startswith("="):
            problems.append(f"{sheet_name}.{key} is no longer a formula")
            continue
        if expect[0] == "sheet":
            found = expect[1] in formula
            label = f"the {expect[1]} tab"
        elif expect[0] == "text":
            found = expect[1] in formula
            label = expect[1]
        else:
            letter = specs[expect[1]].letter(expect[2])
            label = f"{expect[1]}.{expect[2]} (column {letter})"
            if expect[1] == sheet_name:
                # a link inside the same register is a plain A1 reference
                found = bool(re.search(r"(?<![A-Z$])\$?" + letter +
                                       r"\$?5(?![0-9])", formula))
            else:
                found = f"${letter}$" in formula
        if not found:
            problems.append(
                f"{sheet_name}.{key} no longer points at {label} - "
                f"the automation chain is broken")
        checked += 1
    notes.append(f"automation chain: {checked} links verified")


def check_id_joins(wb, problems: list, notes: list) -> None:
    """Two keys hold the workbook together. Verify them both ways.

    The Sale ID is minted by the Sales Entry sheet as a formula
    nobody can overtype, and the Payment History sheet picks it from
    a drop-down.  The size is minted by the Price List and every
    register that mentions a size picks it from the same list.  Break
    either and the seventeen tabs stop being a sales system and
    become seventeen unrelated lists.
    """
    specs = _specs()
    joined_total = 0

    # ---- the Sale ID -------------------------------------------
    sales = specs.get("Sales Entry")
    if sales is None:
        problems.append("the Sales Entry register has gone")
    else:
        column = next((c for c in sales.columns if c.key == "id"),
                      None)
        if column is None or not column.formula:
            problems.append(
                "Sales Entry.id is not a formula - the Sale ID has "
                "to be minted by the workbook, not typed, or two "
                "sales end up sharing one receipt number")
        elif "SalePrefix" not in column.formula:
            problems.append(
                "Sales Entry.id no longer reads SalePrefix, so the "
                "prefix on Settings & Lists does nothing")
        for name, other in specs.items():
            if name == "Sales Entry":
                continue
            col = next((c for c in other.columns if c.key == "sale"),
                       None)
            if col is None or col.formula:
                continue
            joined_total += 1
            source = (col.validate or {}).get("source")
            if not (isinstance(source, str)
                    and source.lstrip("=") == "SaleIDList"):
                problems.append(
                    f"{name}.sale is not a SaleIDList drop-down, so "
                    f"a buyer can mistype the Sale ID and silently "
                    f"disconnect the payment from its sale")
        if joined_total < 1:
            problems.append(
                "nothing joins to a sale by ID - a second payment "
                "would have to overwrite the first")

    # ---- the size ----------------------------------------------
    prices = specs.get("Price List")
    if prices is None:
        problems.append("the Price List register has gone")
    else:
        size_col = next((c for c in prices.columns
                         if c.key == "size"), None)
        if size_col is None or size_col.formula:
            problems.append(
                "Price List.size is not an input column - the size "
                "list a school sells has to be editable")
        size_joins = 0
        for name, other in specs.items():
            if name == "Price List":
                continue
            col = next((c for c in other.columns if c.key == "size"),
                       None)
            if col is None or col.formula:
                continue
            size_joins += 1
            source = (col.validate or {}).get("source")
            if not (isinstance(source, str)
                    and source.lstrip("=") == "SizeList"):
                problems.append(
                    f"{name}.size is not a SizeList drop-down, so a "
                    f"sale can name a size that has no price")
        joined_total += size_joins
        if size_joins < 2:
            problems.append(
                f"only {size_joins} registers pick a size from the "
                f"Price List; the design calls for at least 2")

        # the Inventory tab must take its sizes from the Price List
        inventory = specs.get("Inventory")
        if inventory is not None:
            col = next((c for c in inventory.columns
                        if c.key == "size"), None)
            if col is None or not col.formula:
                problems.append(
                    "Inventory.size is typed rather than taken from "
                    "the Price List, so the two tabs can drift apart")
            elif "Price List" not in (col.formula or ""):
                problems.append(
                    "Inventory.size no longer reads the Price List")
            else:
                joined_total += 1

    notes.append(f"ID joins: {joined_total} register columns joined "
                 f"through the Sale ID and the size")


def check_decisions(wb, problems: list, notes: list) -> None:
    """The decisions this product is not allowed to get wrong.

    Every one of them is a way a school sales sheet quietly starts
    lying to its owner, and every one is checked against the real
    formulas rather than against a promise in the documentation.
    """
    specs = _specs()
    held = []

    def column(sheet, key):
        spec = specs.get(sheet)
        if spec is None:
            problems.append(f"the {sheet} register has gone")
            return None
        col = next((c for c in spec.columns if c.key == key), None)
        if col is None:
            problems.append(f"{sheet}.{key} has gone")
        return col

    def needs(sheet, key, terms, why):
        col = column(sheet, key)
        if col is None or not col.formula:
            problems.append(f"{sheet}.{key} is no longer a formula "
                            f"- {why}")
            return False
        missing = [t for t in terms if t not in col.formula]
        if missing:
            problems.append(
                f"{sheet}.{key} no longer uses {', '.join(missing)} "
                f"- {why}")
            return False
        return True

    # 1. the price is fetched, never typed
    ok = needs("Sales Entry", "unit_price",
               ("Price List.sale_price", "Price List.size"),
               "the sale price has to be looked up from the Price "
               "List by size, or changing a price stops reaching the "
               "sales")
    ok &= needs("Sales Entry", "sale_value",
                ("{unit_price}", "{quantity}"),
                "what a family owes is the looked-up price times the "
                "quantity")
    price_col = column("Sales Entry", "unit_price")
    if price_col is not None and price_col.validate:
        problems.append(
            "Sales Entry.unit_price has a validation on it, which "
            "means somebody is expected to type a price into it")
        ok = False
    if ok:
        held.append("sale price fetched from the Price List")

    # 2. a later payment closes the sale without editing it
    ok = needs("Sales Entry", "paid_later",
               ("Payment History.signed", "Payment History.sale"),
               "the balance has to count the Payment History sheet, "
               "or a second instalment would mean editing the "
               "original sale")
    ok &= needs("Sales Entry", "paid_total",
                ("{received}", "{paid_later}"),
                "total received is the counter payment plus "
                "everything since")
    ok &= needs("Sales Entry", "balance",
                ("{sale_value}", "{paid_total}"),
                "balance is the sale price less everything received")
    sale_col = column("Payment History", "sale")
    if sale_col is None or not (sale_col.validate or {}).get("source"):
        problems.append(
            "Payment History.sale is not a drop-down, so a payment "
            "can be attached to a Sale ID that does not exist")
        ok = False
    if ok:
        held.append("part payments recorded against the original "
                    "sale")

    # 3. an overpayment is shown, not hidden
    balance = column("Sales Entry", "balance")
    credit = column("Sales Entry", "credit")
    owed = column("Sales Entry", "owed")
    if balance is not None and balance.formula:
        if "MAX(0," in balance.formula.replace(" ", ""):
            problems.append(
                "Sales Entry.balance clips at zero, so an "
                "overpayment would be hidden instead of shown as a "
                "credit")
        elif credit is None or not credit.formula:
            problems.append(
                "Sales Entry has no credit column, so an "
                "overpayment is never reported anywhere")
        elif owed is None or not owed.formula:
            problems.append(
                "Sales Entry has no owed column, so the pending "
                "total would net overpayments off against debts")
        else:
            status = column("Sales Entry", "status")
            if status is None or "Overpaid" not in (status.formula
                                                    or ""):
                problems.append(
                    "Sales Entry.status never returns 'Overpaid'")
            else:
                held.append("overpayment shown as a negative "
                            "balance and a credit")

    # 4. a deposit is never counted as income
    deposits = specs.get("Deposit Register")
    if deposits is None:
        problems.append("the Deposit Register has gone")
    else:
        leak = [c.key for c in deposits.columns
                if c.formula and "Sales Entry" in c.formula]
        if leak:
            problems.append(
                f"Deposit Register.{leak[0]} reads the Sales Entry "
                f"sheet - deposits and sales have to stay apart or "
                f"the same money is counted twice")
        else:
            sales = specs.get("Sales Entry")
            back = [c.key for c in (sales.columns if sales else [])
                    if c.formula and "Deposit Register" in c.formula]
            if back:
                problems.append(
                    f"Sales Entry.{back[0]} reads the Deposit "
                    f"Register - a deposit is a transfer, not a sale")
            else:
                held.append("deposits kept separate from sales")

    # 5. stock is derived, never typed over
    inventory = specs.get("Inventory")
    if inventory is not None:
        typed = [c.key for c in inventory.columns
                 if c.key in ("received", "sold", "remaining",
                              "written_off", "stock_value")
                 and not c.formula]
        if typed:
            problems.append(
                f"Inventory.{typed[0]} is typed, not derived - stock "
                f"has to come from the sales and the receipts or it "
                f"stops meaning anything")
        else:
            remaining = next((c for c in inventory.columns
                              if c.key == "remaining"), None)
            formula = (remaining.formula or "") if remaining else ""
            parts = ("{opening}", "{received}", "{written_off}",
                     "{sold}")
            missing = [p for p in parts if p not in formula]
            if missing:
                problems.append(
                    f"Inventory.remaining no longer uses "
                    f"{', '.join(missing)} - every movement has to "
                    f"be in the sum")
            else:
                held.append("stock derived from opening, receipts "
                            "and sales")

    # 6. the duplicate warning is actually wired up
    ok = needs("Sales Entry", "dup_sale",
               ("{student_key}", "{date_num}", "{size}"),
               "a duplicate sale is the same student, the same day "
               "and the same size")
    ok &= needs("Sales Entry", "dup_txn", ("{txn_id}",),
                "the same bank reference twice is usually one "
                "payment entered twice")
    if ok:
        held.append("duplicate sales and references flagged")

    # 7. the audit trail is driven by the registers, not retyped
    ok = needs("Payment History", "is_adjust", ("{entry_type}",),
               "the audit trail has to pick its rows out of the "
               "register rather than have them copied into it")
    ok &= needs("Stock Receipts", "is_adjust", ("{move_type}",),
                "the same for stock corrections and write-offs")
    if ok:
        held.append("audit trail reads the registers")

    notes.append(f"decisions held: {len(held)} of 7 - " +
                 "; ".join(held))


def check_promises(wb, problems: list, notes: list) -> None:
    """The promises this product makes to the buyer in writing.

    1. It is a workbook, not an app: it never connects to a bank, a
       payment gateway or a school management system, and it cannot
       send a message to anybody.
    2. A deposit is a transfer, not income, and the file says so.
    3. Stock is calculated from what was entered, not counted by
       magic.
    4. The figures are a management tool, not an audited account.
    """
    banned_bank = ("connects to your bank", "bank feed",
                   "live bank", "connects to jazzcash",
                   "connects to easypaisa", "payment gateway",
                   "gateway integration", "automatically reconciles",
                   "auto-reconciles", "reads your statement",
                   "imports your statement", "fetches payments")
    banned_sync = ("syncs with", "synchronise with",
                   "synchronize with", "live feed", "api connection",
                   "automatically imports", "real time update",
                   "two-way sync", "automatic sync",
                   "connects to your school management",
                   "integrates with your sms", "sends an sms",
                   "sends sms reminders", "sends reminders to "
                   "parents", "emails parents automatically")
    banned_magic = ("updates itself", "updates automatically from",
                    "counts your stock for you", "knows your stock",
                    "pulls your fee records", "imports your students",
                    "downloads your students")
    bank_hits = sync_hits = magic_hits = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str) or value.startswith("="):
                    continue
                low = value.lower()
                negated = ("not " in low or "never " in low
                           or "cannot" in low or "does not" in low
                           or "no " in low or "nothing " in low
                           or "without " in low or "doesn't" in low
                           or "there is no" in low)
                for phrase in banned_bank:
                    if phrase in low and not negated:
                        bank_hits += 1
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: claims a "
                            f"bank or gateway connection -> "
                            f"{value[:70]}")
                for phrase in banned_sync:
                    if phrase in low and not negated:
                        sync_hits += 1
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: claims a "
                            f"live connection or automatic messaging "
                            f"-> {value[:70]}")
                for phrase in banned_magic:
                    if phrase in low and not negated:
                        magic_hits += 1
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: claims "
                            f"the workbook knows something nobody "
                            f"told it -> {value[:70]}")

    wanted = {
        "entered by you": ("somebody types", "you enter", "you type",
                           "typed in", "enter them", "you record"),
        "no bank or gateway connection": ("does not connect",
                                          "not connect",
                                          "no connection",
                                          "does not sync"),
        "a deposit is not a sale": ("deposit is not",
                                    "deposit is NOT",
                                    "counted twice",
                                    "never counted as revenue",
                                    "never counted as sales"),
        "overpayment is shown": ("overpayment", "negative balance",
                                 "credit"),
        "stock is calculated": ("worked out, never typed",
                                "calculated, never typed",
                                "derived", "never typed"),
        "not an audited account": ("not an audited", "accountant",
                                   "accounts office", "not tax "
                                   "advice"),
    }
    found = {key: False for key in wanted}
    for title in ("Getting Started", "Settings & Lists", "Dashboard",
                  "Daily Summary", "Cash Reconciliation",
                  "Inventory", "Audit Trail"):
        if title not in wb.sheetnames:
            continue
        for row in wb[title].iter_rows():
            for cell in row:
                value = cell.value
                if not isinstance(value, str):
                    continue
                low = value.lower()
                for key, needles in wanted.items():
                    if any(n.lower() in low for n in needles):
                        found[key] = True
    for key, ok in found.items():
        if not ok:
            problems.append(f"the workbook never states the "
                            f"'{key}' honesty note")
    notes.append(f"product promises: {bank_hits} bank claims, "
                 f"{sync_hits} false sync claims, {magic_hits} "
                 f"self-updating claims, honesty notes "
                 f"{sum(found.values())}/{len(found)} present")


def check(path: str) -> int:
    problems: list = list(check_raw_xml(path))
    notes: list = []
    if problems:
        print(f"--- {path}")
        for problem in problems[:40]:
            print(f"    - {problem}")
        return 1
    wb = openpyxl.load_workbook(path, data_only=False)

    # ---------------------------------------------------------- structure
    names = wb.sheetnames
    if names != EXPECTED_SHEETS:
        problems.append(f"sheet order/={names}")
    hidden = [ws.title for ws in wb.worksheets if ws.sheet_state != "visible"]
    if hidden:
        problems.append(f"no tab should be hidden, got {hidden}")

    check_chain(wb, problems, notes)
    check_pages(wb, problems, notes)
    check_id_joins(wb, problems, notes)
    check_decisions(wb, problems, notes)
    check_promises(wb, problems, notes)

    # --------------------------------------------------------- properties
    props = wb.properties
    if props.creator != "Novality Store":
        problems.append(f"creator is {props.creator!r}")
    if props.lastModifiedBy != "Novality Store":
        problems.append(f"lastModifiedBy is {props.lastModifiedBy!r}")

    # --------------------------------------------------------- protection
    for ws in wb.worksheets:
        prot = ws.protection
        if not prot.sheet:
            problems.append(f"{ws.title}: sheet protection off")
        elif not prot.password:
            problems.append(f"{ws.title}: protected without a password")

    # -------------------------------------------------------- definednames
    defined = set(wb.defined_names)
    for ws in wb.worksheets:
        defined |= set(ws.defined_names)
    for name in REQUIRED_LIST_NAMES:
        if name not in defined:
            problems.append(f"drop down list {name} is missing")
    notes.append(f"{len(defined)} defined names")

    # ------------------------------------------------------------ formulas
    used_names: Counter = Counter()
    unknown_functions: Counter = Counter()
    bare_refs: dict = {}
    bad_functions: Counter = Counter()
    formula_cells = 0
    locked_formula_problem = 0
    unlocked_input_cells = 0
    per_sheet = defaultdict(int)

    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.startswith("="):
                    formula_cells += 1
                    per_sheet[ws.title] += 1
                    if "[[" in value or "{" in value or "}" in value:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: unresolved "
                            f"template token -> {value[:90]}")
                    if value != value.strip():
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: formula has "
                            f"stray whitespace around it, which some "
                            f"calculation engines refuse to parse -> "
                            f"{value[:70]!r}")
                    if "#REF" in value:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: #REF -> "
                            f"{value[:90]}")
                    where = f"{ws.title}!{cell.coordinate}"
                    if (cell.protection and not cell.protection.locked
                            and where not in SEEDED_INPUTS):
                        locked_formula_problem += 1
                        if locked_formula_problem < 25:
                            problems.append(
                                f"{where}: formula cell is NOT locked")
                    stripped = re.sub(r'"[^"]*"', '""', value)
                    stripped = re.sub(r"'[^']*'!", "SHEET!", stripped)
                    if value.count('"') % 2:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: odd number of "
                            f"quotes -> {value[:80]}")
                    depth = paren_depth(value)
                    if depth:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: unbalanced "
                            f"brackets ({depth:+d}) -> {value[:80]}")
                    slip = precedence_slip(value)
                    if slip:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: a+b/c where "
                            f"(a+b)/c was meant -> {slip[:90]}")
                    collapsed = collapsed_criteria(value)
                    if collapsed:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: a criteria "
                            f"range and its test were written as one "
                            f"argument, Excel answers #VALUE! -> "
                            f"{collapsed[:90]}")
                    ragged = ragged_criteria(value)
                    if ragged:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: criteria "
                            f"ranges are different sizes, Excel answers "
                            f"#VALUE! -> {ragged[:90]}")
                    if ",)" in stripped or "(," in stripped or \
                            ",," in stripped:
                        problems.append(
                            f"{ws.title}!{cell.coordinate}: empty argument "
                            f"-> {value[:80]}")
                    for func in FUNCTION_RE.findall(stripped):
                        if func in MODERN_ONLY:
                            bad_functions[func] += 1
                        elif func not in KNOWN_FUNCTIONS:
                            unknown_functions[func] += 1
                    for token in NAME_RE.findall(stripped):
                        if token in KNOWN_FUNCTIONS:
                            continue
                        used_names[token] += 1
                    for token in BARE_COL_RE.findall(stripped):
                        if token in KNOWN_FUNCTIONS:
                            continue
                        bare_refs[f"{ws.title}!{cell.coordinate} {token}"] = \
                            value[:90]
                elif value is not None and cell.protection and \
                        not cell.protection.locked:
                    unlocked_input_cells += 1

    # sheet names used inside formulas must exist
    sheet_refs = Counter()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.startswith("="):
                    body = re.sub(r'"[^"]*"', '""', value)
                    for ref in re.findall(r"'([^']+)'!", body):
                        sheet_refs[ref] += 1
                    for ref in re.findall(r"(?<![A-Za-z0-9_'])"
                                          r"([A-Za-z][A-Za-z0-9_]*)!", body):
                        sheet_refs[ref] += 1
    for ref, count in sheet_refs.items():
        if ref not in names:
            problems.append(f"formula points at missing sheet "
                            f"'{ref}' ({count}x)")
    notes.append("cross sheet references: " + ", ".join(
        f"{k} {v}" for k, v in sorted(sheet_refs.items(),
                                      key=lambda kv: -kv[1])[:6]))

    for where, formula in list(bare_refs.items())[:15]:
        if where.rsplit(" ", 1)[-1] not in defined:
            problems.append(f"{where}: column letter with no row "
                            f"number -> {formula}")
    for func, count in unknown_functions.items():
        problems.append(f"unknown function {func}() used {count}x")
    for func, count in bad_functions.items():
        problems.append(f"{func}() needs a modern Excel - used {count}x")

    missing = {}
    for token, count in used_names.items():
        if token in defined:
            continue
        if token in KNOWN_FUNCTIONS or token.upper() in KNOWN_FUNCTIONS:
            continue
        if re.match(r"^[A-Z]{1,3}\d+$", token):
            continue
        missing[token] = count
    for token, count in sorted(missing.items(), key=lambda kv: -kv[1])[:25]:
        problems.append(f"undefined name used {count}x: {token}")

    # ----------------------------------------------------- data validation
    for ws in wb.worksheets:
        for dv in ws.data_validations.dataValidation:
            formula = (dv.formula1 or "").lstrip("=")
            if dv.type == "list" and formula and \
                    re.match(r"^[A-Za-z_][A-Za-z0-9_.]*$", formula):
                if formula not in defined:
                    problems.append(
                        f"{ws.title}: drop down uses missing name "
                        f"{formula}")

    # ------------------------------------------------------------- report
    with zipfile.ZipFile(path) as zf:
        size = sum(i.file_size for i in zf.infolist())
    notes.append(f"{formula_cells:,} formula cells, "
                 f"{unlocked_input_cells:,} unlocked value cells")
    notes.append(f"uncompressed xml {size / 1_000_000:.1f} MB")

    print(f"--- {path}")
    for note in notes:
        print(f"  . {note}")
    print("  . formulas per sheet: " + ", ".join(
        f"{k} {v}" for k, v in sorted(per_sheet.items(),
                                      key=lambda kv: -kv[1])[:10]))
    if problems:
        print(f"  ! {len(problems)} problem(s):")
        for problem in problems[:60]:
            print(f"    - {problem}")
        return 1
    print("  OK - no problems found")
    return 0


if __name__ == "__main__":
    target = (sys.argv[1] if len(sys.argv) > 1
              else "output/landscaping.xlsx")
    raise SystemExit(check(target))
