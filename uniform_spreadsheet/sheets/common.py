"""Small building blocks shared by the register sheets.

Everything a register needs more than once lives here: the
standard columns, the conditional format recipes, the
blank-row guards and the cross sheet lookups.  A register
module should read like a description of its table, not
like a formula library.
"""

from __future__ import annotations

from typing import Any, Dict, List

from ..config import (BANKED_DEPOSIT_TYPES, CREDIT_ENTRY_TYPES,
                      DEBIT_ENTRY_TYPES, STOCK_IN_TYPES,
                      STOCK_OUT_TYPES)
from ..layout import HEADER_ROW, Col
from ..writer import cf_text, list_from, number_check, yes_no

# Everything below assumes the standard geometry: headers on row 4, data from
# row 5 - ROW()-4 therefore gives a 1 based record number.
ROW_OFFSET = HEADER_ROW


# ---------------------------------------------------------------------------
# Standard columns
# ---------------------------------------------------------------------------

def id_col(trigger: str, prefix: str, digits: int = 4, width: float = 11,
           header: str = "ID", note: str = "") -> Col:
    """Auto numbered ID column (blank until the trigger column is filled).

    `prefix` is a formula fragment - either a defined name such as
    ``BookingPrefix`` or a quoted literal such as ``'"BKG-"'``.
    """
    zeros = "0" * digits
    return Col(
        "id", header, width, "id",
        formula=(f'=IF({{{trigger}}}{{r}}="","",'
                 f'{prefix}&TEXT(ROW()-{ROW_OFFSET},"{zeros}"))'),
        note=note or "Generated automatically from the row number. "
                     "Filter the list rather than re-sorting it so the IDs "
                     "keep matching your other tabs.")


def month_col(date_key: str, key: str = "month", header: str = "Month",
              width: float = 10, hidden: bool = True) -> Col:
    """`yyyy-mm` text column - the key every monthly roll-up groups on."""
    return Col(key, header, width, "text",
               formula=(f'=IF({{{date_key}}}{{r}}="","",'
                        f'IF(ISNUMBER({{{date_key}}}{{r}}),'
                        f'TEXT({{{date_key}}}{{r}},"yyyy-mm"),"Not a date"))'),
               hidden=hidden,
               note="Automatic. Every monthly report groups on this.")


def year_col(date_key: str, key: str = "year", header: str = "Year",
             width: float = 8) -> Col:
    return Col(key, header, width, "int",
               formula=(f'=IF({{{date_key}}}{{r}}="","",'
                        f'IF(ISNUMBER({{{date_key}}}{{r}}),'
                        f'YEAR({{{date_key}}}{{r}}),"Not a date"))'),
               hidden=True)


def weekday_col(date_key: str, key: str = "weekday", header: str = "Day",
                width: float = 8, hidden: bool = False) -> Col:
    return Col(key, header, width, "text",
               formula=(f'=IF({{{date_key}}}{{r}}="","",'
                        f'IF(ISNUMBER({{{date_key}}}{{r}}),'
                        f'TEXT({{{date_key}}}{{r}},"ddd"),"Not a date"))'),
               hidden=hidden)


def week_start_col(date_key: str, key: str = "week_start",
                   header: str = "Week beginning", width: float = 12) -> Col:
    """The Monday of that week - a far safer grouping key than WEEKNUM."""
    return Col(key, header, width, "date",
               formula=(f'=IF({{{date_key}}}{{r}}="","",'
                        f'IF(ISNUMBER({{{date_key}}}{{r}}),'
                        f'{{{date_key}}}{{r}}-WEEKDAY({{{date_key}}}{{r}},3),'
                        f'"Not a date"))'),
               hidden=True,
               note="The Monday of that week. Weekly totals group on it.")


def date_num_col(date_key: str, key: str, header: str = "",
                 width: float = 10) -> Col:
    """Hidden numeric mirror of a date column that is **never blank**.

    A blank cell inside a `SUMPRODUCT(cond * range)` is fine, but a
    formula column that returns `""` is not: Excel answers `#VALUE!` the
    moment it multiplies a zero by an empty string.  The calendar, the
    double-booking test and the availability strip all multiply date
    columns, so each one gets a mirror that returns a real 0 instead.
    """
    return Col(key, header or f"{date_key} (number)", width, "number",
               formula=(f'=IF({{{date_key}}}{{r}}="",0,'
                        f'{{{date_key}}}{{r}}*1)'),
               hidden=True,
               note="Automatic. The calendar and the clash checks read this "
                    "instead of the date column, because a blank date would "
                    "break the arithmetic.")


def seq_num_col(trigger: str, key: str = "seq_num",
                header: str = "Row number") -> Col:
    """Hidden never-blank row counter, so INDEX/MATCH can find a row."""
    return Col(key, header, 9, "int",
               formula=(f'=IF({{{trigger}}}{{r}}="",0,ROW()-{ROW_OFFSET})'),
               hidden=True,
               note="Automatic. The calendar uses this to find which "
                    "booking covers a date.")


# ---------------------------------------------------------------------------
# Conditional formatting sets
# ---------------------------------------------------------------------------

def alert_cf() -> List[Dict[str, Any]]:
    """Traffic light colouring for the 'Action' / 'Check' columns."""
    return [
        cf_text("OK", "good", "begins with"),
        cf_text("Ready", "good"),
        cf_text("Won", "good"),
        cf_text("Clash", "bad"),
        cf_text("Double booked", "bad"),
        cf_text("Overdue", "bad"),
        cf_text("Late", "bad"),
        cf_text("Missing", "bad"),
        cf_text("Urgent", "bad"),
        cf_text("Loss", "bad"),
        cf_text("Unpaid", "bad"),
        cf_text("Unbilled", "bad"),
        cf_text("Under water", "bad"),
        cf_text("Out of service", "bad"),
        cf_text("Out of stock", "bad"),
        cf_text("No licence", "bad"),
        cf_text("Expired", "bad"),
        cf_text("Cancelled", "bad"),
        cf_text("Chase", "warn"),
        cf_text("Check", "warn"),
        cf_text("Action", "warn"),
        cf_text("Add", "warn"),
        cf_text("Send", "warn"),
        cf_text("Invoice", "warn"),
        cf_text("Order", "warn"),
        cf_text("Reorder", "warn"),
        cf_text("Low stock", "warn"),
        cf_text("Service", "warn"),
        cf_text("Renew", "warn"),
        cf_text("Follow up", "warn"),
        cf_text("Schedule", "warn"),
        cf_text("Reschedule", "warn"),
        cf_text("Catch up", "warn"),
        cf_text("Confirm", "warn"),
        cf_text("Thin margin", "warn"),
        cf_text("Over hours", "warn"),
        cf_text("Due", "warn"),
        cf_text("Today", "info"),
        cf_text("Tomorrow", "info"),
        cf_text("This week", "info"),
        cf_text("Upcoming", "info"),
        cf_text("Quoted", "info"),
        cf_text("Dormant", "muted"),
        cf_text("Paused", "muted"),
    ]


def status_cf() -> List[Dict[str, Any]]:
    """Colouring for booking, cleaning, payout and maintenance statuses."""
    return [
        cf_text("Active", "good"),
        cf_text("Completed", "good"),
        cf_text("Complete", "good"),
        cf_text("Accepted", "good"),
        cf_text("Paid", "good"),
        cf_text("In service", "good"),
        cf_text("In stock", "good"),
        cf_text("Resolved", "good"),
        cf_text("Compliment", "good"),
        cf_text("Ready", "good"),
        cf_text("Cancelled", "bad"),
        cf_text("Declined", "bad"),
        cf_text("Lost", "bad"),
        cf_text("Overdue", "bad"),
        cf_text("Disputed", "bad"),
        cf_text("Written off", "bad"),
        cf_text("Out of service", "bad"),
        cf_text("Out of stock", "bad"),
        cf_text("Broken", "bad"),
        cf_text("Complaint", "bad"),
        cf_text("Damage claim", "bad"),
        cf_text("Expired", "bad"),
        cf_text("Scheduled", "warn"),
        cf_text("Dispatched", "warn"),
        cf_text("In progress", "warn"),
        cf_text("Needs revisit", "warn"),
        cf_text("Rained off", "warn"),
        cf_text("Part paid", "warn"),
        cf_text("Sent", "warn"),
        cf_text("Followed up", "warn"),
        cf_text("Due renewal", "warn"),
        cf_text("Needs service", "warn"),
        cf_text("In repair", "warn"),
        cf_text("Worn", "warn"),
        cf_text("Low", "warn"),
        cf_text("Quality issue", "warn"),
        cf_text("Lead", "info"),
        cf_text("Draft", "info"),
        cf_text("Seasonal", "info"),
        cf_text("Spare", "info"),
        cf_text("Paused", "muted"),
        cf_text("Dormant", "muted"),
        cf_text("Skipped", "muted"),
        cf_text("On hold", "muted"),
        cf_text("Retired", "muted"),
        cf_text("Left", "muted"),
        cf_text("Inactive", "muted"),
    ]


def priority_cf() -> List[Dict[str, Any]]:
    return [
        cf_text("1 - Urgent", "bold_bad"),
        cf_text("2 - High", "bad"),
        cf_text("3 - Normal", "info"),
        cf_text("4 - Low", "muted"),
        cf_text("5 - When convenient", "muted"),
    ]


def bar_cf(color: str = "#1F4E79") -> List[Dict[str, Any]]:
    return [{"type": "data_bar", "bar_color": color}]


def scale_cf() -> List[Dict[str, Any]]:
    return [{"type": "3_color_scale", "min_color": "#F9DAD6",
             "mid_color": "#FCEBD4", "max_color": "#D8F3DC"}]


def money_cf() -> List[Dict[str, Any]]:
    return [{"type": "cell", "criteria": ">", "value": 0, "fmt": "bold_good"}]


def loss_cf() -> List[Dict[str, Any]]:
    """Red when a profit column goes negative."""
    return [{"type": "cell", "criteria": "<", "value": 0, "fmt": "bold_bad"},
            {"type": "cell", "criteria": ">", "value": 0, "fmt": "good"}]


def owing_cf() -> List[Dict[str, Any]]:
    """Amber on anything still owed, blue on an overpayment."""
    return [{"type": "cell", "criteria": ">", "value": 0.004, "fmt": "warn"},
            {"type": "cell", "criteria": "<", "value": -0.004, "fmt": "info"}]


def flag_yes_no_cf() -> List[Dict[str, Any]]:
    return [cf_text("No", "warn"), cf_text("Yes", "good")]


def flag_no_bad_cf() -> List[Dict[str, Any]]:
    """For the ones where 'No' is a real problem, not a preference."""
    return [cf_text("No", "bad"), cf_text("Yes", "good")]


def target_cf(target_name: str) -> List[Dict[str, Any]]:
    """Green at or above a named target, amber below it."""
    return [
        {"type": "cell", "criteria": ">=", "value": f"={target_name}",
         "fmt": "good"},
        {"type": "cell", "criteria": "<", "value": f"={target_name}",
         "fmt": "warn"},
    ]


def rating_cf() -> List[Dict[str, Any]]:
    return [
        {"type": "cell", "criteria": ">=", "value": 4.8, "fmt": "bold_good"},
        {"type": "cell", "criteria": ">=", "value": 4.5, "fmt": "good"},
        {"type": "cell", "criteria": ">=", "value": 4.0, "fmt": "warn"},
        {"type": "cell", "criteria": "<", "value": 4.0, "fmt": "bad"},
    ]


def yesno(note: str = "") -> Dict[str, Any]:
    return yes_no(note)


def score_validation(maximum: int = 5) -> Dict[str, Any]:
    return {
        "validate": "decimal",
        "criteria": "between",
        "minimum": 1,
        "maximum": maximum,
        "error_title": f"Rating 1-{maximum}",
        "error_message": f"Enter a rating from 1 (poor) to {maximum} "
                         "(excellent). Half stars are fine.",
    }


def pick(name: str, note: str = "") -> Dict[str, Any]:
    """Drop-down fed by a defined name, with an optional hint bubble."""
    opts = dict(list_from(name))
    if note:
        opts["input_message"] = note
    return opts


def amount(minimum: float = 0, maximum: float = 1000000,
           note: str = "", decimal: bool = True) -> Dict[str, Any]:
    """Numeric entry check, with an optional hint bubble."""
    opts = dict(number_check(minimum, maximum, decimal))
    if note:
        opts["input_message"] = note
    return opts


def blank(trigger: str, body: str) -> str:
    """`=IF(trigger="","",body)` with the standard row placeholders."""
    return f'=IF({{{trigger}}}{{r}}="","",{_bare(body)})'


def _bare(body: str) -> str:
    """Drop a leading '=' so a body that is itself a formula nests cleanly.

    `lookup_num_zero()` and friends return whole formulas that start with
    '='. Placed inside `blank()` or `zero()` that leaves an '=' inside the
    formula (`IF(C5="",0,=IF(...))`), which Excel rejects and repairs by
    deleting the formula.
    """
    return body[1:] if body.startswith("=") else body


def zero(trigger: str, body: str) -> str:
    """`=IF(trigger="",0,body)` - for columns that must never return "".

    Any column a `SUMPRODUCT`, `MAX(cond*range)` or calendar lookup reads
    has to be numeric on every single row, including the ones that do not
    apply, or Excel multiplies a number by an empty string and answers
    `#VALUE!`.
    """
    return f'=IF({{{trigger}}}{{r}}="",0,{_bare(body)})'


# ---------------------------------------------------------------------------
# Cross sheet lookups.  Every one is blank-row safe and says what to do
# when the ID does not exist, because a typo in an ID is the single most
# common thing that goes wrong in a workbook like this.
# ---------------------------------------------------------------------------

def lookup(sheet: str, target: str, key_col: str, key: str,
           missing: str = "") -> str:
    """Generic `INDEX/MATCH` against any register, blank row safe."""
    return (f'=IF({{{key}}}{{r}}="","",IFERROR(INDEX([[{sheet}.'
            f'{target}]],MATCH({{{key}}}{{r}},'
            f'[[{sheet}.{key_col}]],0)),"{missing}"))')


def lookup_num(sheet: str, target: str, key_col: str, key: str) -> str:
    """Numeric `INDEX/MATCH` - 0 when the ID is missing or the cell empty.

    `INDEX` on an empty cell returns 0, not "", so numeric lookups are
    coerced with `*1` inside the `IFERROR` rather than compared to "".
    """
    return (f'=IF({{{key}}}{{r}}="","",IFERROR(INDEX([[{sheet}.'
            f'{target}]],MATCH({{{key}}}{{r}},'
            f'[[{sheet}.{key_col}]],0))*1,0))')


def lookup_num_zero(sheet: str, target: str, key_col: str, key: str) -> str:
    """As :func:`lookup_num`, but returns 0 rather than "" on a blank row."""
    return (f'=IF({{{key}}}{{r}}="",0,IFERROR(INDEX([[{sheet}.'
            f'{target}]],MATCH({{{key}}}{{r}},'
            f'[[{sheet}.{key_col}]],0))*1,0))')

def rank_desc(key: str, guard: str = '{name}{r}=""',
              header: str = "Rank", width: float = 9,
              note: str = "") -> Col:
    """Hidden dense rank, 1 = the biggest value in `key`.

    Ties are broken by row order, so the ranks come out 1, 2, 3 ... with
    no gaps and no duplicates.  Pages then read the nth row with an
    ordinary `MATCH(n, rank, 0)` - no array formula, so nothing in the
    workbook needs Ctrl+Shift+Enter.
    """
    return Col(f"{key}_rank", header, width, "int",
               formula=(f'=IF({guard},"",COUNTIFS({{{key}_first}}:'
                        f'{{{key}_last}},">"&{{{key}}}{{r}})+'
                        f'COUNTIFS({{{key}_first}}:{{{key}}}{{r}},'
                        f'{{{key}}}{{r}}))'),
               hidden=True, note=note or f"1 = the largest {key}.")


def rank_asc(key: str, guard: str = '{name}{r}=""',
             header: str = "Rank", width: float = 9,
             note: str = "") -> Col:
    """Hidden dense rank, 1 = the smallest value in `key`."""
    return Col(f"{key}_rank", header, width, "int",
               formula=(f'=IF({guard},"",COUNTIFS({{{key}_first}}:'
                        f'{{{key}_last}},"<"&{{{key}}}{{r}})+'
                        f'COUNTIFS({{{key}_first}}:{{{key}}}{{r}},'
                        f'{{{key}}}{{r}}))'),
               hidden=True, note=note or f"1 = the smallest {key}.")


def seq_key(parent: str, trigger: str = "") -> List[Col]:
    """Hidden `1, 2, 3 ...` within a parent, plus a `parent|n` key.

    Printables and per-parent summaries use `MATCH(parent & "|" & n, key, 0)`
    to pull the nth line of one record without an array formula.
    """
    trig = trigger or parent
    return [
        Col("seq", "Line", 6, "int",
            formula=blank(
                trig,
                f'COUNTIFS({{{parent}_first}}:{{{parent}}}{{r}},'
                f'{{{parent}}}{{r}})'),
            hidden=True),
        Col("key", "Key", 14, "text",
            formula=blank(trig, f'{{{parent}}}{{r}}&"|"&{{seq}}{{r}}'),
            hidden=True),
    ]


def days_until(date_cell: str) -> str:
    """Whole days from today to a date - negative once it has passed."""
    return f'({date_cell}-TodayDate)'


def countdown_band(days_cell: str) -> str:
    """Turn a day count into the band the dashboard groups on."""
    return (f'IF({days_cell}<0,"Past",'
            f'IF({days_cell}<=7,"This week",'
            f'IF({days_cell}<=30,"Next 30 days",'
            f'IF({days_cell}<=90,"1-3 months",'
            f'IF({days_cell}<=180,"3-6 months",'
            f'IF({days_cell}<=365,"6-12 months","Over a year"))))))')



# ---------------------------------------------------------------------------
# Cross sheet lookups - the two join keys
# ---------------------------------------------------------------------------
# A Sale ID owns every later payment against it; a size owns its price
# and its stock. Those two keys are what make this a system rather than
# eight separate lists, and both of them are drop-downs everywhere
# except the sheet that creates them, because a mistyped key is a row
# that silently stops being part of the day's takings.

def lookup_sale(target: str, key: str = "sale", missing: str = "") -> str:
    """A field off the sale this row points at."""
    return lookup("Sales Entry", target, "id", key, missing)


def lookup_sale_num(target: str, key: str = "sale") -> str:
    return lookup_num_zero("Sales Entry", target, "id", key)


def lookup_price(target: str, key: str = "size") -> str:
    """A field off the Price List row for this size."""
    return lookup("Price List", target, "size", key)


def lookup_price_num(target: str, key: str = "size") -> str:
    return lookup_num_zero("Price List", target, "size", key)


def sale_col(key: str = "sale", header: str = "Sale ID",
             width: float = 11, note: str = "") -> Col:
    """The Sale ID drop-down every payment row has to carry."""
    return Col(
        key, header, width, "id",
        validate=pick("SaleIDList",
                      "Pick the sale this money belongs to."),
        note=note or ("Pick it from the list - never type it. This is "
                      "what keeps a part payment attached to the "
                      "uniform it is paying for."))


def size_col(key: str = "size", header: str = "Uniform size",
             width: float = 11, note: str = "") -> Col:
    """The size drop-down. The price follows from it."""
    return Col(
        key, header, width, "int",
        validate=pick("SizeList",
                      "Sizes 26 to 42, as set up on the Price List."),
        note=note or ("Choose the size and the price fills itself in "
                      "from the Price List tab."))


def class_col(key: str = "class", header: str = "Class",
              width: float = 11) -> Col:
    return Col(key, header, width, "text",
               validate=pick("ClassList", "Which class is the student "
                                          "in?"),
               note="Class and section together are how the student "
                    "reports group.")


def section_col(key: str = "section", header: str = "Section",
                width: float = 10) -> Col:
    return Col(key, header, width, "text",
               validate=pick("SectionList", "Which section?"))


def method_col(key: str = "method", header: str = "Payment method",
               width: float = 14) -> Col:
    return Col(key, header, width, "text",
               validate=pick("MethodList", "Cash or Online."),
               note="Cash and online are totalled separately all the "
                    "way through to the deposit reconciliation.")


def student_name_col(key: str = "sale", width: float = 22) -> Col:
    """The student's name, pulled off the sale rather than retyped."""
    return Col("student_name", "Student name", width, "text",
               formula=lookup_sale("student", key,
                                   "Not in Sales Entry"),
               note="Pulled from the sale, so it cannot disagree with "
                    "it.")


# ---------------------------------------------------------------------------
# Status tests. OR() evaluates every argument, so membership is written
# as added booleans throughout.
# ---------------------------------------------------------------------------

def in_list(cell: str, values) -> str:
    """`(c="a")+(c="b")>0` - membership without OR()."""
    terms = "+".join(f'({cell}="{value}")' for value in values)
    return f"({terms}>0)"


def is_cash(cell: str) -> str:
    return f'({cell}="Cash")'


def is_online(cell: str) -> str:
    return f'({cell}="Online")'


def is_credit_entry(cell: str) -> str:
    """A Payment History row that puts money INTO the sale."""
    return in_list(cell, CREDIT_ENTRY_TYPES)


def is_debit_entry(cell: str) -> str:
    """A row that takes money back out - a refund or a write back."""
    return in_list(cell, DEBIT_ENTRY_TYPES)


def is_cash_entry(cell: str) -> str:
    """A Payment History row that moved physical cash."""
    return f'({cell}="Cash")'


def is_banked(cell: str) -> str:
    """A deposit row that really reached an account."""
    return in_list(cell, BANKED_DEPOSIT_TYPES)


def is_stock_in(cell: str) -> str:
    """A stock receipt row that adds to the shelf."""
    return in_list(cell, STOCK_IN_TYPES)


def is_stock_out(cell: str) -> str:
    """A stock receipt row that takes stock off the shelf."""
    return in_list(cell, STOCK_OUT_TYPES)


# ---------------------------------------------------------------------------
# Roll-ups across the registers
# ---------------------------------------------------------------------------

def sum_by(sheet: str, value_col: str, key_col: str, key_cell: str,
           *extra: str) -> str:
    """`SUMIFS` over one register, keyed on an ID.

    `extra` arrives in pairs - a column key and a criterion - because a
    SUMIFS criterion is always TWO arguments and writing it as one is
    the fastest way to a #VALUE! nobody can find.
    """
    parts = [f"[[{sheet}.{value_col}]]", f"[[{sheet}.{key_col}]]",
             key_cell]
    for index in range(0, len(extra), 2):
        parts.append(f"[[{sheet}.{extra[index]}]]")
        parts.append(extra[index + 1])
    return f"SUMIFS({','.join(parts)})"


def count_by(sheet: str, key_col: str, key_cell: str, *extra: str) -> str:
    parts = [f"[[{sheet}.{key_col}]]", key_cell]
    for index in range(0, len(extra), 2):
        parts.append(f"[[{sheet}.{extra[index]}]]")
        parts.append(extra[index + 1])
    return f"COUNTIFS({','.join(parts)})"


def paid_later(sale_cell: str) -> str:
    """Everything the Payment History sheet adds to one sale."""
    return sum_by("Payment History", "signed", "sale", sale_cell)


def cash_from_sales(key_col: str, key_cell: str) -> str:
    return sum_by("Sales Entry", "received", key_col, key_cell,
                  "method", '"Cash"')


def online_from_sales(key_col: str, key_cell: str) -> str:
    return sum_by("Sales Entry", "received", key_col, key_cell,
                  "method", '"Online"')


def sold_units(key_col: str, key_cell: str) -> str:
    """Uniforms sold, counted in units rather than in rows."""
    return sum_by("Sales Entry", "quantity", key_col, key_cell)


def stock_received(size_cell: str) -> str:
    return sum_by("Stock Receipts", "in_qty", "size", size_cell)


def stock_removed(size_cell: str) -> str:
    return sum_by("Stock Receipts", "out_qty", "size", size_cell)


# ---------------------------------------------------------------------------
# The arithmetic the product is built on
# ---------------------------------------------------------------------------

def price_for_size(size_cell: str) -> str:
    """The sale price for a size, straight off the Price List."""
    return (f'IFERROR(INDEX([[Price List.sale_price]],'
            f'MATCH({size_cell},[[Price List.size]],0))*1,0)')


def cost_for_size(size_cell: str) -> str:
    return (f'IFERROR(INDEX([[Price List.cost_price]],'
            f'MATCH({size_cell},[[Price List.size]],0))*1,0)')


def payment_status(due: str, paid: str) -> str:
    """Unpaid / Partly paid / Fully paid / Overpaid, in that order."""
    return (f'IF({paid}<=0,"Unpaid",'
            f'IF({paid}>{due}+OverpayTolerance,"Overpaid",'
            f'IF({paid}>={due}-RoundingTolerance,"Fully paid",'
            f'"Partly paid")))')


def margin(part: str, whole: str) -> str:
    """A percentage that refuses to divide by zero. No leading `=`."""
    return f'IF({whole}<=0,"",ROUND({part}/{whole},4))'


def student_key(name: str, klass: str, section: str) -> str:
    """One text key for a student, so history can be grouped.

    Name alone is not enough in a school of a thousand children, and
    there is no student master sheet in this product on purpose - the
    uniform counter should not have to maintain one. Name, class and
    section together are what the reports group on, and the duplicate
    warning says so where two of them really do collide.
    """
    return (f'UPPER(TRIM({name}))&"|"&TRIM({klass})&"|"'
            f'&TRIM({section})')


# ---------------------------------------------------------------------------
# Alerts
# ---------------------------------------------------------------------------

def alert_chain(trigger: str, tests, default: str = "OK") -> str:
    """Nested IFs from `(condition, message)` pairs, most urgent first.

    Nested rather than OR() or IFS(): OR() evaluates every argument
    even after one is already true, and IFS() needs a modern Excel.
    """
    body = f'"{default}"'
    for condition, message in reversed(tests):
        body = f'IF({condition},"{message}",{body})'
    return f'=IF({{{trigger}}}{{r}}="","",{_bare(body)})'
