"""Everything a school might want to change about this workbook.

No price, class name, size, threshold or disclaimer is written into a
formula anywhere else in this package. A primary school selling two
hundred sets a year and a city college selling four thousand are the
same workbook with different numbers on the Settings tab.

Nothing in here is a `Config` attribute unless it is a field on the
dataclass. The module level constants - the size list, the status
sets, the notes - are imported directly.
"""

from __future__ import annotations

import datetime as _dt
from dataclasses import dataclass, field
from typing import Dict, List, Tuple

# ---------------------------------------------------------------------------
# identity
# ---------------------------------------------------------------------------

PRODUCT_NAME = "School Sports Uniform Sales & Payment Management System"
PRODUCT_SHORT = "School Uniform Sales Manager"
PRODUCT_SUBTITLE = ("Student sales, size-wise pricing, cash and online "
                    "collection, deposits, stock and daily reporting")
LISTING_TITLE = ("School Uniform Sales Spreadsheet | Student Sales Entry, "
                 "Size-Wise Price List, Cash & Online Payment Tracking, "
                 "Deposit Register, Stock Control & Dashboard")

VERSION = "1.0.0"
AUTHOR = "Novality Store"
PASSWORD = "premium"

#: how many rows a dashboard or report list shows before it stops
MAX_ROWS_SHOWN = 12

#: how many lines the printable daily collection report holds
REPORT_LINES = 24

#: how many lines a printable student statement holds
STATEMENT_LINES = 10


# ---------------------------------------------------------------------------
# the honest notes - the validator checks these actually appear
# ---------------------------------------------------------------------------

HONESTY_NOTE = (
    "This is a workbook, not an app. It does not connect to your bank, "
    "it does not read JazzCash, Easypaisa or any payment gateway, and "
    "it cannot send an SMS. Somebody types in what was collected and "
    "the formulas do the arithmetic."
)

DEPOSIT_NOTE = (
    "A deposit is NOT a sale. Money a student pays is income; money the "
    "cashier hands to the office or banks is the same money moving. The "
    "Deposit Register is kept separate from the Sales Entry sheet on "
    "purpose, so the same five thousand rupees is never counted twice."
)

BALANCE_NOTE = (
    "Balance = sale price - everything received, including later "
    "payments on the Payment History sheet. A negative balance is an "
    "overpayment and is shown as a credit rather than hidden, because "
    "money owed back to a parent is still money owed."
)

STOCK_NOTE = (
    "Remaining stock is worked out, never typed: opening stock, plus "
    "everything received on the Stock Receipts sheet, minus everything "
    "sold on the Sales Entry sheet. If the shelf and the sheet "
    "disagree, record a stock receipt or a correction - do not type "
    "over the number, or it stops meaning anything."
)

RECEIPT_NOTE = (
    "The printable receipt is a receipt for uniform sold by the school. "
    "It is not a tax invoice and carries no legal status beyond being "
    "your own record that money changed hands."
)

PRIVACY_NOTE = (
    "This file holds the names of children, their class and their "
    "family's payment position. Keep it on a school machine with a "
    "password, do not email the whole workbook to anybody, and share "
    "the printed pending list with staff who need it - not the file."
)

DUPLICATE_NOTE = (
    "Two students really can share a name in the same class. The "
    "duplicate warning is a prompt to look, not an accusation: check "
    "the date, the size and the receipt before you delete anything."
)

DISCLAIMER = (
    "Figures here are a management and reconciliation tool, not an "
    "audited accounting record and not tax advice. Your school's "
    "accounts office remains the authority on what was banked."
)


# ---------------------------------------------------------------------------
# palette - school navy and gold
# ---------------------------------------------------------------------------


class Palette:
    """The navy the whole workbook is built in."""

    deep = "#0B2545"
    primary = "#13315C"
    primary_mid = "#1F4E79"
    primary_light = "#8DA9C4"
    wash = "#EEF4FA"
    accent = "#A67C00"
    accent_light = "#FFE9A8"
    ink = "#17212B"
    muted = "#6B7A8C"
    rule = "#C3D0DE"
    paper = "#FBFCFE"

    good_bg, good_fg = "#D9F2E3", "#14532D"
    warn_bg, warn_fg = "#FFF2CC", "#7A5B00"
    bad_bg, bad_fg = "#FFD9D9", "#8A1C1C"
    info_bg, info_fg = "#DCE8F7", "#13315C"
    muted_bg, muted_fg = "#EDF1F6", "#6B7A8C"

    # ---- the tones the formats and the writer ask for by name ------
    white = "#FFFFFF"
    input_bg = "#FFFFFF"
    input_border = "#C9D8E8"
    calc_bg = "#F4F8FC"
    calc_border = "#E2EBF4"
    line = "#C3D0DE"
    note_bg = "#F7FAFD"
    grey_text = "#5A6B7C"
    primary_soft = "#E7EFF8"
    accent_soft = "#FBF2DC"
    good_text = good_fg
    warn_text = warn_fg
    bad_text = bad_fg
    info_text = info_fg
    good = "#2F7D55"
    warn = "#B5802A"
    bad = "#B33A3A"


PALETTE = Palette


# ---------------------------------------------------------------------------
# ID prefixes - the join keys the whole product rests on
# ---------------------------------------------------------------------------

ID_PREFIXES: Dict[str, Tuple[str, int]] = {
    "sale": ("SAL-", 4),
    "payment": ("PAY-", 4),
    "deposit": ("DEP-", 4),
    "receipt": ("STK-", 4),
}

#: (label, default, defined name, digits, help text) for Settings
ID_PREFIX_FIELDS: List[Tuple[str, str, str, int, str]] = [
    ("Sale ID", ID_PREFIXES["sale"][0], "SalePrefix",
     ID_PREFIXES["sale"][1],
     "Every uniform sale. The Payment History sheet points back at "
     "it, so this is the number on the receipt."),
    ("Payment ID", ID_PREFIXES["payment"][0], "PaymentPrefix",
     ID_PREFIXES["payment"][1],
     "Every later payment, refund or correction."),
    ("Deposit ID", ID_PREFIXES["deposit"][0], "DepositPrefix",
     ID_PREFIXES["deposit"][1],
     "Every hand-over of money to the office or the bank."),
    ("Stock receipt ID", ID_PREFIXES["receipt"][0], "ReceiptPrefix",
     ID_PREFIXES["receipt"][1],
     "Every delivery of uniform into the store."),
]


# ---------------------------------------------------------------------------
# the sizes, and what they cost
# ---------------------------------------------------------------------------

#: (size, default sale price, default cost price, opening stock)
SIZE_TABLE: List[Tuple[int, float, float, int]] = [
    (26, 1200.0, 820.0, 50),
    (28, 1300.0, 890.0, 60),
    (30, 1400.0, 960.0, 70),
    (32, 1500.0, 1030.0, 80),
    (34, 1600.0, 1100.0, 80),
    (36, 1750.0, 1200.0, 60),
    (38, 1900.0, 1300.0, 50),
    (40, 2050.0, 1410.0, 40),
    (42, 2200.0, 1510.0, 30),
]

SIZES: List[int] = [size for size, *_rest in SIZE_TABLE]

#: what the uniform actually is, printed on the receipt
ITEM_NAME = "Sports uniform set (shirt + trouser)"

SIZE_FITS: Dict[int, str] = {
    26: "Class 2 (smallest fit)",
    28: "Class 2 to 3",
    30: "Class 2 to 3",
    32: "Class 3 to 5",
    34: "Class 5 to 6",
    36: "Class 6 to 8",
    38: "Class 8 to 9",
    40: "Class 9 to 10",
    42: "Class 10 and staff",
}


# ---------------------------------------------------------------------------
# the drop-down lists
# ---------------------------------------------------------------------------

CLASSES: List[str] = [
    "Class 2", "Class 3", "Class 4",
    "Class 5", "Class 6", "Class 7", "Class 8", "Class 9", "Class 10",
    "Staff",
]

SECTIONS: List[str] = ["A", "B", "C", "D", "E", "Single section"]

PAYMENT_METHODS: List[str] = ["Cash", "Online"]

#: how an online payment arrived, for reconciliation
ONLINE_CHANNELS: List[str] = [
    "Bank transfer", "JazzCash", "Easypaisa", "Cheque", "Card machine",
    "School fee portal",
]

PAYMENT_STATUSES: List[str] = [
    "Unpaid", "Partly paid", "Fully paid", "Overpaid",
]

#: what a Payment History row actually is
ENTRY_TYPES: List[str] = [
    "Payment", "Refund", "Discount", "Concession", "Correction",
    "Write off",
]

DEPOSIT_TYPES: List[str] = ["Cash", "Online", "Mixed"]

BANK_ACCOUNTS: List[str] = [
    "School main account", "Fee collection account", "Uniform account",
    "Office cash box", "Principal's office", "Bursar - hand over",
]

STAFF: List[str] = [
    "Uniform counter 1", "Uniform counter 2", "Accounts office",
    "Head clerk", "Bursar", "Store keeper",
]

SUPPLIERS: List[str] = [
    "Al-Noor Textiles", "City Sports Wear", "Ravi Uniform House",
    "School stitching unit", "Other supplier",
]

STOCK_MOVE_TYPES: List[str] = [
    "Purchase", "Opening stock", "Return to supplier",
    "Damaged - written off", "Free issue", "Stock correction",
]

STOCK_STATUSES: List[str] = [
    "In stock", "Low stock", "Out of stock", "Discontinued",
]

SALE_CHANNELS: List[str] = [
    "Uniform counter", "Class teacher", "Sports department",
    "Admission desk", "Delivered to home",
]

ADJUSTMENT_REASONS: List[str] = [
    "Wrong amount entered", "Wrong size issued", "Size exchanged",
    "Sibling discount", "Staff concession", "Hardship concession",
    "Returned uniform", "Duplicate entry removed", "Bank charge",
    "Damaged in storage", "Lost in transit", "Rounding",
]

YES_NO: List[str] = ["Yes", "No"]

#: Payment History rows that put money into a sale
CREDIT_ENTRY_TYPES: List[str] = ["Payment", "Correction"]

#: rows that take money back out of it
DEBIT_ENTRY_TYPES: List[str] = ["Refund", "Discount", "Concession",
                                "Write off"]

#: deposit types that really reached an account
BANKED_DEPOSIT_TYPES: List[str] = ["Cash", "Online", "Mixed"]

#: stock receipt rows that add to the shelf
STOCK_IN_TYPES: List[str] = ["Purchase", "Opening stock",
                             "Stock correction"]

#: stock receipt rows that take stock off it
STOCK_OUT_TYPES: List[str] = ["Return to supplier",
                              "Damaged - written off", "Free issue"]

MONTH_NAMES: List[str] = [
    "January", "February", "March", "April", "May", "June", "July",
    "August", "September", "October", "November", "December",
]

WEEKDAYS: List[str] = [
    "Monday", "Tuesday", "Wednesday", "Thursday", "Friday",
    "Saturday", "Sunday",
]

CURRENCIES: List[Tuple[str, str]] = [
    ("Rs.", "PKR"), ("$", "USD"), ("£", "GBP"), ("€", "EUR"),
    ("₹", "INR"), ("৳", "BDT"), ("د.إ", "AED"),
]


# ---------------------------------------------------------------------------
# the school
# ---------------------------------------------------------------------------


@dataclass
class School:
    name: str = "Al-Hikmah Public School"
    head: str = "Mrs. Sadia Qureshi"
    incharge: str = "Mr. Imran Shah"
    phone: str = "042-3578-1140"
    email: str = "accounts@alhikmah.example"
    address_1: str = "12 Jail Road"
    address_2: str = "Gulberg III"
    city: str = "Lahore"
    region: str = "Punjab"
    postcode: str = "54660"
    country: str = "Pakistan"
    session: str = "2026-27"
    registration: str = "PSRA/LHR/2011/8841"


@dataclass
class Config:
    """Everything the generator needs to write one workbook."""

    school: School = field(default_factory=School)

    currency: str = "Rs."
    currency_code: str = "PKR"

    # ---- the counter --------------------------------------------------
    default_size: int = 32
    max_quantity: int = 20
    sale_price_floor: float = 100.0     # a sale under this looks wrong
    overpay_tolerance: float = 0.0      # rupees of over-payment ignored
    rounding_tolerance: float = 5.0     # a balance under this is "settled"

    # ---- stock ---------------------------------------------------------
    low_stock_level: int = 10           # when a size warns
    critical_stock_level: int = 3       # when a size is nearly gone
    reorder_quantity: int = 30          # the suggested top-up

    # ---- collection and deposits ---------------------------------------
    cash_limit_in_hand: float = 50000.0  # cash the counter may hold
    deposit_within_days: int = 2         # how soon takings must go in
    chase_pending_days: int = 1          # when a balance needs chasing
    statement_days: int = 30             # the window a statement covers

    # ---- targets --------------------------------------------------------
    target_sets_year: int = 900
    target_revenue_year: float = 1_500_000.0
    target_collection_rate: float = 0.95   # of sales value, collected

    # ---- generation ------------------------------------------------------
    author: str = AUTHOR
    password: str = PASSWORD
    protect_sheets: bool = True
    include_sample_data: bool = True
    rows_override: int = 0
    _today: _dt.date = None

    # ---- derived ---------------------------------------------------------

    @property
    def today(self) -> _dt.date:
        return self._today or _dt.date.today()

    # --------------------------------------------------------- formats --
    @property
    def _sign(self) -> str:
        """The currency sign, quoted so Excel treats it as text."""
        return f'"{self.currency}"'

    @property
    def money_format(self) -> str:
        return (f'{self._sign}#,##0.00;[Red]-{self._sign}#,##0.00')

    @property
    def money_format_0(self) -> str:
        return (f'{self._sign}#,##0;[Red]-{self._sign}#,##0')

    @property
    def money_format_4(self) -> str:
        return f'{self._sign}#,##0.0000'

    @property
    def date_format(self) -> str:
        return 'dd mmm yyyy'

    @property
    def time_format(self) -> str:
        return 'hh:mm'

    # ---------------------------------------------------------- naming --
    @property
    def version(self) -> str:
        return VERSION

    @property
    def product_name(self) -> str:
        return PRODUCT_NAME

    @property
    def product_short(self) -> str:
        return PRODUCT_SHORT

    @property
    def listing_title(self) -> str:
        return LISTING_TITLE

    @property
    def report_year(self) -> int:
        return self.today.year

    def prefix(self, key: str) -> str:
        return ID_PREFIXES[key][0]

    def digits(self, key: str) -> int:
        return ID_PREFIXES[key][1]

    def row_count(self, module: str) -> int:
        """Rows for a register, scaled if --rows was given.

        Only the transaction registers scale. The price list and the stock
        list are bounded by the size table, not by the number of sales, so
        they keep their full capacity; scaling them below the number of
        sizes would silently drop sizes from the workbook.
        """
        base = DEFAULT_ROWS.get(module, 200)
        if not self.rows_override or module in UNSCALED_REGISTERS:
            return base
        anchor = DEFAULT_ROWS[SCALE_KEY]
        scaled = int(round(base * self.rows_override / anchor))
        return max(6, scaled)

    def scale_rows(self, count: int) -> int:
        if not self.rows_override:
            return count
        anchor = DEFAULT_ROWS[SCALE_KEY]
        return max(4, int(round(count * self.rows_override / anchor)))

    def sizes(self) -> List[int]:
        return list(SIZES)

    def size_labels(self) -> List[str]:
        return [str(size) for size in SIZES]

    def price_of(self, size: int) -> float:
        for row_size, price, _cost, _stock in SIZE_TABLE:
            if row_size == size:
                return price
        return 0.0

    def cost_of(self, size: int) -> float:
        for row_size, _price, cost, _stock in SIZE_TABLE:
            if row_size == size:
                return cost
        return 0.0

    def opening_stock(self, size: int) -> int:
        for row_size, _price, _cost, stock in SIZE_TABLE:
            if row_size == size:
                return stock
        return 0


# ---------------------------------------------------------------------------
# how big each register is
# ---------------------------------------------------------------------------

DEFAULT_ROWS: Dict[str, int] = {
    "sales": 1200,
    "payments": 600,
    "prices": 20,
    "deposits": 300,
    "inventory": 20,
    "receipts": 200,
}

#: registers that never scale with --rows (bounded by the size table)
UNSCALED_REGISTERS = frozenset({"prices", "inventory"})

#: the register --rows is expressed in terms of
SCALE_KEY = "sales"
SCALE_ANCHOR = "Sales Entry"
