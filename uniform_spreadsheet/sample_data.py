"""A worked example: one term at the Al-Hikmah uniform counter.

Six months of a real-feeling school year. Around four hundred and
fifty sets sold across thirteen classes, most paid in full at the
counter, a steady minority paid in instalments, and the handful of
things that always go wrong in a school office.

In this example you will find: a family who paid half in July and
the rest in September, with both payments recorded against the same
sale; a parent who paid two thousand against a fifteen hundred rupee
uniform and is owed the difference back; nine balances older than
the chase window, the oldest at over three months; a sale entered
twice on the same afternoon with the same size and student, flagged
for checking rather than deleted; an online payment with no
transaction reference against it; a concession for a hardship case
and a correction of a mistyped amount, both with reasons; two sizes
down to single figures and one out of stock with a delivery on
order; a delivery that arrived eight short of the order; and three
days where the cash banked does not match the cash collected
because the banking run is weekly.

Every row here is checked twice before it ships. The keys must all
be *input* columns on their register - a value written into a
formula column is silently dropped and takes the formula with it -
and every value that feeds a drop-down must exist in that
drop-down's list. ``tools/check_uniform_sample.py`` does both
checks, and recomputes the stock and balance narratives in plain
Python.

Dates are relative to ``cfg.today``, so the example stays current
whenever the workbook is built.
"""

from __future__ import annotations

import datetime as _dt
import random as _random
from typing import Any, Callable, Dict, List, Tuple

from .config import SIZE_FITS, SIZE_TABLE, Config

Rows = List[Dict[str, Any]]

SEED = 20260715

#: how far back the worked example runs
HISTORY_DAYS = 182


# ---------------------------------------------------------------------------
# helpers
# ---------------------------------------------------------------------------

def _day(cfg: Config, offset: int) -> _dt.date:
    """A date `offset` days from the build date."""
    return cfg.today + _dt.timedelta(days=offset)


def _sale(n: int) -> str:
    return f"SAL-{n:04d}"


# ---------------------------------------------------------------------------
# the people
# ---------------------------------------------------------------------------

FIRST_NAMES = [
    "Ahmed", "Ayesha", "Bilal", "Fatima", "Hamza", "Hira", "Usman",
    "Zainab", "Ali", "Maryam", "Umar", "Khadija", "Hassan", "Amna",
    "Saad", "Noor", "Talha", "Aiman", "Zain", "Rabia", "Faizan",
    "Sana", "Haris", "Laiba", "Danish", "Eman", "Shahzaib", "Mahnoor",
    "Arslan", "Iqra", "Rehan", "Zoya", "Abdullah", "Areeba", "Taimoor",
    "Hafsa", "Junaid", "Kainat", "Waleed", "Minahil", "Owais",
    "Sumaiya", "Ibrahim", "Anaya", "Mustafa", "Rida", "Shayan",
    "Komal", "Azhar", "Nimra",
]

LAST_NAMES = [
    "Khan", "Ahmed", "Malik", "Shah", "Butt", "Chaudhry", "Qureshi",
    "Sheikh", "Raza", "Hussain", "Javed", "Iqbal", "Farooq", "Aslam",
    "Nawaz", "Siddiqui", "Abbas", "Mehmood", "Rashid", "Tariq",
    "Younis", "Bhatti", "Gillani", "Durrani", "Sial",
]

CLASS_SPREAD: List[Tuple[str, List[str], List[int]]] = [
    ("Class 2", ["A", "B"], [28, 30, 30]),
    ("Class 3", ["A", "B", "C"], [30, 32, 32]),
    ("Class 4", ["A", "B"], [32, 32, 34]),
    ("Class 5", ["A", "B"], [32, 34, 34]),
    ("Class 6", ["A", "B"], [34, 36, 36]),
    ("Class 7", ["A", "B"], [36, 36, 38]),
    ("Class 8", ["A", "B"], [36, 38, 38]),
    ("Class 9", ["A", "B"], [38, 40, 40]),
    ("Class 10", ["A", "B"], [40, 40, 42]),
    ("Staff", ["Single section"], [38, 40, 42]),
]

CHANNELS = ["Uniform counter", "Uniform counter", "Uniform counter",
            "Class teacher", "Admission desk", "Sports department"]

ONLINE_VIA = ["Bank transfer", "JazzCash", "Easypaisa",
              "School fee portal", "Bank transfer"]

COUNTER_STAFF = ["Uniform counter 1", "Uniform counter 2",
                 "Accounts office"]

REMARK_POOL = [
    "", "", "", "", "",
    "Sibling of an existing student",
    "Promised balance by Friday",
    "Exchanged from a smaller size",
    "Paid by elder brother",
    "New admission - full set issued",
    "Second set for the same child",
    "Parent asked for a receipt copy",
]


def _price_of(size: int) -> float:
    for row_size, price, _cost, _stock in SIZE_TABLE:
        if row_size == size:
            return price
    return 0.0


# ---------------------------------------------------------------------------
# the world: one pass that builds sales, payments, deposits and stock
# together so that every total in the workbook can be reconciled
# ---------------------------------------------------------------------------

def _world(cfg: Config) -> Dict[str, Rows]:
    rng = _random.Random(SEED)

    sales: Rows = []
    payments: Rows = []
    deposits: Rows = []
    receipts: Rows = []

    used_names: List[Tuple[str, str, str]] = []

    # how busy each day is: a rush at the start of term, then a trickle
    def _volume(days_ago: int) -> int:
        if days_ago > HISTORY_DAYS - 14:          # the first fortnight
            return rng.randint(7, 14)
        if days_ago > HISTORY_DAYS - 45:
            return rng.randint(3, 7)
        if days_ago > 60:
            return rng.randint(1, 4)
        return rng.randint(0, 3)

    sale_no = 0
    cash_in_hand = 0.0
    last_banked = HISTORY_DAYS

    for days_ago in range(HISTORY_DAYS, -1, -1):
        date = _day(cfg, -days_ago)
        if date.weekday() == 6:                    # Sunday: closed
            continue

        for _ in range(_volume(days_ago)):
            sale_no += 1
            class_name, sections, sizes = rng.choice(CLASS_SPREAD)
            section = rng.choice(sections)
            size = rng.choice(sizes)
            student = (f"{rng.choice(FIRST_NAMES)} "
                       f"{rng.choice(LAST_NAMES)}")
            used_names.append((student, class_name, section))

            quantity = 1 if rng.random() > 0.08 else 2
            price = _price_of(size) * quantity

            # how this family paid
            roll = rng.random()
            if roll < 0.70:                        # paid in full
                received = price
            elif roll < 0.86:                      # part payment
                received = round(price * rng.choice(
                    [0.3, 0.4, 0.5, 0.5, 0.6, 0.7]) / 50) * 50
            elif roll < 0.95:                      # nothing yet
                received = 0.0
            else:                                  # overpaid
                received = price + rng.choice([100, 200, 500])

            online = rng.random() < 0.28
            method = "Online" if online else "Cash"
            via = rng.choice(ONLINE_VIA) if online else ""
            txn = ""
            if online and received > 0:
                txn = f"TXN{rng.randint(10000000, 99999999)}"

            sales.append({
                "date": date,
                "student": student,
                "class": class_name,
                "section": section,
                "size": size,
                "quantity": quantity,
                "channel": rng.choice(CHANNELS),
                "received": received,
                "method": method,
                "txn_id": txn,
                "online_channel": via,
                "remarks": rng.choice(REMARK_POOL),
            })

            if not online:
                cash_in_hand += received

            # a later instalment on roughly half the part payments
            owing = round(price - received, 2)
            if owing > 0 and rng.random() < 0.45 and days_ago > 21:
                gap = rng.randint(7, min(90, max(8, days_ago - 2)))
                pay_date = date + _dt.timedelta(days=gap)
                if pay_date <= cfg.today:
                    part = (owing if rng.random() < 0.7
                            else round(owing * 0.5 / 50) * 50)
                    pay_online = rng.random() < 0.35
                    payments.append({
                        "date": pay_date,
                        "sale": _sale(sale_no),
                        "entry_type": "Payment",
                        "amount": part,
                        "method": "Online" if pay_online else "Cash",
                        "txn_id": (f"TXN{rng.randint(10000000, 99999999)}"
                                   if pay_online else ""),
                        "online_channel": (rng.choice(ONLINE_VIA)
                                           if pay_online else ""),
                        "received_by": rng.choice(COUNTER_STAFF),
                        "reason": "",
                        "remarks": "Balance settled at the counter",
                    })
                    if not pay_online:
                        cash_in_hand += part

        # the weekly banking run: every Thursday, and whenever the
        # drawer goes over the limit
        bank_today = (date.weekday() == 3
                      or cash_in_hand > cfg.cash_limit_in_hand)
        if bank_today and cash_in_hand > 0 and days_ago > 2:
            banked = round(cash_in_hand, 0)
            deposits.append({
                "date": date,
                "reference": f"DS-{date.strftime('%y%m%d')}",
                "deposit_type": "Cash",
                "cash_amount": banked,
                "online_amount": 0,
                "account": "School main account",
                "account_no": "****4417",
                "deposited_by": "Bursar",
                "received_by": "Habib Bank, Jail Road branch",
                "verified": "Yes" if days_ago > 10 else "No",
                "covers_from": _day(cfg, -last_banked),
                "covers_to": date,
                "remarks": "",
            })
            cash_in_hand -= banked
            last_banked = days_ago

    return {
        "sales": sales,
        "payments": payments,
        "deposits": deposits,
        "receipts": receipts,
        "_sale_count": sale_no,
    }


_WORLD: Dict[int, Dict[str, Rows]] = {}


def _get_world(cfg: Config) -> Dict[str, Rows]:
    key = id(cfg)
    if key not in _WORLD:
        _WORLD.clear()
        _WORLD[key] = _decorate(cfg, _world(cfg))
    return _WORLD[key]


# ---------------------------------------------------------------------------
# the deliberate mess - every one of these exercises an alert column
# ---------------------------------------------------------------------------

def _decorate(cfg: Config, world: Dict[str, Rows]) -> Dict[str, Rows]:
    sales: Rows = world["sales"]
    payments: Rows = world["payments"]
    deposits: Rows = world["deposits"]
    rng = _random.Random(SEED + 1)

    # ---- a duplicate sale: same child, same size, same afternoon ---
    if len(sales) > 40:
        twin = dict(sales[-18])
        twin["remarks"] = ("Possible double entry - check against the "
                           "receipt book")
        sales.insert(len(sales) - 17, twin)

    # ---- an online sale with no reference to reconcile -------------
    for row in reversed(sales):
        if row["method"] == "Online" and row["received"] > 0:
            row["txn_id"] = ""
            row["remarks"] = "Reference to be collected from parent"
            break

    # ---- a long overdue balance, older than the chase window -------
    if len(sales) > 120:
        stale = sales[12]
        stale["received"] = 0.0
        stale["remarks"] = ("Chased twice in writing, no response "
                            "yet")

    # ---- a clear overpayment that must show as a credit ------------
    if len(sales) > 60:
        over = sales[-34]
        over["received"] = round(
            _price_of(over["size"]) * over["quantity"] + 500, 2)
        over["remarks"] = ("Parent paid 500 extra - credit to be "
                           "refunded")

    # ---- the adjustments: every one of them carries a reason -------
    sale_count = world["_sale_count"]
    if sale_count > 30:
        payments.extend([
            {
                "date": _day(cfg, -24),
                "sale": _sale(max(4, sale_count // 3)),
                "entry_type": "Concession",
                "amount": 600,
                "method": "Cash",
                "txn_id": "",
                "online_channel": "",
                "received_by": "Head clerk",
                "reason": "Hardship concession",
                "remarks": ("Approved by the principal - family in "
                            "difficulty this term"),
            },
            {
                "date": _day(cfg, -17),
                "sale": _sale(max(6, sale_count // 2)),
                "entry_type": "Correction",
                "amount": 200,
                "method": "Cash",
                "txn_id": "",
                "online_channel": "",
                "received_by": "Accounts office",
                "reason": "Wrong amount entered",
                "remarks": ("1,300 was entered on the day, 1,500 was "
                            "actually taken"),
            },
            {
                "date": _day(cfg, -11),
                "sale": _sale(max(8, sale_count // 4)),
                "entry_type": "Refund",
                "amount": 500,
                "method": "Cash",
                "txn_id": "",
                "online_channel": "",
                "received_by": "Bursar",
                "reason": "Returned uniform",
                "remarks": "Wrong size issued, set returned unworn",
            },
            {
                "date": _day(cfg, -6),
                "sale": _sale(max(10, sale_count // 5)),
                "entry_type": "Discount",
                "amount": 300,
                "method": "Cash",
                "txn_id": "",
                "online_channel": "",
                "received_by": "Head clerk",
                "reason": "Sibling discount",
                "remarks": "Third child in the school",
            },
        ])

    # ---- an unverified deposit that is older than a week -----------
    if len(deposits) > 3:
        deposits[-3]["verified"] = "No"
        deposits[-3]["remarks"] = ("Slip mislaid - ask the bank for a "
                                   "duplicate")
        # and one that sat too long before it was banked
        late = deposits[len(deposits) // 2]
        if (late["date"] - late["covers_from"]).days > 4:
            late["covers_to"] = (late["covers_from"]
                                 + _dt.timedelta(days=2))
        late["remarks"] = ("Banked late - counter was closed for the "
                           "Eid holidays")

    # ---- an online deposit, to show the column is not dead ---------
    deposits.append({
        "date": _day(cfg, -9),
        "reference": "TFR-884102",
        "deposit_type": "Online",
        "cash_amount": 0,
        "online_amount": 18500,
        "account": "School main account",
        "account_no": "****4417",
        "deposited_by": "Accounts office",
        "received_by": "Bank transfer confirmation",
        "verified": "Yes",
        "covers_from": _day(cfg, -16),
        "covers_to": _day(cfg, -10),
        "remarks": ("Moved from the fee collection account to the "
                    "main account"),
    })

    # ---- the deliveries ------------------------------------------
    world["receipts"] = _receipts(cfg, sales, rng)
    return world


def _receipts(cfg: Config, sales: Rows, rng: _random.Random) -> Rows:
    """Deliveries sized so the stock story comes out right.

    Opening stock is on the Inventory tab. What goes here is enough
    purchasing to keep most sizes healthy, two sizes down to single
    figures, and one size out of stock with a delivery on order -
    because a stock tab where nothing is ever short teaches nobody
    what the warning colours are for.
    """
    sold: Dict[int, int] = {}
    for row in sales:
        sold[row["size"]] = sold.get(row["size"], 0) + row["quantity"]

    rows: Rows = []
    low_sizes = {38, 40}
    out_size = 42

    for size, _price, cost, opening in SIZE_TABLE:
        need = sold.get(size, 0)
        if size == out_size:
            target = max(0, need - opening)         # ends up at zero
        elif size in low_sizes:
            target = max(0, need - opening + 6)     # single figures
        else:
            target = max(0, need - opening + rng.randint(25, 55))
        if target <= 0:
            continue

        # split the top-up across two or three deliveries
        parts = 2 if target < 60 else 3
        chunk = target // parts
        for index in range(parts):
            qty = chunk if index < parts - 1 else target - chunk * (parts - 1)
            if qty <= 0:
                continue
            days_ago = HISTORY_DAYS - 7 - index * rng.randint(30, 55)
            rows.append({
                "date": _day(cfg, -max(3, days_ago)),
                "move_type": "Purchase",
                "size": size,
                "supplier": rng.choice(
                    ["Al-Noor Textiles", "City Sports Wear",
                     "Ravi Uniform House"]),
                "po_ref": f"PO-{size}{index + 1}-{rng.randint(100, 999)}",
                "ordered_qty": qty,
                "in_qty": qty,
                "out_qty": 0,
                "unit_cost": cost,
                "received_by": "Store keeper",
                "reason": "",
                "remarks": "",
            })

    rows.sort(key=lambda r: r["date"])

    # ---- a short delivery that still needs chasing -----------------
    if rows:
        short = rows[-2] if len(rows) > 1 else rows[-1]
        short["ordered_qty"] = short["in_qty"] + 8
        short["remarks"] = ("Eight short against the order - supplier "
                            "says they follow next week")

    # ---- size 42 runs down to exactly zero -----------------------
    # The worked example needs the out-of-stock size empty while its
    # order is still outstanding. Whatever the sales did not take is
    # written off as damaged, so no sale has to change.
    opening_out = next(o for s, _p, _c, o in SIZE_TABLE if s == out_size)
    leftover = opening_out - sold.get(out_size, 0)
    if leftover > 0:
        last_sale = max((r["date"] for r in sales if r["size"] == out_size),
                        default=None)
        rows.append({
            "date": last_sale or _day(cfg, -3),
            "move_type": "Damaged - written off",
            "size": out_size,
            "supplier": "",
            "po_ref": "",
            "ordered_qty": 0,
            "in_qty": 0,
            "out_qty": leftover,
            "unit_cost": 0,
            "received_by": "Store keeper",
            "reason": "Damaged in storage",
            "remarks": (f"{leftover} sets found torn in the store room "
                        "at the stock count"),
        })

    # ---- damaged stock, and a counted correction -------------------
    rows.append({
        "date": _day(cfg, -34),
        "move_type": "Damaged - written off",
        "size": 32,
        "supplier": "Al-Noor Textiles",
        "po_ref": "",
        "ordered_qty": 0,
        "in_qty": 0,
        "out_qty": 3,
        "unit_cost": 0,
        "received_by": "Store keeper",
        "reason": "Damaged in storage",
        "remarks": ("Three sets water damaged in the store room "
                    "during the monsoon"),
    })
    rows.append({
        "date": _day(cfg, -15),
        "move_type": "Stock correction",
        "size": 30,
        "supplier": "School stitching unit",
        "po_ref": "",
        "ordered_qty": 0,
        "in_qty": 4,
        "out_qty": 0,
        "unit_cost": 0,
        "received_by": "Head clerk",
        "reason": "Duplicate entry removed",
        "remarks": ("Physical count found four more than the sheet - "
                    "an earlier delivery had been entered once "
                    "instead of twice"),
    })
    rows.append({
        "date": _day(cfg, -5),
        "move_type": "Free issue",
        "size": 28,
        "supplier": "School stitching unit",
        "po_ref": "",
        "ordered_qty": 0,
        "in_qty": 0,
        "out_qty": 2,
        "unit_cost": 0,
        "received_by": "Head clerk",
        "reason": "Hardship concession",
        "remarks": ("Two sets issued free to a family on the "
                    "principal's authority"),
    })

    # ---- a delivery on order for the size that ran out -------------
    rows.append({
        "date": _day(cfg, -4),
        "move_type": "Purchase",
        "size": out_size,
        "supplier": "City Sports Wear",
        "po_ref": f"PO-{out_size}R-401",
        "ordered_qty": 40,
        "in_qty": 0,
        "out_qty": 0,
        "unit_cost": 1510,
        "received_by": "Store keeper",
        "reason": "",
        "remarks": "Ordered - due in at the end of the month",
    })
    return rows


# ---------------------------------------------------------------------------
# the registers
# ---------------------------------------------------------------------------

def _from_world(key: str) -> Callable[[Config], Rows]:
    def builder(cfg: Config) -> Rows:
        return _get_world(cfg)[key]
    return builder


def _prices(cfg: Config) -> Rows:
    return [
        {
            "size": size,
            "fits": SIZE_FITS.get(size, ""),
            "sale_price": price,
            "cost_price": cost,
            "status": ("In stock" if size != 42 else "Low stock"),
            "supplier": ("Al-Noor Textiles" if size <= 32
                         else "City Sports Wear"),
            "notes": "",
        }
        for size, price, cost, _stock in SIZE_TABLE
    ]


def _inventory(cfg: Config) -> Rows:
    return [{"opening": stock} for _size, _p, _c, stock in SIZE_TABLE]


_BUILDERS: Dict[str, Callable[[Config], Rows]] = {
    "prices": _prices,
    "inventory": _inventory,
    "sales": _from_world("sales"),
    "payments": _from_world("payments"),
    "deposits": _from_world("deposits"),
    "receipts": _from_world("receipts"),
}


def get(module: str, cfg: Config) -> Rows:
    """Sample rows for a register module, or an empty list.

    Keyed by the *module* name (``sales``), not the sheet name,
    because a mismatch here produces an empty register and no error
    at all.
    """
    builder = _BUILDERS.get(module)
    if builder is None:
        return []
    return builder(cfg)
