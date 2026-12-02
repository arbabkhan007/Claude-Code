#!/usr/bin/env python3
"""Check the worked example before it is ever written to a workbook.

Four things go wrong with sample data, and all four are silent:

1. a key that is not an input column on that register - the value is
   dropped and the formula it landed on goes with it;
2. a value that is not a member of the drop-down list the column
   validates against - Excel accepts it, then refuses to let the user
   re-pick it;
3. more sample rows than the register has room for;
4. a Sale ID pointing at a sale that does not exist, or a
   narrative that does not add up - stock sold that was never
   bought, a payment dated before the sale it pays for, cash
   banked that was never collected.

    python3 tools/check_uniform_sample.py
"""

from __future__ import annotations

import datetime as _dt
import os
import re
import sys
from typing import Any, Dict, List, Tuple

sys.path.insert(0, os.path.dirname(os.path.dirname(
    os.path.abspath(__file__))))

from uniform_spreadsheet import build as B           # noqa: E402
from uniform_spreadsheet import config as C          # noqa: E402
from uniform_spreadsheet import sample_data as S     # noqa: E402

Problem = Tuple[str, str]

#: a drop-down whose source is one of these names is checked against
#: the matching list in config.py
LIST_SOURCES: Dict[str, List[str]] = {
    "ClassList": C.CLASSES,
    "SectionList": C.SECTIONS,
    "MethodList": C.PAYMENT_METHODS,
    "OnlineChannelList": C.ONLINE_CHANNELS,
    "StatusList": C.PAYMENT_STATUSES,
    "EntryTypeList": C.ENTRY_TYPES,
    "DepositTypeList": C.DEPOSIT_TYPES,
    "AccountList": C.BANK_ACCOUNTS,
    "StaffList": C.STAFF,
    "SupplierList": C.SUPPLIERS,
    "MoveTypeList": C.STOCK_MOVE_TYPES,
    "StockStatusList": C.STOCK_STATUSES,
    "ChannelList": C.SALE_CHANNELS,
    "ReasonList": C.ADJUSTMENT_REASONS,
    "YesNoList": C.YES_NO,
    "WeekdayList": C.WEEKDAYS,
    "MonthNameList": C.MONTH_NAMES,
    "SizeList": list(C.SIZES),
    "CurrencyList": [code for _sign, code in C.CURRENCIES],
}

#: Sale ID columns, checked against the register they point at
FOREIGN_KEYS: List[Tuple[str, str, str, str, int]] = [
    ("payments", "sale", "sales", "SAL-", 4),
]

def _module_name(module) -> str:
    return module.__name__.rsplit(".", 1)[1]


def check_rows(cfg) -> Tuple[List[Problem], Dict[str, Any],
                              Dict[str, Any]]:
    """Keys, drop-down membership and capacity, register by register."""
    problems: List[Problem] = []
    rows_by_module: Dict[str, Any] = {}
    specs: Dict[str, Any] = {}

    for module in B.REGISTER_MODULES:
        short = _module_name(module)
        spec = module.spec(cfg)
        specs[short] = spec
        rows = S.get(short, cfg)
        rows_by_module[short] = rows
        if not rows:
            problems.append((short, "no sample rows at all"))
            continue
        if len(rows) > spec.rows:
            problems.append((
                short,
                f"{len(rows)} sample rows but the register only has "
                f"room for {spec.rows} - the tail is dropped "
                f"silently"))

        inputs = {col.key: col for col in spec.columns
                  if not col.formula}
        formulas = {col.key for col in spec.columns if col.formula}
        for number, row in enumerate(rows, start=1):
            for key, value in row.items():
                if key in formulas:
                    problems.append((
                        short,
                        f"row {number}: '{key}' is a formula column"))
                    continue
                col = inputs.get(key)
                if col is None:
                    problems.append((
                        short, f"row {number}: '{key}' is not a "
                               f"column on this register"))
                    continue
                if value in (None, ""):
                    continue
                if col.style == "date" and not isinstance(
                        value, _dt.date):
                    problems.append((
                        short, f"row {number}: '{key}' should be a "
                               f"date, got {value!r}"))
                if col.style == "time" and not isinstance(
                        value, _dt.time):
                    problems.append((
                        short, f"row {number}: '{key}' should be a "
                               f"time, got {value!r}"))
                if col.style in ("money", "number", "number1", "int",
                                 "percent", "percent0", "rating") \
                        and isinstance(value, str):
                    problems.append((
                        short, f"row {number}: '{key}' should be a "
                               f"number, got {value!r}"))
                validate = col.validate or {}
                source = validate.get("source")
                if isinstance(source, list):
                    if value not in source:
                        problems.append((
                            short, f"row {number}: '{key}' = "
                                   f"{value!r} is not in {source}"))
                elif isinstance(source, str):
                    name = source.lstrip("=")
                    allowed = LIST_SOURCES.get(name)
                    if allowed is not None and value not in allowed:
                        problems.append((
                            short, f"row {number}: '{key}' = "
                                   f"{value!r} is not in {name}"))
    return problems, rows_by_module, specs


def check_joins(cfg, rows_by_module, specs) -> List[Problem]:
    """Every Sale ID must point at a sale that will actually exist."""
    problems: List[Problem] = []
    counts = {name: len(rows) for name, rows in rows_by_module.items()}

    for module, key, target, prefix, digits in FOREIGN_KEYS:
        limit = counts.get(target, 0)
        for number, row in enumerate(rows_by_module.get(module, []),
                                     start=1):
            value = row.get(key)
            if not value:
                problems.append((
                    module, f"row {number}: no Sale ID - this money "
                            f"is attached to nothing"))
                continue
            match = re.fullmatch(prefix + r"(\d{%d})" % digits,
                                 str(value))
            if match is None:
                problems.append((
                    module, f"row {number}: '{key}' = {value!r} is "
                            f"not a {prefix}... ID"))
                continue
            if not 1 <= int(match.group(1)) <= limit:
                problems.append((
                    module, f"row {number}: '{key}' = {value!r} "
                            f"points past the end of {target} "
                            f"({limit} rows)"))

    # every size used anywhere must be on the Price List
    sizes = {row["size"] for row in rows_by_module.get("prices", [])}
    for module in ("sales", "receipts"):
        for number, row in enumerate(rows_by_module.get(module, []),
                                     start=1):
            size = row.get("size")
            if size is not None and size not in sizes:
                problems.append((
                    module, f"row {number}: size {size!r} is not on "
                            f"the Price List"))

    # the Inventory tab takes its sizes from the Price List, so it
    # must have exactly as many rows
    inventory = rows_by_module.get("inventory", [])
    if inventory and len(inventory) != len(sizes):
        problems.append((
            "inventory",
            f"{len(inventory)} opening-stock rows against "
            f"{len(sizes)} sizes on the Price List - the two tabs "
            f"would line up wrongly"))
    return problems


def check_narrative(cfg, rows_by_module) -> List[Problem]:
    """Recompute the story in plain Python and see if it holds."""
    problems: List[Problem] = []
    sales = rows_by_module.get("sales", [])
    payments = rows_by_module.get("payments", [])
    deposits = rows_by_module.get("deposits", [])
    receipts = rows_by_module.get("receipts", [])
    prices = {row["size"]: row["sale_price"]
              for row in rows_by_module.get("prices", [])}
    opening = [row.get("opening", 0)
               for row in rows_by_module.get("inventory", [])]
    sizes = [row["size"] for row in rows_by_module.get("prices", [])]

    # ---- what each sale is worth, and what it has been paid -------
    value: Dict[str, float] = {}
    paid: Dict[str, float] = {}
    sale_date: Dict[str, Any] = {}
    for number, row in enumerate(sales, start=1):
        sale_id = f"SAL-{number:04d}"
        size = row.get("size")
        qty = row.get("quantity") or 1
        if size not in prices:
            continue
        value[sale_id] = round(prices[size] * qty, 2)
        paid[sale_id] = round(row.get("received") or 0, 2)
        sale_date[sale_id] = row.get("date")
        if (row.get("received") or 0) < 0:
            problems.append((
                "sales", f"row {number}: a negative amount received"))
        if row.get("method") == "Online" and not row.get(
                "online_channel") and (row.get("received") or 0) > 0:
            pass        # deliberate: one row like this is in the mess

    credit = {"Payment": 1, "Correction": 1}
    for number, row in enumerate(payments, start=1):
        sale_id = row.get("sale")
        amount = round(row.get("amount") or 0, 2)
        if amount < 0:
            problems.append((
                "payments",
                f"row {number}: amount is negative - the entry type "
                f"carries the sign, not the number"))
        sign = credit.get(row.get("entry_type"), -1)
        if sale_id in paid:
            paid[sale_id] = round(paid[sale_id] + amount * sign, 2)
        if sale_id in sale_date and row.get("date") and sale_date[
                sale_id] and row["date"] < sale_date[sale_id]:
            problems.append((
                "payments",
                f"row {number}: dated {row['date']}, before its sale "
                f"on {sale_date[sale_id]}"))
        if row.get("entry_type") != "Payment" and not row.get(
                "reason"):
            problems.append((
                "payments",
                f"row {number}: a {row.get('entry_type')!r} with no "
                f"reason against it"))

    # ---- the balance story has to contain all four states ---------
    states = {"Unpaid": 0, "Partly paid": 0, "Fully paid": 0,
              "Overpaid": 0}
    for sale_id, due in value.items():
        got = paid.get(sale_id, 0)
        if got <= 0:
            states["Unpaid"] += 1
        elif got > due + cfg.overpay_tolerance:
            states["Overpaid"] += 1
        elif got >= due - cfg.rounding_tolerance:
            states["Fully paid"] += 1
        else:
            states["Partly paid"] += 1
    for state, count in states.items():
        if count == 0:
            problems.append((
                "sales",
                f"no sale ends up {state!r} - the worked example "
                f"should exercise every status and every colour"))

    # ---- cash collected has to cover cash banked ------------------
    cash_in = sum(row.get("received") or 0 for row in sales
                  if row.get("method") == "Cash")
    cash_in += sum(row.get("amount") or 0 for row in payments
                   if row.get("method") == "Cash"
                   and row.get("entry_type") in ("Payment",
                                                 "Correction"))
    cash_out = sum(row.get("cash_amount") or 0 for row in deposits)
    if cash_out > cash_in + 0.5:
        problems.append((
            "deposits",
            f"{cash_out:,.0f} banked in cash but only "
            f"{cash_in:,.0f} was ever collected in cash"))

    # ---- stock: time-ordered, nothing sold before it arrived ------
    sold: Dict[int, int] = {}
    for row in sales:
        size = row.get("size")
        sold[size] = sold.get(size, 0) + (row.get("quantity") or 1)
    received: Dict[int, int] = {}
    removed: Dict[int, int] = {}
    for row in receipts:
        size = row.get("size")
        received[size] = received.get(size, 0) + (row.get("in_qty") or 0)
        removed[size] = removed.get(size, 0) + (row.get("out_qty") or 0)

    out_of_stock = low = 0
    for index, size in enumerate(sizes):
        start = opening[index] if index < len(opening) else 0
        remaining = (start + received.get(size, 0)
                     - removed.get(size, 0) - sold.get(size, 0))
        if remaining < 0:
            problems.append((
                "inventory",
                f"size {size}: {sold.get(size, 0)} sold against "
                f"{start + received.get(size, 0)} ever available - "
                f"remaining would be {remaining}"))
        if remaining <= 0:
            out_of_stock += 1
        elif remaining <= cfg.low_stock_level:
            low += 1
    if out_of_stock == 0:
        problems.append((
            "inventory",
            "no size runs out - the worked example should show what "
            "an out-of-stock warning looks like"))
    if low == 0:
        problems.append((
            "inventory",
            "no size reaches the low stock level - the amber warning "
            "is never exercised"))

    # ---- the mess has to be present -------------------------------
    if not any(row.get("entry_type") == "Concession"
               for row in payments):
        problems.append((
            "payments", "no concession in the worked example"))
    if not any(row.get("entry_type") == "Correction"
               for row in payments):
        problems.append((
            "payments", "no correction in the worked example"))
    if not any(row.get("entry_type") == "Refund" for row in payments):
        problems.append(("payments", "no refund in the worked "
                                     "example"))
    if not any(row.get("move_type") == "Stock correction"
               for row in receipts):
        problems.append((
            "receipts", "no stock correction in the worked example"))
    if not any((row.get("ordered_qty") or 0) > (row.get("in_qty") or 0)
               for row in receipts):
        problems.append((
            "receipts", "no short delivery in the worked example"))
    if not any(row.get("verified") == "No" for row in deposits):
        problems.append((
            "deposits", "every deposit is verified - the warning is "
                        "never exercised"))
    if not any((row.get("online_amount") or 0) > 0
               for row in deposits):
        problems.append((
            "deposits", "no online deposit in the worked example"))

    # ---- duplicates, deliberately -------------------------------
    seen = set()
    duplicates = 0
    for row in sales:
        key = (row.get("student"), row.get("class"),
               row.get("section"), row.get("size"), row.get("date"))
        if key in seen:
            duplicates += 1
        seen.add(key)
    if duplicates == 0:
        problems.append((
            "sales", "no duplicate sale - the duplicate warning is "
                     "never exercised"))

    # ---- somebody has to be overdue ------------------------------
    chased = 0
    for sale_id, due in value.items():
        if paid.get(sale_id, 0) < due - cfg.rounding_tolerance:
            when = sale_date.get(sale_id)
            if when and (cfg.today - when).days >= cfg.chase_pending_days:
                chased += 1
    if chased == 0:
        problems.append((
            "sales", "nothing is past the chase window - the "
                     "reminder list would be empty"))
    return problems


def main() -> int:
    cfg = C.Config()
    problems, rows, specs = check_rows(cfg)
    if rows:
        problems += check_joins(cfg, rows, specs)
        problems += check_narrative(cfg, rows)

    print(f"Sample data: {sum(len(r) for r in rows.values())} rows "
          f"across {len(rows)} registers")
    for name in sorted(rows):
        print(f"  {name:12s} {len(rows[name]):5d}")
    if not problems:
        print("\nNo problems found.")
        return 0
    print(f"\n{len(problems)} problem(s):")
    for where, what in problems[:80]:
        print(f"  [{where}] {what}")
    if len(problems) > 80:
        print(f"  ... and {len(problems) - 80} more")
    return 1


if __name__ == "__main__":
    sys.exit(main())
