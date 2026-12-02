"""Workbook builder: puts the seventeen tabs together in order.

Typical use::

    from uniform_spreadsheet import build_workbook
    build_workbook("School Uniform Sales Manager.xlsx")
"""

from __future__ import annotations

import datetime as _dt
import inspect
import os
from typing import Callable, Dict, List, Optional

from xlsxwriter.workbook import Workbook

from .config import VERSION, Config
from .formats import FormatBook
from .layout import Registry, SheetSpec
from .names import define_cross_sheet_names
from .sheets import (audit, daily, dashboard, deposits, getting_started,
                     inventory, payments, pending, prices, receipt,
                     receipts, reconcile, reports, sales, settings,
                     statement, students)
from .writer import SheetWriter

#: register modules, in the order their specs are registered
REGISTER_MODULES = [
    prices, sales, payments, deposits, receipts, inventory,
]

#: tab order of the finished workbook
SHEET_ORDER: List[str] = [
    "Dashboard",
    "Getting Started",
    "Settings & Lists",
    "Sales Entry",
    "Payment History",
    "Price List",
    "Daily Summary",
    "Print Receipt",
    "Student Search",
    "Student Statement",
    "Pending Payments",
    "Deposit Register",
    "Cash Reconciliation",
    "Inventory",
    "Stock Receipts",
    "Sales Reports",
    "Audit Trail",
]

#: page builders by sheet name
PAGE_BUILDERS: Dict[str, Callable] = {
    "Dashboard": dashboard.build,
    "Getting Started": getting_started.build,
    "Settings & Lists": settings.build,
    "Daily Summary": daily.build,
    "Print Receipt": receipt.build,
    "Student Search": students.build,
    "Student Statement": statement.build,
    "Pending Payments": pending.build,
    "Cash Reconciliation": reconcile.build,
    "Sales Reports": reports.build,
    "Audit Trail": audit.build,
}

#: register modules by sheet name
REGISTER_BY_NAME = {module.NAME: module for module in REGISTER_MODULES}


# ---------------------------------------------------------------------------

def build_register(book, fmts: FormatBook, cfg: Config, reg: Registry,
                   module) -> SheetWriter:
    """Create one register sheet from its :class:`SheetSpec`."""
    spec: SheetSpec = reg[module.NAME]
    sheet = SheetWriter(book, fmts, cfg, reg, spec.name,
                        tab_color=spec.tab_color)
    sheet.grid(spec)
    decorate = getattr(module, "decorate", None)
    if decorate is not None:
        wants_registry = len(inspect.signature(decorate).parameters) >= 4
        if wants_registry:
            decorate(sheet, fmts, cfg, reg)
        else:
            decorate(sheet, fmts, cfg)
    sheet.protect()
    return sheet


def build_workbook(path: str = "School Uniform Sales Manager.xlsx",
                   cfg: Optional[Config] = None) -> str:
    """Write the whole product to *path* and return the path."""
    cfg = cfg or Config()
    folder = os.path.dirname(os.path.abspath(path))
    if folder and not os.path.isdir(folder):
        os.makedirs(folder)

    book = Workbook(path)
    _set_properties(book, cfg)

    fmts = FormatBook(book, cfg)
    reg = Registry()

    # 1. Register every spec first so cross sheet formulas resolve no
    #    matter which tab happens to be written first.
    for module in REGISTER_MODULES:
        reg.add(module.spec(cfg))

    # 2. Write the tabs in their final order.
    sheets: Dict[str, SheetWriter] = {}
    for name in SHEET_ORDER:
        if name in REGISTER_BY_NAME:
            sheets[name] = build_register(book, fmts, cfg, reg,
                                          REGISTER_BY_NAME[name])
        elif name in PAGE_BUILDERS:
            sheets[name] = PAGE_BUILDERS[name](book, fmts, cfg, reg)
        else:                                   # pragma: no cover
            raise KeyError(f"No builder for sheet '{name}'")

    # 3. Live lookup names - the Sale ID list above all, because the
    #    Payment History drop-down is what keeps a part payment
    #    attached to the uniform it is paying for.
    define_cross_sheet_names(book, reg)

    # 4. Final touches: open on the dashboard.
    first = sheets[SHEET_ORDER[0]].ws
    first.activate()
    first.set_first_sheet()

    book.close()
    return path


def _set_properties(book, cfg: Config) -> None:
    book.set_properties({
        "title": cfg.product_name,
        "subject": "Student uniform sales, size-wise price list, "
                   "cash and online payment collection, part "
                   "payments, deposit reconciliation, stock control "
                   "and daily reporting for a school uniform "
                   "counter",
        "author": cfg.author,
        "manager": cfg.author,
        "company": cfg.author,
        "category": "School administration spreadsheet template",
        "keywords": ("school uniform sales spreadsheet, student "
                     "payment tracker, uniform stock management, "
                     "school fee collection sheet, cash and online "
                     "payment register, deposit reconciliation "
                     "template, pending payment reminder list, "
                     "uniform size price list, school accounts "
                     "spreadsheet, student payment statement"),
        "comments": (f"{cfg.product_name}. Created by {cfg.author}. "
                     f"Version {VERSION}. Formula cells are locked "
                     "and every sheet is protected with the "
                     f"password '{cfg.password}'. Sale IDs connect "
                     "the tabs: later payments are recorded on the "
                     "Payment History sheet against the original "
                     "sale rather than overwriting it. Deposits are "
                     "kept separate from student payments so the "
                     "same money is never counted twice as revenue. "
                     "Overpayments are shown as a negative balance "
                     "rather than hidden. Stock is calculated from "
                     "opening stock plus receipts minus sales. This "
                     "workbook does not connect to a bank, a "
                     "payment gateway or any school management "
                     "system, and it cannot send messages."),
        "status": "Final",
        "created": _dt.datetime(cfg.today.year, cfg.today.month,
                                cfg.today.day),
    })
