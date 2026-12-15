"""Workbook level defined names pointing at the register sheets.

The fixed drop-downs - classes, sections, payment methods, suppliers -
define their own names over on `Settings & Lists`. The names here are
the ones that have to follow live data: the sales you have actually
made and the sizes you actually sell. Each is an ``OFFSET`` range that
grows and shrinks with the filled rows, so a sale entered this morning
is in the payment drop-down this afternoon.

Two of them carry the whole product. ``SaleIDList`` is what a later
payment points at, which is how a part payment in January and the
balance in March end up on the same sale instead of overwriting each
other. ``SizeList`` is what a sale points at, which is how a price
typed once on the Price List reaches every tab.

The rest are there so you can write your own formulas against this
workbook without hunting for column letters. ``SUM(SaleBalance)``
works from any sheet, and goes on working after you insert a column.
"""

from __future__ import annotations

from typing import Dict, Tuple

from .layout import Registry, dynamic_name

#: defined name -> (sheet, column key)
CROSS_SHEET_NAMES: Dict[str, Tuple[str, str]] = {
    # ---- the join keys: the two drop-downs the product rests on ----
    "SaleIDList":   ("Sales Entry", "id"),
    "SizeList":     ("Price List", "size"),

    # ---- Sales Entry ------------------------------------------------
    "SaleId":            ("Sales Entry", "id"),
    "SaleSrNo":          ("Sales Entry", "sr_no"),
    "SaleDate":          ("Sales Entry", "date"),
    "SaleStudent":       ("Sales Entry", "student"),
    "SaleClass":         ("Sales Entry", "class"),
    "SaleSection":       ("Sales Entry", "section"),
    "SaleSize":          ("Sales Entry", "size"),
    "SaleQty":           ("Sales Entry", "sets"),
    "SaleQtyTyped":      ("Sales Entry", "quantity"),
    "SaleChannel":       ("Sales Entry", "channel"),
    "SaleUnitPrice":     ("Sales Entry", "unit_price"),
    "SaleValue":         ("Sales Entry", "sale_value"),
    "SaleCost":          ("Sales Entry", "cost_value"),
    "SaleReceived":      ("Sales Entry", "received"),
    "SaleMethod":        ("Sales Entry", "method"),
    "SaleTxnId":         ("Sales Entry", "txn_id"),
    "SaleOnlineVia":     ("Sales Entry", "online_channel"),
    "SalePaidLater":     ("Sales Entry", "paid_later"),
    "SalePaidTotal":     ("Sales Entry", "paid_total"),
    "SaleBalance":       ("Sales Entry", "balance"),
    "SaleStatus":        ("Sales Entry", "status"),
    "SaleRemarks":       ("Sales Entry", "remarks"),
    "SaleCashAtTill":    ("Sales Entry", "cash_received"),
    "SaleOnlineAtTill":  ("Sales Entry", "online_received"),
    "SaleCashTotal":     ("Sales Entry", "cash_total"),
    "SaleOnlineTotal":   ("Sales Entry", "online_total"),
    "SaleIsPaid":        ("Sales Entry", "is_paid"),
    "SaleIsPending":     ("Sales Entry", "is_pending"),
    "SaleIsOver":        ("Sales Entry", "is_over"),
    "SaleOwed":          ("Sales Entry", "owed"),
    "SaleCredit":        ("Sales Entry", "credit"),
    "SaleDaysOpen":      ("Sales Entry", "days_open"),
    "SaleChase":         ("Sales Entry", "chase"),
    "SaleDateNum":       ("Sales Entry", "date_num"),
    "SaleMonth":         ("Sales Entry", "month"),
    "SaleWeekday":       ("Sales Entry", "weekday"),
    "SaleWeekStart":     ("Sales Entry", "week_start"),
    "SaleClassKey":      ("Sales Entry", "class_key"),
    "SaleStudentKey":    ("Sales Entry", "student_key"),
    "SaleStudentOwed":   ("Sales Entry", "student_owed"),
    "SaleDupSale":       ("Sales Entry", "dup_sale"),
    "SaleDupTxn":        ("Sales Entry", "dup_txn"),
    "SaleDayRank":       ("Sales Entry", "day_rank"),
    "SaleDaysRank":      ("Sales Entry", "days_rank"),
    "SaleOwedRank":      ("Sales Entry", "owed_rank"),
    "SaleCreditRank":    ("Sales Entry", "credit_rank"),
    "SaleFilterMatch":   ("Sales Entry", "filter_match"),
    "SaleFilterRank":    ("Sales Entry", "filter_rank"),
    "SaleReceiptMatch":  ("Sales Entry", "receipt_match"),
    "SaleStatementRow":  ("Sales Entry", "statement_match"),
    "SaleAlert":         ("Sales Entry", "alert"),

    # ---- Payment History ---------------------------------------------
    "PayId":            ("Payment History", "id"),
    "PayDate":          ("Payment History", "date"),
    "PaySale":          ("Payment History", "sale"),
    "PayStudent":       ("Payment History", "student_name"),
    "PayClass":         ("Payment History", "class_name"),
    "PayType":          ("Payment History", "entry_type"),
    "PayAmount":        ("Payment History", "amount"),
    "PayMethod":        ("Payment History", "method"),
    "PayTxnId":         ("Payment History", "txn_id"),
    "PayOnlineVia":     ("Payment History", "online_channel"),
    "PayReceivedBy":    ("Payment History", "received_by"),
    "PayReason":        ("Payment History", "reason"),
    "PayRemarks":       ("Payment History", "remarks"),
    "PaySigned":        ("Payment History", "signed"),
    "PayIsMoney":       ("Payment History", "is_money"),
    "PayCash":          ("Payment History", "cash_amount"),
    "PayOnline":        ("Payment History", "online_amount"),
    "PayCollected":     ("Payment History", "collected"),
    "PayBalanceAfter":  ("Payment History", "balance_after"),
    "PaySaleStatus":    ("Payment History", "sale_status"),
    "PaySaleSeq":       ("Payment History", "sale_seq"),
    "PaySaleKey":       ("Payment History", "sale_key"),
    "PayDateNum":       ("Payment History", "date_num"),
    "PayMonth":         ("Payment History", "month"),
    "PayDayRank":       ("Payment History", "day_rank"),
    "PayIsAdjust":      ("Payment History", "is_adjust"),
    "PayAdjustRank":    ("Payment History", "adjust_rank"),
    "PayStatementRow":  ("Payment History", "statement_match"),
    "PayAlert":         ("Payment History", "alert"),

    # ---- Price List ----------------------------------------------------
    "PriceSize":        ("Price List", "size"),
    "PriceFits":        ("Price List", "fits"),
    "PriceSale":        ("Price List", "sale_price"),
    "PriceCost":        ("Price List", "cost_price"),
    "PriceStatus":      ("Price List", "status"),
    "PriceSupplier":    ("Price List", "supplier"),
    "PriceMargin":      ("Price List", "margin_value"),
    "PriceMarginPct":   ("Price List", "margin_pct"),
    "PriceSoldQty":     ("Price List", "sold_qty"),
    "PriceRevenue":     ("Price List", "revenue"),
    "PriceMarginTotal": ("Price List", "margin_total"),
    "PriceSharePct":    ("Price List", "share_pct"),
    "PriceSoldRank":    ("Price List", "sold_qty_rank"),
    "PriceInStock":     ("Price List", "in_stock"),
    "PriceIsActive":    ("Price List", "is_active"),
    "PriceAlert":       ("Price List", "alert"),

    # ---- Deposit Register ------------------------------------------------
    "DepId":           ("Deposit Register", "id"),
    "DepDate":         ("Deposit Register", "date"),
    "DepReference":    ("Deposit Register", "reference"),
    "DepType":         ("Deposit Register", "deposit_type"),
    "DepCash":         ("Deposit Register", "cash_amount"),
    "DepOnline":       ("Deposit Register", "online_amount"),
    "DepTotal":        ("Deposit Register", "total"),
    "DepAccount":      ("Deposit Register", "account"),
    "DepBy":           ("Deposit Register", "deposited_by"),
    "DepReceivedBy":   ("Deposit Register", "received_by"),
    "DepVerified":     ("Deposit Register", "verified"),
    "DepIsVerified":   ("Deposit Register", "is_verified"),
    "DepDaysLate":     ("Deposit Register", "days_late"),
    "DepStatus":       ("Deposit Register", "status"),
    "DepDateNum":      ("Deposit Register", "date_num"),
    "DepMonth":        ("Deposit Register", "month"),
    "DepDayRank":      ("Deposit Register", "day_rank"),
    "DepRecentRank":   ("Deposit Register", "recent_rank"),
    "DepAlert":        ("Deposit Register", "alert"),

    # ---- Inventory ---------------------------------------------------------
    "StockSize":        ("Inventory", "size"),
    "StockOpening":     ("Inventory", "opening"),
    "StockReceived":    ("Inventory", "received"),
    "StockWrittenOff":  ("Inventory", "written_off"),
    "StockSold":        ("Inventory", "sold"),
    "StockRemaining":   ("Inventory", "remaining"),
    "StockStatus":      ("Inventory", "status"),
    "StockCost":        ("Inventory", "cost_price"),
    "StockValue":       ("Inventory", "stock_value"),
    "StockWeeksCover":  ("Inventory", "weeks_cover"),
    "StockReorderQty":  ("Inventory", "reorder_qty"),
    "StockOnOrder":     ("Inventory", "on_order"),
    "StockIsLow":       ("Inventory", "is_low"),
    "StockIsOut":       ("Inventory", "is_out"),
    "StockAlert":       ("Inventory", "alert"),

    # ---- Stock Receipts -------------------------------------------------------
    "RecId":        ("Stock Receipts", "id"),
    "RecDate":      ("Stock Receipts", "date"),
    "RecMoveType":  ("Stock Receipts", "move_type"),
    "RecSize":      ("Stock Receipts", "size"),
    "RecSupplier":  ("Stock Receipts", "supplier"),
    "RecPoRef":     ("Stock Receipts", "po_ref"),
    "RecOrdered":   ("Stock Receipts", "ordered_qty"),
    "RecIn":        ("Stock Receipts", "in_qty"),
    "RecOut":       ("Stock Receipts", "out_qty"),
    "RecUnitCost":  ("Stock Receipts", "unit_cost"),
    "RecLineCost":  ("Stock Receipts", "line_cost"),
    "RecShort":     ("Stock Receipts", "short_qty"),
    "RecIsOpen":    ("Stock Receipts", "is_open"),
    "RecReason":    ("Stock Receipts", "reason"),
    "RecDateNum":   ("Stock Receipts", "date_num"),
    "RecMonth":     ("Stock Receipts", "month"),
    "RecReceivedBy": ("Stock Receipts", "received_by"),
    "RecIsAdjust":  ("Stock Receipts", "is_adjust"),
    "RecAdjustRank": ("Stock Receipts", "adjust_rank"),
    "RecAlert":     ("Stock Receipts", "alert"),
}


def define_cross_sheet_names(book, reg: Registry) -> None:
    """Create the live lookup names. Call after every register is built.

    Fails loudly rather than quietly: a name pointing at a column that
    has been renamed would leave a drop-down silently empty, and an
    empty drop-down is how people start typing Sale IDs by hand.
    """
    missing = []
    for name, (sheet, key) in CROSS_SHEET_NAMES.items():
        if sheet not in reg:
            missing.append(f"{name}: no sheet {sheet!r}")
            continue
        spec = reg[sheet]
        if not any(c.key == key for c in spec.columns):
            missing.append(f"{name}: {sheet!r} has no column {key!r}")
            continue
        book.define_name(
            name,
            dynamic_name(sheet, spec.letter(key), spec.first_data_row,
                         spec.last_data_row,
                         anchor=spec.columns[0] and spec.letter(
                             spec.columns[0].key)))
    if missing:
        raise KeyError("defined names point at nothing: "
                       + "; ".join(missing))
