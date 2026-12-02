"""8. Stock Receipts - deliveries in, and anything that left unsold.

Every uniform that arrives in the store gets a row here, and the
Inventory tab adds them up. Returns to the supplier, damaged sets
and free issues go here too, with the quantity in the out column, so
that the stock figure can be reconciled line by line against a pile
of delivery notes.

This is also where a stock correction is recorded. There is no cell
on the Inventory tab where a count can be typed over the top, so
when the shelf and the sheet disagree the difference is entered here
with a reason - and six months later it is still possible to see
what happened and who decided it.
"""

from __future__ import annotations

from ..config import Config, Palette
from ..layout import Col, SheetSpec
from ..sample_data import get as sample
from ..writer import date_check
from .common import (alert_cf, alert_chain, amount, blank,
                     date_num_col, id_col, is_stock_in, is_stock_out,
                     money_cf, month_col, pick, size_col, status_cf,
                     zero)

NAME = "Stock Receipts"


def spec(cfg: Config) -> SheetSpec:
    return SheetSpec(
        name=NAME,
        title="Stock Receipts & Purchases",
        subtitle="Deliveries in, returns out, and the corrections "
                 "that keep the stock figure honest.",
        tab_color=Palette.accent,
        rows=cfg.row_count("receipts"),
        samples=sample("receipts", cfg),
        freeze_cols=3,
        help_text=(
            "A row per delivery: the date, the supplier, the size "
            "and how many arrived. The Inventory tab picks it up "
            "immediately. For a return or damaged stock, put the "
            "quantity in the 'Out' column instead."),
        extra_notes=[
            "Movement type decides the direction. Purchase, Opening "
            "stock and Stock correction add to the shelf; Return to "
            "supplier, Damaged and Free issue take away from it.",
            "Enter the quantity in the column that matches - In for "
            "arrivals, Out for anything leaving unsold. Typing a "
            "negative number in the In column will look right on "
            "this sheet and wrong on every report.",
            "Ordered and received are separate columns on purpose. "
            "A purchase order that has not arrived yet shows as 'on "
            "order' in the Inventory tab, which is what stops the "
            "same shortage being ordered twice.",
            "The cost on this sheet is what was actually paid for "
            "this delivery. The Price List cost is the standard "
            "cost used for valuation - when the two drift apart it "
            "is time to update the Price List.",
        ],
        columns=[
            Col("sr_no", "Sr. No.", 8, "int",
                formula='=IF({date}{r}="","",ROW()-4)'),
            id_col("date", "ReceiptPrefix",
                   digits=cfg.digits("receipt"),
                   header="Receipt ID", note="Generated."),
            Col("date", "Date", 12, "date",
                validate=date_check(),
                note="The day the stock arrived, or the day the "
                     "correction was agreed."),
            Col("move_type", "Movement", 18, "text",
                validate=pick("MoveTypeList",
                              "What kind of movement this is."),
                note="Decides whether the quantity adds to stock or "
                     "takes away from it."),
            size_col(note="Which size this delivery is. One row per "
                          "size - a delivery of four sizes is four "
                          "rows, which is how it is counted off the "
                          "delivery note anyway."),
            Col("supplier", "Supplier", 22, "text",
                validate=pick("SupplierList", "Who supplied it."),
                note="The list is on the Settings tab."),
            Col("po_ref", "Order / invoice ref", 18, "text",
                note="The purchase order or the supplier's invoice "
                     "number."),
            Col("ordered_qty", "Ordered", 10, "int",
                validate=amount(0, 100000,
                                "How many were ordered.",
                                decimal=False),
                note="What you asked for. Leave blank if the stock "
                     "simply arrived."),
            Col("in_qty", "In", 8, "int",
                validate=amount(0, 100000,
                                "How many arrived.", decimal=False),
                note="How many actually came in. Inventory adds "
                     "this."),
            Col("out_qty", "Out", 8, "int",
                validate=amount(0, 100000,
                                "How many left unsold.",
                                decimal=False),
                note="Returns, damages and free issues. Inventory "
                     "subtracts this."),
            Col("unit_cost", "Unit cost", 12, "money",
                validate=amount(0, 100000,
                                "What this delivery cost per set."),
                note="What was actually paid this time."),
            Col("received_by", "Checked in by", 16, "text",
                validate=pick("StaffList",
                              "Who counted it off the van."),
                note="Who counted it. Worth filling in."),
            Col("reason", "Reason", 22, "text",
                validate=pick("ReasonList",
                              "Why, for anything that is not a "
                              "plain purchase."),
                note="A correction or a write-off without a reason "
                     "is just a number nobody can defend."),
            Col("remarks", "Remarks", 26, "wrap"),

            # ---- derived ------------------------------------------
            Col("net_qty", "Net change", 11, "int",
                formula=zero("date",
                             'IFERROR({in_qty}{r}*1,0)-'
                             'IFERROR({out_qty}{r}*1,0)'),
                note="What this row did to the shelf."),
            Col("line_cost", "Line cost", 13, "money",
                formula=zero("date",
                             'ROUND(IFERROR({in_qty}{r}*1,0)*'
                             'IFERROR({unit_cost}{r}*1,0),2)'),
                cf=money_cf(),
                note="What this delivery cost the school."),
            Col("short_qty", "Short", 8, "int",
                formula=zero("date",
                             'IF(IFERROR({ordered_qty}{r}*1,0)<=0,0,'
                             'MAX(0,IFERROR({ordered_qty}{r}*1,0)-'
                             'IFERROR({in_qty}{r}*1,0)))'),
                note="Ordered but not delivered. Chase it or credit "
                     "it."),
            Col("is_open", "On order", 9, "int",
                formula=zero("date",
                             'IF(AND({short_qty}{r}>0,'
                             '{move_type}{r}="Purchase"),1,0)'),
                hidden=True,
                note="A short delivery counts as still on order."),
            Col("is_in", "Adds", 6, "int",
                formula=zero("date",
                             f'IF({is_stock_in("{move_type}{r}")},'
                             '1,0)'),
                hidden=True),
            Col("is_out", "Removes", 8, "int",
                formula=zero("date",
                             f'IF({is_stock_out("{move_type}{r}")},'
                             '1,0)'),
                hidden=True),
            Col("standard_cost", "Standard cost", 13, "money",
                formula=zero("date",
                             'IFERROR(INDEX([[Price List.cost_price]],'
                             'MATCH({size}{r},[[Price List.size]],0))'
                             '*1,0)'),
                hidden=True),
            Col("cost_gap", "Against standard", 14, "money",
                formula=zero("date",
                             'IF(IFERROR({unit_cost}{r}*1,0)<=0,0,'
                             'ROUND({unit_cost}{r}-'
                             '{standard_cost}{r},2))'),
                cf=money_cf(),
                note="How this delivery's price compares with the "
                     "cost on the Price List."),
            Col("status", "Status", 14, "status",
                formula=blank("date",
                              'IF({short_qty}{r}>0,"Part delivered",'
                              'IF({net_qty}{r}<0,"Stock out",'
                              '"Complete"))'),
                cf=status_cf(),
                hidden=True),
            date_num_col("date", "date_num"),
            month_col("date"),
            Col("is_adjust", "Adjustment", 9, "int",
                formula=zero("date",
                             'IF(({move_type}{r}="Stock correction")+'
                             '({move_type}{r}="Damaged - written off")'
                             '+({move_type}{r}="Return to supplier")+'
                             '({move_type}{r}="Free issue")>0,1,0)'),
                hidden=True),
            Col("adjust_rank", "Audit line", 9, "int",
                formula=zero("date",
                             'IF({is_adjust}{r}=0,0,'
                             'COUNTIFS({is_adjust_first}:'
                             '{is_adjust}{r},1))'),
                hidden=True,
                note="Which line of the audit trail this row is."),
            Col("dup_ref", "Same reference", 9, "int",
                formula=zero("date",
                             'IF({po_ref}{r}="",0,'
                             'COUNTIFS({po_ref_first}:{po_ref_last},'
                             '{po_ref}{r},{size_first}:{size_last},'
                             '{size}{r}))'),
                hidden=True,
                note="The same invoice and size twice usually means "
                     "a delivery booked in twice."),
            Col("alert", "What needs doing", 40, "wrap",
                formula=alert_chain("date", [
                    ('{size}{r}=""',
                     "Missing - no size, so this stock is counted "
                     "nowhere"),
                    ('AND(IFERROR({in_qty}{r}*1,0)=0,'
                     'IFERROR({out_qty}{r}*1,0)=0)',
                     "Add - no quantity in or out on this row"),
                    ('{dup_ref}{r}>1',
                     "Duplicate - same invoice reference and size "
                     "booked in more than once"),
                    ('{short_qty}{r}>0',
                     "Chase - short delivery against the order"),
                    ('AND({is_out}{r}=1,{reason}{r}="")',
                     "Add - stock written off with no reason given"),
                    ('AND({move_type}{r}="Stock correction",'
                     '{reason}{r}="")',
                     "Add - a correction needs a reason beside it"),
                    ('{unit_cost}{r}=""',
                     "Check - no cost recorded for this delivery"),
                ], default="Complete"),
                cf=alert_cf()),
        ])
