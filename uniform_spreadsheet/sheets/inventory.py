"""7. Inventory - stock per size, worked out rather than typed.

Remaining stock is opening stock, plus everything received on the
Stock Receipts sheet, minus everything sold on the Sales Entry
sheet. There is no cell anywhere on this tab where somebody can type
"we have 14 left", and that is deliberate: the moment a stock figure
can be typed over, it stops being evidence of anything.

If the shelf and the sheet disagree, the shelf is right and the
sheet is incomplete. Add the missing receipt, or record a stock
correction with a reason, and the difference becomes a line somebody
can read instead of a mystery.
"""

from __future__ import annotations

from ..config import Config, Palette
from ..layout import Col, SheetSpec, max_if
from ..sample_data import get as sample
from .common import (alert_cf, alert_chain, bar_cf, money_cf,
                     scale_cf, sold_units, status_cf, stock_received,
                     stock_removed, sum_by, zero)

NAME = "Inventory"


def spec(cfg: Config) -> SheetSpec:
    return SheetSpec(
        name=NAME,
        title="Inventory",
        subtitle="Opening stock, sold, received and remaining - by "
                 "size, calculated throughout.",
        tab_color=Palette.accent,
        rows=cfg.row_count("inventory"),
        samples=sample("inventory", cfg),
        freeze_cols=2,
        help_text=(
            "Type the opening stock for each size once, at the start "
            "of the session. After that the only thing you maintain "
            "is deliveries on the Stock Receipts tab - sales deduct "
            "themselves, and the warning column tells you what to "
            "order."),
        extra_notes=[
            "Remaining = opening + received - sold - written off. "
            "Every one of those is a count of real rows somewhere "
            "else in the workbook, so the number can always be "
            "explained.",
            "Low stock and out of stock both come from the levels on "
            "the Settings tab. A school that reorders in forties "
            "wants a different warning level from one that reorders "
            "in tens.",
            "Stock value is at cost, not at the sale price. It is "
            "what the school has tied up on the shelf, which is the "
            "number an auditor will ask for.",
            "A negative remaining figure means more has been sold "
            "than was ever received. That is not a stock problem, it "
            "is a missing delivery - find it rather than adjusting "
            "the opening figure.",
        ],
        columns=[
            Col("size", "Size", 9, "int",
                formula='=IFERROR(INDEX([[Price List.size]],'
                        'ROW()-4)&"","")',
                note="Taken from the Price List so the two tabs can "
                     "never drift apart. Add a size there and it "
                     "appears here."),
            Col("fits", "Usually fits", 18, "text",
                formula='=IF({size}{r}="","",'
                        'IFERROR(INDEX([[Price List.fits]],'
                        'MATCH({size}{r},[[Price List.size]],0))&"",'
                        '""))',
                note="From the Price List."),
            Col("opening", "Opening stock", 14, "int",
                note="What was on the shelf when you started using "
                     "this workbook. Type it once and leave it - "
                     "later deliveries are stock receipts, not "
                     "changes to this."),
            Col("received", "Received", 11, "int",
                formula=zero("size", stock_received("{size}{r}")),
                cf=bar_cf(),
                note="Every delivery booked in on the Stock Receipts "
                     "tab."),
            Col("written_off", "Out / damaged", 13, "int",
                formula=zero("size", stock_removed("{size}{r}")),
                note="Returns to the supplier, damaged sets and free "
                     "issues - whatever left the shelf without being "
                     "sold."),
            Col("sold", "Sold", 10, "int",
                formula=zero("size", sold_units("size", "{size}{r}")),
                cf=bar_cf(),
                note="Counted in sets from the Sales Entry sheet, so "
                     "a sale of two deducts two."),
            Col("remaining", "Remaining", 12, "int",
                formula=zero("size",
                             '{opening}{r}+{received}{r}-'
                             '{written_off}{r}-{sold}{r}'),
                cf=[{"type": "cell", "criteria": "<=", "value": 0,
                     "fmt": "bad"},
                    {"type": "cell", "criteria": "<=",
                     "value": "LowStockLevel", "fmt": "warn"},
                    {"type": "cell", "criteria": ">",
                     "value": "LowStockLevel", "fmt": "good"}],
                note="The number that matters. Calculated, never "
                     "typed."),
            Col("status", "Stock status", 14, "status",
                formula='=IF({size}{r}="","",'
                        'IF({remaining}{r}<=0,"Out of stock",'
                        'IF({remaining}{r}<=CriticalStockLevel,'
                        '"Critical",'
                        'IF({remaining}{r}<=LowStockLevel,'
                        '"Low stock","In stock"))))',
                cf=status_cf(),
                note="From your own warning levels on Settings."),

            # ---- what it is worth ---------------------------------
            Col("cost_price", "Cost price", 12, "money",
                formula=zero("size",
                             'IFERROR(INDEX([[Price List.cost_price]],'
                             'MATCH({size}{r},[[Price List.size]],0))'
                             '*1,0)'),
                note="From the Price List."),
            Col("sale_price", "Sale price", 12, "money",
                formula=zero("size",
                             'IFERROR(INDEX([[Price List.sale_price]],'
                             'MATCH({size}{r},[[Price List.size]],0))'
                             '*1,0)'),
                hidden=True),
            Col("stock_value", "Stock value", 14, "money",
                formula=zero("size",
                             'ROUND(MAX(0,{remaining}{r})*'
                             '{cost_price}{r},2)'),
                cf=money_cf(),
                note="At cost. What is tied up in this size."),
            Col("retail_value", "If all sold", 14, "money",
                formula=zero("size",
                             'ROUND(MAX(0,{remaining}{r})*'
                             '{sale_price}{r},2)'),
                hidden=True),
            Col("value_share", "Share of value", 12, "percent",
                formula='=IF({size}{r}="","",'
                        'IF(SUM({stock_value_first}:'
                        '{stock_value_last})<=0,"",'
                        'ROUND({stock_value}{r}/'
                        'SUM({stock_value_first}:'
                        '{stock_value_last}),4)))',
                cf=scale_cf(),
                hidden=True),

            # ---- how fast it moves --------------------------------
            Col("sold_30", "Sold last 30 days", 15, "int",
                formula=zero("size",
                             'SUMIFS([[Sales Entry.quantity]],'
                             '[[Sales Entry.size]],{size}{r},'
                             '[[Sales Entry.date_num]],">="&'
                             '(TodayDate-30))'),
                note="The rate the ordering suggestion is based on."),
            Col("weeks_cover", "Weeks of cover", 13, "number1",
                formula='=IF({size}{r}="","",'
                        'IF({sold_30}{r}<=0,"",'
                        'ROUND(MAX(0,{remaining}{r})/'
                        '({sold_30}{r}/4.3),1)))',
                note="At the last month's rate. Blank where nothing "
                     "sold - a size with no sales has infinite "
                     "cover and no meaning."),
            Col("reorder_qty", "Suggested order", 14, "int",
                formula=zero("size",
                             'IF({remaining}{r}>LowStockLevel,0,'
                             'MAX(ReorderQuantity,'
                             'LowStockLevel*2-{remaining}{r}))'),
                note="A starting point, not an instruction - it "
                     "tops you back up past the warning level."),
            Col("reorder_cost", "Order would cost", 15, "money",
                formula=zero("size",
                             'ROUND({reorder_qty}{r}*'
                             '{cost_price}{r},2)'),
                hidden=True),
            Col("last_receipt_num", "Last delivery", 13, "number",
                formula=zero("size",
                             max_if("[[Stock Receipts.date_num]]",
                                    "[[Stock Receipts.size]]="
                                    "{size}{r}")),
                hidden=True),
            Col("last_receipt", "Last delivery", 13, "date",
                formula='=IF({size}{r}="","",'
                        'IF({last_receipt_num}{r}<=0,"",'
                        '{last_receipt_num}{r}))',
                note="The most recent delivery of this size."),
            Col("on_order", "On order", 10, "int",
                formula=zero("size",
                             sum_by("Stock Receipts", "ordered_qty",
                                    "size", "{size}{r}",
                                    "is_open", "1")),
                note="Ordered from the supplier and not yet "
                     "arrived."),
            Col("is_low", "Low", 6, "int",
                formula=zero("size",
                             'IF({remaining}{r}<=LowStockLevel,1,0)'),
                hidden=True),
            Col("is_out", "Out", 6, "int",
                formula=zero("size", 'IF({remaining}{r}<=0,1,0)'),
                hidden=True),
            Col("alert", "What needs doing", 42, "wrap",
                formula=alert_chain("size", [
                    ('{remaining}{r}<0',
                     "Urgent - more sold than ever received, a "
                     "delivery is missing from Stock Receipts"),
                    ('AND({remaining}{r}<=0,{on_order}{r}>0)',
                     "Out of stock - nothing left, but a delivery is "
                     "on order"),
                    ('{remaining}{r}<=0',
                     "Out of stock - order this size now"),
                    ('AND({remaining}{r}<=CriticalStockLevel,'
                     '{on_order}{r}<=0)',
                     "Urgent - almost gone and nothing on order"),
                    ('{is_low}{r}=1',
                     "Order - stock has fallen to the warning "
                     "level"),
                    ('{opening}{r}=""',
                     "Add - no opening stock entered for this size"),
                    ('AND({sold_30}{r}<=0,{remaining}{r}>0)',
                     "Check - nothing sold in a month, is this size "
                     "still needed?"),
                ], default="In stock"),
                cf=alert_cf()),
        ])
