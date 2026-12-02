"""5. Price List - one row per size, and the price every sale reads.

This is the only place a uniform price is typed. Change 1,500 to
1,650 here and every open sale on that size reprices itself, every
daily total follows, and the stock valuation moves with it. Nothing
else in the workbook holds a price.

Cost price is here too. A school is not trying to make a margin on
sports kit, but it is trying not to make a loss on it, and the two
columns on the right say which sizes are being sold under what they
cost.
"""

from __future__ import annotations

from ..config import Config, Palette
from ..layout import Col, SheetSpec
from ..sample_data import get as sample
from .common import (alert_cf, alert_chain, amount, bar_cf, count_by,
                     margin, money_cf, pick, rank_desc, scale_cf,
                     sold_units, status_cf, sum_by, zero)

NAME = "Price List"


def spec(cfg: Config) -> SheetSpec:
    return SheetSpec(
        name=NAME,
        title="Price List",
        subtitle="The price of every size. Change it here and the "
                 "whole workbook follows.",
        tab_color=Palette.accent,
        rows=cfg.row_count("prices"),
        samples=sample("prices", cfg),
        freeze_cols=2,
        help_text=(
            "One row per uniform size. Type the sale price in column "
            "C and that is the price the Sales Entry sheet will use "
            "the moment somebody picks that size. The sizes listed "
            "here are also what the size drop-down offers, so adding "
            "a row here adds a size everywhere."),
        extra_notes=[
            "Changing a price does not rewrite history: sales already "
            "entered keep the price that was charged on the day, "
            "because the sale price was copied onto the sale row when "
            "it was made. Only new sales use the new price.",
            "Cost price is what the school pays the supplier. It is "
            "used for the stock valuation and for the margin column, "
            "and it is the number that tells you whether a size is "
            "being subsidised.",
            "Set a size to 'Discontinued' rather than deleting the "
            "row. Deleting it would orphan every sale that used it.",
        ],
        columns=[
            Col("size", "Size", 9, "int",
                validate=amount(20, 60, "Uniform size - 26 to 42 as "
                                        "standard.", decimal=False),
                note="The size as the parent asks for it. This is the "
                     "key the whole workbook joins on, so one row per "
                     "size and no duplicates."),
            Col("fits", "Usually fits", 20, "text",
                note="A guide for the counter - 'Class 3 to 5'. It is "
                     "printed on nothing and binds nobody."),
            Col("sale_price", "Sale price", 13, "money",
                validate=amount(0, 100000, "What a parent pays for "
                                           "this size."),
                note="THE price. Every sale of this size reads it. "
                     "Leave it at 0 and the sale will warn you."),
            Col("cost_price", "Cost price", 13, "money",
                validate=amount(0, 100000, "What the school pays the "
                                           "supplier."),
                note="Used for stock valuation and the margin column. "
                     "Not shown to parents anywhere."),
            Col("status", "Status", 14, "status",
                validate=pick("StockStatusList",
                              "Discontinue a size rather than "
                              "deleting it."),
                cf=status_cf(),
                note="'Discontinued' keeps the history and takes the "
                     "size out of the ordering suggestions."),
            Col("supplier", "Usual supplier", 20, "text",
                validate=pick("SupplierList", "Who it is bought "
                                              "from."),
                note="Only a label here - the real deliveries are on "
                     "the Stock Receipts tab."),
            Col("notes", "Notes", 26, "wrap"),

            # ---- what the price does -------------------------------
            Col("margin_value", "Margin per set", 13, "money",
                formula=zero("size",
                             'ROUND({sale_price}{r}-{cost_price}{r},2)'),
                cf=money_cf(),
                note="Sale price less cost price. Negative means the "
                     "school is paying for part of every set."),
            Col("margin_pct", "Margin %", 10, "percent",
                formula='=IF({size}{r}="","",'
                        + margin('{margin_value}{r}',
                                 '{sale_price}{r}') + ')',
                cf=scale_cf(),
                note="As a percentage of the sale price."),

            # ---- what actually happened ----------------------------
            Col("sold_qty", "Sets sold", 10, "int",
                formula=zero("size", sold_units("size", "{size}{r}")),
                cf=bar_cf(),
                note="Every uniform of this size sold, counted in "
                     "sets rather than in rows."),
            Col("sales_count", "Sales", 9, "int",
                formula=zero("size",
                             count_by("Sales Entry", "size",
                                      "{size}{r}")),
                hidden=True),
            Col("revenue", "Sales value", 14, "money",
                formula=zero("size",
                             sum_by("Sales Entry", "sale_value",
                                    "size", "{size}{r}")),
                cf=money_cf(),
                note="What this size has been sold for, charged - not "
                     "necessarily collected."),
            Col("received", "Received", 14, "money",
                formula=zero("size",
                             sum_by("Sales Entry", "paid_total",
                                    "size", "{size}{r}")),
                hidden=True),
            Col("cost_total", "Cost of sales", 14, "money",
                formula=zero("size",
                             'ROUND({sold_qty}{r}*{cost_price}{r},2)'),
                hidden=True),
            Col("margin_total", "Margin earned", 14, "money",
                formula=zero("size",
                             'ROUND({revenue}{r}-{cost_total}{r},2)'),
                cf=money_cf(),
                note="Sales value less what those sets cost to buy."),
            Col("share_pct", "Share of sales", 11, "percent",
                formula='=IF({size}{r}="","",'
                        'IF(SUM({sold_qty_first}:{sold_qty_last})<=0,'
                        '"",ROUND({sold_qty}{r}/'
                        'SUM({sold_qty_first}:{sold_qty_last}),4)))',
                cf=scale_cf(),
                note="Which sizes the school actually sells. Order to "
                     "this shape, not to a guess."),
            rank_desc("sold_qty", guard='{size}{r}=""',
                      note="1 = the best selling size. The dashboard "
                           "lists them in this order."),

            # ---- stock, pulled from the Inventory tab --------------
            Col("in_stock", "In stock", 10, "int",
                formula=zero("size",
                             'IFERROR(INDEX([[Inventory.remaining]],'
                             'MATCH({size}{r},[[Inventory.size]],0))*1,'
                             '0)'),
                note="Straight off the Inventory tab, so the counter "
                     "can see price and stock on one screen."),
            Col("is_low", "Low", 6, "int",
                formula=zero("size",
                             'IF(AND({status}{r}<>"Discontinued",'
                             '{in_stock}{r}<=LowStockLevel),1,0)'),
                hidden=True),
            Col("is_active", "Active", 7, "int",
                formula=zero("size",
                             'IF({status}{r}="Discontinued",0,1)'),
                hidden=True),
            Col("alert", "What needs doing", 42, "wrap",
                formula=alert_chain("size", [
                    ('{sale_price}{r}<=0',
                     "Urgent - no price set, so this size cannot be "
                     "sold properly"),
                    ('AND({sale_price}{r}>0,'
                     '{sale_price}{r}<{cost_price}{r})',
                     "Loss - selling below cost price"),
                    ('AND({status}{r}<>"Discontinued",'
                     '{in_stock}{r}<=0)',
                     "Out of stock - nothing left in this size"),
                    ('{is_low}{r}=1',
                     "Order - stock has reached the warning level"),
                    ('{cost_price}{r}<=0',
                     "Add - no cost price, so the stock value is "
                     "understated"),
                ]),
                cf=alert_cf()),
        ])
