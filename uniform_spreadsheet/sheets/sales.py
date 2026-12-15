"""3. Sales Entry - the sheet the uniform counter actually uses.

One row per sale. The person at the counter types six things - the
date, the student, the class, the section, the size and what was
handed over - and everything else is worked out: the serial number,
the Sale ID that every later payment points at, the price for that
size, the balance, and whether the family still owes anything.

Three rules this sheet keeps:

* the price is never typed, it is looked up from the Price List;
* the balance counts later payments too, so a part payment entered
  next week closes this row without anybody editing it;
* an overpayment is shown as a negative balance - money owed back to
  a parent is still money owed, and hiding it is how it gets kept.
"""

from __future__ import annotations

from ..config import Config, Palette
from ..layout import Col, SheetSpec
from ..sample_data import get as sample
from ..writer import date_check
from .common import (alert_cf, alert_chain, amount, blank, class_col,
                     date_num_col, is_cash, is_online,
                     id_col, method_col, money_cf, month_col,
                     owing_cf, paid_later, payment_status, pick,
                     price_for_size, section_col, size_col,
                     status_cf, student_key, sum_by, week_start_col,
                     weekday_col, zero)

NAME = "Sales Entry"


def spec(cfg: Config) -> SheetSpec:
    return SheetSpec(
        name=NAME,
        title="Sales Entry",
        subtitle="Every uniform sold, what was paid for it, and what "
                 "is still owed.",
        tab_color=Palette.primary,
        rows=cfg.row_count("sales"),
        samples=sample("sales", cfg),
        freeze_cols=4,
        help_text=(
            "Type the date, the student, the class, the section, the "
            "size and the amount received. The price comes from the "
            "Price List, the balance works itself out, and the "
            "colour tells you where the row stands: green paid, "
            "yellow part paid, red owing or overpaid."),
        extra_notes=[
            "Never type over the Sale Price column. If a price is "
            "wrong, fix it on the Price List - every row using that "
            "size will follow, and the history stays explainable.",
            "A second payment does NOT belong in this sheet. Enter it "
            "on the Payment History tab against this Sale ID and the "
            "balance here closes itself. That is how a part payment "
            "in January and the rest in March both survive.",
            "A negative balance is an overpayment - money the school "
            "owes the family. It is shown, never hidden, and the "
            "dashboard counts it separately from money owed to the "
            "school.",
            "The duplicate column flags the same student, class, "
            "section, size and date twice. Sometimes that is a "
            "sibling and sometimes it is a double entry: look before "
            "you delete.",
        ],
        columns=[
            # ---- what the counter types ---------------------------
            Col("sr_no", "Sr. No.", 8, "int",
                formula='=IF({date}{r}="","",ROW()-4)',
                note="Automatic. It renumbers itself if you filter, "
                     "because it is the row position, not a stored "
                     "number."),
            id_col("date", "SalePrefix", digits=cfg.digits("sale"),
                   header="Sale ID",
                   note="Generated. This is the number on the "
                        "receipt and the number the Payment History "
                        "tab points at."),
            Col("date", "Date", 12, "date",
                validate=date_check(),
                note="The day the uniform was handed over. Start "
                     "here - the whole row stays blank until this is "
                     "filled in."),
            Col("student", "Student name", 24, "text",
                note="Full name as the school records it. The "
                     "student reports group on name, class and "
                     "section together."),
            class_col(),
            section_col(),
            size_col(),
            Col("quantity", "Qty", 7, "int",
                validate=amount(1, cfg.max_quantity,
                                "How many sets of this size.",
                                decimal=False),
                note="Usually 1. Two sets for one child is one row "
                     "with 2 here, which keeps the stock right. Left "
                     "blank, it counts as 1 set."),
            Col("channel", "Sold at", 16, "text",
                validate=pick("ChannelList",
                              "Where the sale happened."),
                note="Optional. Useful when more than one counter is "
                     "selling."),

            # ---- the price, which nobody types --------------------
            Col("unit_price", "Unit price", 12, "money",
                formula=zero("date", price_for_size("{size}{r}")),
                note="From the Price List, by size. Change the price "
                     "there, not here."),
            Col("sale_value", "Sale price", 13, "money",
                formula=zero("date",
                             'ROUND({unit_price}{r}*'
                             'MAX(1,{quantity}{r}),2)'),
                cf=money_cf(),
                note="Unit price times quantity. This is what the "
                     "family owes for this row."),
            Col("unit_cost", "Unit cost", 11, "money",
                formula=zero("date",
                             'IFERROR(INDEX([[Price List.cost_price]],'
                             'MATCH({size}{r},[[Price List.size]],0))'
                             '*1,0)'),
                hidden=True),
            Col("cost_value", "Cost", 11, "money",
                formula=zero("date",
                             'ROUND({unit_cost}{r}*'
                             'MAX(1,{quantity}{r}),2)'),
                hidden=True),

            # ---- the money --------------------------------------
            Col("received", "Amount received", 15, "money",
                validate=amount(0, 1000000,
                                "What was handed over at the "
                                "counter today."),
                note="What was actually taken at the time of sale. "
                     "Leave it 0 if the uniform was issued on "
                     "credit - the balance will say so."),
            method_col(),
            Col("txn_id", "Transaction ID", 18, "text",
                note="The bank reference, JazzCash or Easypaisa "
                     "transaction number. The duplicate check reads "
                     "this, so paste it properly."),
            Col("online_channel", "Online via", 16, "text",
                validate=pick("OnlineChannelList",
                              "How the online payment arrived."),
                note="Only for online payments. It is what the bank "
                     "reconciliation groups on."),
            Col("paid_later", "Paid later", 13, "money",
                formula=zero("date", paid_later("{id}{r}")),
                note="Everything the Payment History tab has added "
                     "to this sale - later instalments, refunds and "
                     "corrections together."),
            Col("paid_total", "Total received", 14, "money",
                formula=zero("date",
                             'ROUND({received}{r}+{paid_later}{r},2)'),
                cf=money_cf(),
                note="Counter payment plus everything since."),
            Col("balance", "Balance", 13, "money",
                formula=zero("date",
                             'ROUND({sale_value}{r}-{paid_total}{r},2)'),
                cf=owing_cf(),
                note="Sale price less everything received. Positive "
                     "is owed to the school, negative is owed back "
                     "to the family."),
            Col("status", "Payment status", 14, "status",
                formula=blank("date",
                              payment_status('{sale_value}{r}',
                                             '{paid_total}{r}')),
                cf=status_cf(),
                note="Works itself out. Fully paid allows for the "
                     "rounding tolerance you set on Settings."),
            Col("remarks", "Remarks", 28, "wrap",
                note="Anything the next person needs to know - "
                     "'promised by Friday', 'exchanged from size "
                     "30', 'sibling of 4-B'."),

            # ---- the split the reconciliation needs ---------------
            Col("cash_received", "Cash", 11, "money",
                formula=zero("date",
                             f'IF({is_cash("{method}{r}")},'
                             '{received}{r},0)'),
                hidden=True),
            Col("online_received", "Online", 11, "money",
                formula=zero("date",
                             f'IF({is_online("{method}{r}")},'
                             '{received}{r},0)'),
                hidden=True),
            Col("cash_total", "Cash all in", 11, "money",
                formula=zero("date",
                             '{cash_received}{r}+'
                             + sum_by("Payment History", "signed",
                                      "sale", "{id}{r}",
                                      "method", '"Cash"')),
                hidden=True),
            Col("online_total", "Online all in", 11, "money",
                formula=zero("date",
                             '{online_received}{r}+'
                             + sum_by("Payment History", "signed",
                                      "sale", "{id}{r}",
                                      "method", '"Online"')),
                hidden=True),

            # ---- the flags every other tab counts -----------------
            Col("is_paid", "Paid", 6, "int",
                formula=zero("date",
                             'IF({status}{r}="Fully paid",1,0)'),
                hidden=True),
            Col("is_pending", "Pending", 7, "int",
                formula=zero("date",
                             'IF(({status}{r}="Unpaid")+'
                             '({status}{r}="Partly paid")>0,1,0)'),
                hidden=True),
            Col("is_over", "Overpaid", 8, "int",
                formula=zero("date",
                             'IF({status}{r}="Overpaid",1,0)'),
                hidden=True),
            Col("owed", "Owed", 11, "money",
                formula=zero("date", 'MAX(0,{balance}{r})'),
                hidden=True,
                note="The positive half of the balance - what the "
                     "pending total adds up."),
            Col("credit", "Credit", 11, "money",
                formula=zero("date", 'MAX(0,-{balance}{r})'),
                hidden=True,
                note="The overpaid half, as a positive number."),
            Col("days_open", "Days owing", 10, "int",
                formula=zero("date",
                             'IF({owed}{r}<=0,0,'
                             'MAX(0,TodayDate-{date}{r}))'),
                note="How long the balance has been outstanding."),
            Col("chase", "Chase", 7, "int",
                formula=zero("date",
                             'IF(AND({owed}{r}>0,'
                             '{days_open}{r}>=ChaseAfterDays),1,0)'),
                hidden=True),
            # Sets counted. The sale value already treats a blank,
            # zero or typed quantity as one set (MAX(1,qty)); this
            # column does the same, so the set counts, the stock and
            # the money always agree.
            Col("sets", "Sets counted", 9, "int",
                formula=zero("date",
                             'IF(ISNUMBER({quantity}{r}),'
                             'MAX(1,{quantity}{r}),1)'),
                hidden=True,
                note="The sets this row counts for. A blank, zero or "
                     "typed quantity counts as one set, the same as "
                     "the sale value does."),

            # ---- keys the reports group on ------------------------
            date_num_col("date", "date_num"),
            month_col("date"),
            weekday_col("date"),
            week_start_col("date"),
            Col("class_key", "Class key", 14, "text",
                formula=blank("date",
                              '{class}{r}&" "&{section}{r}'),
                hidden=True),
            Col("student_key", "Student key", 20, "text",
                formula=blank("date",
                              student_key("{student}{r}",
                                          "{class}{r}",
                                          "{section}{r}")),
                hidden=True,
                note="Name, class and section as one key, so a "
                     "student's history can be pulled together "
                     "without a separate student sheet."),
            Col("student_sales", "Their sales", 10, "int",
                formula=zero("date",
                             'COUNTIFS({student_key_first}:'
                             '{student_key_last},{student_key}{r})'),
                hidden=True),
            Col("student_owed", "They owe", 12, "money",
                formula=zero("date",
                             'ROUND(SUMIFS({owed_first}:{owed_last},'
                             '{student_key_first}:{student_key_last},'
                             '{student_key}{r}),2)'),
                note="Everything this student still owes, across all "
                     "their purchases - not just this row."),

            # ---- the duplicate warnings ---------------------------
            Col("dup_sale", "Same sale twice", 9, "int",
                formula=zero("date",
                             'COUNTIFS({student_key_first}:'
                             '{student_key_last},{student_key}{r},'
                             '{date_num_first}:{date_num_last},'
                             '{date_num}{r},{size_first}:{size_last},'
                             '{size}{r})'),
                hidden=True),
            Col("dup_txn", "Same reference", 9, "int",
                formula=zero("date",
                             'IF({txn_id}{r}="",0,'
                             'COUNTIFS({txn_id_first}:{txn_id_last},'
                             '{txn_id}{r}))'),
                hidden=True),

            # ---- report ordering ----------------------------------
            Col("day_rank", "Day line", 8, "int",
                formula=zero("date",
                             'IF({date_num}{r}<>ReportDate,0,'
                             'COUNTIFS({date_num_first}:{date_num}{r},'
                             'ReportDate))'),
                hidden=True,
                note="Which line of the printable daily report this "
                     "sale is. 0 means it is not on the chosen day."),
            Col("days_rank", "Chase rank", 9, "int",
                formula=zero("date",
                             'IF({chase}{r}=0,0,'
                             'COUNTIFS({days_open_first}:'
                             '{days_open_last},">"&{days_open}{r},'
                             '{chase_first}:{chase_last},1)+'
                             'COUNTIFS({days_open_first}:'
                             '{days_open}{r},{days_open}{r},'
                             '{chase_first}:{chase}{r},1))'),
                hidden=True,
                note="1 = the oldest balance still owing. The "
                     "pending payment report reads this."),
            Col("owed_rank", "Owed rank", 9, "int",
                formula=zero("date",
                             'IF({owed}{r}<=0,0,'
                             'COUNTIFS({owed_first}:{owed_last},'
                             '">"&{owed}{r})+'
                             'COUNTIFS({owed_first}:{owed}{r},'
                             '{owed}{r}))'),
                hidden=True),
            Col("credit_rank", "Credit line", 9, "int",
                formula=zero("date",
                             'IF({credit}{r}<=0,0,'
                             'COUNTIFS({credit_first}:{credit}{r},'
                             '">0"))'),
                hidden=True,
                note="Which line of the overpayment list this sale "
                     "is."),
            Col("filter_match", "Matches filter", 9, "int",
                formula=zero("date",
                             'IF(AND(OR(FilterClass="",'
                             '{class}{r}=FilterClass),'
                             'OR(FilterSection="",'
                             '{section}{r}=FilterSection),'
                             'OR(FilterStatus="",'
                             '{status}{r}=FilterStatus),'
                             'OR(FilterSize="",'
                             '{size}{r}=FilterSize)),1,0)'),
                hidden=True,
                note="1 when this sale matches every filter set on "
                     "the Student Search tab. A blank filter "
                     "matches everything."),
            Col("filter_rank", "Filter line", 9, "int",
                formula=zero("date",
                             'IF({filter_match}{r}=0,0,'
                             'COUNTIFS({filter_match_first}:'
                             '{filter_match}{r},1))'),
                hidden=True,
                note="Which line of the filtered list this sale "
                     "is."),
            Col("receipt_match", "Receipt", 8, "int",
                formula=zero("date",
                             'IF({id}{r}=PrintSale,1,0)'),
                hidden=True,
                note="Marks the sale the printable receipt is set "
                     "to."),
            Col("statement_match", "Statement", 9, "int",
                formula=zero("date",
                             'IF({student_key}{r}<>'
                             'UPPER(TRIM(StatementStudent))&"|"&'
                             'TRIM(StatementClass)&"|"&'
                             'TRIM(StatementSection),0,'
                             'COUNTIFS({student_key_first}:'
                             '{student_key}{r},{student_key}{r}))'),
                hidden=True,
                note="Which line of the student statement this sale "
                     "is."),

            Col("alert", "What needs doing", 44, "wrap",
                formula=alert_chain("date", [
                    ('{size}{r}=""',
                     "Missing - no size chosen, so there is no price"),
                    ('{sale_value}{r}<=0',
                     "Urgent - this size has no price on the Price "
                     "List"),
                    ('{dup_sale}{r}>1',
                     "Duplicate - same student, size and date "
                     "entered more than once, check before deleting"),
                    ('{dup_txn}{r}>1',
                     "Duplicate - this transaction reference is on "
                     "another row too"),
                    ('AND({method}{r}="Online",{txn_id}{r}="")',
                     "Add - online payment with no transaction "
                     "reference to reconcile against"),
                    ('{balance}{r}<0',
                     "Overpaid - money is owed back to the family"),
                    ('{chase}{r}=1',
                     "Chase - balance outstanding longer than your "
                     "chase window"),
                    ('{owed}{r}>0',
                     "Pending - part of this sale is still owed"),
                    ('{method}{r}=""',
                     "Add - no payment method recorded"),
                ], default="Paid"),
                cf=alert_cf()),
        ])
