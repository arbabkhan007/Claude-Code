"""4. Payment History - every rupee that arrives after the sale.

A parent pays five hundred today and the rest at the end of the
month. The wrong way to record that is to go back and edit the
original sale, because then nobody can ever say what was collected on
which day, and the daily report for today quietly changes.

So the first payment stays on the sale where it happened, and
everything afterwards is a row here pointing at the Sale ID. The
balance on the Sales Entry tab adds the two together and closes
itself. The daily collection report reads both sheets, so money shows
up on the day it actually came in.

Refunds, concessions and corrections live here too, with a sign on
them, which is why this sheet doubles as the audit trail: nothing is
ever overwritten, so the history survives.
"""

from __future__ import annotations

from ..config import Config, Palette
from ..layout import Col, SheetSpec
from ..sample_data import get as sample
from ..writer import date_check
from .common import (alert_cf, alert_chain, amount, blank, date_num_col,
                     id_col, is_cash, is_credit_entry, is_online,
                     lookup_sale, lookup_sale_num, method_col,
                     money_cf, month_col, pick, sale_col, status_cf,
                     weekday_col, week_start_col, zero)

NAME = "Payment History"


def spec(cfg: Config) -> SheetSpec:
    return SheetSpec(
        name=NAME,
        title="Payment History",
        subtitle="Later payments, refunds and corrections - each one "
                 "against the sale it belongs to.",
        tab_color=Palette.primary_mid,
        rows=cfg.row_count("payments"),
        samples=sample("payments", cfg),
        freeze_cols=4,
        help_text=(
            "When a family pays off a balance, add a row here: the "
            "date, the Sale ID from the receipt, and the amount. The "
            "original sale keeps its own history and its balance "
            "closes by itself. Never edit the first payment to make "
            "the numbers add up."),
        extra_notes=[
            "Entry type decides the sign. Payment and Correction add "
            "money to the sale; Refund, Discount, Concession and "
            "Write off take it away. The Amount column is always "
            "typed as a positive number - the sheet applies the "
            "sign.",
            "This sheet is the audit trail. A concession for a "
            "hardship case or a correction of a mistyped amount is a "
            "new row with a reason beside it, which means the "
            "original entry and the fix are both still there in "
            "March when somebody asks.",
            "A payment dated before its sale is almost always a "
            "typo, and the alert column says so.",
            "Cash and online are split here exactly as they are on "
            "the sales sheet, so the deposit reconciliation sees "
            "every rupee that came in, whichever day it arrived.",
        ],
        columns=[
            Col("sr_no", "Sr. No.", 8, "int",
                formula='=IF({date}{r}="","",ROW()-4)',
                note="Automatic."),
            id_col("date", "PaymentPrefix",
                   digits=cfg.digits("payment"), header="Payment ID",
                   note="Generated. Quote it on the receipt you hand "
                        "over for the instalment."),
            Col("date", "Date received", 13, "date",
                validate=date_check(),
                note="The day the money actually arrived. The daily "
                     "collection report groups on this, not on the "
                     "sale date."),
            sale_col(note="Pick the sale from the list - it is the "
                          "Sale ID printed on the parent's receipt. "
                          "This is what attaches the payment to the "
                          "right uniform."),
            Col("student_name", "Student", 22, "text",
                formula=lookup_sale("student",
                                    missing="Sale ID not found"),
                note="Pulled off the sale, so it cannot disagree "
                     "with it. If it says 'not found', the Sale ID "
                     "is wrong."),
            Col("class_name", "Class", 11, "text",
                formula=lookup_sale("class"),
                note="From the sale."),
            Col("section_name", "Section", 9, "text",
                formula=lookup_sale("section"),
                hidden=True),
            Col("entry_type", "Entry type", 15, "text",
                validate=pick("EntryTypeList",
                              "Payment, refund, concession or "
                              "correction."),
                note="Decides whether this row adds to the sale or "
                     "takes away from it."),
            Col("amount", "Amount", 13, "money",
                validate=amount(0, 1000000,
                                "Always positive - the entry type "
                                "decides the direction."),
                note="Type it as a positive number even for a "
                     "refund. The signed column below does the "
                     "arithmetic."),
            method_col(),
            Col("txn_id", "Transaction ID", 18, "text",
                note="The bank or wallet reference. Reconciliation "
                     "reads it."),
            Col("online_channel", "Online via", 16, "text",
                validate=pick("OnlineChannelList",
                              "How the online payment arrived."),
                hidden=True),
            Col("received_by", "Received by", 18, "text",
                validate=pick("StaffList",
                              "Who took the money."),
                note="Who is accountable for it until it is "
                     "deposited."),
            Col("reason", "Reason", 22, "text",
                validate=pick("ReasonList",
                              "Why, for anything that is not a "
                              "plain payment."),
                note="Required in spirit for refunds, concessions "
                     "and corrections - this is the line somebody "
                     "will read in six months."),
            Col("remarks", "Remarks", 26, "wrap"),

            # ---- the arithmetic ----------------------------------
            Col("direction", "Direction", 9, "int",
                formula=zero("date",
                             f'IF({is_credit_entry("{entry_type}{r}")},'
                             '1,-1)'),
                hidden=True),
            Col("signed", "Applied to sale", 14, "money",
                formula=zero("date",
                             'ROUND(ABS(IFERROR({amount}{r}*1,0))*'
                             '{direction}{r},2)'),
                cf=money_cf(),
                note="The amount with its sign applied. This is the "
                     "number the sale's balance uses."),
            Col("is_money", "Real money", 8, "int",
                formula=zero("date",
                             'IF(({entry_type}{r}="Discount")+'
                             '({entry_type}{r}="Concession")+'
                             '({entry_type}{r}="Write off")>0,0,1)'),
                hidden=True,
                note="A concession is not cash through the door, so "
                     "the collection and deposit figures leave it "
                     "out."),
            Col("cash_amount", "Cash", 11, "money",
                formula=zero("date",
                             f'IF(AND({is_cash("{method}{r}")},'
                             '{is_money}{r}=1),{signed}{r},0)'),
                hidden=True),
            Col("online_amount", "Online", 11, "money",
                formula=zero("date",
                             f'IF(AND({is_online("{method}{r}")},'
                             '{is_money}{r}=1),{signed}{r},0)'),
                hidden=True),
            Col("collected", "Collected", 12, "money",
                formula=zero("date",
                             '{cash_amount}{r}+{online_amount}{r}'),
                hidden=True,
                note="What the reconciliation counts - cash plus "
                     "online, concessions excluded."),

            # ---- what it did to the sale -------------------------
            Col("sale_value", "Sale price", 12, "money",
                formula=zero("date", lookup_sale_num("sale_value")),
                hidden=True),
            Col("sale_date", "Sale date", 11, "date",
                formula=blank("date", lookup_sale_num("date_num")),
                hidden=True),
            Col("balance_after", "Balance now", 13, "money",
                formula=zero("date", lookup_sale_num("balance")),
                note="The sale's balance as it stands today, after "
                     "every payment on it. Not a running balance - "
                     "the sale is the place that adds up."),
            Col("sale_status", "Sale status", 14, "status",
                formula=blank("date", lookup_sale("status")),
                cf=status_cf(),
                note="Where the sale stands now."),
            Col("days_after", "Days after sale", 12, "int",
                formula=zero("date",
                             'IF({sale_date}{r}<=0,0,'
                             '{date}{r}-{sale_date}{r})'),
                hidden=True),

            # ---- keys --------------------------------------------
            Col("sale_seq", "Line", 6, "int",
                formula=zero("date",
                             'IF({sale}{r}="",0,'
                             'COUNTIFS({sale_first}:{sale}{r},'
                             '{sale}{r}))'),
                hidden=True,
                note="Which payment this is against that sale - "
                     "1st, 2nd, 3rd. The receipt lists them in "
                     "order."),
            Col("sale_key", "Sale line key", 14, "text",
                formula=blank("date",
                              '{sale}{r}&"|"&{sale_seq}{r}'),
                hidden=True,
                note="Sale ID and line number as one key, so the "
                     "printable receipt can pull the nth payment "
                     "without an array formula."),
            date_num_col("date", "date_num"),
            month_col("date"),
            weekday_col("date"),
            week_start_col("date"),
            Col("day_rank", "Day line", 8, "int",
                formula=zero("date",
                             'IF({date_num}{r}<>ReportDate,0,'
                             'COUNTIFS({date_num_first}:{date_num}{r},'
                             'ReportDate))'),
                hidden=True),
            Col("statement_match", "Statement", 9, "int",
                formula=zero("date",
                             'IF({sale}{r}="",0,'
                             'IF(COUNTIFS([[Sales Entry.id]],'
                             '{sale}{r},[[Sales Entry.statement_match]],'
                             '">0")=0,0,'
                             'COUNTIFS({sale_first}:{sale}{r},'
                             '{sale}{r})))'),
                hidden=True,
                note="Marks the payments belonging to the student "
                     "the statement is set to."),
            Col("is_adjust", "Adjustment", 9, "int",
                formula=zero("date",
                             'IF({entry_type}{r}="Payment",0,1)'),
                hidden=True),
            Col("adjust_rank", "Audit line", 9, "int",
                formula=zero("date",
                             'IF({is_adjust}{r}=0,0,'
                             'COUNTIFS({is_adjust_first}:'
                             '{is_adjust}{r},1))'),
                hidden=True,
                note="Which line of the audit trail this row is."),
            Col("dup_txn", "Same reference", 9, "int",
                formula=zero("date",
                             'IF({txn_id}{r}="",0,'
                             'COUNTIFS({txn_id_first}:{txn_id_last},'
                             '{txn_id}{r})+'
                             'COUNTIFS([[Sales Entry.txn_id]],'
                             '{txn_id}{r}))'),
                hidden=True,
                note="Counts this reference on both money sheets - "
                     "the same bank reference twice is usually one "
                     "payment entered twice."),

            Col("alert", "What needs doing", 42, "wrap",
                formula=alert_chain("date", [
                    ('{sale}{r}=""',
                     "Missing - no Sale ID, so this money is "
                     "attached to nothing"),
                    ('{student_name}{r}="Sale ID not found"',
                     "Urgent - that Sale ID is not on the Sales "
                     "Entry sheet"),
                    ('ABS(IFERROR({amount}{r}*1,0))<=0',
                     "Add - no amount entered"),
                    ('{dup_txn}{r}>1',
                     "Duplicate - this transaction reference appears "
                     "more than once"),
                    ('AND({sale_date}{r}>0,{date}{r}<{sale_date}{r})',
                     "Check - this payment is dated before the sale "
                     "it pays for"),
                    ('AND({entry_type}{r}<>"Payment",'
                     '{reason}{r}="")',
                     "Add - a correction or concession needs a "
                     "reason beside it"),
                    ('AND({method}{r}="Online",{txn_id}{r}="")',
                     "Add - online payment with no reference"),
                    ('{balance_after}{r}<0',
                     "Overpaid - the sale is now in credit"),
                    ('{balance_after}{r}>0',
                     "Pending - the sale still has a balance"),
                ], default="OK"),
                cf=alert_cf()),
        ])
