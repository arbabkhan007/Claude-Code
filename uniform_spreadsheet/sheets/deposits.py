"""6. Deposit Register - money handed to the office or the bank.

The single most common way a sales sheet goes wrong is counting a
deposit as income. It is not. A parent paying Rs. 1,500 is revenue;
the cashier walking Rs. 40,000 to the bank at the end of the week is
the same money changing hands. Add them together and the school's
uniform income doubles on paper.

So deposits live here, on their own sheet, and no dashboard figure
adds a deposit to a sale. What this sheet answers instead is the
question the bursar actually asks: of everything collected, how much
has reached an account, and how much is still sitting in the drawer?
"""

from __future__ import annotations

from ..config import Config, Palette
from ..layout import Col, SheetSpec
from ..sample_data import get as sample
from ..writer import date_check
from .common import (alert_cf, alert_chain, amount, date_num_col,
                     id_col, money_cf, month_col, pick, status_cf,
                     weekday_col, zero)

NAME = "Deposit Register"


def spec(cfg: Config) -> SheetSpec:
    return SheetSpec(
        name=NAME,
        title="Deposit Register",
        subtitle="Cash and online takings handed over to the office "
                 "or banked. Never counted as sales.",
        tab_color=Palette.deep,
        rows=cfg.row_count("deposits"),
        samples=sample("deposits", cfg),
        freeze_cols=3,
        help_text=(
            "One row every time money leaves the counter: the date, "
            "a reference, how much cash and how much online, and "
            "which account it went into. The reconciliation at the "
            "bottom of the Daily Summary compares this against what "
            "was collected."),
        extra_notes=[
            "A deposit is a transfer, not income. Nothing on this "
            "sheet is ever added to sales anywhere in the workbook - "
            "if it were, every rupee would be counted twice.",
            "Online collection usually needs no deposit row: the "
            "money is already in the account. Record one only when "
            "you are moving it between accounts, and the "
            "undeposited-online figure on the summary will tell you "
            "whether your school works that way.",
            "Keep the deposit slip number in the reference column. "
            "When the bank statement and this sheet disagree in "
            "August, that number is the only thing that will settle "
            "it.",
            "Verified means somebody has seen the money in the "
            "account, not just that the slip was written. Until it "
            "is ticked, the row still counts as deposited but the "
            "alert keeps asking.",
        ],
        columns=[
            Col("sr_no", "Sr. No.", 8, "int",
                formula='=IF({date}{r}="","",ROW()-4)'),
            id_col("date", "DepositPrefix",
                   digits=cfg.digits("deposit"), header="Deposit ID",
                   note="Generated."),
            Col("date", "Deposit date", 13, "date",
                validate=date_check(),
                note="The day the money was handed over or banked."),
            Col("reference", "Deposit reference", 20, "text",
                note="The slip number, the transfer reference, or "
                     "'handed to bursar, signed'. Something a second "
                     "person could trace."),
            Col("deposit_type", "Deposit type", 14, "text",
                validate=pick("DepositTypeList",
                              "Cash, online, or both in one slip."),
                note="Use 'Mixed' only when one slip really covers "
                     "both - otherwise two rows read better."),
            Col("cash_amount", "Cash deposited", 15, "money",
                validate=amount(0, 10000000,
                                "Notes and coin handed over."),
                cf=money_cf(),
                note="Leave at 0 for an online-only transfer."),
            Col("online_amount", "Online deposited", 16, "money",
                validate=amount(0, 10000000,
                                "Money moved between accounts."),
                cf=money_cf(),
                note="Only for online money being moved. Payments "
                     "that arrived in the account already do not "
                     "need a row."),
            Col("total", "Total deposit", 15, "money",
                formula=zero("date",
                             'ROUND(IFERROR({cash_amount}{r}*1,0)+'
                             'IFERROR({online_amount}{r}*1,0),2)'),
                cf=money_cf(),
                note="Cash plus online. The reconciliation adds this "
                     "column up."),
            Col("account", "Bank / account", 22, "text",
                validate=pick("AccountList",
                              "Where it went."),
                note="Which account or which officer. The list is on "
                     "the Settings tab."),
            Col("account_no", "Account number", 18, "text",
                note="Optional, and best kept as the last four "
                     "digits only."),
            Col("deposited_by", "Deposited by", 16, "text",
                validate=pick("StaffList", "Who took it in."),
                note="Who carried the money."),
            Col("received_by", "Received by", 16, "text",
                note="Who signed for it at the other end. A deposit "
                     "with nobody's name on it is an argument "
                     "waiting to happen."),
            Col("verified", "Verified", 10, "flag",
                validate=pick("YesNoList",
                              "Has it been seen in the account?"),
                note="Tick it once the statement shows it, not when "
                     "the slip is written."),
            Col("covers_from", "Covers from", 12, "date",
                validate=date_check(),
                note="Optional. The first day of takings this "
                     "deposit covers, for a weekly banking run."),
            Col("covers_to", "Covers to", 12, "date",
                validate=date_check(),
                note="The last day of takings in this deposit."),
            Col("remarks", "Remarks", 26, "wrap"),

            # ---- derived ------------------------------------------
            Col("is_verified", "Checked", 8, "int",
                formula=zero("date",
                             'IF({verified}{r}="Yes",1,0)'),
                hidden=True),
            Col("is_cash", "Cash row", 8, "int",
                formula=zero("date",
                             'IF(IFERROR({cash_amount}{r}*1,0)>0,1,0)'),
                hidden=True),
            Col("days_late", "Days to bank", 12, "int",
                formula=zero("date",
                             'IF({covers_to}{r}="",0,'
                             'MAX(0,{date}{r}-{covers_to}{r}))'),
                note="How long the money sat before it was banked. "
                     "Your target is on the Settings tab."),
            Col("status", "Status", 14, "status",
                formula='=IF({date}{r}="","",'
                        'IF({is_verified}{r}=1,"Verified",'
                        'IF(TodayDate-{date}{r}>7,"Unverified - old",'
                        '"Awaiting check")))',
                cf=status_cf(),
                hidden=True),
            date_num_col("date", "date_num"),
            month_col("date"),
            weekday_col("date"),
            Col("day_total", "Banked that day", 14, "money",
                formula=zero("date",
                             'ROUND(SUMIFS({total_first}:{total_last},'
                             '{date_num_first}:{date_num_last},'
                             '{date_num}{r}),2)'),
                hidden=True),
            Col("day_rank", "Day line", 8, "int",
                formula=zero("date",
                             'IF({date_num}{r}<>ReportDate,0,'
                             'COUNTIFS({date_num_first}:{date_num}{r},'
                             'ReportDate))'),
                hidden=True),
            Col("recent_rank", "Recent", 8, "int",
                formula=zero("date",
                             'COUNTIFS({date_num_first}:'
                             '{date_num_last},">"&{date_num}{r})+'
                             'COUNTIFS({date_num_first}:'
                             '{date_num}{r},{date_num}{r})'),
                hidden=True,
                note="1 = the newest deposit. The reconciliation "
                     "tab lists them in this order."),
            Col("dup_ref", "Same reference", 9, "int",
                formula=zero("date",
                             'IF({reference}{r}="",0,'
                             'COUNTIFS({reference_first}:'
                             '{reference_last},{reference}{r}))'),
                hidden=True),
            Col("alert", "What needs doing", 40, "wrap",
                formula=alert_chain("date", [
                    ('{total}{r}<=0',
                     "Add - a deposit of nothing is probably an "
                     "unfinished row"),
                    ('{reference}{r}=""',
                     "Missing - no deposit reference to trace this "
                     "by"),
                    ('{dup_ref}{r}>1',
                     "Duplicate - this reference is on another "
                     "deposit too"),
                    ('AND({is_verified}{r}=0,TodayDate-{date}{r}>7)',
                     "Check - deposited over a week ago and still "
                     "not verified against the account"),
                    ('AND({covers_from}{r}<>"",{covers_to}{r}<>"",'
                     '{covers_to}{r}<{covers_from}{r})',
                     "Check - the period this covers ends before it "
                     "starts"),
                    ('{days_late}{r}>DepositWithinDays',
                     "Overdue - this money sat longer than your "
                     "banking window before it went in"),
                    ('{received_by}{r}=""',
                     "Add - nobody is recorded as having received "
                     "it"),
                    ('{is_verified}{r}=0',
                     "Confirm - waiting to be seen on the account"),
                ], default="Verified"),
                cf=alert_cf()),
        ])
