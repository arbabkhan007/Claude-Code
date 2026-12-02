"""`Print Receipt` - the slip that goes across the counter.

Pick a Sale ID at the top and the receipt fills itself in: the
school's name, the student, the class, the size, the price, what was
paid at the time, everything paid since, and what is still owed. If
the family has overpaid it says so, in words, because a credit a
parent does not know about is a complaint waiting to happen.

Two copies print on one page - one for the parent, one for the file.
"""

from __future__ import annotations

from ..config import Config, Palette, RECEIPT_NOTE
from ..layout import Registry
from ..writer import SheetWriter, list_from

NAME = "Print Receipt"
LAST_COL = 7
HISTORY_LINES = 5


def _field(key: str) -> str:
    """A text field off the chosen sale."""
    return (f'=IF(PrintSale="","",IFERROR(INDEX([[Sales Entry.{key}]],'
            f'MATCH(PrintSale,[[Sales Entry.id]],0))&"",""))')


def _num(key: str) -> str:
    """A numeric field off the chosen sale."""
    return f"={_raw(key)}"


def _raw(key: str) -> str:
    """The same lookup without the leading `=`, for nesting."""
    return (f'IF(PrintSale="","",IFERROR(INDEX([[Sales Entry.{key}]],'
            f'MATCH(PrintSale,[[Sales Entry.id]],0))*1,0))')


def _raw_text(key: str) -> str:
    """A text lookup without the leading `=`, for nesting."""
    return (f'IFERROR(INDEX([[Sales Entry.{key}]],'
            f'MATCH(PrintSale,[[Sales Entry.id]],0))&"","")')


def build(book, fmts, cfg: Config, reg: Registry) -> SheetWriter:
    s = SheetWriter(book, fmts, cfg, reg, NAME,
                    tab_color=Palette.accent)

    s.banner("Print Receipt",
             "Pick a sale. The receipt below fills itself in and "
             "prints on one page.",
             LAST_COL)
    s.set_col(0, 0, 22)
    s.set_col(1, 2, 20)
    s.set_col(3, 3, 16)
    s.set_col(4, LAST_COL, 16)

    row = 4
    row = s.field(row, "Sale ID to print", None, name="PrintSale",
                  validate=list_from("SaleIDList"), help_col=5,
                  help_text="Pick the sale. It is the ID in column B "
                            "of the Sales Entry tab.")
    row += 1
    row = s.note(
        row,
        "Everything below is pulled from the sale you picked. "
        "Nothing here is typed, so a receipt reprinted in March "
        "shows the payments made since - which is usually exactly "
        "what the parent is asking about.",
        LAST_COL, height=30)
    row += 1

    print_top = row

    # ---------------------------------------------------- the head --
    s.merge(row, 0, LAST_COL, "=SchoolName", fmts.chrome("print_title"))
    row += 1
    s.merge(row, 0, LAST_COL,
            '=SchoolAddress&", "&SchoolCity&"   |   "&SchoolPhone&'
            '"   |   "&SchoolEmail', fmts.chrome("note"))
    row += 1
    s.merge(row, 0, LAST_COL, '="SPORTS UNIFORM RECEIPT"',
            fmts.chrome("print_sub"))
    row += 2

    s.write(row, 0, "Receipt no.", fmts.chrome("form_label"))
    s.merge(row, 1, 2, '=IF(PrintSale="","",PrintSale)',
            fmts.chrome("form_value"))
    s.write(row, 4, "Date", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL,
            '=IF(PrintSale="","",IFERROR(TEXT(INDEX('
            '[[Sales Entry.date]],MATCH(PrintSale,'
            '[[Sales Entry.id]],0)),"d mmmm yyyy"),""))',
            fmts.chrome("form_value"))
    row += 1
    s.write(row, 0, "Student name", fmts.chrome("form_label"))
    s.merge(row, 1, 2, _field("student"), fmts.chrome("form_value"))
    s.write(row, 4, "Session", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL, "=SessionName", fmts.chrome("form_value"))
    row += 1
    s.write(row, 0, "Class", fmts.chrome("form_label"))
    s.merge(row, 1, 2,
            '=IF(PrintSale="","",IFERROR(INDEX([[Sales Entry.class]],'
            'MATCH(PrintSale,[[Sales Entry.id]],0))&" - "&'
            'INDEX([[Sales Entry.section]],MATCH(PrintSale,'
            '[[Sales Entry.id]],0)),""))', fmts.chrome("form_value"))
    s.write(row, 4, "Issued by", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL, "=InChargeName",
            fmts.chrome("form_value"))
    row += 2

    # -------------------------------------------------- the item ----
    s.table_head(row, 0,
                 ["Item", "Size", "Qty", "Unit price", "Amount"],
                 widths=[30, 10, 8, 16, 16])
    head = row
    s.formula(head + 1, 0, '=IF(PrintSale="","",ItemName)',
              fmts.calc("text"))
    s.formula(head + 1, 1, _num("size"), fmts.calc("int"))
    s.formula(head + 1, 2, _num("quantity"), fmts.calc("int"))
    s.formula(head + 1, 3, _num("unit_price"), fmts.calc("money"))
    s.formula(head + 1, 4, _num("sale_value"), fmts.calc("money"))
    for extra in range(2, 4):
        for col in range(5):
            s.write(head + extra, col, None,
                    fmts.chrome("form_line"))
    row = head + 4

    s.calc_row(row, 0,
               ["Total", "", "", "", _num("sale_value")],
               styles=["total_label", "text", "text", "text",
                       "money"])
    row += 1
    s.calc_row(row, 0,
               ["Paid at the counter", "", "", "", _num("received")],
               styles=["label", "text", "text", "text", "money"])
    row += 1
    s.calc_row(row, 0,
               ["Paid since", "", "", "", _num("paid_later")],
               styles=["label", "text", "text", "text", "money"])
    row += 1
    s.calc_row(row, 0,
               ["Total received", "", "", "", _num("paid_total")],
               styles=["label_bold", "text", "text", "text", "money"])
    row += 1
    balance_row = row
    s.calc_row(row, 0,
               ["Balance", "", "", "", _num("balance")],
               styles=["total_label", "text", "text", "text",
                       "money"])
    s.cf(f"E{balance_row + 1}",
         {"type": "cell", "criteria": ">", "value": 0, "fmt": "bad"})
    s.cf(f"E{balance_row + 1}",
         {"type": "cell", "criteria": "<", "value": 0, "fmt": "warn"})
    s.cf(f"E{balance_row + 1}",
         {"type": "cell", "criteria": "=", "value": 0, "fmt": "good"})
    row += 2

    # ------------------------------------------------ the sentence --
    owed = ('IFERROR(INDEX([[Sales Entry.balance]],'
            'MATCH(PrintSale,[[Sales Entry.id]],0))*1,0)')
    s.merge(row, 0, LAST_COL,
            '=IF(PrintSale="","",'
            f'IF({owed}>RoundingTolerance,'
            '"Balance outstanding: "&CurrencySign&" "&'
            f'TEXT({owed},"#,##0.00")&'
            '". Please settle at the uniform counter.",'
            f'IF({owed}<-OverpayTolerance,'
            '"Overpaid by "&CurrencySign&" "&'
            f'TEXT(-{owed},"#,##0.00")&'
            '" - this amount is held as credit and is refundable at '
            'the accounts office.",'
            '"Paid in full. Thank you.")))',
            fmts.chrome("note_box"))
    s.row_height(row, 32)
    row += 1
    s.merge(row, 0, LAST_COL,
            '=IF(PrintSale="","","Payment method: "&'
            f'{_raw_text("method")}&'
            f'IF({_raw_text("txn_id")}=""," ",'
            f'" | Reference: "&{_raw_text("txn_id")}))',
            fmts.chrome("note"))
    row += 2

    # ------------------------------------------- payments against it --
    s.merge(row, 0, LAST_COL, "Payments received against this sale",
            fmts.chrome("subsection"))
    row += 1
    s.table_head(row, 0,
                 ["#", "Date", "Payment ID", "Type", "Amount",
                  "Method", "Reference"],
                 widths=[5, 14, 13, 14, 14, 11, 18])
    head = row
    s.formula(head + 1, 0, '=IF(PrintSale="","",1)',
              fmts.chrome("line_number"))
    s.formula(head + 1, 1,
              '=IF(PrintSale="","",IFERROR(INDEX([[Sales Entry.date]],'
              'MATCH(PrintSale,[[Sales Entry.id]],0)),""))',
              fmts.calc("date"))
    s.formula(head + 1, 2, '=IF(PrintSale="","","At the counter")',
              fmts.calc("text"))
    s.formula(head + 1, 3, '=IF(PrintSale="","","Payment")',
              fmts.calc("text"))
    s.formula(head + 1, 4, _num("received"), fmts.calc("money"))
    s.formula(head + 1, 5, _field("method"), fmts.calc("text"))
    s.formula(head + 1, 6, _field("txn_id"), fmts.calc("text"))

    for n in range(1, HISTORY_LINES + 1):
        line = head + 1 + n
        s.formula(line, 0,
                  f'=IF(COUNTIFS([[Payment History.sale]],PrintSale,'
                  f'[[Payment History.sale_seq]],{n})=0,"",{n + 1})',
                  fmts.chrome("line_number"))
        pick = (f'MATCH(PrintSale&"|"&{n},'
                f'[[Payment History.sale_key]],0)')
        s.formula(line, 1,
                  f'=IFERROR(INDEX([[Payment History.date]],{pick}),'
                  f'"")', fmts.calc("date"))
        s.formula(line, 2,
                  f'=IFERROR(INDEX([[Payment History.id]],{pick})&"",'
                  f'"")', fmts.calc("id"))
        s.formula(line, 3,
                  f'=IFERROR(INDEX([[Payment History.entry_type]],'
                  f'{pick})&"","")', fmts.calc("text"))
        s.formula(line, 4,
                  f'=IFERROR(INDEX([[Payment History.signed]],'
                  f'{pick})*1,"")', fmts.calc("money"))
        s.formula(line, 5,
                  f'=IFERROR(INDEX([[Payment History.method]],'
                  f'{pick})&"","")', fmts.calc("text"))
        s.formula(line, 6,
                  f'=IFERROR(INDEX([[Payment History.txn_id]],'
                  f'{pick})&"","")', fmts.calc("text"))
    row = head + HISTORY_LINES + 3

    # ------------------------------------------------ the signature --
    s.write(row, 0, "Received by", fmts.chrome("form_label"))
    s.merge(row, 1, 3, None, fmts.chrome("form_line"))
    s.write(row, 4, "Parent signature", fmts.chrome("form_label"))
    s.merge(row, 5, LAST_COL, None, fmts.chrome("form_line"))
    row += 2
    s.merge(row, 0, LAST_COL, RECEIPT_NOTE, fmts.chrome("note"))
    s.row_height(row, 30)
    row += 1
    s.merge(row, 0, LAST_COL,
            '="Keep this receipt. Quote receipt number "&'
            'IF(PrintSale="","___",PrintSale)&'
            '" for any question about this purchase."',
            fmts.chrome("note"))
    print_bottom = row

    s.ws.print_area(print_top, 0, print_bottom, LAST_COL)
    s.finish(freeze_row=4, gridlines=False, fit_width=True)
    s.protect()
    return s
