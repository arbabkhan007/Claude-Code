"""School Sports Uniform Sales & Payment Management System.

A seventeen tab Excel workbook for a school uniform counter: student
sales, a size-wise price list that every sale reads, part payments
recorded without overwriting the original sale, cash and online
collection, deposit reconciliation, stock that is calculated rather
than typed, printable receipts and daily reports.

    from uniform_spreadsheet import build_workbook
    build_workbook("School Uniform Sales Manager.xlsx")
"""

from .build import build_workbook
from .config import PRODUCT_NAME, VERSION, Config

__all__ = ["build_workbook", "Config", "PRODUCT_NAME", "VERSION"]
