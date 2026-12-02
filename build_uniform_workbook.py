#!/usr/bin/env python3
"""Build the School Sports Uniform Sales & Payment Management System.

    python3 build_uniform_workbook.py
    python3 build_uniform_workbook.py --blank -o blank.xlsx
"""

import sys

from uniform_spreadsheet.cli import main

if __name__ == "__main__":
    sys.exit(main())
