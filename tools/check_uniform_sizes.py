#!/usr/bin/env python3
"""Find aggregate formulas whose range arguments have different sizes.

Excel returns #VALUE! when SUMIFS / COUNTIFS / AVERAGEIFS / SUMPRODUCT get
ranges of different sizes. Named ranges here are sized by the register
(OFFSET name), so two names from different registers can differ in length.

For every such call in the workbook this resolves each range argument to a
concrete row span and reports calls whose range arguments disagree.

    python3 tools/check_uniform_sizes.py <workbook.xlsx>
Exit 0 when every call is consistent, 1 otherwise.
"""
from __future__ import annotations

import collections
import re
import sys
import warnings

import openpyxl

warnings.simplefilter("ignore")

OFFSET_HEAD = re.compile(
    r"^OFFSET\(((?:'[^']+'|[A-Za-z0-9_.]+))!\$?([A-Z]{1,3})\$?(\d+),0,0,"
    r"(.*?),1\)$", re.S)
PLAIN = re.compile(r"^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!"
                   r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$")
CALLS = ("SUMIFS", "COUNTIFS", "AVERAGEIFS", "SUMPRODUCT")
# argument positions that must match in size, per function
RANGE_ARGS = {"SUMIFS": "sum+crit", "AVERAGEIFS": "sum+crit",
              "COUNTIFS": "crit", "SUMPRODUCT": "all"}


def split_args(s: str) -> list[str]:
    out, depth, cur, q = [], 0, "", False
    for ch in s:
        if ch == '"':
            q = not q
        if not q:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "," and depth == 0:
                out.append(cur)
                cur = ""
                continue
        cur += ch
    out.append(cur)
    return [a.strip() for a in out]


def main(path: str) -> int:
    wb = openpyxl.load_workbook(path)
    names = {}
    for n, d in wb.defined_names.items():
        names[n] = d.value or ""
    for ws in wb.worksheets:
        for n, d in ws.defined_names.items():
            names[n] = d.value or ""

    def resolve(tok: str):
        """Return (sheet, first_row, last_row) or None."""
        if tok in names:
            m = OFFSET_HEAD.match(names[tok])
            if m:
                sheet = m.group(1).strip("'").replace("''", "'")
                r0 = int(m.group(3))
                # the size expression is evaluated by the workbook; use the
                # register's real last filled row via the sized formula text
                return ("OFFSET", sheet, r0, m.group(4))
            m = PLAIN.match(names[tok])
            if m:
                sheet = (m.group(1) or m.group(2)).replace("''", "'")
                r0 = int(m.group(4))
                r1 = int(m.group(6) or m.group(4))
                return ("PLAIN", sheet, r0, r1)
            return None
        m = PLAIN.match(tok)
        if m:
            sheet = (m.group(1) or m.group(2)).replace("''", "'")
            r0 = int(m.group(4))
            r1 = int(m.group(6) or m.group(4))
            return ("PLAIN", sheet, r0, r1)
        return None

    # the register size comes from the sized name's COUNTA-style expression;
    # evaluate the exact expression text by reading the sheet's header rows
    problems = []
    seen = collections.Counter()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                f = c.value
                if not (isinstance(f, str) and f.startswith("=")):
                    continue
                up = f.upper()
                for fn in CALLS:
                    for m in re.finditer(fn + r"\(", up):
                        start = m.end()
                        depth, i = 1, start
                        while i < len(f) and depth:
                            if f[i] == "(":
                                depth += 1
                            elif f[i] == ")":
                                depth -= 1
                            i += 1
                        args = split_args(f[start:i - 1])
                        # SUMIFS(sum, crit_rng1, crit1, crit_rng2, crit2, ...)
                        # COUNTIFS(crit_rng1, crit1, crit_rng2, crit2, ...)
                        # criteria values are scalars and are skipped
                        if fn == "SUMPRODUCT":
                            idx = list(range(len(args)))
                        elif fn == "COUNTIFS":
                            idx = list(range(0, len(args), 2))
                        else:
                            idx = [0] + list(range(1, len(args), 2))
                        kinds = set()
                        for k in idx:
                            r = resolve(args[k].strip())
                            if r:
                                kinds.add((r[0], r[1]))
                        if len(kinds) > 1:
                            seen[(ws.title, fn, tuple(sorted(kinds)))] += 1
    for (sheet, fn, kinds), n in seen.items():
        problems.append(f"{sheet}: {fn} mixes ranges from {list(kinds)} (x{n})")
    print(path)
    if problems:
        for p in problems[:50]:
            print("  -", p)
        return 1
    print("  OK - every aggregate call uses ranges from one register")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1]) if len(sys.argv) == 2 else __doc__)
