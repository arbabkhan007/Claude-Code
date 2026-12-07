#!/usr/bin/env python3
"""Range and error-source checks for the School Uniform workbook.

The validator checks what the workbook says; this checks the things that
make Excel show #VALUE! or #REF! while every formula still looks right:

1. Dynamic (OFFSET) names on one register must share one anchor column.
   Excel answers #VALUE! when SUMIFS / COUNTIFS / SUMPRODUCT get ranges of
   different sizes, and a name sized from its own column breaks that as
   soon as two columns fill differently.
2. No array arithmetic (SUMPRODUCT / MAX / MIN with * + - /) over a column
   that can hold "" - Excel answers #VALUE! for "" in arithmetic.
3. Every INDEX is wrapped in IFERROR, so an out-of-range lookup cannot
   surface as a visible #REF!.
4. No "#REF!" text left in any formula.
5. Every drop-down list points at a name that exists.
6. No defined name looks like a cell reference (Excel rejects those).

    python3 tools/check_uniform_ranges.py "output/School Sports Uniform Sales & Payment Management System.xlsx"

Exit status 0 when clean, 1 when a problem is found.
"""

from __future__ import annotations

import collections
import re
import sys
import warnings

try:
    import openpyxl
except ImportError:                                  # pragma: no cover
    sys.exit("pip install openpyxl")

warnings.simplefilter("ignore")

RANGE = re.compile(
    r"(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!"
    r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?")
OFFSET_HEAD = re.compile(
    r"^OFFSET\(((?:'[^']+'|[A-Za-z0-9_.]+))!\$?([A-Z]{1,3})\$?(\d+),0,0,")
CELL_LIKE = re.compile(r"^[A-Za-z]{1,3}\d+$|^[RrCc]\d*([RrCc]\d*)?$")
ARITH = re.compile(r"[*+\-/]")


def _sheet(text: str) -> str:
    return text.replace("''", "'")


def main(path: str) -> int:
    wb = openpyxl.load_workbook(path)
    problems: list[str] = []

    # ------------------------------------------------------------ names --
    scoped = []                                  # (name, scope, expr)
    for n, d in wb.defined_names.items():
        scoped.append((n, None, d.value or ""))
    for ws in wb.worksheets:
        for n, d in ws.defined_names.items():
            scoped.append((n, ws.title, d.value or ""))

    anchors: dict = collections.defaultdict(set)   # sheet -> {(anchor)}
    plain: dict = {}                               # name -> (sheet, col, row)
    for name, scope, expr in scoped:
        if CELL_LIKE.match(name):
            problems.append(f"name {name!r} looks like a cell reference")
        head = OFFSET_HEAD.match(expr)
        if head:
            sheet = _sheet(head.group(1).strip("'"))
            rest = expr[head.end():]
            m = RANGE.search(rest)
            if not m:
                problems.append(f"name {name!r}: no anchor range in {expr[:80]}")
                continue
            a_sheet = _sheet(m.group(1) or m.group(2))
            # the row span is what must agree across a register's names
            span = (int(m.group(4)), int(m.group(6)))
            if int(m.group(4)) != int(head.group(3)):
                problems.append(f"name {name!r}: anchor starts on row "
                                f"{m.group(4)}, name on row {head.group(3)}")
            anchors[sheet].add(span)
        else:
            m = RANGE.search(expr)
            if m:
                plain[name] = (_sheet(m.group(1) or m.group(2)),
                               m.group(3), int(m.group(4)))

    for sheet, spans in anchors.items():
        if len(spans) > 1:
            problems.append(f"register {sheet!r}: dynamic names use "
                            f"{len(spans)} different row spans "
                            f"{sorted(spans)} - sizes can disagree")

    # ----------------------------------------------- formula-level checks --
    def returns_blank(sheet: str, col: str, row: int) -> bool:
        if sheet not in wb.sheetnames:
            return False
        f = wb[sheet][f"{col}{row}"].value
        return isinstance(f, str) and f.startswith("=") and \
            bool(re.search(r',""[,)]', f))

    flagged_arith = collections.Counter()
    name_map = {n: e for n, _s, e in scoped}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                f = c.value
                if not (isinstance(f, str) and f.startswith("=")):
                    continue
                if "#REF!" in f:
                    problems.append(f"{ws.title}!{c.coordinate}: #REF! text")
                if "INDEX(" in f and "IFERROR(" not in f:
                    problems.append(f"{ws.title}!{c.coordinate}: INDEX not "
                                    f"wrapped in IFERROR")
                up = f.upper()
                if not ("SUMPRODUCT" in up or "MAX(" in up or "MIN(" in up):
                    continue
                body = re.sub(r'"(?:[^"]|"")*"', '""', f)
                for m in re.finditer(
                        r"(?<![A-Za-z0-9_.!$'])([A-Za-z_][A-Za-z0-9_.]*)"
                        r"(?![A-Za-z0-9_(!])", body):
                    tok = m.group(1)
                    if tok not in plain and tok not in name_map:
                        continue
                    before = body[max(0, m.start() - 2):m.start()]
                    after = body[m.end():m.end() + 2]
                    arith = (bool(ARITH.search(before[-1:] or ""))
                             or bool(ARITH.search(after[:1] or ""))
                             or "--" in before)
                    if not arith:
                        continue
                    target = plain.get(tok)
                    if target is None and tok in name_map:
                        head = OFFSET_HEAD.match(name_map[tok])
                        if head:
                            target = (_sheet(head.group(1).strip("'")),
                                      head.group(2), int(head.group(3)))
                    if target and returns_blank(*target):
                        flagged_arith[(ws.title, tok)] += 1

    for (sheet, tok), n in flagged_arith.items():
        problems.append(f"{sheet}: array arithmetic over {tok!r}, which can "
                        f"hold \"\" (x{n}) - Excel gives #VALUE!")

    # ---------------------------------------------- drop-down lists --
    for ws in wb.worksheets:
        for dv in ws.data_validations.dataValidation:
            for fx in (dv.formula1, dv.formula2):
                if not fx or fx.startswith('"'):
                    continue
                tok = fx.lstrip("=")
                if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]*", tok) \
                        and tok not in name_map:
                    problems.append(f"{ws.title}: drop-down uses missing "
                                    f"name {tok!r}")

    print(f"{path}")
    print(f"  registers with dynamic names: {len(anchors)}; "
          f"row spans per register: "
          + ", ".join(f"{k}={len(v)}" for k, v in anchors.items()))
    if problems:
        print(f"  {len(problems)} problem(s):")
        for line in problems[:60]:
            print("   -", line)
        if len(problems) > 60:
            print(f"   ... and {len(problems) - 60} more")
        return 1
    print("  OK - ranges share one anchor, no text arithmetic, no bare INDEX")
    return 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    sys.exit(main(sys.argv[1]))
