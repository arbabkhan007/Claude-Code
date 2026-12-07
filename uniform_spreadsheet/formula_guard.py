"""Stop a typed word in a number cell from breaking every total.

Excel answers ``#VALUE!`` to ``"500/-" + 0``. One such entry - a
pasted "Rs 500", a stray "2 sets" in an amount column - therefore turns
the row's own totals into errors, and every ``SUM`` that reads that
column (the Dashboard, the Student Search, the Daily Summary) into an
error with it. Validation on the input cells stops typing, but a paste
goes straight past it.

The rule here is small and applied to every formula the workbook writes:

* a reference to a cell **in the same row** that sits next to an
  arithmetic operator (``+ - * /``) is written as ``N(reference)``;
* ``N()`` gives the number for a number, ``0`` for text, and passes an
  error straight through, so a real formula error still shows;
* references to other rows, to other sheets, inside ranges, and in
  comparisons or lookups are left alone - text there is meaningful
  (a Sale ID, a class name) and must not be turned into zero.

The Dashboard counts the text entries so nothing is silently dropped
(see ``dashboard.py``, "typed as text").
"""

from __future__ import annotations

import re

# A same-row cell reference, not part of a longer name, not followed by
# "(" (a function), "!" (another sheet) or ":" (a range). Preceded by ":"
# too so the second half of a range is never mistaken for a single cell.
_REF = re.compile(
    r"(?<![A-Za-z0-9_.!$':])(\$?)([A-Z]{1,3})(\$?)(\d+)"
    r"(?![\d(!:A-Za-z_])")
_OPERATOR = "+-*/"


def _string_spans(text: str):
    """Spans of double-quoted literals, which are never rewritten."""
    spans, i = [], 0
    while i < len(text):
        if text[i] == '"':
            j = i + 1
            while j < len(text):
                if text[j] == '"':
                    if j + 1 < len(text) and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            spans.append((i, j + 1))
            i = j + 1
        else:
            i += 1
    return spans


def guard_formula(text: str, row: int) -> str:
    """Return ``text`` with same-row arithmetic operands wrapped in ``N()``.

    ``row`` is the 1-based row the formula is written to.
    """
    if not text or not text.startswith("="):
        return text
    strings = _string_spans(text)

    def inside_string(pos: int) -> bool:
        return any(a <= pos < b for a, b in strings)

    out, last = [], 0
    for match in _REF.finditer(text):
        if inside_string(match.start()):
            continue
        if int(match.group(4)) != row:
            continue
        before = text[:match.start()].rstrip()
        after = text[match.end():].lstrip()
        left_op = before[-1:] in _OPERATOR and before != ""
        right_op = after[:1] in _OPERATOR and after != ""
        if not (left_op or right_op):
            continue
        out.append(text[last:match.start()])
        out.append("N(" + match.group(0) + ")")
        last = match.end()
    out.append(text[last:])
    return "".join(out)


class GuardedSheet:
    """Proxy for an XlsxWriter worksheet that guards every formula.

    Everything except ``write_formula`` is passed straight through, so the
    rest of the writer is unchanged.
    """

    def __init__(self, worksheet):
        self._ws = worksheet

    def write_formula(self, row, col, formula, cell_format=None, value=0):
        return self._ws.write_formula(
            row, col, guard_formula(formula, row + 1), cell_format, value)

    def __getattr__(self, name):
        return getattr(self._ws, name)
