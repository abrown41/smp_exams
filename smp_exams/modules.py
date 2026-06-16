"""
'L<N> modules' cell format.

Each summary sheet has a per-level 'L# modules' column holding one
line per module, in the form:

    MTH1011 (72P)
    MTH1015 (56PH)       # PH shows the actual recorded mark
    MTH1021 (38F)
    AMA3011 (ABSMc)      # ABS-only rows show the exam-board code

This module owns both halves of the protocol:

  * `format_module_list`  -- write the cell from a list of
    (code, display_value, unit, ebn, avg_mark) tuples
  * `parse_module_line`   -- read a single line back into
    (code, mark, ebn)
"""

import re


# Module-line format: '<CODE> (<mark><ebn>)' where <CODE> is e.g.
# 'MTH1011' and <ebn> is an optional trailing letter run (P, PH, F,
# etc.). ABS-only rows look like '<CODE> (<absent_code>)' where the
# parenthesised value is a pure alphabetic string instead of a mark.
MODULE_LINE_RE = re.compile(
    r'^([A-Z]{3,4}\d{3,4})\s*\((-?\d+(?:\.\d+)?)([A-Za-z]*)\)$')
ABS_LINE_RE = re.compile(
    r'^([A-Z]{3,4}\d{3,4})\s*\(([A-Za-z]+)\)$')


def _fmt_mark_for_display(m):
    """Render a mark as '40' or '38.5' (integers when possible)."""
    if isinstance(m, bool):
        return str(m)
    if isinstance(m, float):
        if m == int(m):
            return str(int(m))
        return f"{m:.1f}"
    return str(m)


def format_module_list(items):
    """Render a list of (code, display_value, unit, ebn, avg_mark)
    tuples as one entry per line.

    Numeric marks are followed by their result code (P, PH, F, ...).
    Non-numeric marks (ABS codes) already encode the result and are
    shown verbatim regardless of ebn. The unit and avg_mark fields
    are ignored by this formatter -- they are kept on the tuple for
    use by the rank-score and predominance calculations."""
    if not items:
        return ''
    out = []
    for item in items:
        # Be tolerant of older 3-/4-tuples in case anything calls in
        # with reduced shape.
        code = item[0]
        mark = item[1]
        ebn  = item[3] if len(item) >= 4 else None
        mark_str = _fmt_mark_for_display(mark)
        if isinstance(mark, (int, float)) and not isinstance(mark, bool):
            ebn_str = str(ebn).strip() if ebn is not None else ''
            out.append(f"{code} ({mark_str}{ebn_str})")
        else:
            out.append(f"{code} ({mark_str})")
    return '\n'.join(out)


def parse_module_line(line):
    """Parse one line of an 'L<N> modules' cell. Returns
    (code, mark, ebn) where mark is a number or None for absent rows.
    Returns (None, None, None) if the line doesn't match."""
    line = line.strip()
    m = MODULE_LINE_RE.match(line)
    if m:
        code, mark_s, ebn = m.group(1), m.group(2), m.group(3)
        try:
            mark = float(mark_s)
            if mark == int(mark):
                mark = int(mark)
        except ValueError:
            mark = None
        return code, mark, ebn
    m = ABS_LINE_RE.match(line)
    if m:
        return m.group(1), None, m.group(2)
    return None, None, None
