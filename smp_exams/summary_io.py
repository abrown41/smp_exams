"""
Readers for summary workbooks produced by `level_summary.py`.

Used by both `level_overview.py` and `gender_analysis.py`. The
workbook contains the original L1..L4 sheets passed through from QSIS
plus our new L1_summary..L4_summary sheets, so the same file path
provides admit-term lookups (from the raw L# sheet) and per-student
summary rows (from the L<level>_summary sheet).
"""

import re

from openpyxl import load_workbook


def read_summary_rows(path_or_wb, level):
    """Return [{header: value, ...}, ...] for the L<level>_summary
    sheet. Accepts either a workbook path or an already-open
    workbook (read-only is fine)."""
    own_wb = False
    if isinstance(path_or_wb, str):
        wb = load_workbook(path_or_wb, read_only=True, data_only=True)
        own_wb = True
    else:
        wb = path_or_wb
    sheet_name = f'L{level}_summary'
    if sheet_name not in wb.sheetnames:
        if own_wb:
            wb.close()
        raise ValueError(
            f"'{sheet_name}' sheet not found in summary workbook")
    ws = wb[sheet_name]
    header = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True)))
    rows = [dict(zip(header, r))
            for r in ws.iter_rows(min_row=2, values_only=True)]
    if own_wb:
        wb.close()
    return rows


def read_admit_terms(path, level):
    """Return {sid: admit_term} from the raw QSIS L<level> sheet.
    Returns {} if the sheet (or its expected columns) cannot be
    found."""
    out = {}
    if not path:
        return out
    wb = load_workbook(path, read_only=True, data_only=True)
    sheet_name = f'L{level}'
    if sheet_name not in wb.sheetnames:
        wb.close()
        return out
    ws = wb[sheet_name]
    hdr = [c.value for c in ws[2]]
    try:
        col_id    = hdr.index('ID') + 1
        col_admit = hdr.index('Admit Term') + 1
    except ValueError:
        wb.close()
        return out
    for row in ws.iter_rows(min_row=3, values_only=True):
        if not row or len(row) < max(col_id, col_admit):
            continue
        try:
            sid = int(str(row[col_id - 1]).strip())
        except (TypeError, ValueError):
            continue
        if not re.match(r'^4\d{7}$', str(sid)):
            continue
        if sid not in out:
            out[sid] = row[col_admit - 1]
    wb.close()
    return out


_CURRENT_TERM_RE = re.compile(r'Term\s*=\s*(\d{4})')


def read_current_term(path):
    """Return the current academic term encoded in the QSIS A1
    metadata string (e.g. 'Term=2251'). Falls back to the max Admit
    Term seen across any L# sheet, then to None."""
    if not path:
        return None
    wb = load_workbook(path, read_only=True, data_only=True)
    for sn in ('L1', 'L2', 'L3', 'L4'):
        if sn not in wb.sheetnames:
            continue
        a1 = wb[sn]['A1'].value
        if isinstance(a1, str):
            m = _CURRENT_TERM_RE.search(a1)
            if m:
                wb.close()
                return m.group(1)
    best = None
    for sn in ('L1', 'L2', 'L3', 'L4'):
        if sn not in wb.sheetnames:
            continue
        ws = wb[sn]
        hdr = [c.value for c in ws[2]]
        if 'Admit Term' not in hdr:
            continue
        col_admit = hdr.index('Admit Term') + 1
        for row in ws.iter_rows(min_row=3, values_only=True):
            v = row[col_admit - 1] if len(row) >= col_admit else None
            if v is None:
                continue
            s = str(v).strip()
            if s.isdigit() and (best is None or s > best):
                best = s
    wb.close()
    return best
