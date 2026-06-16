"""
External-summary spreadsheet reader.

Other schools (e.g. Physics) supply their grade rosters as a single
wide 'level summary' workbook with one row per student and one column
per module rather than per-module files. Both the populate_qsis and
level_summary scripts consume those workbooks, so the reader lives
here in the shared library.

Sheet layout (defaults can be overridden via the EXT_SUMMARY_*
constants):

    Row 1 : header row.
            col 1   'SIS User ID'
            col 2   'Student'
            col 3   'Pathway'
            col 4   'sub-path'
            col 5   (blank separator)
            col 6+  one module code per column (e.g. 'PHY4001',
                    'MTH4022', 'AMA4005'). Scanning stops at the
                    first non-module header.
    Rows 4+: one student per row, SIS User ID in col 1, marks in
            the module columns.

External marks become Mark/MarkResult pairs with a synthesised EBN:
'P' when the numeric mark >= EXT_SUMMARY_PASS_MIN, 'F' below.
Non-numeric strings ('P', 'NA', etc.) are written verbatim into
Mark with a blank EBN. Cells whose value begins with 'ABS'
(case-insensitive) are recognised as exam-board absent notes: the
original string is written into MarkResult and Mark is set to 'NA'.
"""

import os
import re
import glob

from openpyxl import load_workbook

from .qsis import is_empty


EXT_SUMMARY_SHEET_DEFAULT  = 'Summary'
EXT_SUMMARY_HEADER_ROW     = 1
EXT_SUMMARY_FIRST_DATA_ROW = 4
EXT_SUMMARY_ID_COL         = 1
EXT_SUMMARY_FIRST_MOD_COL  = 6
EXT_SUMMARY_MODULE_RE      = re.compile(r'^[A-Z]{3,4}\d{3,4}$')
EXT_SUMMARY_ABSENT_PREFIX  = 'ABS'
EXT_SUMMARY_ABSENT_MARK_PLACEHOLDER = 'NA'
EXT_SUMMARY_PASS_MIN       = 40


def _derive_ext_ebn(mark):
    """Derive the EBN/result code for an external-summary mark.
    'P' for numeric >= PASS_MIN, 'F' for numeric below, None for
    non-numeric strings."""
    if mark is None or isinstance(mark, bool):
        return None
    if isinstance(mark, (int, float)):
        return 'P' if mark >= EXT_SUMMARY_PASS_MIN else 'F'
    if isinstance(mark, str):
        s = mark.strip()
        if not s:
            return None
        try:
            f = float(s)
            return 'P' if f >= EXT_SUMMARY_PASS_MIN else 'F'
        except ValueError:
            return None
    return None


def read_external_summary(filepath, sheet_name=EXT_SUMMARY_SHEET_DEFAULT):
    """Read one wide-format external-summary sheet. Returns
    ({(sno, module_code): (mark, ebn)}, n_students_seen)."""
    try:
        wb = load_workbook(filepath, data_only=True, read_only=True)
    except Exception as e:
        print(f"  Error opening {filepath}: {e}")
        return {}, 0

    if sheet_name not in wb.sheetnames:
        print(f"  '{sheet_name}' sheet not found in {filepath} "
              f"(sheets: {wb.sheetnames[:5]}...)")
        wb.close()
        return {}, 0

    ws = wb[sheet_name]
    header = next(ws.iter_rows(min_row=EXT_SUMMARY_HEADER_ROW,
                               max_row=EXT_SUMMARY_HEADER_ROW,
                               values_only=True), None)
    if not header:
        wb.close()
        return {}, 0

    module_cols = []
    for col_idx in range(EXT_SUMMARY_FIRST_MOD_COL - 1, len(header)):
        h = header[col_idx]
        if not isinstance(h, str):
            break
        code = h.strip().upper().replace(' ', '')
        if not EXT_SUMMARY_MODULE_RE.match(code):
            break
        module_cols.append((col_idx, code))

    if not module_cols:
        print(f"  No module-code columns found in '{sheet_name}' of {filepath}")
        wb.close()
        return {}, 0

    data = {}
    students_seen = 0
    for row in ws.iter_rows(min_row=EXT_SUMMARY_FIRST_DATA_ROW,
                            values_only=True):
        if row is None:
            continue
        sid_val = row[EXT_SUMMARY_ID_COL - 1] \
            if len(row) >= EXT_SUMMARY_ID_COL else None
        if sid_val is None:
            continue
        try:
            sid = int(str(sid_val).strip())
        except (TypeError, ValueError):
            continue
        if not re.match(r'^4\d{7}$', str(sid)):
            continue
        students_seen += 1
        for col_idx, mod_code in module_cols:
            if col_idx >= len(row):
                continue
            mark_val = row[col_idx]
            if is_empty(mark_val):
                continue
            if (isinstance(mark_val, str)
                    and mark_val.strip().upper().startswith(
                        EXT_SUMMARY_ABSENT_PREFIX)):
                data[(sid, mod_code)] = (
                    EXT_SUMMARY_ABSENT_MARK_PLACEHOLDER,
                    mark_val.strip())
                continue
            ebn = _derive_ext_ebn(mark_val)
            data[(sid, mod_code)] = (mark_val, ebn)

    wb.close()
    return data, students_seen


def _expand_external_paths(paths):
    """Expand each path (file or directory) into a flat sorted list
    of actual .xlsx files to read. Lock-file shadows are filtered."""
    files = []
    for p in paths:
        if not os.path.exists(p):
            print(f"  Warning: external-summary path '{p}' not found - "
                  f"skipping")
            continue
        if os.path.isdir(p):
            found = sorted(glob.glob(os.path.join(p, '*.xlsx')),
                           key=lambda f: os.path.basename(f).lower())
            found = [f for f in found
                     if not os.path.basename(f).startswith('~$')]
            if not found:
                print(f"  Warning: no .xlsx files found in directory '{p}'")
                continue
            files.extend(found)
        else:
            files.append(p)
    return files


def read_all_external_summaries(paths, sheet_name=EXT_SUMMARY_SHEET_DEFAULT):
    """Read every external-summary spreadsheet in <paths>, where each
    path may be a file or a directory of files. Returns
    {(sno, module_code): (mark, ebn)}."""
    merged = {}
    if not paths:
        return merged
    files = _expand_external_paths(paths)
    if not files:
        return merged
    print(f"\n=== Reading external-summary sheet '{sheet_name}' "
          f"from {len(files)} file(s) ===")
    for filepath in files:
        data, n_students = read_external_summary(filepath, sheet_name)
        print(f"  {os.path.basename(filepath)}: "
              f"{n_students} student rows -> {len(data)} mark entries")
        merged.update(data)
    return merged
