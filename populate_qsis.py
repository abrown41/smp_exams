#!/usr/bin/env python3
"""
populate_qsis.py

Read individual module-result spreadsheets (as produced by the School's
grade roster / module-marks template) and fill in the gaps in a
qsis_report.xlsx export. Rows in the qsis report that describe a module
the student has not yet been marked on have empty Mark/MarkResult cells
-- this script populates those cells from the Main sheet of the
matching module spreadsheet, and fills in empty Resit/ResitResult cells
from the Supplementary sheet when present.

Individual module spreadsheets (e.g. MTH1015_GradeRoster_Jan25.xlsx)
are expected to contain:
    'Main' sheet:          primary exam results
    'Supplementary' sheet: resit results (same layout as Main; may
                           be a blank template until resits are marked)

Within each of those sheets:
    A1      : module code
    Row 40  : header row
    Row 41+ : one row per student with
              A = name, B = student_no (8-digit 4xxxxxxx),
              C = mark, D = EBN (pass/fail code)

Other schools (e.g. Physics) supply their grade rosters as a single
wide 'level summary' workbook with one row per student and one column
per module rather than per-module files. This script accepts those via
`-x / --external-summary PATH` (repeatable). PATH may be either a
single .xlsx file OR a directory containing one or more .xlsx files
(all matching files in the directory are read; lock-files are
ignored). The sheet to read defaults to 'Summary'; override globally
with `--external-sheet NAME`.

External-summary sheet layout (cols 1..4 student metadata, col 5
blank, cols 6+ one module code per column):
    Row 1   : header row.
              col 1 'SIS User ID'
              col 2 'Student'
              col 3 'Pathway'
              col 4 'sub-path'
              col 5 blank (separator)
              col 6+: one module code per column
    Rows 4+ : one student per row.

External marks are written into Mark/MarkResult using a synthesised
EBN: 'P' when the numeric mark >= 40, 'F' when below. Non-numeric
strings ('P', 'NA', etc.) are written verbatim into Mark with a blank
EBN. Cells whose value is a string starting with 'ABS' (case-
insensitive) are treated as exam-board absent notes: the original
string is written into MarkResult and Mark is set to 'NA', so the
level_summary script's ABS-surfacing logic picks them up.

Existing (non-empty) cells in the qsis workbook are never overwritten.

Usage:
    python populate_qsis.py -q qsis_report.xlsx -d January -d June
    python populate_qsis.py -q qsis_report.xlsx -d January -d June \\
                            -ds resits
    python populate_qsis.py -q qsis_report.xlsx -d January -d June \\
                            -x external
"""

import os
import re
import glob
import argparse

from openpyxl import load_workbook

from smp_exams.qsis import is_empty, coerce_mark


# Column constants for the QSIS sheet rows we touch.
QSIS_COL_ID          = 3
QSIS_COL_SUBJECT     = 7
QSIS_COL_CATALOG     = 8
QSIS_COL_MARK        = 11
QSIS_COL_MARKRESULT  = 12
QSIS_COL_RESIT       = 13
QSIS_COL_RESITRESULT = 14

# Roster (per-module spreadsheet) layout.
MODULE_FIRST_DATA_ROW = 41

# External-summary spreadsheet layout (one row per student, one column
# per module).
EXT_SUMMARY_SHEET_DEFAULT  = 'Summary'
EXT_SUMMARY_HEADER_ROW     = 1
EXT_SUMMARY_FIRST_DATA_ROW = 4
EXT_SUMMARY_ID_COL         = 1
EXT_SUMMARY_FIRST_MOD_COL  = 6
EXT_SUMMARY_MODULE_RE      = re.compile(r'^[A-Z]{3,4}\d{3,4}$')
EXT_SUMMARY_ABSENT_PREFIX  = 'ABS'
EXT_SUMMARY_ABSENT_MARK_PLACEHOLDER = 'NA'
EXT_SUMMARY_PASS_MIN       = 40


# ----------------------------------------------------------------------
# Roster (per-module spreadsheet) reading
# ----------------------------------------------------------------------

def read_module_spreadsheet(filepath, sheet_name):
    """Read one sheet ('Main' or 'Supplementary') of a single module
    spreadsheet. Returns (module_code, {sno: (mark, ebn)})."""
    try:
        wb = load_workbook(filepath, data_only=True, read_only=True)
    except Exception as e:
        print(f"  Error opening {filepath}: {e}")
        return None, {}

    if sheet_name not in wb.sheetnames:
        wb.close()
        return None, {}

    sheet = wb[sheet_name]
    module_code = sheet['A1'].value
    if not module_code:
        wb.close()
        return None, {}
    module_code = str(module_code).strip()

    student_data = {}
    for row in sheet.iter_rows(min_row=MODULE_FIRST_DATA_ROW,
                               values_only=True):
        if not row or len(row) < 4:
            continue
        name_val, sno_val, mark_val, ebn_val = row[0], row[1], row[2], row[3]
        if sno_val is None:
            continue
        try:
            sno = int(str(sno_val).strip())
        except (TypeError, ValueError):
            continue
        if not re.match(r'^4\d{7}$', str(sno)):
            continue
        if is_empty(mark_val) and is_empty(ebn_val):
            continue
        student_data[sno] = (mark_val, ebn_val)

    wb.close()
    return module_code, student_data


def read_all_module_spreadsheets(directories, sheet_name):
    """Read <sheet_name> from every *.xlsx found in <directories>.
    Returns {(student_no, module_code): (mark, ebn)}."""
    merged = {}
    if not directories:
        return merged
    print(f"\n=== Reading '{sheet_name}' sheets from "
          f"{len(directories)} directory(ies) ===")
    for directory in directories:
        if not os.path.exists(directory):
            print(f"  Warning: directory '{directory}' not found - skipping")
            continue
        xlsx_files = sorted(glob.glob(os.path.join(directory, '*.xlsx')))
        xlsx_files = [f for f in xlsx_files
                      if not os.path.basename(f).startswith('~$')]
        print(f"  {directory}: {len(xlsx_files)} xlsx files")
        for filepath in xlsx_files:
            module_code, data = read_module_spreadsheet(filepath, sheet_name)
            if not module_code:
                continue
            print(f"    {os.path.basename(filepath)} [{module_code}]: "
                  f"{len(data)} student rows")
            for sno, (m, e) in data.items():
                merged[(sno, module_code)] = (m, e)
    return merged


def _normalise_cell(v):
    """Compare-friendly normalisation (trim whitespace, None -> '')."""
    if v is None:
        return ''
    if isinstance(v, str):
        return v.strip()
    return v


def read_real_resit_data(directories):
    """Build a resit-data dict by reading each file's Main AND
    Supplementary sheets and only keeping Supplementary entries that
    actually DIFFER from the Main entry for that same student-module.

    The individual spreadsheets use the Supplementary sheet as a
    template that starts life as a copy of Main, so an unchanged
    Supplementary row indicates 'no resit happened' rather than a
    real resit result."""
    resit = {}
    if not directories:
        return resit
    print(f"\n=== Reading Supplementary sheets (vs Main) from "
          f"{len(directories)} directory(ies) ===")
    for directory in directories:
        if not os.path.exists(directory):
            print(f"  Warning: directory '{directory}' not found - skipping")
            continue
        xlsx_files = sorted(glob.glob(os.path.join(directory, '*.xlsx')))
        xlsx_files = [f for f in xlsx_files
                      if not os.path.basename(f).startswith('~$')]
        print(f"  {directory}: {len(xlsx_files)} xlsx files")
        for filepath in xlsx_files:
            code_main, main = read_module_spreadsheet(filepath, 'Main')
            code_supp, supp = read_module_spreadsheet(filepath, 'Supplementary')
            module_code = code_main or code_supp
            if not module_code or not supp:
                continue
            kept = 0
            for sno, (s_mk, s_ebn) in supp.items():
                m_mk, m_ebn = main.get(sno, (None, None))
                if (_normalise_cell(s_mk) == _normalise_cell(m_mk)
                        and _normalise_cell(s_ebn) == _normalise_cell(m_ebn)):
                    continue
                resit[(sno, module_code)] = (s_mk, s_ebn)
                kept += 1
            if kept:
                print(f"    {os.path.basename(filepath)} [{module_code}]: "
                      f"{kept} real resit rows")
    return resit


# ----------------------------------------------------------------------
# External-summary spreadsheet reading
# ----------------------------------------------------------------------

def _derive_ext_ebn(mark):
    """Derive the EBN/result code for an external-summary mark.
    'P' for numeric >= PASS_MIN, 'F' for numeric below it, None for
    non-numeric entries (which carry their own code into the Mark
    cell)."""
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
    """Read one wide-format external-summary sheet (e.g. PHY_L4 'Summary')
    and return its per-student marks as {(sno, module_code): (mark, ebn)}."""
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
            # ABS-prefixed strings -> exam-board absent note.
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
    """Expand each -x argument (file or directory) into a flat sorted
    list of actual .xlsx files to read. Lock-file shadows are
    filtered out."""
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
    path may be a file or a directory of files."""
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


# ----------------------------------------------------------------------
# QSIS populator
# ----------------------------------------------------------------------

def populate_qsis(qsis_path, main_data, supp_data, output_path):
    """Open qsis_path, fill in empty Mark/MarkResult from main_data
    and empty Resit/ResitResult from supp_data, save to output_path."""
    print(f"\n=== Loading qsis workbook: {qsis_path} ===")
    print("(this may take 10-20s for a full export)")
    wb = load_workbook(qsis_path)

    stats = {
        'rows_seen':          0,
        'mark_filled':        0,
        'mark_not_in_main':   0,
        'mark_already_set':   0,
        'resit_filled':       0,
        'resit_not_in_supp':  0,
        'resit_already_set':  0,
        'rows_no_module':     0,
    }

    for sheet_name in ['L1', 'L2', 'L3', 'L4']:
        if sheet_name not in wb.sheetnames:
            print(f"  Sheet '{sheet_name}' not present - skipping")
            continue
        ws = wb[sheet_name]
        print(f"\nProcessing {sheet_name} (max_row={ws.max_row})")
        sheet_filled_mark = 0
        sheet_filled_resit = 0

        for row in range(3, ws.max_row + 1):
            sid_val = ws.cell(row=row, column=QSIS_COL_ID).value
            if sid_val is None:
                continue
            try:
                sid = int(str(sid_val).strip())
            except (TypeError, ValueError):
                continue
            if not re.match(r'^4\d{7}$', str(sid)):
                continue

            subject = ws.cell(row=row, column=QSIS_COL_SUBJECT).value
            catalog = ws.cell(row=row, column=QSIS_COL_CATALOG).value
            if not subject or not catalog:
                stats['rows_no_module'] += 1
                continue
            module_code = f"{str(subject).strip()}{str(catalog).strip()}"
            stats['rows_seen'] += 1

            # -- Main mark fill --
            mark_cell       = ws.cell(row=row, column=QSIS_COL_MARK)
            markresult_cell = ws.cell(row=row, column=QSIS_COL_MARKRESULT)
            if is_empty(mark_cell.value) and is_empty(markresult_cell.value):
                key = (sid, module_code)
                if key in main_data:
                    mk, ebn = main_data[key]
                    mark_cell.value = coerce_mark(mk)
                    markresult_cell.value = ebn
                    stats['mark_filled'] += 1
                    sheet_filled_mark += 1
                else:
                    stats['mark_not_in_main'] += 1
            else:
                stats['mark_already_set'] += 1

            # -- Resit fill --
            resit_cell       = ws.cell(row=row, column=QSIS_COL_RESIT)
            resitresult_cell = ws.cell(row=row, column=QSIS_COL_RESITRESULT)
            if is_empty(resit_cell.value) and is_empty(resitresult_cell.value):
                key = (sid, module_code)
                if key in supp_data:
                    mk, ebn = supp_data[key]
                    resit_cell.value = coerce_mark(mk)
                    resitresult_cell.value = ebn
                    stats['resit_filled'] += 1
                    sheet_filled_resit += 1
                else:
                    stats['resit_not_in_supp'] += 1
            else:
                stats['resit_already_set'] += 1

        print(f"  Filled {sheet_filled_mark} Mark cells and "
              f"{sheet_filled_resit} Resit cells in {sheet_name}")

    print(f"\n=== Overall statistics ===")
    for k in ('rows_seen', 'mark_filled', 'mark_already_set',
              'mark_not_in_main', 'resit_filled', 'resit_already_set',
              'resit_not_in_supp', 'rows_no_module'):
        print(f"  {k:22s}: {stats[k]}")

    print(f"\n=== Saving to: {output_path} ===")
    wb.save(output_path)
    print("Done.")


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description=(
            "Populate empty Mark/MarkResult (and Resit/ResitResult) cells "
            "in a qsis_report.xlsx export from individual module result "
            "spreadsheets."),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Fill Mark gaps from the January and June module rosters:
  python populate_qsis.py -q qsis_report.xlsx -d January -d June

  # Pull Supplementary / resit data from a separate directory:
  python populate_qsis.py -q qsis_report.xlsx -d January -d June \\
                          -ds resits

  # Pull in wide-format external summary workbooks (e.g. Physics):
  python populate_qsis.py -q qsis_report.xlsx -d January -d June \\
                          -x external
""")
    parser.add_argument('-q', '--qsis-file', required=True,
                        help='Path to the input qsis_report.xlsx')
    parser.add_argument('-d', '--directory', action='append', default=[],
                        metavar='DIR',
                        help="Directory of individual module spreadsheets. "
                             "May be given multiple times. By default both "
                             "the 'Main' and 'Supplementary' sheets of each "
                             "file are read.")
    parser.add_argument('-ds', '--directory-supplementary',
                        action='append', default=[], metavar='DIR',
                        help="Extra directories to scan only for the "
                             "'Supplementary' sheets. Repeatable.")
    parser.add_argument('-x', '--external-summary', action='append',
                        default=[], metavar='PATH',
                        help="Path to a wide-format level-summary workbook "
                             "OR a directory containing such workbooks. "
                             "Repeatable.")
    parser.add_argument('--external-sheet', default=EXT_SUMMARY_SHEET_DEFAULT,
                        metavar='NAME',
                        help=f"Sheet name to read from each -x file "
                             f"(default: '{EXT_SUMMARY_SHEET_DEFAULT}').")
    parser.add_argument('-o', '--output', default=None,
                        help='Output .xlsx filename '
                             '(default: <input>_filled.xlsx in the same dir)')
    parser.add_argument('--no-supp-from-main-dirs', action='store_true',
                        help="Do not read the 'Supplementary' sheet from "
                             "the -d directories.")
    args = parser.parse_args()

    if not os.path.exists(args.qsis_file):
        print(f"Error: qsis file '{args.qsis_file}' not found")
        raise SystemExit(1)
    if (not args.directory and not args.directory_supplementary
            and not args.external_summary):
        print("Error: at least one -d, -ds or -x must be given")
        raise SystemExit(1)

    output_path = args.output
    if not output_path:
        base, ext = os.path.splitext(args.qsis_file)
        output_path = f"{base}_filled{ext or '.xlsx'}"

    main_data = read_all_module_spreadsheets(args.directory, 'Main')

    supp_dirs = []
    if not args.no_supp_from_main_dirs:
        supp_dirs.extend(args.directory)
    supp_dirs.extend(args.directory_supplementary)
    supp_data = read_real_resit_data(supp_dirs)

    ext_data = read_all_external_summaries(args.external_summary,
                                           args.external_sheet)
    if ext_data:
        overlaps = sum(1 for k in ext_data if k in main_data)
        main_data.update(ext_data)
        print(f"  External-summary entries:    {len(ext_data)} "
              f"({overlaps} overlapped existing Main entries)")

    print(f"\n=== Summary ===")
    print(f"  Main-sheet entries:          {len(main_data)}")
    print(f"  Supplementary-sheet entries: {len(supp_data)}")

    populate_qsis(args.qsis_file, main_data, supp_data, output_path)


if __name__ == '__main__':
    main()
