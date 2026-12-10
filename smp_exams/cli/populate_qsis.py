"""
populate_qsis -- fill the qsis_report with marks from per-module
rosters plus external-summary workbooks.

Run via the `populate_qsis` console script (installed by pip) or
directly as `python -m smp_exams.cli.populate_qsis ...`. The
top-level `populate_qsis.py` shim in the project root forwards here.

The script only fills empty Mark/MarkResult and Resit/ResitResult
cells; anything already populated in QSIS is left alone.
"""

import os
import re
import glob
import argparse

from openpyxl import load_workbook

from ..qsis import is_empty, coerce_mark
from ..external import (
    read_all_external_summaries, EXT_SUMMARY_SHEET_DEFAULT,
)


QSIS_COL_ID          = 3
QSIS_COL_SUBJECT     = 7
QSIS_COL_CATALOG     = 8
QSIS_COL_MARK        = 11
QSIS_COL_MARKRESULT  = 12
QSIS_COL_RESIT       = 13
QSIS_COL_RESITRESULT = 14

MODULE_FIRST_DATA_ROW = 41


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
        _name, sno_val, mark_val, ebn_val = row[0], row[1], row[2], row[3]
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
    if v is None:
        return ''
    if isinstance(v, str):
        return v.strip()
    return v


def read_real_resit_data(directories):
    """Build a resit-data dict by diffing each file's Supplementary
    sheet against its Main sheet. The Supplementary sheet starts
    life as a copy of Main, so an unchanged row indicates no resit."""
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
# QSIS populator
# ----------------------------------------------------------------------

def populate_qsis(qsis_path, main_data, supp_data, output_path):
    """Open qsis_path, fill empty Mark/MarkResult from main_data and
    empty Resit/ResitResult from supp_data, save to output_path."""
    print(f"\n=== Loading qsis workbook: {qsis_path} ===")
    print("(this may take 10-20s for a full export)")
    wb = load_workbook(qsis_path)

    stats = {
        'rows_seen': 0, 'mark_filled': 0, 'mark_not_in_main': 0,
        'mark_already_set': 0, 'resit_filled': 0,
        'resit_not_in_supp': 0, 'resit_already_set': 0,
        'resit_filled_after_fail': 0,
        'resit_skipped_same_as_main': 0, 'resit_deferred_to_supp': 0,
        'rows_no_module': 0,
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

            mark_cell        = ws.cell(row=row, column=QSIS_COL_MARK)
            markresult_cell  = ws.cell(row=row, column=QSIS_COL_MARKRESULT)
            resit_cell       = ws.cell(row=row, column=QSIS_COL_RESIT)
            resitresult_cell = ws.cell(row=row, column=QSIS_COL_RESITRESULT)
            key = (sid, module_code)

            # --- Main Mark/MarkResult fill ---
            if is_empty(mark_cell.value) and is_empty(markresult_cell.value):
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
                # Special case: the existing MarkResult is a
                # non-pass main-sitting outcome ('F' or an 'ABS'
                # absent note) and main_data now carries a real
                # mark for this (student, module). That mark is
                # semantically a resit result -- the main sitting
                # didn't yield a pass and this is what came back
                # next -- so fill Resit/ResitResult if they're
                # still empty. The original MarkResult is left
                # intact as the audit trail of the main sitting.
                #
                # Two exceptions (see tests/test_shadow_rule.py):
                #  * the incoming mark is the main sitting itself
                #    (same mark + result as the row already holds),
                #    e.g. on a re-run, or an external summary that
                #    still shows the June fail -- nothing new;
                #  * the supplementary data has an entry for this
                #    (student, module) -- the real resit, which the
                #    supplementary fill below writes instead.
                existing_mr = str(markresult_cell.value or '').strip().upper()
                new_from_main = main_data.get(key)
                needs_resit = (existing_mr == 'F'
                               or existing_mr.startswith('ABS'))
                if (needs_resit
                        and new_from_main is not None
                        and is_empty(resit_cell.value)
                        and is_empty(resitresult_cell.value)):
                    new_mk, new_ebn = new_from_main
                    # Only promote if the incoming mark is
                    # substantive (numeric, or a code like P/PH/F).
                    # An incoming ABS shouldn't be reshuffled here.
                    is_numeric = isinstance(new_mk, (int, float)) \
                        and not isinstance(new_mk, bool)
                    ebn_up = str(new_ebn or '').strip().upper()
                    incoming_is_abs = ebn_up.startswith('ABS')
                    same_as_main = (
                        coerce_mark(new_mk) == coerce_mark(mark_cell.value)
                        and ebn_up == existing_mr)
                    substantive = ((is_numeric or ebn_up in ('P', 'PH', 'F'))
                                   and not incoming_is_abs)
                    if not substantive:
                        pass
                    elif same_as_main:
                        stats['resit_skipped_same_as_main'] += 1
                    elif key in supp_data:
                        stats['resit_deferred_to_supp'] += 1
                    else:
                        resit_cell.value = coerce_mark(new_mk)
                        resitresult_cell.value = new_ebn
                        stats['resit_filled_after_fail'] += 1
                        sheet_filled_resit += 1

            # --- Supplementary Resit/ResitResult fill ---
            if is_empty(resit_cell.value) and is_empty(resitresult_cell.value):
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
              'mark_not_in_main', 'resit_filled', 'resit_filled_after_fail',
              'resit_skipped_same_as_main', 'resit_deferred_to_supp',
              'resit_already_set', 'resit_not_in_supp', 'rows_no_module'):
        print(f"  {k:26s}: {stats[k]}")

    print(f"\n=== Saving to: {output_path} ===")
    wb.save(output_path)
    print("Done.")


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        prog='populate_qsis',
        description=(
            "Populate empty Mark/MarkResult (and Resit/ResitResult) "
            "cells in a qsis_report.xlsx export from per-module roster "
            "spreadsheets and/or external-summary workbooks."),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  populate_qsis -q qsis_report.xlsx -d rosters
  populate_qsis -q qsis_report.xlsx -d rosters -ds supp -x external
""")
    parser.add_argument('-q', '--qsis-file', required=True,
                        help='Path to the input qsis_report.xlsx')
    parser.add_argument('-d', '--directory', action='append', default=[],
                        metavar='DIR',
                        help='Directory of per-module rosters; repeatable.')
    parser.add_argument('-ds', '--directory-supplementary',
                        action='append', default=[], metavar='DIR',
                        help='Extra directories to scan only for '
                             "'Supplementary' sheets. Repeatable.")
    parser.add_argument('-x', '--external-summary', action='append',
                        default=[], metavar='PATH',
                        help="External-summary workbook file OR directory. "
                             "Repeatable.")
    parser.add_argument('--external-sheet', default=EXT_SUMMARY_SHEET_DEFAULT,
                        metavar='NAME',
                        help=f"Sheet name to read from each -x file "
                             f"(default: '{EXT_SUMMARY_SHEET_DEFAULT}').")
    parser.add_argument('-o', '--output', default=None,
                        help='Output .xlsx filename '
                             '(default: <input>_filled.xlsx).')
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
