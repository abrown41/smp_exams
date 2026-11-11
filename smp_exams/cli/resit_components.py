"""
resit_components -- flat per-component resit-eligibility report.

For every student with at least one un-completed (F / ABS) module at
each level, reads the per-module roster and emits one row per
(student, module, component): columns are Last name, First name,
Student ID, Module code, Component, Mark (as % of the component's
Range), Can retake?, Capped?.

Output is an xlsx with one sheet per level (L1..L4).

`Capped?` is decided from the student's MAIN-sitting attempt at the
component, regardless of --source:
  * passed                       -> 'n/a'   (nothing to retake)
  * failed numeric               -> 'yes'
  * non-medical absence (ABS...) -> 'yes'
  * medical absence   (ABSm...)  -> 'no'
  * no mark recorded             -> 'no'
Per School regs, only a non-medical prior attempt caps the retake.

Run via the `resit_components` console script (installed by pip) or
directly as `python -m smp_exams.cli.resit_components ...`.

Usage:
    resit_components -q qsis_report_filled.xlsx -r rosters
    resit_components -q qsis_report_filled.xlsx -r rosters \\
                     --source supplementary -o resit_components_supp.xlsx
"""

import os
import glob
import argparse

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from ..qsis import (
    LEVEL_SHEETS, collect_sheet_data, unresolved_fail_modules,
)
from ..roster import (
    read_roster_components, classify_component, can_retake,
    retake_capped,
)


# ----------------------------------------------------------------------
# Styles
# ----------------------------------------------------------------------

HEADER_FONT = Font(bold=True, color='FFFFFF')
HEADER_FILL = PatternFill('solid', fgColor='2E4A62')
PASSED_FILL      = PatternFill('solid', fgColor='E3F1DC')   # pale green
FAILED_FILL      = PatternFill('solid', fgColor='F7D4D4')   # pale red
ABSENT_FILL      = PatternFill('solid', fgColor='FFE7AA')   # amber
ABSENT_MED_FILL  = PatternFill('solid', fgColor='EADFF4')   # pale lilac
MISSING_FILL     = PatternFill('solid', fgColor='EEEEEE')   # grey
CAPPED_FILL      = PatternFill('solid', fgColor='FBE5B8')   # pale amber
CENTRE = Alignment(horizontal='center')
LEFT   = Alignment(horizontal='left')


# ----------------------------------------------------------------------
# Roster loader (lazy, caches by module code)
# ----------------------------------------------------------------------

def build_roster_index(rosters_dir, source_sheet):
    """Scan the rosters directory once and return a dict
    {module_code: file_path} for every roster that has the given
    sheet. Workbooks are not opened for data here -- that happens on
    demand."""
    files = sorted(glob.glob(os.path.join(rosters_dir, '*.xlsx')))
    files = [f for f in files if not os.path.basename(f).startswith('~$')]
    idx = {}
    skipped = 0
    for p in files:
        try:
            wb = load_workbook(p, data_only=True, read_only=True)
        except Exception as e:
            print(f"  Error indexing {p}: {e}")
            skipped += 1
            continue
        if source_sheet not in wb.sheetnames:
            wb.close()
            skipped += 1
            continue
        a1 = wb[source_sheet]['A1'].value
        wb.close()
        if a1 is None:
            skipped += 1
            continue
        code = str(a1).strip().upper().replace(' ', '')
        idx[code] = p
    print(f"  Indexed {len(idx)} rosters "
          f"({skipped} skipped: no '{source_sheet}' sheet or no A1)")
    return idx


class ComponentCache:
    """Lazy per-module roster loader. Caches the parsed sheet once
    per module to avoid re-opening the workbook."""
    def __init__(self, roster_index, source_sheet):
        self._index = roster_index
        self._sheet = source_sheet
        self._cache = {}

    def get(self, module_code):
        code = module_code.upper().replace(' ', '')
        if code in self._cache:
            return self._cache[code]
        path = self._index.get(code)
        if path is None:
            self._cache[code] = None
            return None
        parsed = read_roster_components(path, self._sheet)
        self._cache[code] = parsed
        return parsed


# ----------------------------------------------------------------------
# Mark formatting
# ----------------------------------------------------------------------

def _format_mark_pct(raw, range_val):
    """Render a component mark for the 'Mark' column as a percentage
    of the component's Range.

    * Numeric mark + valid numeric Range   -> the numeric % (e.g. 48.0)
      written with openpyxl so the cell's number format can render it
      as '48%'.
    * Numeric mark without usable Range    -> the raw number.
    * Text mark (ABS, ABSMe, etc.)         -> the text, verbatim.
    * Empty                                -> None.
    Returns (value, is_percentage)."""
    if raw is None:
        return None, False
    if isinstance(raw, bool):
        return str(raw), False
    if isinstance(raw, (int, float)):
        if range_val in (None, 0):
            return raw, False
        try:
            return float(raw) / float(range_val), True
        except (TypeError, ValueError):
            return raw, False
    s = str(raw).strip()
    if s == '':
        return None, False
    # Numeric string? treat as number.
    try:
        f = float(s)
        if range_val in (None, 0):
            return f, False
        return f / float(range_val), True
    except ValueError:
        return s, False


# ----------------------------------------------------------------------
# Status fills
# ----------------------------------------------------------------------

def _status_fill(status, raw_mark):
    from ..roster import is_medical_absence
    if status == 'passed':
        return PASSED_FILL
    if status == 'failed':
        return FAILED_FILL
    if status == 'absent':
        return ABSENT_MED_FILL if is_medical_absence(raw_mark) else ABSENT_FILL
    return MISSING_FILL


# ----------------------------------------------------------------------
# Per-level sheet writer
# ----------------------------------------------------------------------

COLUMNS = ['Last name', 'First name', 'Student ID', 'Module code',
           'Overall', 'Component', 'Mark', 'Can retake?', 'Capped?']
COL_WIDTHS = [16, 14, 12, 12, 12, 26, 10, 12, 10]


def _is_numeric(v):
    if v is None or isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    try:
        float(str(v).strip())
        return True
    except (TypeError, ValueError):
        return False


def _fmt_mark_short(v):
    """Compact mark display for the Overall column."""
    if isinstance(v, bool):
        return str(v)
    if isinstance(v, (int, float)):
        if v == int(v):
            return str(int(v))
        return f"{v:.1f}"
    s = str(v).strip()
    try:
        f = float(s)
        if f == int(f):
            return str(int(f))
        return f"{f:.1f}"
    except ValueError:
        return s


def _overall_leg(mark_raw, result):
    """One 'leg' of an overall result (main or resit).

    Examples:
      (4, 'F')       -> '4F'
      ('NA', 'ABSM') -> 'ABSM'
      (None, 'ABS')  -> 'ABS'
      (45, 'P')      -> '45P'
      (None, None)   -> ''
    """
    r = (str(result).strip() if result is not None else '')
    if _is_numeric(mark_raw):
        m = _fmt_mark_short(mark_raw)
        return f"{m}{r}" if r else m
    # Non-numeric or missing main mark: lean on the result code.
    if r:
        return r
    # Last resort -- whatever text is in the mark cell (e.g. 'NA').
    s = (str(mark_raw).strip() if mark_raw is not None else '')
    return s


def overall_result_str(sid_module_rows, subj, cat, leg='main'):
    """Return a compact overall-result string for one student+module,
    looking only at the requested QSIS leg:
      leg='main'  -> Mark + MarkResult   (e.g. '4F', 'ABSM')
      leg='resit' -> Resit + ResitResult (e.g. '45P', 'F')
    Empty string if nothing is recorded for that leg."""
    want = (subj, cat)
    parts = []
    for m in sid_module_rows:
        s = str(m.get('subject') or '').strip().upper()
        c = str(m.get('catalog') or '').strip()
        if (s, c) != want:
            continue
        if leg == 'resit':
            piece = _overall_leg(m.get('resit_raw'), m.get('resitresult'))
        else:
            piece = _overall_leg(m.get('mark_raw'), m.get('markresult'))
        if piece and piece not in parts:
            parts.append(piece)
    return ' ; '.join(parts)


def write_level_sheet_flat(wb, sheet_name, students, info, modules,
                           cache_display, cache_main, display_sheet,
                           overall_leg='main'):
    """Build the per-level worksheet in flat tabular form.

    * cache_display is the ComponentCache for whichever source the user
      chose for the 'Mark' column (main or supplementary).
    * cache_main is always the Main cache; it's used to decide
      'Capped?' per regs.
    """
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    ws.freeze_panes = 'A2'

    for ci, w in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    # Header row
    for ci, h in enumerate(COLUMNS, start=1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = CENTRE

    # Sort students by (Plan/Sub-Plan, Last, First) for stability
    def _key(sid):
        inf = info[sid]
        return (
            ((inf.get('plan') or '').strip() + ' '
             + (inf.get('subplan') or '').strip()).lower(),
            str(inf.get('last') or '').lower(),
            str(inf.get('first') or '').lower(),
        )

    r = 2
    n_students = 0
    n_modules  = 0
    n_rows     = 0

    for sid in sorted(students, key=_key):
        unresolved = unresolved_fail_modules(modules[sid])
        if not unresolved:
            continue
        n_students += 1
        inf = info[sid]
        last  = inf.get('last',  '') or ''
        first = inf.get('first', '') or ''

        for subj, cat in unresolved:
            module_code = f"{subj}{cat}"
            n_modules += 1
            overall = overall_result_str(modules[sid], subj, cat,
                                         leg=overall_leg)
            parsed_disp = cache_display.get(module_code)
            parsed_main = (cache_main.get(module_code)
                           if cache_main is not cache_display
                           else parsed_disp)

            def _write_fixed(cur_r):
                """Write the per-row fixed columns 1..5
                (Last, First, SID, Module code, Overall)."""
                ws.cell(row=cur_r, column=1, value=last).alignment = LEFT
                ws.cell(row=cur_r, column=2, value=first).alignment = LEFT
                ws.cell(row=cur_r, column=3, value=sid).alignment = CENTRE
                ws.cell(row=cur_r, column=4, value=module_code
                        ).alignment = CENTRE
                ws.cell(row=cur_r, column=5, value=overall
                        ).alignment = CENTRE

            # If we have no roster at all, emit one placeholder row
            # so the student+module isn't silently missing from the
            # report.
            if parsed_disp is None and parsed_main is None:
                _write_fixed(r)
                c = ws.cell(row=r, column=6,
                            value=f"(no roster with a '{display_sheet}' "
                                  f"sheet found for {module_code})")
                c.font = Font(italic=True, color='888888')
                r += 1
                n_rows += 1
                continue

            components_src = parsed_disp or parsed_main
            disp_marks = (parsed_disp['students'].get(sid, {})
                          if parsed_disp else {})
            main_marks = (parsed_main['students'].get(sid, {})
                          if parsed_main else {})

            # If the student isn't in the roster at all, emit a note row.
            if (parsed_disp and sid not in parsed_disp['students']
                    and parsed_main and sid not in parsed_main['students']):
                _write_fixed(r)
                c = ws.cell(row=r, column=6,
                            value=f"(student {sid} not in {module_code})")
                c.font = Font(italic=True, color='A04040')
                r += 1
                n_rows += 1
                continue

            for comp in components_src['components']:
                name      = comp['name']
                range_val = comp['range']

                raw_disp = disp_marks.get(name)
                status_disp, _ = classify_component(raw_disp, range_val)
                raw_main = main_marks.get(name)
                status_main, _ = classify_component(raw_main, range_val)

                retakeable = can_retake(status_disp)
                capped = retake_capped(raw_main, status_main)

                mark_val, is_pct = _format_mark_pct(raw_disp, range_val)

                _write_fixed(r)
                nc = ws.cell(row=r, column=6, value=name)
                nc.alignment = LEFT

                mc = ws.cell(row=r, column=7, value=mark_val)
                mc.alignment = CENTRE
                if is_pct:
                    mc.number_format = '0%'
                mc.fill = _status_fill(status_disp, raw_disp)

                rc = ws.cell(row=r, column=8,
                             value='yes' if retakeable else 'no')
                rc.alignment = CENTRE

                cc = ws.cell(row=r, column=9, value=capped)
                cc.alignment = CENTRE
                if capped == 'yes':
                    cc.fill = CAPPED_FILL

                r += 1
                n_rows += 1

    ws.auto_filter.ref = (f"A1:{get_column_letter(len(COLUMNS))}"
                          f"{max(r - 1, 1)}")
    return n_students, n_modules, n_rows


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        prog='resit_components',
        description=(
            "Flat per-component resit-eligibility report. One row per "
            "(student, module, component) for every student with an "
            "unresolved (F / ABS) module. 'Capped?' is decided from "
            "the main-sitting attempt (per School regs)."),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  resit_components -q qsis_report_filled.xlsx -r rosters
  resit_components -q qsis_report_filled.xlsx -r rosters \\
                   --source supplementary -o resit_components_supp.xlsx
""")
    parser.add_argument('-q', '--qsis-file', required=True,
                        help='Path to the (filled) qsis_report.xlsx. '
                             'Drives which students have unresolved '
                             'F/ABS modules.')
    parser.add_argument('-r', '--rosters-dir', required=True,
                        help='Directory of per-module roster xlsx files.')
    parser.add_argument('--source', choices=('main', 'supplementary'),
                        default='main',
                        help="Which roster sheet to read for the "
                             "'Mark' column (default: main). The "
                             "Capped? column is always decided from "
                             "the Main sheet.")
    parser.add_argument('-o', '--output', default=None,
                        help='Output xlsx (default: '
                             'resit_components_<source>.xlsx).')
    args = parser.parse_args()

    if not os.path.exists(args.qsis_file):
        parser.error(f"qsis file '{args.qsis_file}' not found")
    if not os.path.isdir(args.rosters_dir):
        parser.error(f"rosters dir '{args.rosters_dir}' not found")

    display_sheet = ('Main' if args.source == 'main'
                     else 'Supplementary')
    output_path = args.output or f'resit_components_{args.source}.xlsx'

    print(f"=== Loading qsis: {args.qsis_file} ===")
    wb_ro = load_workbook(args.qsis_file, read_only=True, data_only=True)
    per_sheet = {}
    for sn in LEVEL_SHEETS:
        if sn not in wb_ro.sheetnames:
            print(f"  '{sn}' not present - skipping")
            continue
        sheet_level = int(sn[1:])
        print(f"  Reading {sn} ...")
        ws = wb_ro[sn]
        per_sheet[sn] = collect_sheet_data(ws, sheet_level)
        print(f"    {len(per_sheet[sn][0])} unique students")
    wb_ro.close()

    print(f"\n=== Indexing rosters in {args.rosters_dir} "
          f"(display sheet: {display_sheet}) ===")
    idx_display = build_roster_index(args.rosters_dir, display_sheet)
    cache_display = ComponentCache(idx_display, display_sheet)
    if display_sheet == 'Main':
        cache_main = cache_display
    else:
        print(f"  Also indexing 'Main' sheet for Capped? column ...")
        idx_main = build_roster_index(args.rosters_dir, 'Main')
        cache_main = ComponentCache(idx_main, 'Main')

    print(f"\n=== Building report ===")
    wb = Workbook()
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']
    totals_students = 0
    totals_modules  = 0
    totals_rows     = 0
    for sn, (students, info, modules) in per_sheet.items():
        level_idx = int(sn[1:])
        summary_name = f"L{level_idx}"
        n_stu, n_mod, n_rows = write_level_sheet_flat(
            wb, summary_name, students, info, modules,
            cache_display, cache_main, display_sheet,
            overall_leg=('main' if args.source == 'main' else 'resit'))
        totals_students += n_stu
        totals_modules  += n_mod
        totals_rows     += n_rows
        print(f"  {summary_name}: {n_stu} students, "
              f"{n_mod} modules, {n_rows} component rows")

    if not wb.sheetnames:
        wb.create_sheet('Empty')
        wb['Empty'].cell(row=1, column=1,
                         value='No unresolved-fail modules found.')

    print(f"\n=== Writing {output_path} ===")
    wb.save(output_path)
    print(f"Done. {totals_students} students, "
          f"{totals_modules} unresolved modules, "
          f"{totals_rows} component rows.")


if __name__ == '__main__':
    main()
