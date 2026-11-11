"""
level_summary -- append L1_summary..L4_summary sheets to a filled
qsis_report.xlsx.

Run via the `level_summary` console script (installed by pip) or
directly as `python -m smp_exams.cli.level_summary ...`. The
top-level `level_summary.py` shim in the project root forwards here.
"""

import os
import re
import argparse
from collections import defaultdict

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from ..qsis import (
    LEVEL_SHEETS, TOTAL_LEVEL_UNITS,
    collect_sheet_data, determine_module_mark,
    extract_display_mark, abs_code_from_row,
    is_resit_candidate,
)
from ..pathways import (
    allowed_subjects_for_student, excluded_modules_for_student,
    is_allowed_subject, is_excluded_module,
    is_placement_pathway, has_passed_placement, is_on_placement_now,
    has_msci_equivalent,
)
from ..degree import (
    compute_final_mark, truncate_to_1dp,
    classify_degree_mark, borderline_higher_boundary, compute_predominance,
    can_graduate_at, can_progress_at, overflowing_levels,
)
from ..modules import format_module_list
from ..xlsx import (
    HEADER_FONT, HEADER_FILL, FLAG_N_FILL, CENTRE, WRAP_TOP,
)
from ..external import read_all_external_summaries
from ..summary_io import read_current_term


# ----------------------------------------------------------------------
# Per-student computation
# ----------------------------------------------------------------------

def compute_student_levels(sid_modules, allowed_subjects,
                           excluded_modules=None):
    """For one student's list of module dicts, compute for each
    level 1..4 the weighted average, passed CATS, total CATS, the
    list of (code, display, unit, ebn, avg_mark) tuples that drive
    the L# modules summary cell, and the failed-CATS running total."""
    level_averages = {L: None for L in (1, 2, 3, 4)}
    level_cats     = {L: 0   for L in (1, 2, 3, 4)}
    level_units_total = {L: 0 for L in (1, 2, 3, 4)}
    level_modules  = {L: [] for L in (1, 2, 3, 4)}
    weighted_totals = {L: 0.0 for L in (1, 2, 3, 4)}
    counted_any     = {L: False for L in (1, 2, 3, 4)}
    failed_cats_total = 0

    groups = defaultdict(list)
    abs_attempts = defaultdict(list)
    for row_idx, mod in enumerate(sid_modules):
        if not is_allowed_subject(mod['subject'], allowed_subjects):
            continue
        if is_excluded_module(mod['subject'], mod['catalog'], excluded_modules):
            continue
        lvl = mod['level']
        if lvl is None or lvl not in (1, 2, 3, 4):
            continue
        module_code = f"{str(mod['subject']).strip().upper()}" \
                      f"{str(mod['catalog']).strip()}"
        final = determine_module_mark(
            mod['mark_raw'], mod['markresult'],
            mod['resit_raw'], mod['resitresult'])
        if final is None:
            abs_code = abs_code_from_row(mod)
            if abs_code is not None:
                strt = mod.get('strt_level') or 0
                abs_attempts[(lvl, module_code)].append(
                    (abs_code, strt, row_idx))
            continue
        unit = mod['unit_taken']
        if unit is None:
            continue
        avg_mark, ebn = final
        disp_mark = extract_display_mark(
            mod['mark_raw'], mod['markresult'],
            mod['resit_raw'], mod['resitresult'], avg_mark)
        groups[(lvl, module_code)].append((avg_mark, disp_mark, ebn, unit))

    for (lvl, code), attempts in groups.items():
        best_avg, best_disp, best_ebn, best_unit = max(
            attempts, key=lambda a: a[0])
        weighted_totals[lvl] += best_avg * best_unit / TOTAL_LEVEL_UNITS
        counted_any[lvl] = True
        level_units_total[lvl] += best_unit
        level_modules[lvl].append(
            (code, best_disp, best_unit, best_ebn, best_avg))
        ebn_str = (best_ebn or '').strip().upper() \
            if isinstance(best_ebn, str) else str(best_ebn).upper()
        if ebn_str in ('P', 'PH'):
            level_cats[lvl] += best_unit
        else:
            failed_cats_total += best_unit

    for (lvl, code), attempts in abs_attempts.items():
        if (lvl, code) in groups:
            continue
        abs_code, _strt, _row = max(attempts, key=lambda a: (a[1], a[2]))
        level_modules[lvl].append((code, abs_code, None, None, None))

    for L in (1, 2, 3, 4):
        if counted_any[L]:
            level_averages[L] = weighted_totals[L]
        level_modules[L].sort(key=lambda x: x[0])

    return (level_averages, level_cats, failed_cats_total,
            level_units_total, level_modules)


# ----------------------------------------------------------------------
# Rank-score (award nomination)
# ----------------------------------------------------------------------

def compute_rank_scores(students_level_modules, level_idx,
                        extra_module_marks=None):
    """For each module at <level_idx>, rank students by mark (0 =
    best, ties averaged), normalise to [0, 1] and sum per student.
    Lower = better. Extras from non-QSIS students widen the pool but
    don't contribute result rows."""
    module_entries = defaultdict(list)
    qsis_sids = set()
    for sid, level_modules in students_level_modules.items():
        qsis_sids.add(sid)
        for code, _disp, _unit, _ebn, mark in level_modules.get(level_idx, []):
            if not isinstance(mark, (int, float)) or isinstance(mark, bool):
                continue
            module_entries[code].append((sid, mark))

    if extra_module_marks:
        for code, sid_marks in extra_module_marks.items():
            seen = {s for s, _ in module_entries.get(code, [])}
            for sid, mark in sid_marks:
                if sid in seen:
                    continue
                if not isinstance(mark, (int, float)) or isinstance(mark, bool):
                    continue
                module_entries[code].append((sid, mark))
                seen.add(sid)

    totals = defaultdict(float)
    for code, entries in module_entries.items():
        n = len(entries)
        if n == 0:
            continue
        if n == 1:
            totals[entries[0][0]] += 0.0
            continue
        ordered = sorted(entries, key=lambda x: -x[1])
        i = 0
        denom = n - 1
        while i < n:
            j = i
            while j + 1 < n and ordered[j + 1][1] == ordered[i][1]:
                j += 1
            avg_rank = (i + j) / 2.0
            norm_score = avg_rank / denom
            for k in range(i, j + 1):
                totals[ordered[k][0]] += norm_score
            i = j + 1

    return {sid: t for sid, t in totals.items() if sid in qsis_sids}


# ----------------------------------------------------------------------
# Sheet writer
# ----------------------------------------------------------------------

def write_summary_sheet(wb, sheet_name, level_idx, students, info, modules,
                        extra_module_marks=None):
    """Create/replace <sheet_name> in <wb> with one row per student."""
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)

    avg_cols     = [f"L{L}_avg"     for L in range(1, level_idx + 1)]
    cats_cols    = [f"L{L}_CATS"    for L in range(1, level_idx + 1)]
    modules_cols = [f"L{L} modules" for L in range(1, level_idx + 1)]
    headers = ['ID', 'Last', 'First', 'Gender', 'Plan Descr',
               'Sub-Plan Descr', 'Course Length (yrs)'] \
              + avg_cols + cats_cols + modules_cols

    extras = []
    if level_idx == 3:
        extras = ['final mark', 'degree mark', 'classification',
                  'predominance', 'can graduate', 'can progress']
    elif level_idx == 4:
        extras = ['final mark', 'degree mark', 'classification',
                  'predominance', 'can graduate']
    headers = headers + extras + ['rank score', 'CATS overflow']

    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = CENTRE
    ws.freeze_panes = 'A2'

    flagged_students = []

    if level_idx in (3, 4):
        students = [sid for sid in students
                    if not is_on_placement_now(modules[sid])]

    per_student = {}
    for sid in students:
        inf = info[sid]
        allowed = allowed_subjects_for_student(inf.get('plan'),
                                               inf.get('subplan'))
        excluded_mods = excluded_modules_for_student(inf.get('plan'),
                                                     inf.get('subplan'))
        (level_avgs, level_cats, failed_total,
         level_units_total, level_modules) = compute_student_levels(
            modules[sid], allowed, excluded_mods)
        per_student[sid] = {
            'level_avgs':        level_avgs,
            'level_cats':        level_cats,
            'failed_total':      failed_total,
            'level_units_total': level_units_total,
            'level_modules':     level_modules,
        }

    rank_scores = compute_rank_scores(
        {sid: per_student[sid]['level_modules'] for sid in students},
        level_idx,
        extra_module_marks=extra_module_marks)

    def _sort_key(sid):
        inf = info[sid]
        programme = (
            (inf.get('plan') or '').strip()
            + ' ' + (inf.get('subplan') or '').strip()
        ).strip()
        ps = per_student[sid]
        if level_idx in (3, 4):
            metric = truncate_to_1dp(
                compute_final_mark(ps['level_avgs'], level_idx))
        else:
            metric = ps['level_avgs'].get(level_idx)
        missing = metric is None
        return (programme.lower(), missing, -(metric or 0))

    students = sorted(students, key=_sort_key)

    for r, sid in enumerate(students, start=2):
        inf = info[sid]
        ps = per_student[sid]
        level_avgs        = ps['level_avgs']
        level_cats        = ps['level_cats']
        failed_total      = ps['failed_total']
        level_units_total = ps['level_units_total']
        level_modules     = ps['level_modules']

        row_vals = [
            sid,
            inf.get('last', ''),
            inf.get('first', ''),
            inf.get('gender', ''),
            inf.get('plan', ''),
            inf.get('subplan', ''),
            inf.get('course_length'),
        ]
        for L in range(1, level_idx + 1):
            v = level_avgs[L]
            row_vals.append(round(v, 2) if v is not None else None)
        for L in range(1, level_idx + 1):
            row_vals.append(level_cats[L])
        modules_cell_values = []
        for L in range(1, level_idx + 1):
            cell_text = format_module_list(level_modules[L])
            row_vals.append(cell_text)
            modules_cell_values.append(cell_text)

        if level_idx in (3, 4):
            final_mark = compute_final_mark(level_avgs, level_idx)
            row_vals.append(round(final_mark, 2)
                            if final_mark is not None else None)

            degree_mark = truncate_to_1dp(final_mark)
            row_vals.append(degree_mark)

            classification = classify_degree_mark(degree_mark)

            boundary = borderline_higher_boundary(degree_mark)
            if boundary is None:
                predominance = ''
            else:
                pred = compute_predominance(level_modules, level_idx, boundary)
                predominance = pred or ''
                if pred == 'YES':
                    classification = classify_degree_mark(boundary)

            is_placement = is_placement_pathway(inf.get('plan'),
                                                inf.get('subplan'))
            placement_status = (has_passed_placement(modules[sid])
                                if is_placement else None)
            grad_flag = can_graduate_at(level_idx, inf.get('course_length'),
                                        level_cats,
                                        is_placement=is_placement,
                                        placement_status=placement_status)
            if grad_flag != 'Y':
                classification = 'NA'

            row_vals.append(classification or '')
            row_vals.append(predominance)
            row_vals.append(grad_flag)
            if level_idx == 3:
                if not has_msci_equivalent(inf.get('plan'),
                                           inf.get('subplan')):
                    progress_flag = 'NA'
                else:
                    progress_flag = can_progress_at(
                        3, level_cats, failed_total,
                        compute_final_mark(level_avgs, 3))
                row_vals.append(progress_flag)

        rs = rank_scores.get(sid)
        row_vals.append(round(rs, 3) if rs is not None else None)

        overflow = overflowing_levels(level_units_total, level_idx)
        overflow_flag = 'Y' if overflow else 'N'
        row_vals.append(overflow_flag)

        if overflow:
            flagged_students.append({
                'sid':    sid,
                'name':   f"{inf.get('last','')}, {inf.get('first','')}"
                          .strip(', '),
                'plan':   inf.get('plan', ''),
                'levels': {L: level_units_total[L] for L in overflow},
            })

        for c, v in enumerate(row_vals, start=1):
            cell = ws.cell(row=r, column=c, value=v)
            header = headers[c - 1]
            if header in ('can graduate', 'can progress') and v == 'N':
                cell.fill = FLAG_N_FILL
                cell.alignment = CENTRE
            elif header == 'CATS overflow' and v == 'Y':
                cell.fill = FLAG_N_FILL
                cell.alignment = CENTRE
            elif header in ('can graduate', 'can progress', 'CATS overflow',
                            'classification', 'predominance', 'rank score',
                            'Gender'):
                cell.alignment = CENTRE
            elif header.endswith(' modules'):
                cell.alignment = WRAP_TOP

        max_lines = 1
        for txt in modules_cell_values:
            if txt:
                max_lines = max(max_lines, txt.count('\n') + 1)
        if max_lines > 1:
            ws.row_dimensions[r].height = 15 * max_lines + 3

    base_widths = [11, 14, 14, 8, 28, 22, 14] \
                  + [10] * level_idx \
                  + [10] * level_idx \
                  + [38] * level_idx
    extra_widths = []
    for h in extras:
        if h in ('final mark', 'degree mark'):
            extra_widths.append(12)
        else:
            extra_widths.append(14)
    extra_widths.append(12)   # rank score
    extra_widths.append(14)   # CATS overflow
    widths = base_widths + extra_widths
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w

    return len(students), flagged_students


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        prog='level_summary',
        description=("Add L1_summary..L4_summary sheets to a (filled) "
                     "qsis_report.xlsx."),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  level_summary -q qsis_report_filled.xlsx
  level_summary -q qsis_report_filled.xlsx -x external \\
                -o qsis_report_with_summary.xlsx
""")
    parser.add_argument('-q', '--qsis-file', required=True,
                        help='Path to input qsis_report (.xlsx)')
    parser.add_argument('-o', '--output', default=None,
                        help='Output filename (default: <input>_summary.xlsx)')
    parser.add_argument('-x', '--external-summary', action='append',
                        default=[], metavar='PATH',
                        help="External-summary .xlsx file OR directory "
                             "(repeatable). Marks for students not in the "
                             "qsis report are folded into the per-module "
                             "rank pool. Does NOT add summary rows.")
    parser.add_argument('--external-sheet', default='Summary',
                        metavar='NAME',
                        help="Sheet name to read from each -x file "
                             "(default: 'Summary').")
    parser.add_argument('--resits-only', action='store_true',
                        help="Restrict the L#_summary sheets to students "
                             "whose input MarkResult was 'F' or begins "
                             "with 'ABS' on at least one module -- i.e. "
                             "the resit cohort. Use this after merging "
                             "resit-period data (via populate_qsis -ds) "
                             "so the summary + downstream reports show "
                             "only students who were participating in "
                             "the resits.")
    args = parser.parse_args()

    if not os.path.exists(args.qsis_file):
        print(f"Error: qsis file '{args.qsis_file}' not found")
        raise SystemExit(1)

    output_path = args.output
    if not output_path:
        base, ext = os.path.splitext(args.qsis_file)
        output_path = f"{base}_summary{ext or '.xlsx'}"

    print(f"=== Loading qsis workbook (read-only): {args.qsis_file} ===")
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

    if args.resits_only:
        current_term = read_current_term(args.qsis_file)
        print(f"  Resits-only filter: current term = {current_term}")
        total_before = sum(len(s[0]) for s in per_sheet.values())
        filtered = {}
        for sn, (students, info, modules) in per_sheet.items():
            keep = [sid for sid in students
                    if is_resit_candidate(modules[sid], current_term)]
            filtered[sn] = (keep, info, modules)
            print(f"  Resits-only filter: {sn} kept "
                  f"{len(keep)} of {len(students)} students")
        per_sheet = filtered
        total_after = sum(len(s[0]) for s in per_sheet.values())
        print(f"  Resits-only filter: kept {total_after} of "
              f"{total_before} students overall")

    extras_by_level = {1: defaultdict(list), 2: defaultdict(list),
                       3: defaultdict(list), 4: defaultdict(list)}
    if args.external_summary:
        ext_data = read_all_external_summaries(args.external_summary,
                                               args.external_sheet)
        kept = 0
        skipped = 0
        for (sid, code), (mark, _ebn) in ext_data.items():
            if not isinstance(mark, (int, float)) or isinstance(mark, bool):
                skipped += 1
                continue
            m = re.match(r'^[A-Z]{3,4}(\d)', code)
            if not m:
                skipped += 1
                continue
            level = int(m.group(1))
            if level not in extras_by_level:
                continue
            extras_by_level[level][code].append((sid, mark))
            kept += 1
        per_level_summary = ", ".join(
            f"L{L}={sum(len(v) for v in extras_by_level[L].values())}"
            for L in (1, 2, 3, 4))
        print(f"  External rank-pool entries kept: {kept} "
              f"({per_level_summary}); skipped non-numeric: {skipped}")

    print(f"\n=== Loading qsis workbook (writable) ===")
    wb = load_workbook(args.qsis_file)
    flagged_by_sheet = {}
    for sn, (students, info, modules) in per_sheet.items():
        level_idx = int(sn[1:])
        summary_name = f"{sn}_summary"
        n, flagged = write_summary_sheet(
            wb, summary_name, level_idx, students, info, modules,
            extra_module_marks=extras_by_level[level_idx])
        flagged_by_sheet[summary_name] = flagged
        print(f"  {summary_name}: {n} rows written, "
              f"{len(flagged)} CATS-overflow")

    print(f"\n=== Saving: {output_path} ===")
    wb.save(output_path)
    print("Done.")

    total_flagged = sum(len(v) for v in flagged_by_sheet.values())
    if total_flagged:
        print(f"\n=== CATS-overflow report ({total_flagged} flagged rows) ===")
        for sn, flagged in flagged_by_sheet.items():
            if not flagged:
                continue
            print(f"\n{sn}: {len(flagged)} student(s) still over 120 CATS "
                  f"at some level")
            for f in flagged:
                lvls = ", ".join(
                    f"L{L}={f['levels'][L]}" for L in sorted(f['levels']))
                print(f"  {f['sid']}  {f['name']:30s}  "
                      f"{(f['plan'] or '')[:30]:30s}  {lvls}")
    else:
        print("\nNo CATS overflow remains after the subject filter.")


if __name__ == '__main__':
    main()
