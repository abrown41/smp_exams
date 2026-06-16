#!/usr/bin/env python3
"""
level_overview.py

Reproduce the manually compiled 'Level N Overview' report tables and
emit them as an xlsx workbook (one sheet per table). Pairs naturally
with level_summary.py output and the per-module roster files.

Tables produced at every level:
    1. ModuleSummary  - per-module CATS, AVG, Standard Dev, Pass,
                        Students (full-cohort row plus an 'SMP' row
                        for modules the School shares with other
                        departments).
    2. ProgrammeProgression - per-programme student count + how many
                        progress (level-specific rule). L3 also shows
                        a Graduate column; L4 shows only Graduate.
    3. YearStatistics - 'on-time' vs 'repeat year' vs 'transfer in'
                        totals, derived from Admit Term.
    4. CATSDistribution - L1 only: count of students at each L1_CATS
                        bucket. Skipped at L2+ as the cumulative-CATS
                        range is wide and less informative there.
    5. NonProgression - count of non-progressing students broken down
                        by number of failed modules + an AbsM-only
                        bucket.

L2 and L3 also emit:
    6. TransferRecommendations - summary counts + lists of BSc
                        students eligible for upgrade to a 4-year
                        masters pathway and 4-year students who must
                        downgrade (L2) / graduate as BSc (L3).
                        Eligibility uses a weighted average across
                        prior years; at L3 BOTH the L2 and L3
                        weighted averages must clear 55.

Progression rules:
    L1: L1_CATS >= 100. Physics-pathway students additionally must
        pass PHY1004.
    L2: L1_CATS + L2_CATS >= 220 (a single fail tolerated).
    L3: 'can progress' column = Y.
    L4: 'can graduate' column = Y (graduation, not progression).

Inputs:
    -q / --qsis-file     The level_summary output workbook (contains
                         both the original L1..L4 sheets and the
                         L1_summary..L4_summary sheets).
    -r / --rosters-dir   Directory of per-module GradeRoster xlsx
                         files for the full-cohort row of Table 1.
    -l / --level         Level to report on (1..4). If omitted,
                         overviews are produced for L1, L2 and L3.
    -o / --output        Output xlsx (default level<L>_overview.xlsx).
                         Only valid in combination with -l.

Usage:
    python level_overview.py -q test_summary.xlsx -r rosters
    python level_overview.py -q test_summary.xlsx -r rosters -l 2
"""

import os
import re
import math
import glob
import argparse
import statistics
from collections import Counter, defaultdict

from openpyxl import load_workbook, Workbook

from smp_exams.pathways import (
    map_programme, PROGRAMME_PATTERNS, OTHER_PROGRAMME,
    TRANSFERABLE_BSC_PROGRAMMES, FOUR_YEAR_PROGRAMMES,
    is_physics_pathway,
)
from smp_exams.modules import parse_module_line
from smp_exams.summary_io import (
    read_summary_rows, read_admit_terms, read_current_term,
)
from smp_exams.xlsx import write_table, write_sheet


# ----------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------

# Roster Main-sheet layout (matches populate_qsis).
ROSTER_FIRST_DATA_ROW = 41
ROSTER_COL_SNO  = 2
ROSTER_COL_MARK = 3
ROSTER_COL_EBN  = 4

# Per-level config. Each entry tells the script which CATS threshold
# to apply and which 'can_*' column (if any) to defer to.
LEVEL_CONFIG = {
    1: {'cats_threshold': 100, 'cats_total': 120},
    2: {'cats_threshold': 220, 'cats_total': 240, 'cumulative': True},
    3: {'use_column': 'can progress', 'cats_total': 360},
    4: {'use_column': 'can graduate', 'cats_total': 480},
}

# L1 physics-pathway students must pass this module on top of the
# >=100 CATS threshold.
PHYSICS_REQUIRED_MODULE = 'PHY1004'

# Transfer-eligibility threshold + per-level weights for the L2/L3
# Transfer Recommendations table.
TRANSFER_AVG_THRESHOLD = 55.0
TRANSFER_WEIGHTS = {
    2: {1: 0.25, 2: 0.75},
    3: {1: 0.10, 2: 0.30, 3: 0.60},
}

DEFAULT_LEVELS = (1, 2, 3)


# ----------------------------------------------------------------------
# Per-row helpers (predicates)
# ----------------------------------------------------------------------

def _passed_module(modules_cell, target_code):
    for line in str(modules_cell or '').splitlines():
        code, _mark, ebn = parse_module_line(line)
        if code != target_code:
            continue
        if isinstance(ebn, str) and ebn.strip().upper() in ('P', 'PH'):
            return True
    return False


def _level_graduates(row, level):
    """L3/L4: 'can graduate' = Y. Other levels: not applicable."""
    if level not in (3, 4):
        return False
    v = row.get('can graduate')
    return isinstance(v, str) and v.strip().upper() == 'Y'


def _level_progresses(row, level):
    """Apply the level-specific progression rule."""
    cfg = LEVEL_CONFIG[level]
    if 'use_column' in cfg:
        v = row.get(cfg['use_column'])
        return isinstance(v, str) and v.strip().upper() == 'Y'

    threshold = cfg['cats_threshold']
    if cfg.get('cumulative'):
        total = 0
        for L in range(1, level + 1):
            v = row.get(f'L{L}_CATS')
            if not isinstance(v, (int, float)):
                return False
            total += v
        if total < threshold:
            return False
    else:
        v = row.get(f'L{level}_CATS')
        if not isinstance(v, (int, float)) or v < threshold:
            return False

    if level == 1 and is_physics_pathway(row.get('Plan Descr'),
                                         row.get('Sub-Plan Descr')):
        return _passed_module(row.get('L1 modules'),
                              PHYSICS_REQUIRED_MODULE)
    return True


def numeric(seq):
    return [x for x in seq if isinstance(x, (int, float))
            and not isinstance(x, bool)]


# ----------------------------------------------------------------------
# Roster reading (full-cohort Module Summary)
# ----------------------------------------------------------------------

def read_roster_main(path):
    """Read one roster's Main sheet. Returns (module_code,
    [{sid, mark, ebn}, ...])."""
    rows = []
    wb = load_workbook(path, read_only=True, data_only=True)
    if 'Main' not in wb.sheetnames:
        wb.close()
        return None, rows
    ws = wb['Main']
    module_code = ws['A1'].value
    if module_code is not None:
        module_code = str(module_code).strip().upper().replace(' ', '')
    for row in ws.iter_rows(min_row=ROSTER_FIRST_DATA_ROW,
                            values_only=True):
        if not row or len(row) < 4:
            continue
        sno_val = row[ROSTER_COL_SNO - 1]
        if sno_val is None:
            continue
        try:
            sid = int(str(sno_val).strip())
        except (TypeError, ValueError):
            continue
        if not re.match(r'^4\d{7}$', str(sid)):
            continue
        rows.append({
            'sid':  sid,
            'mark': row[ROSTER_COL_MARK - 1],
            'ebn':  row[ROSTER_COL_EBN - 1],
        })
    wb.close()
    return module_code, rows


# ----------------------------------------------------------------------
# Table 1: Module Summary
# ----------------------------------------------------------------------

def _module_stats(marks, ebns):
    nums = numeric(marks)
    avg = (sum(nums) / len(nums)) if nums else None
    stdev = statistics.pstdev(nums) if len(nums) >= 2 else None
    pass_count = sum(1 for e in ebns
                     if isinstance(e, str)
                     and e.strip().upper() in ('P', 'PH'))
    return {
        'avg':      round(avg, 1) if avg is not None else None,
        'stdev':    round(stdev, 1) if stdev is not None else None,
        'pass':     pass_count,
        'students': len(marks),
    }


def build_module_summary(rosters_dir, summary_rows, level):
    SMP_DUPLICATE_TOLERANCE = 5
    level_digit = str(level)

    def _matches_level(code):
        m = re.match(r'^[A-Z]{3,4}(\d)', code or '')
        return bool(m) and m.group(1) == level_digit

    roster_paths = sorted(glob.glob(os.path.join(rosters_dir, '*.xlsx')))
    roster_paths = [p for p in roster_paths
                    if not os.path.basename(p).startswith('~$')]
    by_module = {}
    for path in roster_paths:
        code, rows = read_roster_main(path)
        if not code or not _matches_level(code):
            continue
        if code not in by_module:
            by_module[code] = {'marks': [], 'ebns': []}
        for r in rows:
            by_module[code]['marks'].append(r['mark'])
            by_module[code]['ebns'].append(r['ebn'])

    smp_by_module = defaultdict(lambda: {'marks': [], 'ebns': []})
    mods_col = f'L{level} modules'
    for s in summary_rows:
        cell = s.get(mods_col)
        if not cell:
            continue
        for line in str(cell).splitlines():
            code, mark, ebn = parse_module_line(line)
            if code is None or not _matches_level(code):
                continue
            smp_by_module[code]['marks'].append(mark)
            smp_by_module[code]['ebns'].append(ebn)

    cats_hint = {
        # L1
        'MTH1011': 30, 'MTH1015': 10, 'MTH1021': 30, 'MTH1025': 10,
        'SOR1020': 30, 'SOR1021': 10,
        'PHY1001': 40, 'PHY1002': 40, 'PHY1003': 20, 'PHY1004': 20,
        # L2
        'MTH2011': 20, 'MTH2014': 20, 'MTH2021': 20, 'MTH2031': 20,
        'MTH2012': 20, 'MTH2013': 20,
        'SOR2002': 20, 'SOR2003': 20,
        'PHY2001': 20, 'PHY2002': 20, 'PHY2003': 20, 'PHY2004': 20,
        'PHY2005': 20,
    }

    rows = []
    codes = sorted({c for c in (set(by_module) | set(smp_by_module))
                    if _matches_level(c)})
    for code in codes:
        roster_stats = (_module_stats(by_module[code]['marks'],
                                      by_module[code]['ebns'])
                        if code in by_module else None)
        smp_stats = (_module_stats(smp_by_module[code]['marks'],
                                   smp_by_module[code]['ebns'])
                     if code in smp_by_module else None)
        if roster_stats is not None:
            rows.append({
                'Module':       code,
                'CATS':         cats_hint.get(code, ''),
                'AVG':          roster_stats['avg'],
                'Standard Dev': roster_stats['stdev'],
                'Pass':         roster_stats['pass'],
                'Students':     roster_stats['students'],
            })
            if smp_stats and abs(
                    roster_stats['students'] - smp_stats['students']
                    ) > SMP_DUPLICATE_TOLERANCE:
                rows.append({
                    'Module':       f'{code} SMP',
                    'CATS':         cats_hint.get(code, ''),
                    'AVG':          smp_stats['avg'],
                    'Standard Dev': smp_stats['stdev'],
                    'Pass':         smp_stats['pass'],
                    'Students':     smp_stats['students'],
                })
        elif smp_stats is not None:
            rows.append({
                'Module':       code,
                'CATS':         cats_hint.get(code, ''),
                'AVG':          smp_stats['avg'],
                'Standard Dev': smp_stats['stdev'],
                'Pass':         smp_stats['pass'],
                'Students':     smp_stats['students'],
            })
    return rows


# ----------------------------------------------------------------------
# Table 2: Programme progression
# ----------------------------------------------------------------------

def build_programme_progression(summary_rows, level):
    counts = defaultdict(lambda: {'students': 0, 'progress': 0,
                                  'graduate': 0})
    for s in summary_rows:
        label = map_programme(s.get('Plan Descr'), s.get('Sub-Plan Descr'))
        counts[label]['students'] += 1
        if _level_progresses(s, level):
            counts[label]['progress'] += 1
        if _level_graduates(s, level):
            counts[label]['graduate'] += 1

    order = [label for label, _ in PROGRAMME_PATTERNS]
    if OTHER_PROGRAMME in counts:
        order.append(OTHER_PROGRAMME)

    cols = ['Programme', 'Students']
    if level in (1, 2, 3):
        cols.append('Progress')
    if level in (3, 4):
        cols.append('Graduate')

    rows = []
    for label in order:
        if label not in counts:
            continue
        c = counts[label]
        row = {'Programme': label, 'Students': c['students']}
        if 'Progress' in cols:
            row['Progress'] = c['progress']
        if 'Graduate' in cols:
            row['Graduate'] = c['graduate']
        rows.append(row)
    return rows, cols


# ----------------------------------------------------------------------
# Table 3: Year statistics
# ----------------------------------------------------------------------

def build_year_statistics(summary_rows, admit_terms, level, current_term):
    if not admit_terms:
        total = len(summary_rows)
        progress = sum(1 for s in summary_rows
                       if _level_progresses(s, level))
        return [{'Category': 'Total', 'Students': total,
                 'Progress': progress}]

    try:
        current_n = int(current_term)
        expected_n = current_n - (level - 1) * 10
    except (TypeError, ValueError):
        expected_n = None

    def _bucket_year(sid):
        t = admit_terms.get(sid)
        if t is None:
            return 'unknown'
        try:
            n = int(str(t).strip())
        except (TypeError, ValueError):
            return 'unknown'
        if expected_n is None:
            return 'unknown'
        if n == expected_n:
            return 'on-time'
        if n < expected_n:
            return 'repeat year'
        return 'transfer in'

    def _bucket_family(plan):
        plan = (plan or '').lower()
        if any(k in plan for k in ('msci', 'mmath', 'mphys')):
            return 'M.Sci.'
        if 'bsc' in plan:
            return 'B.Sc.'
        return 'Other'

    buckets = defaultdict(lambda: defaultdict(
        lambda: {'students': 0, 'progress': 0}))
    for s in summary_rows:
        sid = s.get('ID')
        try:
            sid = int(str(sid).strip()) if sid is not None else None
        except (TypeError, ValueError):
            sid = None
        fam = _bucket_family(s.get('Plan Descr'))
        sub = _bucket_year(sid) if sid is not None else 'unknown'
        buckets[fam][sub]['students'] += 1
        if _level_progresses(s, level):
            buckets[fam][sub]['progress'] += 1

    rows = []
    for fam in ('B.Sc.', 'M.Sci.', 'Other'):
        for sub in ('on-time', 'repeat year', 'transfer in', 'unknown'):
            stats = buckets[fam].get(sub)
            if not stats or stats['students'] == 0:
                continue
            rows.append({
                'Category': f"{fam} {sub}",
                'Students': stats['students'],
                'Progress': stats['progress'],
            })

    total = len(summary_rows)
    progress = sum(1 for s in summary_rows if _level_progresses(s, level))
    rows.append({'Category': 'Total', 'Students': total,
                 'Progress': progress})
    return rows


# ----------------------------------------------------------------------
# Table 4: CATS distribution (L1 only)
# ----------------------------------------------------------------------

def build_cats_distribution(summary_rows, level):
    cats_total = LEVEL_CONFIG[level]['cats_total']
    cats_buckets = list(range(cats_total, -10, -10))
    cfg = LEVEL_CONFIG[level]
    if cfg.get('cumulative'):
        def _cats(s):
            total = 0
            for L in range(1, level + 1):
                v = s.get(f'L{L}_CATS')
                if not isinstance(v, (int, float)):
                    return None
                total += v
            return total
        column_label = ' + '.join(f'L{L}_CATS' for L in range(1, level + 1))
    else:
        def _cats(s):
            v = s.get(f'L{level}_CATS')
            return v if isinstance(v, (int, float)) else None
        column_label = f'L{level}_CATS'

    counts = Counter()
    for s in summary_rows:
        v = _cats(s)
        if v is None:
            continue
        bucket = int(math.floor(v / 10)) * 10
        bucket = max(0, min(cats_total, bucket))
        counts[bucket] += 1
    return [
        {'CATS achieved': b, 'Number of students': counts.get(b, 0)}
        for b in cats_buckets
    ], column_label


# ----------------------------------------------------------------------
# Table 5: Non-progression breakdown
# ----------------------------------------------------------------------

def _count_failures(modules_cell):
    fails = 0
    has_numeric = False
    has_abs = False
    for line in str(modules_cell or '').splitlines():
        code, mark, ebn = parse_module_line(line)
        if code is None:
            continue
        if mark is not None:
            has_numeric = True
            if isinstance(ebn, str) and ebn.upper().startswith('F'):
                fails += 1
        else:
            has_abs = True
    abs_only = has_abs and not has_numeric
    return fails, abs_only


def build_non_progression(summary_rows, level):
    by_fails = Counter()
    abs_only_total = 0
    mods_col = f'L{level} modules'
    for s in summary_rows:
        if _level_progresses(s, level):
            continue
        fails, abs_only = _count_failures(s.get(mods_col))
        if abs_only:
            abs_only_total += 1
            continue
        by_fails[fails] += 1
    rows = []
    for n in sorted(by_fails):
        label = (f'F {n} module(s)' if n > 0
                 else 'Non-progressing, no F recorded')
        rows.append({'Category': label, 'Number of students': by_fails[n]})
    if abs_only_total:
        rows.append({'Category': 'AbsM only',
                     'Number of students': abs_only_total})
    return rows


# ----------------------------------------------------------------------
# Table 6: Transfer recommendations (L2 + L3)
# ----------------------------------------------------------------------

def _transfer_eligible(row, level):
    """A student is transfer-eligible at <level> only if their
    weighted average is >= TRANSFER_AVG_THRESHOLD at every transfer
    level from L2 up to and including <level>."""
    for L in range(2, level + 1):
        if L not in TRANSFER_WEIGHTS:
            continue
        wavg = _weighted_avg_for_transfer(row, L)
        if wavg is None or wavg < TRANSFER_AVG_THRESHOLD:
            return False
    return True


def _weighted_avg_for_transfer(row, level):
    """Weighted average for transfer eligibility at <level>. Levels
    the student has no average for are excluded and the remaining
    weights are renormalised (so a true L2 transfer-in is scored on
    L2 alone, not on a formula that pretends a missing L1 was 0)."""
    weights = TRANSFER_WEIGHTS.get(level)
    if not weights:
        return None
    present = []
    for L, w in weights.items():
        v = row.get(f'L{L}_avg')
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            present.append((L, w, v))
    if not present:
        return None
    total_w = sum(w for _, w, _ in present)
    if total_w <= 0:
        return None
    return sum(w * v for _, w, v in present) / total_w


def build_transfer_recommendations(summary_rows, level):
    weights = TRANSFER_WEIGHTS.get(level)
    if not weights:
        return None, None, None, None

    downgrade_label = (
        '4-year students who must graduate as BSc (< 55)'
        if level == 3 else 'Masters must downgrade (< 55)')
    upgrade_label  = 'BSc eligible for upgrade (>= 55)'
    continue_label = '4-year students who can continue (>= 55)'
    info_label     = 'BSc not eligible (< 55) -- info only'

    counts = {upgrade_label: 0, downgrade_label: 0,
              continue_label: 0, info_label: 0}
    upgrade, downgrade = [], []

    avg_cols = [f'L{L}_avg' for L in sorted(weights.keys())]
    list_cols = (['ID', 'Last', 'First', 'Plan Descr', 'Sub-Plan Descr']
                 + avg_cols + ['Weighted avg'])
    show_l2_wavg = level >= 3
    if show_l2_wavg:
        list_cols.append('L2 Weighted avg')

    for s in summary_rows:
        label = map_programme(s.get('Plan Descr'), s.get('Sub-Plan Descr'))
        wavg = _weighted_avg_for_transfer(s, level)
        if wavg is None:
            continue
        wavg_round = round(wavg, 2)
        student_rec = {
            'ID':             s.get('ID'),
            'Last':           s.get('Last'),
            'First':          s.get('First'),
            'Plan Descr':     s.get('Plan Descr'),
            'Sub-Plan Descr': s.get('Sub-Plan Descr'),
            'Weighted avg':   wavg_round,
        }
        for c in avg_cols:
            student_rec[c] = s.get(c)
        if show_l2_wavg:
            l2_wavg = _weighted_avg_for_transfer(s, 2)
            student_rec['L2 Weighted avg'] = (
                round(l2_wavg, 2) if l2_wavg is not None else None)

        eligible = _transfer_eligible(s, level)

        # Only the transferable BSc programmes are considered.
        # Maths + Language and Maths w Finance students are silently
        # skipped (no MSci variant exists).
        if label in TRANSFERABLE_BSC_PROGRAMMES:
            if eligible:
                counts[upgrade_label] += 1
                upgrade.append(student_rec)
            else:
                counts[info_label] += 1
        elif label in FOUR_YEAR_PROGRAMMES:
            if eligible:
                counts[continue_label] += 1
            else:
                counts[downgrade_label] += 1
                downgrade.append(student_rec)

    summary = [{'Category': k, 'Number of students': v}
               for k, v in counts.items()]
    upgrade.sort(key=lambda r: -r['Weighted avg'])
    downgrade.sort(key=lambda r: -r['Weighted avg'])
    return summary, upgrade, downgrade, list_cols


# ----------------------------------------------------------------------
# Per-level entry point
# ----------------------------------------------------------------------

def run_for_level(qsis_file, rosters_dir, level, output_path):
    print(f"=== Reading {qsis_file} (L{level}) ===")
    summary = read_summary_rows(qsis_file, level)
    print(f"  {len(summary)} L{level}_summary rows")
    admit = read_admit_terms(qsis_file, level)
    current_term = read_current_term(qsis_file)
    print(f"  Admit-term lookups for {len(admit)} sids; "
          f"current term = {current_term}")

    print("=== Building tables ===")
    module_summary = build_module_summary(rosters_dir, summary, level)
    progress_table, progress_cols = build_programme_progression(summary, level)
    year_table     = build_year_statistics(summary, admit, level, current_term)
    if level == 1:
        cats_table, cats_column_label = build_cats_distribution(summary, level)
    else:
        cats_table, cats_column_label = None, None
    non_prog_table = build_non_progression(summary, level)
    print(f"  ModuleSummary    : {len(module_summary)} rows")
    print(f"  ProgrammeProgress: {len(progress_table)} rows ({progress_cols})")
    print(f"  YearStatistics   : {len(year_table)} rows")
    if cats_table is not None:
        print(f"  CATSDistribution : {len(cats_table)} rows "
              f"(bucketed by {cats_column_label})")
    else:
        print(f"  CATSDistribution : skipped (only emitted at L1)")
    print(f"  NonProgression   : {len(non_prog_table)} rows")

    print(f"=== Writing {output_path} ===")
    wb = Workbook()
    if 'Sheet' in wb.sheetnames:
        del wb['Sheet']

    write_sheet(wb, 'ModuleSummary', module_summary,
                ['Module', 'CATS', 'AVG', 'Standard Dev', 'Pass', 'Students'],
                column_widths={'Module': 14, 'CATS': 8, 'AVG': 8,
                               'Standard Dev': 14, 'Pass': 8, 'Students': 10})
    write_sheet(wb, 'ProgrammeProgression', progress_table, progress_cols,
                column_widths={'Programme': 32, 'Students': 12,
                               'Progress': 12, 'Graduate': 12})
    write_sheet(wb, 'YearStatistics', year_table,
                ['Category', 'Students', 'Progress'],
                column_widths={'Category': 24, 'Students': 12,
                               'Progress': 12})
    if cats_table is not None:
        write_sheet(wb, 'CATSDistribution', cats_table,
                    ['CATS achieved', 'Number of students'],
                    column_widths={'CATS achieved': 16,
                                   'Number of students': 22})
    write_sheet(wb, 'NonProgression', non_prog_table,
                ['Category', 'Number of students'],
                column_widths={'Category': 32, 'Number of students': 22})

    if level in TRANSFER_WEIGHTS:
        summary_counts, upgrade_list, downgrade_list, list_cols = \
            build_transfer_recommendations(summary, level)
        downgrade_title = (
            f'4-year students who must graduate as BSc '
            f'(weighted avg < {TRANSFER_AVG_THRESHOLD:g})'
            if level == 3
            else f'4-year students who must downgrade to BSc '
                 f'(weighted avg < {TRANSFER_AVG_THRESHOLD:g})')
        print(f"  TransferRecommendations: "
              f"{len(upgrade_list)} upgrade-eligible, "
              f"{len(downgrade_list)} "
              f"{'must-graduate' if level == 3 else 'must-downgrade'}")
        if 'TransferRecommendations' in wb.sheetnames:
            del wb['TransferRecommendations']
        ws = wb.create_sheet('TransferRecommendations')
        list_widths = {'ID': 11, 'Last': 14, 'First': 14,
                       'Plan Descr': 28, 'Sub-Plan Descr': 22,
                       'L1_avg': 9, 'L2_avg': 9, 'L3_avg': 9,
                       'Weighted avg': 14, 'L2 Weighted avg': 16}
        next_row = write_table(
            ws, summary_counts, ['Category', 'Number of students'],
            start_row=1, title='Summary counts',
            column_widths={'Category': 46, 'Number of students': 22})
        next_row = write_table(
            ws, upgrade_list, list_cols,
            start_row=next_row,
            title=f'BSc students eligible for upgrade '
                  f'(weighted avg >= {TRANSFER_AVG_THRESHOLD:g})',
            column_widths=list_widths)
        write_table(
            ws, downgrade_list, list_cols,
            start_row=next_row,
            title=downgrade_title,
            column_widths=list_widths)

    wb.save(output_path)
    print("Done.")


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description=("Reproduce the manually compiled 'Level N Overview' "
                     "tables and write them to an xlsx workbook."),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  # Produce L1, L2 and L3 overviews in one go (default)
  python level_overview.py -q test_summary.xlsx -r rosters

  # Just one level
  python level_overview.py -q test_summary.xlsx -r rosters -l 2

  # Override the output filename for a single-level run
  python level_overview.py -q test_summary.xlsx -r rosters \\
                           -l 3 -o l3_report.xlsx
""")
    parser.add_argument('-q', '--qsis-file', required=True,
                        help='Path to the level_summary output workbook.')
    parser.add_argument('-r', '--rosters-dir', required=True,
                        help='Directory of per-module GradeRoster xlsx files.')
    parser.add_argument('-l', '--level', type=int, default=None,
                        choices=(1, 2, 3, 4),
                        help='Level to report on (1..4). If omitted, '
                             f'overviews are produced for levels '
                             f'{", ".join(map(str, DEFAULT_LEVELS))}.')
    parser.add_argument('-o', '--output', default=None,
                        help='Output xlsx (default: level<L>_overview.xlsx). '
                             'Only valid in combination with -l.')
    args = parser.parse_args()

    if not os.path.exists(args.qsis_file):
        parser.error(f"input file '{args.qsis_file}' not found")
    if not os.path.isdir(args.rosters_dir):
        parser.error(f"rosters dir '{args.rosters_dir}' not found")

    if args.level is None:
        if args.output:
            parser.error('-o cannot be used without -l: when running '
                         'multiple levels each gets its own default '
                         'output file.')
        levels_to_run = list(DEFAULT_LEVELS)
    else:
        levels_to_run = [args.level]

    for level in levels_to_run:
        output_path = args.output or f'level{level}_overview.xlsx'
        run_for_level(args.qsis_file, args.rosters_dir, level, output_path)


if __name__ == '__main__':
    main()
