#!/usr/bin/env python3
"""
gender_analysis.py

Read the level summary sheets produced by level_summary.py and
generate a PDF of gender-breakdown histograms:

  Page 1: L1 progression by gender   (rule: L1_CATS >= 100)
  Page 2: L2 progression by gender   (rule: L1_CATS + L2_CATS >= 220)
  Page 3: L3 progression by gender   (rule: 'can progress' = Y;
                                     4-year pathways only)
  Page 4: L3 degree-classification breakdown by gender (3-year
                                     pathways only -- 4-year students
                                     are already counted on Page 3)
  Page 5: L4 degree-classification breakdown by gender

Each chart is a 2-panel figure: a stacked bar chart on the left
(M segment at the bottom, F/X on top, total annotated above each
stack) and a cohort gender-split pie + averages block on the right.
The averages block reports the level average on the progression
pages and the degree mark on the classification pages; on the
classification pages it's restricted to graduating students so that
failing students don't drag the mean down.

F and X are bucketed together as 'F/X' (female + non-binary). N and
U values are folded into the same bucket. Anything else falls into a
catch-all 'Other' that appears only in the cohort pie.

Numeric tables print to stdout for cross-reference.

Usage:
    python gender_analysis.py -q test_summary.xlsx
    python gender_analysis.py -q test_summary.xlsx \\
                              -o gender_breakdown.pdf
"""

import os
import argparse
from collections import Counter

from openpyxl import load_workbook

import matplotlib
matplotlib.use('Agg')                     # headless-safe PDF backend
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.backends.backend_pdf import PdfPages

from smp_exams.summary_io import read_summary_rows as _read_summary_rows


# ----------------------------------------------------------------------
# Configuration
# ----------------------------------------------------------------------
GENDERS_ORDER = ('Overall', 'F/X', 'M')
GENDER_COLOURS = {
    'Overall': '#5B7B96',
    'F/X':     '#FF0000',
    'M':       '#7AA095',
    'Other':   '#BBBBBB',   # cohort-pie fallback
}
CLASSES = ('First', '2:1', '2:2', 'Third')
LEVEL_SHEETS = ('L1_summary', 'L2_summary', 'L3_summary', 'L4_summary')


# ----------------------------------------------------------------------
# Bucketing & counting
# ----------------------------------------------------------------------

def gender_bucket(value):
    """Map a raw Gender cell to one of the named buckets used by the
    histograms. F, X, N and U are all folded into 'F/X' (non-male).
    Anything else falls into 'Other'."""
    if value in ('F', 'X', 'N', 'U'):
        return 'F/X'
    if value == 'M':
        return 'M'
    return 'Other'


def counts_3way(rows, predicate):
    """For a Y/N predicate, return {True/False: Counter}, where each
    Counter is keyed by gender bucket ('Overall', 'F/X', 'M')."""
    result = {True: Counter(), False: Counter()}
    for r in rows:
        outcome = bool(predicate(r))
        b = gender_bucket(r.get('Gender'))
        result[outcome]['Overall'] += 1
        if b in ('F/X', 'M'):
            result[outcome][b] += 1
    return result


def classification_counts(rows, classes=CLASSES):
    """{class -> Counter} for the named classes. Anything outside
    <classes> (NA, blank, ABS, ...) is ignored."""
    result = {c: Counter() for c in classes}
    for r in rows:
        c = r.get('classification')
        if c not in result:
            continue
        b = gender_bucket(r.get('Gender'))
        result[c]['Overall'] += 1
        if b in ('F/X', 'M'):
            result[c][b] += 1
    return result


# ----------------------------------------------------------------------
# Per-level predicates -- the rules from level_overview duplicated
# here so the gender script can run against any summary file
# independently.
# ----------------------------------------------------------------------

def _l1_progress(r):
    v = r.get('L1_CATS')
    return isinstance(v, (int, float)) and v >= 100


def _l2_progress(r):
    v1, v2 = r.get('L1_CATS'), r.get('L2_CATS')
    return (isinstance(v1, (int, float)) and isinstance(v2, (int, float))
            and (v1 + v2) >= 220)


def _l3_progress(r):
    """Y in the 'can progress' column."""
    return str(r.get('can progress', '')).strip().upper() == 'Y'


def _can_graduate(r):
    """Y in the 'can graduate' column -- used to filter the degree-
    mark averages on the L3/L4 classification pages so that failing
    students don't drag the means down."""
    return str(r.get('can graduate', '')).strip().upper() == 'Y'


# ----------------------------------------------------------------------
# Plotting helpers
# ----------------------------------------------------------------------

def _set_ymax(ax, max_value, padding=1.18, floor=5):
    ax.set_ylim(0, max(floor, max_value * padding))


def _label_nonzero(ax, bars, **kwargs):
    """Place segment labels only where the bar has a non-zero height
    (so a zero-height segment doesn't print '0' on the axis)."""
    labels = [str(int(b.get_height())) if b.get_height() > 0 else ''
              for b in bars]
    ax.bar_label(bars, labels=labels, **kwargs)


def _draw_stacked_gender_bars(ax, x, m_vals, fx_vals, width=0.55):
    """Draw M (bottom) + F/X (top) stacked bars at the given x
    positions. Returns the per-bar totals."""
    bars_m = ax.bar(x, m_vals, width, label='M',
                    color=GENDER_COLOURS['M'], edgecolor='#333',
                    linewidth=0.6)
    bars_fx = ax.bar(x, fx_vals, width, bottom=m_vals, label='F/X',
                     color=GENDER_COLOURS['F/X'], edgecolor='#333',
                     linewidth=0.6)
    _label_nonzero(ax, bars_m, label_type='center', fontsize=9,
                   color='white', fontweight='bold')
    _label_nonzero(ax, bars_fx, label_type='center', fontsize=9,
                   color='white', fontweight='bold')
    totals = [m + fx for m, fx in zip(m_vals, fx_vals)]
    for xi, t in zip(x, totals):
        if t > 0:
            ax.text(xi, t, f' {t}', ha='center', va='bottom',
                    fontsize=10, fontweight='bold')
    return totals


def plot_progress(ax, data, title, subtitle=None):
    """Single stacked bar per category: 'Can progress' / 'Cannot
    progress'. M at the bottom, F/X on top."""
    cats = ('Can progress', 'Cannot progress')
    keys = (True, False)
    x = np.arange(len(cats))
    m_vals  = [data[k].get('M', 0)   for k in keys]
    fx_vals = [data[k].get('F/X', 0) for k in keys]
    totals = _draw_stacked_gender_bars(ax, x, m_vals, fx_vals)

    ax.set_xticks(x); ax.set_xticklabels(cats)
    ax.set_ylabel('Number of students')
    ax.set_title(title, fontsize=14, weight='bold')
    if subtitle:
        ax.text(0.5, 1.02, subtitle, transform=ax.transAxes,
                ha='center', va='bottom', fontsize=10, style='italic',
                color='#555')
    ax.legend(loc='upper right', framealpha=0.9)
    ax.grid(axis='y', alpha=0.25); ax.set_axisbelow(True)
    _set_ymax(ax, max(totals) if totals else 0)


def plot_classification(ax, cls_data, title, subtitle=None):
    """One stacked bar per classification (First / 2:1 / 2:2 /
    Third). M at the bottom, F/X on top."""
    x = np.arange(len(CLASSES))
    m_vals  = [cls_data[c].get('M', 0)   for c in CLASSES]
    fx_vals = [cls_data[c].get('F/X', 0) for c in CLASSES]
    totals = _draw_stacked_gender_bars(ax, x, m_vals, fx_vals)

    ax.set_xticks(x); ax.set_xticklabels(CLASSES)
    ax.set_ylabel('Number of students')
    ax.set_title(title, fontsize=14, weight='bold')
    if subtitle:
        ax.text(0.5, 1.02, subtitle, transform=ax.transAxes,
                ha='center', va='bottom', fontsize=10, style='italic',
                color='#555')
    ax.legend(loc='upper right', framealpha=0.9)
    ax.grid(axis='y', alpha=0.25); ax.set_axisbelow(True)
    _set_ymax(ax, max(totals) if totals else 0)


def plot_gender_pie(ax, rows, title='Cohort gender split'):
    """Pie chart showing the level cohort split by gender bucket."""
    counts = Counter()
    for r in rows:
        counts[gender_bucket(r.get('Gender'))] += 1
    order = [k for k in ('M', 'F/X', 'Other') if counts.get(k, 0) > 0]
    sizes = [counts[k] for k in order]
    colours = [GENDER_COLOURS.get(k, '#CCCCCC') for k in order]
    total = sum(sizes)
    labels = [f"{k}\n{counts[k]} ({100 * counts[k] / total:.0f}%)"
              for k in order]
    ax.pie(sizes, labels=labels, colors=colours, startangle=90,
           textprops={'fontsize': 9},
           wedgeprops={'edgecolor': '#333', 'linewidth': 0.6})
    ax.set_title(title, fontsize=11); ax.set_aspect('equal')


def averages_by_gender(rows, value_key):
    """Mean of <value_key> across rows, bucketed into Overall, F/X
    and M. Non-numeric values are skipped. Returns a dict with the
    three averages (None when the bucket has no values)."""
    buckets = {'Overall': [], 'F/X': [], 'M': []}
    for r in rows:
        v = r.get(value_key)
        if not isinstance(v, (int, float)) or isinstance(v, bool):
            continue
        buckets['Overall'].append(v)
        b = gender_bucket(r.get('Gender'))
        if b in ('F/X', 'M'):
            buckets[b].append(v)

    def _mean(vals):
        return (sum(vals) / len(vals)) if vals else None

    return {k: _mean(v) for k, v in buckets.items()}


def annotate_averages_below(ax, averages, heading):
    """4-line averages block beneath an axes (used for the pie side
    panel). Monospace so columns align."""
    def _fmt(v):
        return f"{v:.1f}" if v is not None else "n/a"
    lines = (
        f"{heading}",
        f"  Overall : {_fmt(averages['Overall'])}",
        f"  F/X     : {_fmt(averages['F/X'])}",
        f"  M       : {_fmt(averages['M'])}",
    )
    ax.text(0.5, -0.10, '\n'.join(lines), transform=ax.transAxes,
            ha='center', va='top', fontsize=9, family='monospace')


# ----------------------------------------------------------------------
# Numeric tables printer
# ----------------------------------------------------------------------

def _row_fmt(counter):
    return '  ' + '  '.join(f'{g}={counter.get(g, 0)}' for g in GENDERS_ORDER)


def print_tables(l1_prog, l2_prog, l3_prog, l3_cls, l4_cls):
    print('\n--- Numeric summary ---')
    print('L1 progression (L1_CATS >= 100):')
    print('  Can progress    ', _row_fmt(l1_prog[True]))
    print('  Cannot progress ', _row_fmt(l1_prog[False]))
    print('L2 progression (L1_CATS + L2_CATS >= 220):')
    print('  Can progress    ', _row_fmt(l2_prog[True]))
    print('  Cannot progress ', _row_fmt(l2_prog[False]))
    print('L3 progression (4-year pathways only, can progress = Y):')
    print('  Can progress    ', _row_fmt(l3_prog[True]))
    print('  Cannot progress ', _row_fmt(l3_prog[False]))
    print('L3 classifications (3-year pathways only):')
    for c in CLASSES:
        print(f'  {c:6s}', _row_fmt(l3_cls[c]))
    print('L4 classifications:')
    for c in CLASSES:
        print(f'  {c:6s}', _row_fmt(l4_cls[c]))


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description=(
            "Generate a PDF of gender-breakdown histograms from the "
            "level summary sheets produced by level_summary.py. "
            "Requires a 'Gender' column on each L#_summary sheet."),
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python gender_analysis.py -q test_summary.xlsx
  python gender_analysis.py -q test_summary.xlsx -o gender_breakdown.pdf
""")
    parser.add_argument('-q', '--summary-file', required=True,
                        help='Path to the level_summary output workbook.')
    parser.add_argument('-o', '--output', default=None,
                        help='Output PDF filename '
                             '(default: <input>_gender_breakdown.pdf).')
    args = parser.parse_args()

    if not os.path.exists(args.summary_file):
        print(f"Error: summary file '{args.summary_file}' not found")
        raise SystemExit(1)

    output_path = args.output
    if not output_path:
        base, _ = os.path.splitext(args.summary_file)
        output_path = f"{base}_gender_breakdown.pdf"

    print(f"=== Loading summary workbook: {args.summary_file} ===")
    # Open the workbook once and check which sheets are present.
    wb = load_workbook(args.summary_file, read_only=True, data_only=True)
    present = {sn for sn in LEVEL_SHEETS if sn in wb.sheetnames}
    missing = [sn for sn in LEVEL_SHEETS if sn not in present]
    if missing:
        print(f"Warning: missing sheet(s) {missing} -- "
              f"those pages will be skipped.")
    wb.close()

    def _read(level):
        sheet = f'L{level}_summary'
        return _read_summary_rows(args.summary_file, level) \
            if sheet in present else []

    l1_rows = _read(1); l2_rows = _read(2)
    l3_rows = _read(3); l4_rows = _read(4)

    # L3 splits cleanly into two cohorts: 4-year students are
    # accounted for in the progression bar (they're the ones whose
    # 'can progress' decision matters), and 3-year students are
    # accounted for in the classification bar (they graduate at L3).
    # Counting either group twice would double-credit them, so each
    # downstream table picks the right subset.
    l3_rows_4yr = [r for r in l3_rows
                   if r.get('Course Length (yrs)') == 4]
    l3_rows_3yr = [r for r in l3_rows
                   if r.get('Course Length (yrs)') == 3]

    l1_prog = counts_3way(l1_rows, _l1_progress)
    l2_prog = counts_3way(l2_rows, _l2_progress)
    l3_prog = counts_3way(l3_rows_4yr, _l3_progress)
    l3_cls  = classification_counts(l3_rows_3yr)
    l4_cls  = classification_counts(l4_rows)

    print_tables(l1_prog, l2_prog, l3_prog, l3_cls, l4_cls)

    plt.rcParams.update({'font.family': 'DejaVu Sans', 'font.size': 11})

    def _new_two_panel(width=10.0, height=5.5):
        """Figure with bar-chart axes (left) + pie axes (right). 3:1
        width ratio leaves the bar chart unsquished."""
        fig = plt.figure(figsize=(width, height))
        gs = fig.add_gridspec(1, 2, width_ratios=[3, 1], wspace=0.25)
        ax_bars = fig.add_subplot(gs[0])
        ax_pie  = fig.add_subplot(gs[1])
        return fig, ax_bars, ax_pie

    with PdfPages(output_path) as pdf:
        if l1_rows:
            fig, ax_bars, ax_pie = _new_two_panel()
            plot_progress(ax_bars, l1_prog, 'L1 progression by gender')
            plot_gender_pie(ax_pie, l1_rows,
                            title=f'L1 cohort ({len(l1_rows)})')
            annotate_averages_below(
                ax_pie, averages_by_gender(l1_rows, 'L1_avg'),
                'L1 average')
            pdf.savefig(fig, bbox_inches='tight'); plt.close(fig)

        if l2_rows:
            fig, ax_bars, ax_pie = _new_two_panel()
            plot_progress(ax_bars, l2_prog, 'L2 progression by gender')
            plot_gender_pie(ax_pie, l2_rows,
                            title=f'L2 cohort ({len(l2_rows)})')
            annotate_averages_below(
                ax_pie, averages_by_gender(l2_rows, 'L2_avg'),
                'L2 average')
            pdf.savefig(fig, bbox_inches='tight'); plt.close(fig)

        if l3_rows_4yr:
            fig, ax_bars, ax_pie = _new_two_panel()
            plot_progress(ax_bars, l3_prog,
                          'L3 progression by gender (4-year pathways only)')
            plot_gender_pie(ax_pie, l3_rows_4yr,
                            title=f'L3 4-yr cohort ({len(l3_rows_4yr)})')
            annotate_averages_below(
                ax_pie, averages_by_gender(l3_rows_4yr, 'L3_avg'),
                'L3 average (4-yr)')
            pdf.savefig(fig, bbox_inches='tight'); plt.close(fig)

        if l3_rows_3yr:
            fig, ax_bars, ax_pie = _new_two_panel(width=10.5)
            plot_classification(
                ax_bars, l3_cls,
                'L3 degree-classification breakdown by gender '
                '(3-year pathways only)')
            plot_gender_pie(
                ax_pie, l3_rows_3yr,
                title=f'L3 3-yr cohort ({len(l3_rows_3yr)})')
            # Restrict the degree-mark averages to graduating
            # 3-year students -- the only ones whose L3 mark IS a
            # final degree mark this year.
            l3_grads = [r for r in l3_rows_3yr if _can_graduate(r)]
            annotate_averages_below(
                ax_pie, averages_by_gender(l3_grads, 'degree mark'),
                f'Degree mark (graduates: {len(l3_grads)})')
            pdf.savefig(fig, bbox_inches='tight'); plt.close(fig)

        if l4_rows:
            fig, ax_bars, ax_pie = _new_two_panel(width=10.5)
            plot_classification(
                ax_bars, l4_cls,
                'L4 degree-classification breakdown by gender')
            plot_gender_pie(ax_pie, l4_rows,
                            title=f'L4 cohort ({len(l4_rows)})')
            l4_grads = [r for r in l4_rows if _can_graduate(r)]
            annotate_averages_below(
                ax_pie, averages_by_gender(l4_grads, 'degree mark'),
                f'Degree mark (graduates: {len(l4_grads)})')
            pdf.savefig(fig, bbox_inches='tight'); plt.close(fig)

    print(f"\n=== Wrote {output_path} ===")


if __name__ == '__main__':
    main()
