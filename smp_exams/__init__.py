"""
smp_exams -- shared library for the School of Mathematics & Physics
exam-board processing scripts.

Submodules:

  qsis        QSIS column constants + mark / EBN / ABS-code extraction
              and the workbook reader `collect_sheet_data`.
  pathways    Plan / Sub-Plan parsing: programme bucketing, placement
              detection, terminal-BSc detection, the per-student
              subject filter.
  degree      Degree mark / classification / predominance, plus the
              `can_graduate_at` and `can_progress_at` rule engines.
  modules     Format and parse the 'L<N> modules' summary cell.
  summary_io  Read the summary workbook produced by level_summary.
  xlsx        Shared write helpers (table writer + header styles).

Companion scripts (run from the parent directory):
  populate_qsis     -- fill the qsis_report with roster + external marks
  level_summary     -- append L1_summary..L4_summary sheets
  level_overview    -- build the per-level overview report workbooks
  gender_analysis   -- produce the gender-breakdown histograms PDF
"""

__version__ = '0.1.0'
