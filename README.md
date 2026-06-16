# SMP Exams — exam-board processing scripts

End-to-end pipeline for processing the QSIS export plus per-module grade
rosters into:

1. A filled-in QSIS workbook with marks merged from every available source.
2. Per-level summary sheets (`L1_summary` … `L4_summary`) with weighted
   averages, CATS totals, classification, predominance, can-graduate /
   can-progress flags and an award-nomination rank score.
3. Per-level overview report workbooks (Module Summary, Programme
   Progression, Year Statistics, CATS Distribution, Non-Progression,
   Transfer Recommendations).
4. A PDF of gender-breakdown histograms with cohort gender-split pies and
   per-bucket averages.

## Layout

```
exams/
  populate_qsis.py        # Step 1: fill the qsis_report with mark data
  level_summary.py        # Step 2: append L#_summary sheets
  level_overview.py       # Step 3: build the per-level overview workbooks
  gender_analysis.py      # Step 4: produce the gender-breakdown PDF
  smp_exams/              # shared library used by all four scripts
    __init__.py
    qsis.py               # QSIS column constants + mark extraction
    pathways.py           # programme / placement / subject filter logic
    degree.py             # classification + predominance + progression
    modules.py            # 'L<N> modules' summary-cell format
    summary_io.py         # readers for summary + admit-term workbooks
    xlsx.py               # shared workbook write helpers
  README.md
  pyproject.toml
```

Inputs that the scripts expect (you supply these):
* a QSIS export `qsis_report.xlsx`
* a directory of per-module grade rosters (e.g. `rosters/`)
* optionally a directory of external-summary workbooks from other
  schools (e.g. `external/`)
* optionally a separate directory holding supplementary (resit) rosters

## Dependencies

Tested against Python 3.10+. The runtime requirements are:

* `openpyxl`
* `matplotlib` and `numpy` (only the gender-analysis script needs these)

Install in a virtualenv:

```
pip install openpyxl matplotlib numpy
```

Or, if you'd like to install the helper library as an editable package,
from this directory:

```
pip install -e .
```

The four top-level scripts can be run directly from this directory and
do not need the package to be installed (they import `smp_exams.*` and
Python will find it via the current working directory).

## Workflow

A typical run looks like this. Substitute your own filenames for the
inputs; the outputs use the defaults shown.

### 1. Populate QSIS

Fill in the gaps in the QSIS export using per-module roster files plus
any external-summary workbooks supplied by other schools.

```
python populate_qsis.py -q qsis_report.xlsx -d rosters -ds supp \
                        -x external -o qsis_report_filled.xlsx
```

* `-q` is the input QSIS file.
* `-d` is a directory of per-module rosters (repeatable).
* `-ds` is a directory of supplementary/resit rosters (repeatable).
* `-x` is an external-summary workbook file OR a directory of such
  files (repeatable). The default sheet name is `Summary`; override
  globally with `--external-sheet`.
* `-o` is the output workbook (default: `<input>_filled.xlsx`).

The script only fills *empty* Mark/MarkResult and Resit/ResitResult
cells — anything already populated in QSIS is left alone. External
cells whose value begins with `ABS` (case-insensitive) are recognised
as exam-board absent notes: the string lands in MarkResult and the
Mark cell is set to `NA`.

### 2. Build the per-level summary sheets

Add `L1_summary` … `L4_summary` to the filled QSIS workbook.

```
python level_summary.py -q qsis_report_filled.xlsx \
                        -x external \
                        -o qsis_report_with_summary.xlsx
```

* `-q` is the filled QSIS workbook from Step 1.
* `-x` (optional) repeats the external-summary path so that non-QSIS
  students (e.g. Physics-only) are folded into the rank-score
  denominator on each module. They do *not* appear as summary rows.
* `-o` is the output (default: `<input>_summary.xlsx`).

Each summary row carries: `ID, Last, First, Gender, Plan Descr,
Sub-Plan Descr, Course Length, L#_avg, L#_CATS, L# modules, [L3/L4
extras], rank score, CATS overflow`. Rows are grouped by Plan +
Sub-Plan and sorted by the level's primary metric (degree mark for
L3/L4, level average for L1/L2), highest first.

Students currently on placement (an `MTH3099` or `PHY3099` row with
no graded result) are excluded from L3 and L4 summaries. Students on
terminal-BSc programmes (Maths + French/Spanish/Finance) show
`can progress = NA`.

### 3. Build the overview report workbooks

Reproduce the manually compiled Level N Overview tables.

```
python level_overview.py -q qsis_report_with_summary.xlsx -r rosters
```

By default this produces `level1_overview.xlsx`, `level2_overview.xlsx`
and `level3_overview.xlsx` in one go. To produce a single level:

```
python level_overview.py -q qsis_report_with_summary.xlsx -r rosters \
                         -l 2 -o l2_report.xlsx
```

(`-o` is only valid in single-level mode.)

Each overview workbook contains:

* **ModuleSummary** — per-module CATS, AVG, Standard Dev, Pass,
  Students (full-cohort row plus an SMP subset where the school
  shares the module).
* **ProgrammeProgression** — per-programme student count + Progress
  (L1/L2/L3) + Graduate (L3/L4).
* **YearStatistics** — on-time vs repeat year vs transfer in.
* **CATSDistribution** — L1 only.
* **NonProgression** — count of non-progressing students by number
  of failed modules + an AbsM-only bucket.
* **TransferRecommendations** — L2/L3 only. Summary counts plus
  per-student lists of BSc students eligible for upgrade and 4-year
  students who must downgrade (L2) / graduate as BSc (L3).

The progression rule is per-level (CATS thresholds at L1/L2,
deferring to the `can progress` / `can graduate` columns at L3/L4).
The L3 transfer eligibility requires both the L3 *and* the L2
weighted average to clear 55.

### 4. Gender-breakdown PDF

```
python gender_analysis.py -q qsis_report_with_summary.xlsx \
                          -o gender_breakdown.pdf
```

Produces a 5-page PDF: L1/L2/L3 progression by gender and L3/L4
classification breakdown by gender. Each page has a stacked bar
chart (M segment at the bottom, F/X on top, total annotated above)
and a side panel showing the cohort gender-split pie + a small
averages block (level average for the progression pages, degree
mark for the classification pages, restricted to graduates).

## Customising the rules

Most of the rule logic lives in `smp_exams/`. A few common changes:

* **Programme buckets** — `smp_exams/pathways.py::PROGRAMME_PATTERNS`
  is an ordered list of `(label, regex)` pairs against `Plan Descr +
  Sub-Plan Descr`. Add a new programme or split an existing one by
  editing this table.
* **Per-pathway subject filter** — same file,
  `PATHWAY_SUBJECT_PATTERNS` (subjects allowed for specific pathways)
  and `PATHWAY_OVERRIDES` (subjects/modules to strip even when
  otherwise allowed).
* **Placement-module codes** — `PLACEMENT_MODULE_CODES`.
* **Classification table** — `smp_exams/degree.py::CLASSIFICATIONS`
  (band lower bounds), `HIGHER_BOUNDARIES`, `BORDERLINE_BAND` and
  `PREDOMINANCE_THRESHOLD`.
* **Graduation / progression thresholds** — same file:
  `GRAD_THRESHOLD_3YR`, `GRAD_THRESHOLD_4YR`,
  `EARLY_BSC_THRESHOLD`, `MIN_CURRENT_LEVEL_CATS`,
  `MAX_FAILED_CATS_TOTAL`, `MIN_FINAL_MARK_L3_TO_L4`.
* **Transfer eligibility (L2/L3)** —
  `level_overview.py::TRANSFER_AVG_THRESHOLD` and
  `TRANSFER_WEIGHTS`.

## Notes

The scripts are idempotent — re-running any step with the same inputs
produces the same outputs. Hand edits made directly to the
`qsis_report_filled.xlsx` (e.g. correcting a mark) survive the
`level_summary` / `level_overview` / `gender_analysis` passes.
