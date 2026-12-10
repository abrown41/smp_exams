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
5. A per-component resit-eligibility report: for every student with an
   unresolved F / ABS module, whether each component can be retaken and
   whether the retake will be capped.

## Layout

```
./
  smp_exams/              # installable Python package
    __init__.py
    qsis.py               # QSIS column constants, mark extraction, resit-candidate helpers
    roster.py             # per-module roster reader + component classifier
    pathways.py           # programme / placement / subject filter logic
    degree.py             # classification + predominance + progression
    modules.py            # 'L<N> modules' summary-cell format
    summary_io.py         # readers for summary + admit-term workbooks
    external.py           # external-summary spreadsheet reader
    xlsx.py               # shared workbook write helpers
    cli/                  # the five CLI entry points
      __init__.py
      populate_qsis.py
      level_summary.py
      level_overview.py
      gender_analysis.py
      resit_components.py
  populate_qsis.py        # 1-line shim -> smp_exams.cli.populate_qsis:main
  level_summary.py        # 1-line shim -> smp_exams.cli.level_summary:main
  level_overview.py       # 1-line shim -> smp_exams.cli.level_overview:main
  gender_analysis.py      # 1-line shim -> smp_exams.cli.gender_analysis:main
  resit_components.py     # 1-line shim -> smp_exams.cli.resit_components:main
  README.md
  pyproject.toml
```

Inputs that the scripts expect (you supply these):
* a QSIS export `qsis_report.xlsx`
* a directory of per-module grade rosters (e.g. `rosters/`)
* optionally a directory of external-summary workbooks from other
  schools (e.g. `external/`)
* optionally a separate directory holding supplementary (resit) rosters

## Dependencies + installation

Tested against Python 3.10+. The pipeline depends on `openpyxl`,
`matplotlib` and `numpy` (all declared in `pyproject.toml`).

### Recommended: pip install

From this directory:

```
pip install -e .
```

That installs all dependencies and puts five console scripts on your
PATH:

```
populate_qsis    -q qsis_report.xlsx -d rosters
level_summary    -q qsis_report_filled.xlsx
level_overview   -q qsis_report_with_summary.xlsx -r rosters
gender_analysis  -q qsis_report_with_summary.xlsx
resit_components -q qsis_report_filled.xlsx -r rosters
```

(Drop the `-e` for a non-editable install.)

### Alternative: run scripts directly

The five top-level `.py` files are one-line shims that import the
matching CLI module, so you can run them without `pip install` as
long as the dependencies are present and the working directory is
the project root:

```
pip install openpyxl matplotlib numpy
python populate_qsis.py -q qsis_report.xlsx -d rosters
```

`python -m smp_exams.cli.populate_qsis ...` also works for any of the
five CLI modules.

## Workflow

A typical run looks like this. Substitute your own filenames for the
inputs; the outputs use the defaults shown. The examples below assume
`pip install -e .` has been run so the console scripts are on PATH;
replace `populate_qsis` etc. with `python populate_qsis.py` if you
prefer the shim form.

### 1. Populate QSIS

Fill in the gaps in the QSIS export using per-module roster files plus
any external-summary workbooks supplied by other schools.

```
populate_qsis -q qsis_report.xlsx -d rosters -ds supp \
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

When a row's existing MarkResult is `F` or an `ABS…` code and a roster
(`-d`) or external summary (`-x`) supplies a mark for it, that mark is
treated as the resit and written to Resit/ResitResult instead. This is
skipped when the incoming mark and result are the same as the row's
existing Mark/MarkResult, and when a supplementary roster (`-ds`) has
an entry for the student and module (the supplementary mark is used).
Re-running `populate_qsis` on its own output therefore changes nothing.

### 2. Build the per-level summary sheets

Add `L1_summary` … `L4_summary` to the filled QSIS workbook.

```
level_summary -q qsis_report_filled.xlsx \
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
level_overview -q qsis_report_with_summary.xlsx -r rosters
```

By default this produces `level1_overview.xlsx`, `level2_overview.xlsx`
and `level3_overview.xlsx` in one go. To produce a single level:

```
level_overview -q qsis_report_with_summary.xlsx -r rosters \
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
gender_analysis -q qsis_report_with_summary.xlsx \
                -o gender_breakdown.pdf
```

Produces a 5-page PDF: L1/L2/L3 progression by gender and L3/L4
classification breakdown by gender. Each page has a stacked bar
chart (M segment at the bottom, F/X on top, total annotated above)
and a side panel showing the cohort gender-split pie + a small
averages block (level average for the progression pages, degree
mark for the classification pages, restricted to graduates).

### 5. Resit-component report

```
resit_components -q qsis_report_filled.xlsx -r rosters \
                 --source main -o resits.xlsx
```

* `-q` is the filled QSIS workbook from Step 1. It decides which
  students have unresolved (F / ABS) modules.
* `-r` is the directory of per-module rosters.
* `--source` is `main` (default) or `supplementary`: which roster sheet
  (`Main` or `Supplementary`) supplies the `Mark` column.
* `-o` is the output (default: `resit_components_<source>.xlsx`).

The output has one sheet per level present in QSIS (`L1` … `L4`), with
one row per (student, unresolved module, component). Columns:
`Last name, First name, Student ID, Module code, Overall, Component,
Mark, Can retake?, Capped?`.

* **Mark** is the component mark as a percentage of the component's
  Range, from the `--source` sheet. A component passes at 40% of its
  Range.
* **Can retake?** is `no` if the component is passed on the `--source`
  sheet, `yes` otherwise.
* **Capped?** is always decided from the Main-sitting attempt, whatever
  `--source` is: passed → `n/a`; failed numeric or non-medical absence
  (`ABS`, `ABSe`) → `yes`; medical absence (`ABSM`, `ABSMe`, `AbsM`) or
  no main mark → `no`.
* **Overall** is the module result from the QSIS row, for the chosen leg
  only: Mark + MarkResult under `--source main`, Resit + ResitResult
  under `--source supplementary`.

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
  `smp_exams/cli/level_overview.py::TRANSFER_AVG_THRESHOLD` and
  `TRANSFER_WEIGHTS`.

## Notes

The scripts are idempotent — re-running any step with the same inputs
produces the same outputs. Hand edits made directly to the
`qsis_report_filled.xlsx` (e.g. correcting a mark) survive the
`level_summary` / `level_overview` / `gender_analysis` passes.
