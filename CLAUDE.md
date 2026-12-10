# CLAUDE.md — SMP Exams workspace

Guidance for future Claude sessions working in this repo. Read
`README.md` for the end-user workflow; this file is the developer /
agent contract.

## What this is

A Python pipeline that turns the QSIS export + per-module grade
rosters into (a) a filled QSIS workbook, (b) per-level summary
sheets, (c) per-level overview reports, (d) a gender-breakdown PDF,
and (e) a per-component resit-eligibility report. Used by the exam
board at QUB School of Mathematics & Physics.

## Audience

Right now Andrew is the only user and the only developer. Plan for
more hands eventually: colleagues may come to run the scripts, and
other agents may touch the code. That means:

* **Keep changes non-breaking by default.** CLI flag names,
  defaults, and output column orderings are a contract. If a
  change has to break the contract, say so in the commit body and
  update `README.md` in the same commit.
* **Err on the side of asking** when the request is ambiguous
  rather than silently widening scope.

## Confidentiality

The xlsx inputs and outputs contain real student IDs, names, marks
and personal attributes.

* **Never commit any xlsx / pdf / csv / json.** `.gitignore`
  excludes them; keep it that way.
* **Never paste student IDs or names into chat output** unless
  they're already on the user's screen (i.e. they just asked about
  that specific student). Summarise by counts and codes instead
  (e.g. "3 students in L2 flagged for transfer" rather than
  listing names).
* **Operate on xlsx files via the Python code only.** Do not
  `Read` these workbooks directly; use the `openpyxl` readers in
  `smp_exams/` (which are already set up to extract only what's
  needed) and surface aggregates. If you need to examine a value
  for debugging, write a tiny script that prints the single field
  rather than dumping rows.
* **The one exception** is the project's own synthetic test
  fixtures in `tests/fixtures/` — those contain only made-up data
  and are safe to Read.

## Repo layout

```
smp_exams/               installable package
  qsis.py                QSIS column constants, row readers, resit-candidate helpers
  roster.py              per-module roster reader + component classifier
  external.py            external-summary spreadsheet reader (handles '48PH' etc.)
  pathways.py            programme/placement/subject-filter rules
  degree.py              classification, progression, graduation rules
  modules.py             'L<N> modules' summary-cell format
  summary_io.py          readers for summary + admit-term workbooks
  xlsx.py                shared write helpers (header styles, table writer)
  cli/                   console entry points — one module per `project.scripts` line
    populate_qsis.py
    level_summary.py
    level_overview.py
    gender_analysis.py
    resit_components.py
<script>.py              1-line shim at the root for each CLI (e.g. `python resit_components.py`)
pyproject.toml           pip-installable; registers console scripts
README.md                end-user workflow
tests/                   test suite (planned — see tests/WORKFLOW.md)
archive/                 inactive material kept locally, not in git
rosters/                 per-module roster xlsx files (inputs, gitignored)
external/                external-summary workbooks from other schools (inputs, gitignored)
supp/                    supplementary (resit) roster inputs (gitignored)
*.xlsx                   input data + outputs — confidential, gitignored
```

## Dev setup

```
pip install -e .
```

Creates these console scripts on PATH:

* `populate_qsis`
* `level_summary`
* `level_overview`
* `gender_analysis`
* `resit_components`

Each one is also runnable as `python <name>.py` from the repo root
(shim) or `python -m smp_exams.cli.<name>`.

## Pipeline order

```
1. populate_qsis     QSIS export + rosters + externals → filled QSIS
2. level_summary     filled QSIS → + L1..L4 summary sheets
3. level_overview    summary workbook → per-level overview reports
4. gender_analysis   summary workbook → gender-breakdown PDF
5. resit_components  filled QSIS + rosters → per-component resit report
```

Re-running any stage with the same inputs is idempotent. Hand-edits
to `qsis_report_filled.xlsx` survive stages 2–5.

## Working conventions

* **Only process L1–L4 sheets.** The user manually fixes QSIS so
  every student appears in the correct `L<N>` sheet; do not
  auto-detect level from alternative sheets like "Theo Phys" or
  "all MTH". See `smp_exams/qsis.py::LEVEL_SHEETS`.
* **Idempotence.** Any stage must survive being re-run. When
  adding logic, think about whether the second run would clobber a
  hand-edit or produce different output.
* **Big xlsx files are inputs.** Open `qsis_report*.xlsx` with
  `openpyxl.load_workbook(..., read_only=True, data_only=True)` —
  anything else is slow and memory-heavy. Per-module rosters
  (~325 rows) are the one exception: they need random `ws.cell(r,c)`
  access, and `read_only=True` makes that O(n) per lookup, so
  open them normally.
* **Keep CLI scripts thin.** Argument parsing + a `main()` in
  `smp_exams/cli/<name>.py`; the real logic belongs in the library
  so it stays testable.
* **Preserve the CLI contract.** See `## Audience`. If a flag's
  semantics change, update `README.md` in the same commit.
* **Don't invent new output formats unless asked.** The pipeline
  produces xlsx + one PDF; adding Word, HTML, email output etc.
  should be prompted explicitly by Andrew.
* **No `--no-verify`, no force-pushes, no `git config` changes**
  unless Andrew explicitly asks.

## Domain rules worth remembering

These are non-obvious and have bitten us before:

* **Absence codes.**
  - `ABSM` / `ABSMe` / `AbsM` — medical absence. Treated as a
    non-attempt → retake is **uncapped**.
  - `ABSe` — absent with excuse (not medical). Treated as a
    non-medical absence → retake is **capped**.
  - Plain `ABS` — unexcused absence. **Capped.**
  The implementing rule is "contains an 'M' after the leading
  'ABS'" → medical; see `smp_exams/roster.py::is_medical_absence`.
* **Component pass threshold** = 40% of the component's Range
  (`smp_exams/roster.py::COMPONENT_PASS_FRACTION`). Passed
  components cannot be retaken.
* **External EBN suffixes.** External cells like `48PH` parse as
  `(mark=48, ebn='PH')` — see `smp_exams/external.py::NUMERIC_WITH_EBN_RE`.
* **ABS-shadow rule in `populate_qsis`.** If the existing QSIS
  MarkResult is `F` or starts with `ABS`, a new external/roster
  number is promoted to the Resit/ResitResult columns rather than
  overwriting the Mark/MarkResult. This is how
  O'Connor/Kitchen/Murphy etc. get their resit marks in. Two
  exceptions: no promotion when the incoming mark + result equal the
  row's own Mark + MarkResult (it's the main sitting again, e.g. on a
  re-run), and none when the supplementary data has an entry for the
  (student, module) -- the supplementary fill writes the Resit
  instead. See `tests/test_shadow_rule.py`.
* **`--resits-only` filter (`level_summary`)** flags a student as
  a resit candidate per-module: the student must have an F/ABS
  that is either in the current academic year OR still unresolved
  in the latest term. See `smp_exams/qsis.py::is_resit_candidate`.
* **Capping rule for `resit_components`.** The `Capped?` column is
  always decided from the Main-sitting attempt (regardless of
  `--source`): passed → n/a; failed-numeric or non-medical absence
  → yes; medical absence or no main mark → no. See
  `smp_exams/roster.py::retake_capped`.
* **`Overall` column in `resit_components`** reflects only the
  chosen `--source` leg of the QSIS row: Mark+MarkResult for
  `--source main`, Resit+ResitResult for `--source supplementary`.
* **Placement detection.** `MTH3099` / `PHY3099` with no graded
  result → student excluded from L3/L4 summaries.
* **Terminal-BSc programmes** (Maths + French/Spanish/Finance)
  show `can progress = NA`.

## Git workflow

**Branch per change.** Do not commit directly to `main`.

1. Branch off `main` with a short kebab-case name describing the
   change, e.g. `resit-components-overall-column`, `fix-abs-shadow-f`.
2. Make the change, with one logical commit per branch where
   possible.
3. Commit subjects: lowercase imperative, short — matching the
   existing history (`add cli tools`, `handles students taking
   modules at different levels`). Longer context goes in the body.
4. Open a PR (or wait for Andrew to review the branch directly if
   no remote PR flow is set up). Do not self-merge.

Commits end with:

```
Co-Authored-By: Claude Opus 4.7 <noreply@anthropic.com>
```

PR descriptions end with:

```
🤖 Generated with [Claude Code](https://claude.com/claude-code)
```

## When Andrew asks for a change

1. Reproduce the current behaviour first. For xlsx data, this
   means a short Python script, not a direct `Read` of the file
   (see `## Confidentiality`). Do not take the problem statement
   as ground truth — confirm against the data.
2. Change only what's asked. If the change implies touching an
   adjacent rule, surface it rather than silently widening scope.
3. Verify with a known case. The usual suspects (SIDs listed here
   are the fixed debugging set already shared with Andrew; it is
   fine to name them when debugging because he raised them first):
   * Resits-only / capping: Theodore Colhoun (40480013), Benjamin
     Murphy (40442191), Alex O'Connor (40399054), Cormac Kitchen
     (40372741), Arianna Stocks (40372457).
   * Progression: use the `L<N>` summary of the most recent
     filled QSIS.
4. Update `README.md` when a CLI flag, default or output column
   changes.

## Testing

`tests/` currently holds only `WORKFLOW.md`, which spells out the
intended suite (synthetic fixtures, pytest, unit + integration
tests per domain rule). Read that before adding any tests.
Fixtures and test code must contain no real student data.

## Future tooling

Andrew wants to add developer tooling later. Do NOT install or
configure any of it until he asks. When he does, the plan is:

* **Linter / formatter:** `ruff` (handles both — `ruff check` and
  `ruff format`). Config in `[tool.ruff]` in `pyproject.toml`.
  Start with the default rule set plus `I` (import sorting) and
  `UP` (pyupgrade). Line length 88.
* **Type checker:** `mypy` (strict on new modules, lenient
  elsewhere initially). Config in `[tool.mypy]`.
* **Pre-commit hook:** `pre-commit` running ruff format, ruff
  check and (once stable) mypy on staged files.
* **CI:** GitHub Actions (or equivalent) running
  `pip install -e '.[test]' && ruff check && pytest -q` on push.
  Add this only after the test suite from `tests/WORKFLOW.md` is
  in and passing locally.

Each of those is one small branch of its own; don't bundle them.

## Known gaps / TODO

* **No test suite yet.** `tests/WORKFLOW.md` has the plan; build
  the fixtures and tests in small branches once Andrew switches to
  agentic mode.
* **Dev tooling not installed.** See `## Future tooling`.
* **`venv/`, `build/`, `*.egg-info/`, `__pycache__/`** exist in
  the working tree but are now gitignored. They can be deleted
  locally without consequence.
* **`archive/`** holds inactive material (`25folders/` moved here).
  Not tracked in git. Safe to prune further.
