# tests/WORKFLOW.md — test-suite plan

This directory is a placeholder. No tests exist yet; this file
describes what should be built and how. Future-Claude in agentic
mode: read this before writing any test code; confirm the plan with
Andrew first, then implement in small branches.

## Why a test suite matters here

The pipeline operates on live, confidential student data, so
hand-verification is slow and risky, and one bug in a mark-promotion
rule can quietly misclassify students. Spot-checks are what we use
now (short inline Python scripts against the latest `qsis_report_
filled.xlsx`), which is fine for interactive work but offers no
regression safety when a rule is refactored.

## Ground rules

1. **No live data in `tests/`.** Every fixture must be synthetic
   and committed to the repo. Live xlsx files are in `.gitignore`.
2. **Fixtures must look like real inputs but contain made-up IDs
   and names.** Use obviously-fake surnames (`Alpha`, `Bravo`,
   ...) and SIDs in the `49999xxx` range. SIDs must start with `4`
   and be 8 digits, or `collect_sheet_data` silently skips the row
   (see `smp_exams/qsis.py::VALID_SID_RE`). Overlap with real SIDs
   doesn't matter: fixtures never touch live data.
3. **Each rule gets a positive and a negative case.** For every
   domain rule in CLAUDE.md > "Domain rules worth remembering",
   write one test that proves the rule fires and one that proves
   it doesn't fire when it shouldn't.
4. **Tests must not write into the repo-root xlsx files.** Use
   `tmp_path` (pytest) for any file output, so a crashed test
   cannot corrupt a real run.

## Tooling

Use **pytest** (add to a `[project.optional-dependencies]` test
section in `pyproject.toml`, e.g. `test = ["pytest>=8"]`, installed
via `pip install -e '.[test]'`). Run with `pytest -q` from the repo
root. Add a tiny `pytest.ini` or `[tool.pytest.ini_options]` block
that points `testpaths` at `tests/`.

No coverage tool to start with — add `coverage.py` only once the
suite is non-trivial.

## Directory layout

```
tests/
  WORKFLOW.md                   this file
  conftest.py                   shared fixture helpers (make_qsis_row, etc.)
  fixtures/
    tiny_qsis.xlsx              a 3-student QSIS with L1..L4 sheets
    roster_MTH1011_Main.xlsx    a 3-student roster with 4 components
    roster_MTH1011_Supp.xlsx    the Supp sheet with 1 student present
    external_PHY.xlsx           a small external-summary workbook
  test_roster.py                roster.py unit tests
  test_qsis.py                  qsis.py readers and resit-candidate rules
  test_external.py              external.py EBN parsing, incl. '48PH'
  test_populate_qsis.py         integration: run populate_qsis main() on fixtures
  test_level_summary.py         integration: resits-only, placement exclusion
  test_resit_components.py      integration: Capped column, Overall column
```

The fixtures should be small xlsx files committed to the repo
(they are safe because they contain no real data). Build them with
a one-off script `tests/fixtures/_build_fixtures.py` so they can be
regenerated deterministically if the roster schema changes; the
script itself is part of the repo, the generated xlsx files are
too.

## Unit-test checklist

Concrete rules to cover (one positive + one negative case for each
unless noted):

### `smp_exams/roster.py`
* `is_medical_absence`: `'ABSM'`, `'ABSMe'`, `'AbsM'` → True;
  `'ABS'`, `'ABSe'`, `''`, `None`, `42`, `'PASS'` → False.
* `classify_component`:
  - numeric ≥ 40% of Range → `'passed'`.
  - numeric < 40% → `'failed'`.
  - `'ABS'` / `'ABSMe'` → `'absent'`.
  - `None` or empty string → `'empty'`.
  - numeric-string `'45'` with Range 100 → `'passed'`.
  - Range of 0 or None → `'empty'` for numeric input.
* `can_retake`: `'passed'` → False; everything else → True.
* `retake_capped`: full truth table (passed/failed/absent-medical/
  absent-non-medical/empty) × the expected `'n/a'`/`'yes'`/`'no'`.
* `read_roster_components`: reads a fixture Main sheet; returns
  the expected components list and students dict; returns `None`
  when the sheet is absent.

### `smp_exams/external.py`
* `NUMERIC_WITH_EBN_RE` on `'48PH'` → `(48, 'PH')`, on `'34.5F'`
  → `(34.5, 'F')`, on `'ABS'` → no match.
* External-row reader round-trip on `fixtures/external_PHY.xlsx`.

### `smp_exams/qsis.py`
* `collect_sheet_data` on `fixtures/tiny_qsis.xlsx L1`:
  verify the student set, the per-sid row counts, and a couple
  of field values.
* `is_resit_candidate`:
  - student with a current-term F → True.
  - student whose only F/ABS was passed in a later term → False.
  - student with a historical ABS still unresolved → True.
  - student with no F/ABS → False.
* `unresolved_fail_modules`: returns the right (SUBJECT, CATALOG)
  tuples.

### `smp_exams/cli/populate_qsis.py`
* Run `main()` with synthetic argv on fixture inputs; assert that
  the output workbook has the expected Resit cell filled where
  the ABS-shadow rule should fire (`MR='F'` + external `48PH`
  → `Resit=48`, `ResitResult='PH'`; `MR='ABSMe'` + external
  `89` → `Resit=89`, `ResitResult='P'`).
* Hand-edits survive a re-run (idempotence).

#### ABS-shadow rule: known fragility and agreed fix

Current outputs from Andrew's real commands are correct, but the rule
is fragile: it promotes *any* incoming mark on an `F` / `ABS…` row
into Resit/ResitResult, without checking whether that mark is the
main-sitting result QSIS already holds. Found 2026-12 with the
regression harness:

1. Re-running `populate_qsis` on its own output copies every
   roster-filled `F` mark into Resit (97 rows on the June data).
2. An August run with `-d rosters` copies June main-sitting marks
   into Resit, and because the supplementary fill only writes into
   *empty* Resit cells, the copy blocks the real resit mark.
3. An external summary that still shows the June fail produces a
   spurious "resit" identical to the main sitting (2 rows in the
   real August output).

Agreed behaviour (Andrew, 2026-12-10), options A + B:

* **A.** Do not promote when the incoming mark + result equal the
  row's existing Mark + MarkResult (compare after normalising, so
  `35` / `35.0` / `'35'` match).
* **B.** Supplementary data takes priority: if the (student, module)
  has a supplementary entry, skip the shadow promotion and let the
  supplementary fill write Resit/ResitResult.

Tests to write first (they fail before the fix), one per case
above, plus negative cases showing a genuinely new external mark on
an `F` / `ABSMe` row is still promoted.

### `smp_exams/cli/level_summary.py`
* `--resits-only` includes a student with a current-term F/ABS
  and excludes one whose previously-failed module has since been
  passed.
* Placement row (`MTH3099` ungraded) excludes the student from L3
  and L4.

### `smp_exams/cli/resit_components.py`
* Known-case table (one row per expected output row):
  - main-sitting ABSM → `Capped?='no'`, `Can retake?='yes'`.
  - main-sitting plain ABS → `Capped?='yes'`.
  - main-sitting failed numeric → `Capped?='yes'`.
  - main-sitting passed → `Can retake?='no'`, `Capped?='n/a'`.
  - `Overall` column shows just the main leg under `--source main`
    and just the resit leg under `--source supplementary`.
  - no-roster row still carries an `Overall` value.

## Running tests locally

Once implemented:

```
pip install -e '.[test]'
pytest -q
```

Target: full suite under 10 s. The integration tests open xlsx
fixtures but no real QSIS file, so they should be quick.

## CI

Not in scope yet. When a CI worth having exists, a GitHub Actions
workflow that runs `pytest -q` on push to any branch, blocking
merge to `main` on failure, is the minimum bar. Don't add CI until
the suite has settled — flaky early-days tests block real work.

## Future tooling

See `CLAUDE.md > Future tooling` for the lint/format/type-check
plan. Those tools belong in CI alongside pytest when they land.
