"""The ABS-shadow rule in populate_qsis (see WORKFLOW.md > 'ABS-shadow
rule: known fragility and agreed fix').

When a QSIS row already carries a non-pass main sitting (MarkResult
'F' or 'ABS...') and a mark arrives from a -d roster Main sheet or an
-x external summary, that mark is promoted into Resit/ResitResult.

Agreed behaviour (A + B):
  A. don't promote a mark identical to the row's own Mark+MarkResult;
  B. if the supplementary data has an entry for the (student, module),
     skip the promotion and let the supplementary fill write the Resit.
"""

import pytest
from openpyxl import load_workbook

from builders import mod, student, write_external, write_qsis, write_roster
from conftest import sheet_rows
from smp_exams.cli.populate_qsis import main
from test_populate_qsis import quad

ALPHA = student(49999001, 'Alpha')
EXAM = [('Exam', 100, 100)]


@pytest.fixture
def dirs(tmp_path):
    d = {name: tmp_path / name for name in ('rosters', 'supp', 'external')}
    for p in d.values():
        p.mkdir()
    d['tmp'] = tmp_path
    return d


def _populate(run_cli, qsis, out, *args):
    run_cli(main, 'populate_qsis', '-q', qsis, '-o', out,
            '--no-supp-from-main-dirs', *args)
    return out


# ---------------------------------------------------------------------
# Cases that mis-promote today (fail before the fix)
# ---------------------------------------------------------------------

def test_rerun_on_own_output_does_not_copy_main_mark(run_cli, dirs):
    """Case 1: the first run fills 30F from the roster; re-running on
    that output must not then 'promote' the same 30F into Resit."""
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx', {'L1': [mod(ALPHA, 'MTH1011')]})
    write_roster(dirs['rosters'] / 'MTH1011.xlsx', 'MTH1011', EXAM,
                 {49999001: {'mark': 30, 'ebn': 'F'}})
    first = _populate(run_cli, qsis, dirs['tmp'] / 'f1.xlsx',
                      '-d', dirs['rosters'])
    assert quad(first, 'L1', 3) == (30, 'F', None, None)
    second = _populate(run_cli, first, dirs['tmp'] / 'f2.xlsx',
                       '-d', dirs['rosters'])
    assert quad(second, 'L1', 3) == (30, 'F', None, None)


def test_full_rerun_is_idempotent(run_cli, dirs):
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx', {'L1': [
        mod(ALPHA, 'MTH1011'), mod(ALPHA, 'MTH1021'),
        mod(ALPHA, 'PHY1001', 30, 'F')]})
    write_roster(dirs['rosters'] / 'MTH1011.xlsx', 'MTH1011', EXAM,
                 {49999001: {'mark': 30, 'ebn': 'F'}})
    write_roster(dirs['rosters'] / 'MTH1021.xlsx', 'MTH1021', EXAM,
                 {49999001: {'mark': 'NA', 'ebn': 'ABSM'}})
    write_external(dirs['external'] / 'phy.xlsx', ['PHY1001'],
                   {49999001: {'PHY1001': '48PH'}})
    args = ('-d', dirs['rosters'], '-x', dirs['external'])
    first = _populate(run_cli, qsis, dirs['tmp'] / 'f1.xlsx', *args)
    second = _populate(run_cli, first, dirs['tmp'] / 'f2.xlsx', *args)
    assert sheet_rows(second, 'L1') == sheet_rows(first, 'L1')


def test_august_run_with_main_rosters_keeps_real_resit(run_cli, dirs):
    """Case 2: QSIS holds June's 30F, the -d roster Main sheet repeats
    it, and the supp roster has the real resit 45P."""
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx',
                      {'L1': [mod(ALPHA, 'MTH1011', 30, 'F')]})
    june = {49999001: {'mark': 30, 'ebn': 'F'}}
    write_roster(dirs['rosters'] / 'MTH1011.xlsx', 'MTH1011', EXAM, june)
    write_roster(dirs['supp'] / 'MTH1011.xlsx', 'MTH1011', EXAM, june,
                 supp_overrides={49999001: {'mark': 45, 'ebn': 'P'}})
    out = _populate(run_cli, qsis, dirs['tmp'] / 'f.xlsx',
                    '-d', dirs['rosters'], '-ds', dirs['supp'])
    assert quad(out, 'L1', 3) == (30, 'F', 45, 'P')


@pytest.mark.parametrize('ext_cell', [30, 30.0, '30', '30F'])
def test_external_repeating_june_fail_is_not_a_resit(run_cli, dirs, ext_cell):
    """Case 3 (option A): the external summary still shows the June
    fail, in any of the forms a cell can take."""
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx',
                      {'L1': [mod(ALPHA, 'PHY1001', 30, 'F')]})
    write_external(dirs['external'] / 'phy.xlsx', ['PHY1001'],
                   {49999001: {'PHY1001': ext_cell}})
    out = _populate(run_cli, qsis, dirs['tmp'] / 'f.xlsx',
                    '-x', dirs['external'])
    assert quad(out, 'L1', 3) == (30, 'F', None, None)


def test_supplementary_beats_external_promotion(run_cli, dirs):
    """Option B: a supplementary entry wins over a new external mark."""
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx',
                      {'L1': [mod(ALPHA, 'MTH1011', 30, 'F')]})
    write_roster(dirs['supp'] / 'MTH1011.xlsx', 'MTH1011', EXAM,
                 {49999001: {'mark': 30, 'ebn': 'F'}},
                 supp_overrides={49999001: {'mark': 45, 'ebn': 'P'}})
    write_external(dirs['external'] / 'mth.xlsx', ['MTH1011'],
                   {49999001: {'MTH1011': '48PH'}})
    out = _populate(run_cli, qsis, dirs['tmp'] / 'f.xlsx',
                    '-ds', dirs['supp'], '-x', dirs['external'])
    assert quad(out, 'L1', 3) == (30, 'F', 45, 'P')


# ---------------------------------------------------------------------
# Cases that must keep promoting (pass before and after the fix)
# ---------------------------------------------------------------------

@pytest.mark.parametrize('qsis_quad, ext_cell, expected', [
    ((30, 'F'), '48PH', (30, 'F', 48, 'PH')),           # new mark
    ((30, 'F'), '30PH', (30, 'F', 30, 'PH')),           # same mark, new result
    (('NA', 'ABSMe'), 89, ('NA', 'ABSMe', 89, 'P')),    # medical absence
    (('NA', 'ABS'), 35, ('NA', 'ABS', 35, 'F')),        # failed the resit
    (('NA', 'ABSM'), 'ABSM', ('NA', 'ABSM', None, None)),  # ABS never promoted
])
def test_genuinely_new_external_marks_are_promoted(run_cli, dirs, qsis_quad,
                                                   ext_cell, expected):
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx',
                      {'L1': [mod(ALPHA, 'PHY1001', *qsis_quad)]})
    write_external(dirs['external'] / 'phy.xlsx', ['PHY1001'],
                   {49999001: {'PHY1001': ext_cell}})
    out = _populate(run_cli, qsis, dirs['tmp'] / 'f.xlsx',
                    '-x', dirs['external'])
    assert quad(out, 'L1', 3) == expected


def test_new_roster_mark_on_failed_row_is_promoted(run_cli, dirs):
    qsis = write_qsis(dirs['tmp'] / 'q.xlsx',
                      {'L1': [mod(ALPHA, 'MTH1011', 'NA', 'ABS')]})
    write_roster(dirs['rosters'] / 'MTH1011.xlsx', 'MTH1011', EXAM,
                 {49999001: {'mark': 52, 'ebn': 'P'}})
    out = _populate(run_cli, qsis, dirs['tmp'] / 'f.xlsx',
                    '-d', dirs['rosters'])
    assert quad(out, 'L1', 3) == ('NA', 'ABS', 52, 'P')
