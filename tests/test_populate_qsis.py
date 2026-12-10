"""Integration tests: run populate_qsis main() on synthetic inputs."""

import pytest
from openpyxl import load_workbook

from builders import mod, student, write_external, write_qsis, write_roster
from smp_exams.cli.populate_qsis import main
from smp_exams.qsis import COL_MARK, COL_MARKRESULT, COL_RESIT, COL_RESITRESULT

ALPHA = student(49999001, 'Alpha')
BRAVO = student(49999002, 'Bravo')
CHARLIE = student(49999003, 'Charlie')
DELTA = student(49999004, 'Delta')
ECHO = student(49999005, 'Echo')

COMPONENTS = [('Exam', 100, 100)]


def quad(path, sheet, row):
    """(Mark, MarkResult, Resit, ResitResult) of one QSIS row."""
    wb = load_workbook(path, read_only=True)
    ws = wb[sheet]
    vals = [ws.cell(row=row, column=c).value
            for c in (COL_MARK, COL_MARKRESULT, COL_RESIT, COL_RESITRESULT)]
    wb.close()
    return tuple(vals)


@pytest.fixture
def inputs(tmp_path):
    """QSIS + main rosters + supp rosters + external summaries.

    L1 rows (sheet row numbers in brackets):
      [3] Alpha MTH1011  empty           roster Main 65P      -> filled
      [4] Alpha MTH1021  70P (hand-set)  roster Main 50P      -> untouched
      [5] Bravo PHY1001  30F             external '48PH'      -> shadow: Resit 48PH
      [6] Charlie PHY1001 NA/ABSMe       external 89          -> shadow: Resit 89P
      [7] Delta MTH1011  empty           not in roster        -> stays empty
      [8] Delta PHY1001  empty           external 'ABSM'      -> NA / ABSM
      [9] Echo MTH1011   30F             supp roster 45P      -> Resit 45P

    Echo's 30F main mark is deliberately absent from every roster's
    Main sheet: when it is present, the ABS-shadow rule copies it into
    Resit and blocks the supplementary mark. That fragility has its
    own tests in test_shadow_rule.py.
    """
    rosters = tmp_path / 'rosters'
    supp = tmp_path / 'supp'
    ext = tmp_path / 'external'
    for d in (rosters, supp, ext):
        d.mkdir()
    qsis = write_qsis(tmp_path / 'qsis.xlsx', {'L1': [
        mod(ALPHA, 'MTH1011'),
        mod(ALPHA, 'MTH1021', 70, 'P'),
        mod(BRAVO, 'PHY1001', 30, 'F'),
        mod(CHARLIE, 'PHY1001', 'NA', 'ABSMe'),
        mod(DELTA, 'MTH1011'),
        mod(DELTA, 'PHY1001'),
        mod(ECHO, 'MTH1011', 30, 'F'),
    ]})
    main_rows = {49999001: {'mark': 65, 'ebn': 'P'},
                 49999005: {'mark': None, 'ebn': None}}
    write_roster(rosters / 'MTH1011_GradeRoster.xlsx', 'MTH1011', COMPONENTS,
                 main_rows)
    write_roster(rosters / 'MTH1021_GradeRoster.xlsx', 'MTH1021', COMPONENTS,
                 {49999001: {'mark': 50, 'ebn': 'P'}})
    write_roster(supp / 'MTH1011_GradeRoster_Aug.xlsx', 'MTH1011', COMPONENTS,
                 main_rows,
                 supp_overrides={49999005: {'mark': 45, 'ebn': 'P'}})
    write_external(ext / 'PHY_L1.xlsx', ['PHY1001'], {
        49999002: {'PHY1001': '48PH'},
        49999003: {'PHY1001': 89},
        49999004: {'PHY1001': 'ABSM'},
    })
    return dict(qsis=qsis, rosters=rosters, supp=supp, ext=ext,
                out=tmp_path / 'filled.xlsx')


def _run(run_cli, inputs, *extra):
    run_cli(main, 'populate_qsis', '-q', inputs['qsis'],
            '-o', inputs['out'], *extra)
    return inputs['out']


def test_full_run(run_cli, inputs):
    out = _run(run_cli, inputs, '-d', inputs['rosters'], '-ds', inputs['supp'],
               '-x', inputs['ext'], '--no-supp-from-main-dirs')
    assert quad(out, 'L1', 3) == (65, 'P', None, None)
    assert quad(out, 'L1', 4) == (70, 'P', None, None)
    assert quad(out, 'L1', 5) == (30, 'F', 48, 'PH')
    assert quad(out, 'L1', 6) == ('NA', 'ABSMe', 89, 'P')
    assert quad(out, 'L1', 7) == (None, None, None, None)
    assert quad(out, 'L1', 8) == ('NA', 'ABSM', None, None)
    assert quad(out, 'L1', 9) == (30, 'F', 45, 'P')


def test_main_rosters_only(run_cli, inputs):
    out = _run(run_cli, inputs, '-d', inputs['rosters'])
    assert quad(out, 'L1', 3) == (65, 'P', None, None)
    assert quad(out, 'L1', 5) == (30, 'F', None, None)   # no external given
    assert quad(out, 'L1', 9) == (30, 'F', None, None)   # Main dirs' Supp unchanged


def test_supp_sheet_read_from_main_dirs_unless_disabled(run_cli, inputs,
                                                        tmp_path):
    # Put the roster whose Supplementary sheet differs into a -d directory.
    out = _run(run_cli, inputs, '-d', inputs['supp'])
    assert quad(out, 'L1', 9) == (30, 'F', 45, 'P')
    out = _run(run_cli, inputs, '-d', inputs['supp'], '--no-supp-from-main-dirs')
    assert quad(out, 'L1', 9) == (30, 'F', None, None)


def test_default_output_name(run_cli, inputs):
    run_cli(main, 'populate_qsis', '-q', inputs['qsis'], '-d', inputs['rosters'])
    assert inputs['qsis'].with_name('qsis_filled.xlsx').exists()


def test_hand_edits_survive_rerun(run_cli, inputs, tmp_path):
    out = _run(run_cli, inputs, '-d', inputs['rosters'], '-ds', inputs['supp'],
               '-x', inputs['ext'], '--no-supp-from-main-dirs')
    wb = load_workbook(out)
    wb['L1'].cell(row=3, column=COL_MARK, value=66)      # hand correction
    wb['L1'].cell(row=9, column=COL_RESIT, value=47)
    wb.save(out)
    out2 = tmp_path / 'filled2.xlsx'
    run_cli(main, 'populate_qsis', '-q', out, '-o', out2, '-d', inputs['rosters'],
            '-ds', inputs['supp'], '-x', inputs['ext'], '--no-supp-from-main-dirs')
    assert quad(out2, 'L1', 3) == (66, 'P', None, None)
    assert quad(out2, 'L1', 9) == (30, 'F', 47, 'P')


def test_missing_inputs_exit(run_cli, inputs, tmp_path):
    with pytest.raises(SystemExit):
        run_cli(main, 'populate_qsis', '-q', tmp_path / 'nope.xlsx',
                '-d', inputs['rosters'])
    with pytest.raises(SystemExit):
        run_cli(main, 'populate_qsis', '-q', inputs['qsis'])


def test_junk_qsis_rows_are_left_alone(run_cli, inputs):
    wb = load_workbook(inputs['qsis'])
    ws = wb['L1']
    for r, sid in ((10, 'Total'), (11, 12345)):
        ws.cell(row=r, column=3, value=sid)
        ws.cell(row=r, column=7, value='MTH')
        ws.cell(row=r, column=8, value='1011')
    ws.cell(row=12, column=3, value=49999001)       # no module code
    wb.save(inputs['qsis'])
    out = _run(run_cli, inputs, '-d', inputs['rosters'])
    for r in (10, 11, 12):
        assert quad(out, 'L1', r) == (None, None, None, None)
