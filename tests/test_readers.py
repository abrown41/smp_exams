"""Workbook readers, exercised against synthetic files in tmp_path."""

import pytest
from openpyxl import Workbook, load_workbook

from builders import (CURRENT_TERM, PREVIOUS_TERM, mod, student,
                      write_external, write_qsis, write_roster)
from smp_exams.cli.populate_qsis import (read_all_module_spreadsheets,
                                         read_module_spreadsheet,
                                         read_real_resit_data)
from smp_exams.external import (read_all_external_summaries,
                                read_external_summary)
from smp_exams.qsis import collect_sheet_data
from smp_exams.roster import read_roster_components
from smp_exams.summary_io import (read_admit_terms, read_current_term,
                                  read_summary_rows)

COMPONENTS = [('Exam', 70, 100), ('Coursework', 30, 20)]


@pytest.fixture
def roster(tmp_path):
    return write_roster(
        tmp_path / 'MTH1011_GradeRoster.xlsx', 'MTH 1011', COMPONENTS,
        main={
            49999001: {'mark': 65, 'ebn': 'P',
                       'comps': {'Exam': 60, 'Coursework': 16}},
            49999002: {'mark': 'NA', 'ebn': 'ABSM',
                       'comps': {'Exam': 'ABSM', 'Coursework': 12}},
            49999003: {'mark': None, 'ebn': None, 'comps': {}},
        },
        supp_overrides={
            49999002: {'mark': 48, 'ebn': 'P',
                       'comps': {'Exam': 45, 'Coursework': 12}},
        })


# ---------------------------------------------------------------------
# roster.read_roster_components
# ---------------------------------------------------------------------

def test_read_roster_components_main(roster):
    got = read_roster_components(roster, 'Main')
    assert got['module_code'] == 'MTH1011'          # spaces stripped
    assert got['sheet'] == 'Main'
    assert got['components'] == [
        {'name': 'Exam', 'weight': 70, 'range': 100},
        {'name': 'Coursework', 'weight': 30, 'range': 20}]
    assert got['students'][49999001] == {'Exam': 60, 'Coursework': 16}
    assert got['students'][49999002]['Exam'] == 'ABSM'
    assert got['students'][49999003] == {'Exam': None, 'Coursework': None}


def test_read_roster_components_supplementary_finds_shifted_columns(roster):
    got = read_roster_components(roster, 'Supplementary')
    assert got['students'][49999002] == {'Exam': 45, 'Coursework': 12}
    assert got['students'][49999001] == {'Exam': 60, 'Coursework': 16}


def test_read_roster_components_missing_sheet_or_code(tmp_path, roster):
    assert read_roster_components(roster, 'Nope') is None
    wb = Workbook()
    wb.active.title = 'Main'
    blank = tmp_path / 'blank.xlsx'
    wb.save(blank)
    assert read_roster_components(blank, 'Main') is None
    assert read_roster_components(tmp_path / 'missing.xlsx') is None


def test_read_roster_components_stops_at_section_header(tmp_path):
    path = write_roster(tmp_path / 'r.xlsx', 'MTH1021',
                        [('Exam', 100, 100), ('Core module data', 0, 0)],
                        main={49999001: {'comps': {'Exam': 50}}})
    got = read_roster_components(path)
    assert [c['name'] for c in got['components']] == ['Exam']


def test_read_roster_skips_non_numeric_student_no(tmp_path):
    path = write_roster(tmp_path / 'r.xlsx', 'MTH1021', [('Exam', 100, 100)],
                        main={'total': {'comps': {'Exam': 50}},
                              49999001: {'comps': {'Exam': 70}}})
    assert list(read_roster_components(path)['students']) == [49999001]


# ---------------------------------------------------------------------
# populate_qsis roster readers
# ---------------------------------------------------------------------

def test_read_module_spreadsheet(roster):
    code, data = read_module_spreadsheet(roster, 'Main')
    assert code == 'MTH 1011'     # populate_qsis does not normalise A1
    # empty mark + empty EBN rows are dropped
    assert data == {49999001: (65, 'P'), 49999002: ('NA', 'ABSM')}


def test_read_module_spreadsheet_missing(tmp_path, roster):
    assert read_module_spreadsheet(roster, 'Nope') == (None, {})
    assert read_module_spreadsheet(tmp_path / 'x.xlsx', 'Main') == (None, {})


def test_read_all_module_spreadsheets_skips_lock_files(tmp_path, roster):
    (tmp_path / '~$MTH1011_GradeRoster.xlsx').write_bytes(b'lock')
    got = read_all_module_spreadsheets([str(tmp_path),
                                        str(tmp_path / 'nope')], 'Main')
    assert set(got) == {(49999001, 'MTH 1011'), (49999002, 'MTH 1011')}
    assert read_all_module_spreadsheets([], 'Main') == {}


def test_read_real_resit_data_keeps_only_changed_rows(tmp_path, roster):
    got = read_real_resit_data([str(tmp_path)])
    assert got == {(49999002, 'MTH 1011'): (48, 'P')}
    assert read_real_resit_data([]) == {}


# ---------------------------------------------------------------------
# external summaries
# ---------------------------------------------------------------------

@pytest.fixture
def external(tmp_path):
    d = tmp_path / 'external'
    d.mkdir()
    write_external(d / 'PHY_L1.xlsx', ['PHY1001', 'PHY1002'], {
        49999001: {'PHY1001': 72, 'PHY1002': '48PH'},
        49999002: {'PHY1001': 'ABSMe', 'PHY1002': 35},
        49999003: {'PHY1001': ' 34.5F ', 'PHY1002': 'P'},
        12345: {'PHY1001': 50},                         # not a SID
    })
    return d


def test_read_external_summary(external):
    data, n = read_external_summary(external / 'PHY_L1.xlsx')
    assert n == 3
    assert data == {
        (49999001, 'PHY1001'): (72, 'P'),
        (49999001, 'PHY1002'): (48, 'PH'),
        (49999002, 'PHY1001'): ('NA', 'ABSMe'),
        (49999002, 'PHY1002'): (35, 'F'),
        (49999003, 'PHY1001'): (34.5, 'F'),
        (49999003, 'PHY1002'): ('P', None),
    }


def test_read_external_summary_wrong_sheet_or_no_modules(tmp_path, external):
    assert read_external_summary(external / 'PHY_L1.xlsx', 'Other') == ({}, 0)
    path = write_external(tmp_path / 'nomods.xlsx', [], {49999001: {}})
    assert read_external_summary(path) == ({}, 0)
    assert read_external_summary(tmp_path / 'missing.xlsx') == ({}, 0)


def test_read_all_external_summaries_dir_and_file(tmp_path, external):
    (external / '~$PHY_L1.xlsx').write_bytes(b'lock')
    other = write_external(tmp_path / 'csc.xlsx', ['CSC1001'],
                           {49999004: {'CSC1001': 66}})
    got = read_all_external_summaries(
        [str(external), str(other), str(tmp_path / 'nope')])
    assert len(got) == 7
    assert got[(49999004, 'CSC1001')] == (66, 'P')
    assert read_all_external_summaries([]) == {}
    empty = tmp_path / 'empty'
    empty.mkdir()
    assert read_all_external_summaries([str(empty)]) == {}


# ---------------------------------------------------------------------
# qsis.collect_sheet_data
# ---------------------------------------------------------------------

def test_collect_sheet_data(tmp_path):
    alpha = student(49999001, 'Alpha', plan='MSci Mathematics')
    bravo = student(49999002, 'Bravo', gender='F')
    path = write_qsis(tmp_path / 'q.xlsx', {'L4': [
        mod(alpha, 'MTH4011', 70, 'P', strt_level='03'),
        mod(alpha, 'MTH4012', 65, 'P', strt_level='04'),
        mod(bravo, 'MTH3011', 30, 'F', resit=45, rr='P', unit='20'),
        mod(student(99999001, 'Fake'), 'MTH1011', 50, 'P'),   # bad SID
    ]})
    wb = load_workbook(path, read_only=True)
    order, info, modules = collect_sheet_data(wb['L4'], 4)
    wb.close()
    assert order == [49999001, 49999002]
    assert info[49999001]['course_length'] == 4
    assert info[49999002]['course_length'] == 3
    assert info[49999002]['gender'] == 'F'
    assert [m['level'] for m in modules[49999001]] == [3, 4]
    b = modules[49999002][0]
    assert (b['subject'], b['catalog'], b['unit_taken']) == ('MTH', '3011', 20)
    assert (b['mark_raw'], b['markresult'], b['resit_raw'],
            b['resitresult']) == (30, 'F', 45, 'P')
    assert b['term'] == CURRENT_TERM


# ---------------------------------------------------------------------
# summary_io
# ---------------------------------------------------------------------

def test_read_admit_terms_and_current_term(tmp_path):
    a = student(49999001, 'Alpha', admit_term='2231')
    b = student(49999002, 'Bravo', admit_term=PREVIOUS_TERM)
    path = write_qsis(tmp_path / 'q.xlsx', {'L2': [
        mod(a, 'MTH2011', 60, 'P'), mod(a, 'MTH2012', 60, 'P'),
        mod(b, 'MTH2011', 60, 'P')]})
    assert read_admit_terms(str(path), 2) == {49999001: '2231',
                                              49999002: PREVIOUS_TERM}
    assert read_admit_terms(str(path), 1) == {}
    assert read_admit_terms(None, 1) == {}
    assert read_current_term(str(path)) == CURRENT_TERM
    assert read_current_term(None) is None


def test_read_current_term_falls_back_to_max_admit_term(tmp_path):
    a = student(49999001, 'Alpha', admit_term='2231')
    b = student(49999002, 'Bravo', admit_term='2241')
    path = write_qsis(tmp_path / 'q.xlsx', {'L2': [
        mod(a, 'MTH2011', 60, 'P'), mod(b, 'MTH2011', 60, 'P')]})
    wb = load_workbook(path)
    wb['L2']['A1'] = 'no metadata'
    wb.save(path)
    assert read_current_term(str(path)) == '2241'


def test_read_summary_rows(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = 'L1_summary'
    ws.append(['ID', 'L1_avg'])
    ws.append([49999001, 61.5])
    path = tmp_path / 's.xlsx'
    wb.save(path)
    assert read_summary_rows(str(path), 1) == [{'ID': 49999001,
                                                'L1_avg': 61.5}]
    with pytest.raises(ValueError):
        read_summary_rows(str(path), 2)
    wb2 = load_workbook(path, read_only=True)
    assert len(read_summary_rows(wb2, 1)) == 1
    wb2.close()


# ---------------------------------------------------------------------
# Rows the readers must skip
# ---------------------------------------------------------------------

def _junk_rows(ws, id_col, first_row):
    """Blank, non-numeric and non-SID ID cells from <first_row> on."""
    for i, v in enumerate([None, 'Total', 12345, '  ']):
        ws.cell(row=first_row + i, column=id_col, value=v)


def test_collect_sheet_data_skips_junk_ids(tmp_path):
    path = write_qsis(tmp_path / 'q.xlsx', {'L1': []})
    wb = load_workbook(path)
    _junk_rows(wb['L1'], 3, 3)
    wb.save(path)
    wb = load_workbook(path, read_only=True)
    assert collect_sheet_data(wb['L1'], 1)[0] == []
    wb.close()


def test_external_summary_skips_junk_ids(tmp_path):
    path = write_external(tmp_path / 'e.xlsx', ['PHY1001'], {})
    wb = load_workbook(path)
    _junk_rows(wb['Summary'], 1, 4)
    wb['Summary'].cell(row=8, column=1, value=49999001)   # short row
    wb.save(path)
    assert read_external_summary(path) == ({}, 1)


def test_read_admit_terms_without_expected_headers(tmp_path):
    # (A sheet with no row 2 at all raises IndexError; real QSIS
    # sheets always carry the header row, so that is not tested.)
    wb = Workbook()
    wb.active.title = 'L1'
    wb.active.append(['QSIS report'])
    wb.active.append(['Something', 'Else'])
    path = tmp_path / 'q.xlsx'
    wb.save(path)
    assert read_admit_terms(str(path), 1) == {}
    assert read_current_term(str(path)) is None


def test_read_module_spreadsheet_skips_junk_rows(tmp_path):
    path = write_roster(tmp_path / 'r.xlsx', 'MTH1011', [('Exam', 100, 100)],
                        main={49999001: {'mark': 50, 'ebn': 'P'},
                              'Total': {'mark': 1, 'ebn': 'x'},
                              12345: {'mark': 1, 'ebn': 'x'}})
    assert read_module_spreadsheet(path, 'Main') == ('MTH1011',
                                                     {49999001: (50, 'P')})
    wb = Workbook()
    wb.active.title = 'Main'
    blank = tmp_path / 'blank.xlsx'
    wb.save(blank)
    assert read_module_spreadsheet(blank, 'Main') == (None, {})
    assert read_real_resit_data([str(tmp_path / 'nope')]) == {}
