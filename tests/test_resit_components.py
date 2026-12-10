"""resit_components: helpers and main() on synthetic QSIS + rosters."""

import pytest

from builders import mod, student, write_qsis, write_roster
from conftest import sheet_dicts, sheet_rows
from smp_exams.cli.resit_components import (_format_mark_pct, _overall_leg,
                                            main, overall_result_str)


@pytest.mark.parametrize('mark, result, expected', [
    (4, 'F', '4F'), ('NA', 'ABSM', 'ABSM'), (None, 'ABS', 'ABS'),
    (45, 'P', '45P'), (None, None, ''), (38.5, None, '38.5'),
    ('NA', None, 'NA'), ('45', 'P', '45P'),
])
def test_overall_leg(mark, result, expected):
    assert _overall_leg(mark, result) == expected


def test_overall_result_str_legs():
    rows = [{'subject': 'MTH', 'catalog': '1011', 'mark_raw': 30,
             'markresult': 'F', 'resit_raw': 38, 'resitresult': 'F'},
            {'subject': 'mth', 'catalog': '1011', 'mark_raw': 'NA',
             'markresult': 'ABSM', 'resit_raw': None, 'resitresult': None},
            {'subject': 'MTH', 'catalog': '1021', 'mark_raw': 70,
             'markresult': 'P', 'resit_raw': None, 'resitresult': None}]
    assert overall_result_str(rows, 'MTH', '1011') == '30F ; ABSM'
    assert overall_result_str(rows, 'MTH', '1011', leg='resit') == '38F'


@pytest.mark.parametrize('raw, rng, expected', [
    (None, 100, (None, False)), (45, 100, (0.45, True)),
    (15, 20, (0.75, True)), ('10', 20, (0.5, True)), (45, None, (45, False)),
    ('10', 0, (10.0, False)), ('ABSM', 100, ('ABSM', False)),
    ('', 100, (None, False)), (True, 100, ('True', False)),
])
def test_format_mark_pct(raw, rng, expected):
    assert _format_mark_pct(raw, rng) == expected


# ---------------------------------------------------------------------
# main()
# ---------------------------------------------------------------------

COMPONENTS = [('Exam', 70, 100), ('Coursework', 30, 20)]

ALPHA = student(49999001, 'Alpha')        # failed exam, passed coursework
BRAVO = student(49999002, 'Bravo')        # medical / unexcused absences
CHARLIE = student(49999003, 'Charlie')    # excused (non-medical), no CW mark
DELTA = student(49999004, 'Delta')        # module with no roster
ECHO = student(49999005, 'Echo')          # not on the roster
FOXTROT = student(49999006, 'Foxtrot')    # passed everything: not listed


@pytest.fixture
def inputs(tmp_path):
    rosters = tmp_path / 'rosters'
    rosters.mkdir()
    write_roster(rosters / 'MTH1011_GradeRoster.xlsx', 'MTH1011', COMPONENTS,
                 main={
                     49999001: {'comps': {'Exam': 25, 'Coursework': 15}},
                     49999002: {'comps': {'Exam': 'ABSM', 'Coursework': 'ABS'}},
                     49999003: {'comps': {'Exam': 'ABSe'}},
                     49999006: {'comps': {'Exam': 70, 'Coursework': 18}},
                 },
                 supp_overrides={
                     49999001: {'comps': {'Exam': 45, 'Coursework': 15}},
                 })
    qsis = write_qsis(tmp_path / 'filled.xlsx', {'L1': [
        mod(ALPHA, 'MTH1011', 30, 'F', 38, 'F'),
        mod(BRAVO, 'MTH1011', 'NA', 'ABSM'),
        mod(CHARLIE, 'MTH1011', 'NA', 'ABSe'),
        mod(DELTA, 'MTH1031', 20, 'F'),
        mod(ECHO, 'MTH1011', 10, 'F'),
        mod(FOXTROT, 'MTH1011', 67, 'P'),
    ]})
    return dict(qsis=qsis, rosters=rosters, tmp=tmp_path)


def _run(run_cli, inputs, source):
    out = inputs['tmp'] / f'resits_{source}.xlsx'
    run_cli(main, 'resit_components', '-q', inputs['qsis'],
            '-r', inputs['rosters'], '--source', source, '-o', out)
    return out


def _by_key(rows):
    return {(r['Student ID'], r['Module code'], r['Component']): r
            for r in rows}


def test_header_and_sheets(run_cli, inputs):
    out = _run(run_cli, inputs, 'main')
    assert sheet_rows(out, 'L1')[0] == [
        'Last name', 'First name', 'Student ID', 'Module code', 'Overall',
        'Component', 'Mark', 'Can retake?', 'Capped?']


def test_main_source_capping_table(run_cli, inputs):
    rows = _by_key(sheet_dicts(_run(run_cli, inputs, 'main'), 'L1'))
    def cell(sid, comp):
        r = rows[(sid, 'MTH1011', comp)]
        return r['Mark'], r['Can retake?'], r['Capped?']
    assert cell(49999001, 'Exam') == (0.25, 'yes', 'yes')       # failed
    assert cell(49999001, 'Coursework') == (0.75, 'no', 'n/a')  # passed
    assert cell(49999002, 'Exam') == ('ABSM', 'yes', 'no')      # medical
    assert cell(49999002, 'Coursework') == ('ABS', 'yes', 'yes')
    assert cell(49999003, 'Exam') == ('ABSe', 'yes', 'yes')     # non-medical
    assert cell(49999003, 'Coursework') == (None, 'yes', 'no')  # no mark
    assert rows[(49999001, 'MTH1011', 'Exam')]['Overall'] == '30F'
    assert rows[(49999002, 'MTH1011', 'Exam')]['Overall'] == 'ABSM'
    assert not any(k[0] == 49999006 for k in rows)


def test_placeholder_rows(run_cli, inputs):
    rows = sheet_dicts(_run(run_cli, inputs, 'main'), 'L1')
    delta = [r for r in rows if r['Student ID'] == 49999004]
    assert len(delta) == 1
    assert delta[0]['Module code'] == 'MTH1031'
    assert delta[0]['Overall'] == '20F'                # still carries Overall
    echo = [r for r in rows if r['Student ID'] == 49999005]
    assert len(echo) == 1
    assert echo[0]['Component'] == '(student 49999005 not in MTH1011)'


def test_supplementary_source(run_cli, inputs):
    rows = _by_key(sheet_dicts(_run(run_cli, inputs, 'supplementary'), 'L1'))
    exam = rows[(49999001, 'MTH1011', 'Exam')]
    assert exam['Mark'] == 0.45
    assert exam['Can retake?'] == 'no'       # passed on the supp sheet
    assert exam['Capped?'] == 'yes'          # still decided from Main
    assert exam['Overall'] == '38F'          # resit leg only
    bravo = rows[(49999002, 'MTH1011', 'Exam')]
    assert bravo['Overall'] is None          # no resit leg recorded yet


def test_default_output_and_missing_inputs(run_cli, inputs, tmp_path,
                                           monkeypatch):
    monkeypatch.chdir(tmp_path)
    run_cli(main, 'resit_components', '-q', inputs['qsis'],
            '-r', inputs['rosters'])
    assert (tmp_path / 'resit_components_main.xlsx').exists()
    with pytest.raises(SystemExit):
        run_cli(main, 'resit_components', '-q', tmp_path / 'nope.xlsx',
                '-r', inputs['rosters'])
    with pytest.raises(SystemExit):
        run_cli(main, 'resit_components', '-q', inputs['qsis'],
                '-r', tmp_path / 'nope')


def test_no_unresolved_modules_gives_placeholder_sheet(run_cli, tmp_path):
    qsis = write_qsis(tmp_path / 'q.xlsx', {'L1': [
        mod(FOXTROT, 'MTH1011', 67, 'P')]})
    rosters = tmp_path / 'r'
    rosters.mkdir()
    out = tmp_path / 'o.xlsx'
    run_cli(main, 'resit_components', '-q', qsis, '-r', rosters, '-o', out)
    assert sheet_rows(out, 'L1') == [sheet_rows(out, 'L1')[0]]   # header only
