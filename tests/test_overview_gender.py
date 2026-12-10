"""level_overview and gender_analysis: table builders on summary-row
dicts, plus an end-to-end run of both CLIs on a level_summary output."""

import pytest

from builders import mod, student, write_qsis, write_roster
from conftest import sheet_dicts, sheet_rows
from smp_exams.cli import gender_analysis as ga
from smp_exams.cli import level_overview as lo
from smp_exams.cli.level_summary import main as level_summary_main


def _row(sid=49999001, plan='BSc Mathematics', sub='', gender='M', **kw):
    r = {'ID': sid, 'Last': 'Alpha', 'First': 'Test', 'Gender': gender,
         'Plan Descr': plan, 'Sub-Plan Descr': sub}
    r.update(kw)
    return r


# ---------------------------------------------------------------------
# level_overview predicates and tables
# ---------------------------------------------------------------------

@pytest.mark.parametrize('row, level, expected', [
    (_row(L1_CATS=100), 1, True),
    (_row(L1_CATS=90), 1, False),
    (_row(L1_CATS=None), 1, False),
    # physics pathways also need PHY1004 passed
    (_row(plan='BSc Applied Mathematics and Physics', L1_CATS=120,
          **{'L1 modules': 'PHY1004 (55P)'}), 1, True),
    (_row(plan='BSc Applied Mathematics and Physics', L1_CATS=120,
          **{'L1 modules': 'PHY1004 (30F)'}), 1, False),
    (_row(L1_CATS=100, L2_CATS=120), 2, True),      # cumulative 220
    (_row(L1_CATS=100, L2_CATS=110), 2, False),
    (_row(L1_CATS='x', L2_CATS=120), 2, False),
    (_row(**{'can progress': 'Y'}), 3, True),
    (_row(**{'can progress': 'NA'}), 3, False),
    (_row(**{'can graduate': ' y '}), 4, True),
])
def test_level_progresses(row, level, expected):
    assert lo._level_progresses(row, level) is expected


def test_level_graduates():
    assert lo._level_graduates(_row(**{'can graduate': 'Y'}), 3) is True
    assert lo._level_graduates(_row(**{'can graduate': 'N'}), 4) is False
    assert lo._level_graduates(_row(**{'can graduate': 'Y'}), 2) is False


def test_programme_progression():
    rows = [_row(L1_CATS=120), _row(L1_CATS=60),
            _row(plan='MSci Mathematics', L1_CATS=120),
            _row(plan='BA History', L1_CATS=120)]
    table, cols = lo.build_programme_progression(rows, 1)
    assert cols == ['Programme', 'Students', 'Progress']
    assert table == [
        {'Programme': 'B.Sc. Maths', 'Students': 2, 'Progress': 1},
        {'Programme': 'M.Math. Maths', 'Students': 1, 'Progress': 1},
        {'Programme': 'Other / Unclassified', 'Students': 1, 'Progress': 1}]
    _t, cols = lo.build_programme_progression(rows, 3)
    assert cols == ['Programme', 'Students', 'Progress', 'Graduate']
    _t, cols = lo.build_programme_progression(rows, 4)
    assert cols == ['Programme', 'Students', 'Graduate']


def test_year_statistics():
    rows = [_row(1, L1_CATS=100, L2_CATS=120),         # on-time, progresses
            _row(2, L1_CATS=100, L2_CATS=100),         # repeat year
            _row(3, plan='MSci Mathematics', L1_CATS=120, L2_CATS=120),
            _row(4, L1_CATS=120, L2_CATS=120)]         # no admit term
    admit = {1: '2241', 2: '2231', 3: '2251'}
    got = lo.build_year_statistics(rows, admit, 2, '2251')
    assert got == [
        {'Category': 'B.Sc. on-time', 'Students': 1, 'Progress': 1},
        {'Category': 'B.Sc. repeat year', 'Students': 1, 'Progress': 0},
        {'Category': 'B.Sc. unknown', 'Students': 1, 'Progress': 1},
        {'Category': 'M.Sci. transfer in', 'Students': 1, 'Progress': 1},
        {'Category': 'Total', 'Students': 4, 'Progress': 3}]
    assert lo.build_year_statistics(rows, {}, 2, '2251') == [
        {'Category': 'Total', 'Students': 4, 'Progress': 3}]


def test_cats_distribution():
    rows = [_row(L1_CATS=120), _row(L1_CATS=115), _row(L1_CATS=0),
            _row(L1_CATS=None)]
    table, label = lo.build_cats_distribution(rows, 1)
    assert label == 'L1_CATS'
    counts = {r['CATS achieved']: r['Number of students'] for r in table}
    assert list(counts) == list(range(120, -10, -10))
    assert (counts[120], counts[110], counts[0], counts[60]) == (1, 1, 1, 0)
    _t, label = lo.build_cats_distribution([_row(L1_CATS=120, L2_CATS=100)], 2)
    assert label == 'L1_CATS + L2_CATS'


def test_non_progression():
    rows = [
        _row(L1_CATS=120, **{'L1 modules': 'MTH1011 (70P)'}),     # progresses
        _row(L1_CATS=60, **{'L1 modules': 'MTH1011 (30F)\nMTH1021 (20F)'}),
        _row(L1_CATS=80, **{'L1 modules': 'MTH1011 (30F)'}),
        _row(L1_CATS=0, **{'L1 modules': 'MTH1011 (ABSM)'}),
        _row(L1_CATS=0, **{'L1 modules': None}),
    ]
    assert lo.build_non_progression(rows, 1) == [
        {'Category': 'Non-progressing, no F recorded', 'Number of students': 1},
        {'Category': 'F 1 module(s)', 'Number of students': 1},
        {'Category': 'F 2 module(s)', 'Number of students': 1},
        {'Category': 'AbsM only', 'Number of students': 1}]


def test_transfer_recommendations_l2():
    rows = [_row(1, L1_avg=60, L2_avg=60),                       # upgrade
            _row(2, L1_avg=40, L2_avg=50),                       # info only
            _row(3, plan='MSci Mathematics', L1_avg=50, L2_avg=50),  # downgrade
            _row(4, plan='MSci Mathematics', L1_avg=70, L2_avg=70),  # continue
            _row(5, plan='BSc Mathematics with French', L1_avg=70, L2_avg=70),
            _row(6)]                                             # no averages
    summary, up, down, cols = lo.build_transfer_recommendations(rows, 2)
    counts = {r['Category']: r['Number of students'] for r in summary}
    assert counts == {'BSc eligible for upgrade (>= 55)': 1,
                      'Masters must downgrade (< 55)': 1,
                      '4-year students who can continue (>= 55)': 1,
                      'BSc not eligible (< 55) -- info only': 1}
    assert [r['ID'] for r in up] == [1] and [r['ID'] for r in down] == [3]
    assert cols[-1] == 'Weighted avg'


def test_transfer_recommendations_l3_needs_l2_too():
    rows = [_row(1, L1_avg=40, L2_avg=50, L3_avg=80)]   # L3 wavg ok, L2 not
    summary, up, _down, cols = lo.build_transfer_recommendations(rows, 3)
    assert up == []
    assert cols[-1] == 'L2 Weighted avg'
    assert lo.build_transfer_recommendations(rows, 4) == (None, None, None,
                                                          None)


def test_module_summary(tmp_path):
    rosters = tmp_path / 'rosters'
    rosters.mkdir()
    write_roster(rosters / 'MTH1011.xlsx', 'MTH1011', [('Exam', 100, 100)], {
        49999000 + i: {'mark': m, 'ebn': e}
        for i, (m, e) in enumerate([(70, 'P'), (50, 'P'), (30, 'F'),
                                    ('NA', 'ABSM')] + [(60, 'P')] * 6)})
    write_roster(rosters / 'MTH2011.xlsx', 'MTH2011', [('Exam', 100, 100)],
                 {49999001: {'mark': 70, 'ebn': 'P'}})
    summary = [_row(**{'L1 modules': 'MTH1011 (70P)\nMTH1021 (40PH)'}),
               _row(**{'L1 modules': 'MTH1011 (50P)'})]
    table = {r['Module']: r for r in lo.build_module_summary(rosters,
                                                             summary, 1)}
    assert set(table) == {'MTH1011', 'MTH1011 SMP', 'MTH1021'}
    full = table['MTH1011']
    assert (full['CATS'], full['Pass'], full['Students']) == (30, 8, 10)
    assert full['AVG'] == round((70 + 50 + 30 + 60 * 6) / 9, 1)
    assert table['MTH1011 SMP']['Students'] == 2
    assert table['MTH1021'] == {'Module': 'MTH1021', 'CATS': 30, 'AVG': 40,
                                'Standard Dev': None, 'Pass': 1,
                                'Students': 1}


# ---------------------------------------------------------------------
# gender_analysis helpers
# ---------------------------------------------------------------------

@pytest.mark.parametrize('g, expected', [
    ('F', 'F/X'), ('X', 'F/X'), ('N', 'F/X'), ('U', 'F/X'), ('M', 'M'),
    (None, 'Other'), ('?', 'Other'),
])
def test_gender_bucket(g, expected):
    assert ga.gender_bucket(g) == expected


def test_counts_and_averages_by_gender():
    rows = [_row(gender='F', L1_CATS=120, L1_avg=70),
            _row(gender='M', L1_CATS=60, L1_avg=50),
            _row(gender=None, L1_CATS=120, L1_avg='x')]
    c = ga.counts_3way(rows, ga._l1_progress)
    assert c[True] == {'Overall': 2, 'F/X': 1}
    assert c[False] == {'Overall': 1, 'M': 1}
    assert ga.averages_by_gender(rows, 'L1_avg') == {
        'Overall': 60, 'F/X': 70, 'M': 50}


def test_classification_counts_and_predicates():
    rows = [_row(gender='F', classification='First'),
            _row(gender='M', classification='First'),
            _row(gender='M', classification='NA')]
    got = ga.classification_counts(rows)
    assert got['First'] == {'Overall': 2, 'F/X': 1, 'M': 1}
    assert got['2:1'] == {}
    assert ga._l2_progress(_row(L1_CATS=100, L2_CATS=120)) is True
    assert ga._l2_progress(_row(L1_CATS=100, L2_CATS=None)) is False
    assert ga._l3_progress(_row(**{'can progress': 'y'})) is True
    assert ga._can_graduate(_row(**{'can graduate': 'N'})) is False


# ---------------------------------------------------------------------
# End to end: level_summary -> level_overview / gender_analysis
# ---------------------------------------------------------------------

@pytest.fixture
def summary(tmp_path, run_cli):
    rows = {}
    people = [('Alpha', 'F', 'BSc Mathematics', 65),
              ('Bravo', 'M', 'MSci Mathematics', 45),
              ('Charlie', 'X', 'BSc Mathematics', 72)]
    for lvl in (1, 2, 3, 4):
        rows[f'L{lvl}'] = []
        for i, (last, g, plan, mark) in enumerate(people, start=1):
            s = student(49999000 + 10 * lvl + i, last, gender=g, plan=plan)
            for done in range(1, lvl + 1):
                rows[f'L{lvl}'] += [
                    mod(s, f'MTH{done}011', mark, 'P' if mark >= 40 else 'F',
                        unit=60),
                    mod(s, f'MTH{done}021', mark, 'P' if mark >= 40 else 'F',
                        unit=60)]
    qsis = write_qsis(tmp_path / 'filled.xlsx', rows)
    out = tmp_path / 'summary.xlsx'
    run_cli(level_summary_main, 'level_summary', '-q', qsis, '-o', out)
    rosters = tmp_path / 'rosters'
    rosters.mkdir()
    write_roster(rosters / 'MTH1011.xlsx', 'MTH1011', [('Exam', 100, 100)],
                 {49999011: {'mark': 65, 'ebn': 'P'}})
    return out, rosters


def test_level_overview_default_levels(run_cli, summary, tmp_path,
                                       monkeypatch):
    out, rosters = summary
    monkeypatch.chdir(tmp_path)
    run_cli(lo.main, 'level_overview', '-q', out, '-r', rosters)
    from openpyxl import load_workbook
    for lvl in (1, 2, 3):
        wb = load_workbook(tmp_path / f'level{lvl}_overview.xlsx',
                           read_only=True)
        names = wb.sheetnames
        wb.close()
        assert names[:3] == ['ModuleSummary', 'ProgrammeProgression',
                             'YearStatistics']
        assert ('CATSDistribution' in names) is (lvl == 1)
        assert ('TransferRecommendations' in names) is (lvl in (2, 3))
    prog = sheet_dicts(tmp_path / 'level1_overview.xlsx',
                       'ProgrammeProgression')
    assert prog == [
        {'Programme': 'B.Sc. Maths', 'Students': 2, 'Progress': 2},
        {'Programme': 'M.Math. Maths', 'Students': 1, 'Progress': 1}]
    assert not (tmp_path / 'level4_overview.xlsx').exists()


def test_level_overview_single_level_and_errors(run_cli, summary, tmp_path):
    out, rosters = summary
    l4 = tmp_path / 'l4.xlsx'
    run_cli(lo.main, 'level_overview', '-q', out, '-r', rosters,
            '-l', '4', '-o', l4)
    prog = sheet_dicts(l4, 'ProgrammeProgression')
    # The fixture puts BSc students in L4 too: they can't graduate at L4.
    assert prog == [
        {'Programme': 'B.Sc. Maths', 'Students': 2, 'Graduate': 0},
        {'Programme': 'M.Math. Maths', 'Students': 1, 'Graduate': 1}]
    for bad in (['-o', l4],                                   # -o needs -l
                ['-l', '9'],
                ['-r', tmp_path / 'nope']):
        args = ['-q', out, '-r', rosters, *bad]
        with pytest.raises(SystemExit):
            run_cli(lo.main, 'level_overview', *args)


def test_gender_analysis_pdf(run_cli, summary, tmp_path):
    out, _ = summary
    pdf = tmp_path / 'gender.pdf'
    run_cli(ga.main, 'gender_analysis', '-q', out, '-o', pdf)
    data = pdf.read_bytes()
    assert data.startswith(b'%PDF')
    pages = data.count(b'/Type /Page') - data.count(b'/Type /Pages')
    assert pages == 5
    run_cli(ga.main, 'gender_analysis', '-q', out)
    assert out.with_name('summary_gender_breakdown.pdf').exists()
    with pytest.raises(SystemExit):
        run_cli(ga.main, 'gender_analysis', '-q', tmp_path / 'nope.xlsx')
