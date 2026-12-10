"""level_summary: per-student computation and main() on synthetic QSIS."""

import pytest

from builders import (PREVIOUS_TERM, mod, student, write_external,
                      write_qsis)
from conftest import sheet_dicts
from smp_exams.cli.level_summary import (compute_rank_scores,
                                         compute_student_levels, main)
from smp_exams.pathways import UNIVERSAL_SUBJECTS


def _m(code, mark=None, mr=None, resit=None, rr=None, unit=20, level=None):
    """A module dict as collect_sheet_data would return it."""
    return {'subject': code[:3], 'catalog': code[3:],
            'level': level or int(code[3]), 'strt_level': 1,
            'unit_taken': unit, 'mark_raw': mark, 'markresult': mr,
            'resit_raw': resit, 'resitresult': rr}


# ---------------------------------------------------------------------
# compute_student_levels
# ---------------------------------------------------------------------

def test_compute_student_levels_average_and_cats():
    mods = [_m('MTH1011', 70, 'P', unit=60), _m('MTH1021', 30, 'F', unit=40),
            _m('SOR1020', 56, 'PH', unit=20)]
    avgs, cats, failed, units, modules = compute_student_levels(
        mods, UNIVERSAL_SUBJECTS)
    # (70*60 + 30*40 + 40*20) / 120  -- PH contributes 40
    assert avgs[1] == pytest.approx((4200 + 1200 + 800) / 120)
    assert avgs[2] is None
    assert cats[1] == 80
    assert failed == 40
    assert units[1] == 120
    assert [m[0] for m in modules[1]] == ['MTH1011', 'MTH1021', 'SOR1020']
    assert modules[1][2][1] == 56          # display mark keeps the real PH mark


def test_compute_student_levels_best_attempt_counts_once():
    mods = [_m('MTH1011', 30, 'F', unit=20), _m('MTH1011', 55, 'P', unit=20)]
    avgs, cats, failed, units, modules = compute_student_levels(
        mods, UNIVERSAL_SUBJECTS)
    assert cats[1] == 20 and failed == 0 and units[1] == 20
    assert modules[1] == [('MTH1011', 55, 20, 'P', 55)]


def test_compute_student_levels_filters_and_abs_only_rows():
    mods = [_m('CSC1001', 80, 'P'),                          # not allowed
            _m('MTH1015', 80, 'P'),                          # excluded
            _m('MTH1011', 'NA', 'ABSM'),                     # ABS-only
            _m('MTH1021', 50, 'P', unit=None),               # no units
            _m('MTH9011', 50, 'P', level=9)]                 # bad level
    avgs, cats, failed, units, modules = compute_student_levels(
        mods, UNIVERSAL_SUBJECTS, {('MTH', '1015')})
    assert avgs[1] is None
    assert modules[1] == [('MTH1011', 'ABSM', None, None, None)]


def test_compute_rank_scores_with_ties_and_extras():
    lm = {
        49999001: {1: [('MTH1011', 80, 20, 'P', 80)]},
        49999002: {1: [('MTH1011', 60, 20, 'P', 60)]},
        49999003: {1: [('MTH1011', 60, 20, 'P', 60),
                       ('MTH1021', 50, 20, 'P', 50)]},
    }
    got = compute_rank_scores(lm, 1, extra_module_marks={
        'MTH1011': [(41000001, 40), (49999001, 99)]})
    # MTH1011 pool: 80, 60, 60, 40 -> ranks 0, 1.5, 1.5, 3 over denom 3
    assert got[49999001] == pytest.approx(0.0)
    assert got[49999002] == pytest.approx(0.5)
    assert got[49999003] == pytest.approx(0.5)    # + 0 for sole MTH1021
    assert 41000001 not in got


# ---------------------------------------------------------------------
# main()
# ---------------------------------------------------------------------

ALPHA = student(49999001, 'Alpha', gender='F')
BRAVO = student(49999002, 'Bravo')
CHARLIE = student(49999003, 'Charlie')
DELTA = student(49999004, 'Delta', plan='BSc Mathematics with French')
ECHO = student(49999005, 'Echo', plan='BSc Mathematics with Placement')
FOXTROT = student(49999006, 'Foxtrot', plan='MSci Mathematics')


def _full_l3(stu, mark, **kw):
    """A full 120-CATS L1-L3 record at <mark>."""
    rows = []
    for lvl in (1, 2, 3):
        rows += [mod(stu, f'MTH{lvl}011', mark, 'P', unit=60, **kw),
                 mod(stu, f'MTH{lvl}021', mark, 'P', unit=60, **kw)]
    return rows


@pytest.fixture
def qsis(tmp_path):
    return write_qsis(tmp_path / 'filled.xlsx', {
        'L1': [
            # current-term fail -> resit candidate
            mod(ALPHA, 'MTH1011', 30, 'F', unit=60),
            mod(ALPHA, 'MTH1021', 70, 'P', unit=60),
            # old fail, since passed -> not a candidate
            mod(BRAVO, 'MTH1011', 30, 'F', unit=60, term=PREVIOUS_TERM),
            mod(BRAVO, 'MTH1011', 50, 'P', unit=60),
            mod(BRAVO, 'MTH1021', 80, 'P', unit=60),
            # clean pass -> not a candidate
            mod(CHARLIE, 'MTH1011', 60, 'P', unit=60),
            mod(CHARLIE, 'MTH1021', 60, 'P', unit=60),
        ],
        'L3': [
            *_full_l3(DELTA, 65),                       # terminal BSc
            *_full_l3(ECHO, 65), mod(ECHO, 'MTH3099', unit=0),  # on placement
            *_full_l3(FOXTROT, 69.5),                   # 4-yr, borderline First
        ],
    })


def _run(run_cli, qsis, *extra):
    out = qsis.with_name('summary.xlsx')
    run_cli(main, 'level_summary', '-q', qsis, '-o', out, *extra)
    return out


def test_summary_sheets_and_columns(run_cli, qsis):
    out = _run(run_cli, qsis)
    l1 = {r['ID']: r for r in sheet_dicts(out, 'L1_summary')}
    assert set(l1) == {49999001, 49999002, 49999003}
    a = l1[49999001]
    assert a['Gender'] == 'F'
    assert a['Course Length (yrs)'] == 3
    assert a['L1_avg'] == 50
    assert a['L1_CATS'] == 60
    assert a['L1 modules'] == 'MTH1011 (30F)\nMTH1021 (70P)'
    assert l1[49999002]['L1_avg'] == 65          # best attempt counts
    assert {'rank score', 'CATS overflow'} <= set(a)
    l3_header = list(sheet_dicts(out, 'L3_summary')[0])
    assert l3_header[-8:] == ['final mark', 'degree mark', 'classification',
                              'predominance', 'can graduate', 'can progress',
                              'rank score', 'CATS overflow']


def test_l3_placement_terminal_bsc_and_classification(run_cli, qsis):
    out = _run(run_cli, qsis)
    l3 = {r['ID']: r for r in sheet_dicts(out, 'L3_summary')}
    assert 49999005 not in l3                      # on placement: excluded
    assert l3[49999004]['can progress'] == 'NA'    # BSc with French
    assert l3[49999004]['can graduate'] == 'Y'
    assert l3[49999004]['classification'] == '2:1'
    f = l3[49999006]
    assert f['degree mark'] == 69.5
    assert f['predominance'] == 'NO'
    assert f['classification'] == '2:1'
    assert f['can progress'] == 'Y'


def test_rows_sorted_by_programme_then_metric(run_cli, qsis):
    out = _run(run_cli, qsis)
    ids = [r['ID'] for r in sheet_dicts(out, 'L1_summary')]
    assert ids == [49999002, 49999003, 49999001]   # 65, 60, 50


def test_resits_only(run_cli, qsis):
    out = _run(run_cli, qsis, '--resits-only')
    assert [r['ID'] for r in sheet_dicts(out, 'L1_summary')] == [49999001]
    assert sheet_dicts(out, 'L3_summary') == []


def test_external_marks_widen_rank_pool(run_cli, qsis, tmp_path):
    before = {r['ID']: r['rank score']
              for r in sheet_dicts(_run(run_cli, qsis), 'L1_summary')}
    ext = write_external(tmp_path / 'ext.xlsx', ['MTH1011', 'PHY1001'], {
        41000001: {'MTH1011': 90, 'PHY1001': 'ABS'}})
    after = {r['ID']: r['rank score']
             for r in sheet_dicts(_run(run_cli, qsis, '-x', ext),
                                  'L1_summary')}
    assert set(after) == set(before)               # no rows added
    assert after[49999002] > before[49999002]      # someone ranks above now


def test_default_output_and_missing_input(run_cli, qsis, tmp_path):
    run_cli(main, 'level_summary', '-q', qsis)
    assert qsis.with_name('filled_summary.xlsx').exists()
    with pytest.raises(SystemExit):
        run_cli(main, 'level_summary', '-q', tmp_path / 'nope.xlsx')


def test_rerun_on_summary_is_idempotent(run_cli, qsis, tmp_path):
    out = _run(run_cli, qsis)
    out2 = tmp_path / 'again.xlsx'
    run_cli(main, 'level_summary', '-q', out, '-o', out2)
    assert sheet_dicts(out2, 'L1_summary') == sheet_dicts(out, 'L1_summary')
    assert sheet_dicts(out2, 'L3_summary') == sheet_dicts(out, 'L3_summary')


# ---------------------------------------------------------------------
# Classification, placement graduation and CATS overflow
# ---------------------------------------------------------------------

GOLF = student(49999007, 'Golf', plan='MSci Mathematics')
HOTEL = student(49999008, 'Hotel', plan='BSc Mathematics with Placement')
INDIA = student(49999009, 'India', plan='BSc Mathematics with Placement')
JULIET = student(49999010, 'Juliet')


@pytest.fixture
def qsis_edges(tmp_path):
    golf = [mod(GOLF, f'MTH{l}0{n}1', 67, 'P', unit=60)
            for l in (1, 2) for n in (1, 2)]
    golf += [mod(GOLF, 'MTH3011', 71, 'P', unit=60),
             mod(GOLF, 'MTH3021', 71, 'P', unit=60)]
    return write_qsis(tmp_path / 'edges.xlsx', {
        'L1': [
            mod(JULIET, 'MTH1011', 60, 'P', unit=60),
            mod(JULIET, 'MTH1021', 60, 'P', unit=60),
            mod(JULIET, 'MTH1031', 60, 'P', unit=60),     # 180 CATS
            mod(JULIET, 'MTH1041', 'NA', 'ABSM', unit=20,
                term=PREVIOUS_TERM),
            mod(JULIET, 'MTH1041', 55, 'P', unit=20),     # ABS superseded
        ],
        'L3': [
            *golf,
            *_full_l3(HOTEL, 62), mod(HOTEL, 'MTH3099', mr='P', unit=0),
            *_full_l3(INDIA, 62), mod(INDIA, 'MTH3099', mr='F', unit=0),
        ],
    })


def test_predominance_upgrades_borderline_to_first(run_cli, qsis_edges):
    out = _run(run_cli, qsis_edges)
    g = {r['ID']: r for r in sheet_dicts(out, 'L3_summary')}[49999007]
    assert 69 <= g['degree mark'] < 70
    assert g['predominance'] == 'YES'
    assert g['classification'] == 'First'


def test_placement_must_be_passed_to_graduate(run_cli, qsis_edges):
    l3 = {r['ID']: r for r in sheet_dicts(_run(run_cli, qsis_edges),
                                          'L3_summary')}
    assert l3[49999008]['can graduate'] == 'Y'
    assert l3[49999008]['classification'] == '2:1'
    assert l3[49999009]['can graduate'] == 'N'
    assert l3[49999009]['classification'] == 'NA'


def test_cats_overflow_flag_and_report(run_cli, qsis_edges, capsys):
    out = _run(run_cli, qsis_edges)
    j = sheet_dicts(out, 'L1_summary')[0]
    assert j['CATS overflow'] == 'Y'
    assert 'MTH1041 (55P)' in j['L1 modules']
    assert 'ABSM' not in j['L1 modules']
    assert 'CATS-overflow report (1 flagged rows)' in capsys.readouterr().out
