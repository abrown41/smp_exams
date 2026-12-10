"""Unit tests for the pure helpers in smp_exams/qsis.py.

collect_sheet_data is tested in test_readers.py.
"""

import pytest

from smp_exams.qsis import (
    abs_code_from_row,
    catalog_to_module_level,
    classify_module_status,
    classify_value,
    coerce_mark,
    determine_module_mark,
    extract_display_mark,
    is_empty,
    is_resit_candidate,
    level_num_from_strt_level,
    looks_like_sid,
    resolve_module_level,
    to_unit_number,
    unresolved_fail_modules,
)


# ---------------------------------------------------------------------
# Value helpers
# ---------------------------------------------------------------------

@pytest.mark.parametrize('v, expected', [
    (None, True), ('', True), ('  ', True), ('x', False), (0, False),
])
def test_is_empty(v, expected):
    assert is_empty(v) is expected


@pytest.mark.parametrize('v, expected', [
    (None, ('empty', None)),
    ('', ('empty', None)),
    (55, ('num', 55)),
    (55.0, ('num', 55)),
    (55.5, ('num', 55.5)),
    (' 48 ', ('num', 48)),
    ('48.5', ('num', 48.5)),
    ('ABS', ('text', 'ABS')),
    (True, ('text', 'True')),
])
def test_classify_value(v, expected):
    assert classify_value(v) == expected


@pytest.mark.parametrize('v, expected', [
    (None, None), ('', None), (35, 35), (35.0, 35), ('35', 35),
    (' 35.5 ', 35.5), ('NA', 'NA'), (True, 'True'),
])
def test_coerce_mark(v, expected):
    out = coerce_mark(v)
    assert out == expected
    assert type(out) is type(expected)


@pytest.mark.parametrize('v, expected', [
    (None, None), (True, None), (20, 20), (7.5, 7.5), ('20', 20.0),
    ('', None), ('abc', None),
])
def test_to_unit_number(v, expected):
    assert to_unit_number(v) == expected


@pytest.mark.parametrize('v, expected', [
    ('01', 1), (1, 1), (3.0, 3), ('4', 4), (0, None), ('0', None),
    (None, None), (True, None), ('', None), ('x', None),
])
def test_level_num_from_strt_level(v, expected):
    assert level_num_from_strt_level(v) == expected


@pytest.mark.parametrize('cat, expected', [
    ('1011', 1), (4023, 4), ('0123', None), ('', None), (None, None),
    ('X12', None),
])
def test_catalog_to_module_level(cat, expected):
    assert catalog_to_module_level(cat) == expected


@pytest.mark.parametrize('cat, sheet_level, strt, expected', [
    ('1011', 2, 2, 1),        # 1xxx-3xxx always their own level
    ('2011', 3, 3, 2),
    ('3011', 4, 4, 3),
    ('4011', 4, 3, 3),        # L4 student who started L4 module at L3
    ('4011', 4, 4, 4),
    ('4011', 4, None, 4),
    ('4011', 3, 3, 3),        # L3 student taking a 4xxx module
    ('5011', 4, 4, 4),
    ('X', 2, 2, None),
])
def test_resolve_module_level(cat, sheet_level, strt, expected):
    assert resolve_module_level(cat, sheet_level, strt) == expected


@pytest.mark.parametrize('v, expected', [
    (40000001, True), ('49999001', True), (' 41234567 ', True),
    (99999001, False), (4000001, False), ('abc', False), (None, False),
])
def test_looks_like_sid(v, expected):
    assert looks_like_sid(v) is expected


# ---------------------------------------------------------------------
# determine_module_mark
# ---------------------------------------------------------------------

@pytest.mark.parametrize('quad, expected', [
    ((None, None, None, None), None),
    ((72, 'P', None, None), (72, 'P')),
    ((30, 'F', 45, 'P'), (45, 'P')),          # resit wins
    ((30, 'F', 35, 'F'), (35, 'F')),          # both <=40: higher
    ((38, 'F', 30, 'F'), (38, 'F')),
    ((30, 'F', 40, 'P'), (40, 'P')),
    ((56, 'PH', None, None), (40, 'PH')),     # PH capped at 40
    ((30, 'F', 56, 'PH'), (40, 'PH')),
    (('NA', 'ABSM', None, None), None),       # text only
    (('NA', 'ABSM', 55, 'P'), (55, 'P')),
    ((None, None, 55, 'P'), (55, 'P')),
    ((60, None, None, None), (60, '')),
])
def test_determine_module_mark(quad, expected):
    assert determine_module_mark(*quad) == expected


@pytest.mark.parametrize('quad, expected', [
    ((None, None, None, None), 'not_attempted'),
    ((72, 'P', None, None), 'pass'),
    ((30, 'F', 45, 'p'), 'pass'),
    ((56, 'PH', None, None), 'pass'),
    ((30, 'F', None, None), 'fail'),
    (('NA', 'ABS', None, None), 'fail'),
    ((None, 'ABSM', None, None), 'fail'),
])
def test_classify_module_status(quad, expected):
    assert classify_module_status(*quad) == expected


@pytest.mark.parametrize('quad, avg, expected', [
    ((72, 'P', None, None), 72, 72),           # no PH: avg mark
    ((56, 'PH', None, None), 40, 56),          # PH: recorded mark
    ((30, 'F', 58, 'PH'), 40, 58),             # resit-side PH wins
    (('x', 'PH', None, None), 40, 40),         # no numeric backing
])
def test_extract_display_mark(quad, avg, expected):
    assert extract_display_mark(*quad, avg) == expected


@pytest.mark.parametrize('mod, expected', [
    ({'mark_raw': 'NA', 'markresult': 'ABSM',
      'resit_raw': None, 'resitresult': None}, 'ABSM'),
    ({'mark_raw': 'NA', 'markresult': 'ABS',
      'resit_raw': None, 'resitresult': 'ABSMe'}, 'ABSMe'),
    ({'mark_raw': 30, 'markresult': 'ABS',
      'resit_raw': None, 'resitresult': None}, None),   # numeric mark
    ({'mark_raw': 30, 'markresult': 'F',
      'resit_raw': None, 'resitresult': None}, None),
])
def test_abs_code_from_row(mod, expected):
    assert abs_code_from_row(mod) == expected


# ---------------------------------------------------------------------
# Resit-candidate rules
# ---------------------------------------------------------------------

def _row(subject, catalog, mr=None, rr=None, term='2251'):
    return {'subject': subject, 'catalog': catalog, 'markresult': mr,
            'resitresult': rr, 'term': term}


def test_current_term_fail_is_candidate():
    rows = [_row('MTH', '1011', 'F', term='2251')]
    assert is_resit_candidate(rows, '2251') is True


def test_current_term_fail_counts_even_if_resit_passed():
    rows = [_row('MTH', '1011', 'F', 'P', term='2251')]
    assert is_resit_candidate(rows, '2251') is True


def test_old_fail_later_passed_is_not_candidate():
    rows = [_row('MTH', '1011', 'F', term='2241'),
            _row('MTH', '1011', 'P', term='2251')]
    assert is_resit_candidate(rows, '2251') is False


def test_old_unresolved_absence_is_candidate():
    rows = [_row('MTH', '1011', 'ABSM', term='2241'),
            _row('MTH', '1021', 'P', term='2251')]
    assert is_resit_candidate(rows, '2251') is True


def test_no_fail_is_not_candidate():
    rows = [_row('MTH', '1011', 'P'), _row('MTH', '1021', 'PH')]
    assert is_resit_candidate(rows, '2251') is False


def test_no_current_term_falls_back_to_unresolved_rule():
    assert is_resit_candidate([_row('MTH', '1011', 'F', 'P')], None) is False
    assert is_resit_candidate([_row('MTH', '1011', 'F')], None) is True


def test_rows_without_module_are_ignored():
    assert is_resit_candidate([_row(None, '1011', 'F')], '2251') is False


def test_unresolved_fail_modules():
    rows = [
        _row('MTH', '1011', 'F'),                      # unresolved
        _row('mth', '1021', 'ABSMe'),                  # unresolved, normalised
        _row('MTH', '1031', 'F', 'P'),                 # resolved by resit
        _row('SOR', '1020', 'F', term='2241'),
        _row('SOR', '1020', 'PH'),                     # resolved later
        _row('PHY', '1001', 'P'),                      # never failed
        _row(None, None, 'F'),
    ]
    assert unresolved_fail_modules(rows) == [('MTH', '1011'), ('MTH', '1021')]
