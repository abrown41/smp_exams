"""Unit tests for the pure helpers in smp_exams/roster.py.

The roster *reader* is tested in test_readers.py, against synthetic
workbooks built in tmp_path.
"""

import pytest

from smp_exams.roster import (
    COMPONENT_PASS_FRACTION,
    can_retake,
    classify_component,
    is_absence,
    is_medical_absence,
    retake_capped,
)


def test_pass_fraction_is_forty_percent():
    assert COMPONENT_PASS_FRACTION == 0.4


# ---------------------------------------------------------------------
# is_medical_absence / is_absence
# ---------------------------------------------------------------------

@pytest.mark.parametrize('mark', ['ABSM', 'ABSMe', 'AbsM', 'absm', ' ABSMc '])
def test_medical_absence_codes(mark):
    assert is_medical_absence(mark) is True


@pytest.mark.parametrize('mark', ['ABS', 'ABSe', 'Abs', '', None, 42, 'PASS',
                                  'M', 'NA'])
def test_non_medical_or_non_absence(mark):
    assert is_medical_absence(mark) is False


@pytest.mark.parametrize('mark', ['ABS', 'ABSe', 'ABSMe', ' abs '])
def test_is_absence_true(mark):
    assert is_absence(mark) is True


@pytest.mark.parametrize('mark', [None, 0, 35, 'P', 'NA', ''])
def test_is_absence_false(mark):
    assert is_absence(mark) is False


# ---------------------------------------------------------------------
# classify_component
# ---------------------------------------------------------------------

@pytest.mark.parametrize('mark, rng, expected', [
    (40, 100, ('passed', 40)),        # exactly the threshold passes
    (39.9, 100, ('failed', 39.9)),
    (8, 20, ('passed', 8)),           # 40% of a 20-mark Range
    (7, 20, ('failed', 7)),
    (12.0, 20, ('passed', 12)),       # integral float shown as int
    ('45', 100, ('passed', 45)),      # numeric string
    ('12.5', 100, ('failed', 12.5)),
    ('ABS', 100, ('absent', 'ABS')),
    ('ABSMe', 100, ('absent', 'ABSMe')),
    (None, 100, ('empty', None)),
    ('', 100, ('empty', None)),
    ('   ', 100, ('empty', None)),
    (50, None, ('empty', 50)),        # no usable Range
    (50, 0, ('empty', 50)),
    ('50', None, ('empty', 50)),
    (True, 100, ('absent', 'True')),  # bools are not marks
])
def test_classify_component(mark, rng, expected):
    assert classify_component(mark, rng) == expected


def test_classify_component_custom_fraction():
    assert classify_component(45, 100, pass_fraction=0.5)[0] == 'failed'


def test_classify_component_bad_range_is_failed():
    assert classify_component(50, 'n/a')[0] == 'failed'


# ---------------------------------------------------------------------
# can_retake / retake_capped
# ---------------------------------------------------------------------

@pytest.mark.parametrize('status, expected', [
    ('passed', False), ('failed', True), ('absent', True), ('empty', True),
])
def test_can_retake(status, expected):
    assert can_retake(status) is expected


@pytest.mark.parametrize('main_mark, main_status, expected', [
    (70, 'passed', 'n/a'),
    (20, 'failed', 'yes'),
    ('ABS', 'absent', 'yes'),       # unexcused absence: capped
    ('ABSe', 'absent', 'yes'),      # non-medical excused: capped
    ('ABSM', 'absent', 'no'),       # medical: uncapped
    ('ABSMe', 'absent', 'no'),
    ('AbsM', 'absent', 'no'),
    (None, 'empty', 'no'),          # no main attempt: uncapped
])
def test_retake_capped_truth_table(main_mark, main_status, expected):
    assert retake_capped(main_mark, main_status) == expected
