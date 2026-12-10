"""Unit tests for smp_exams/degree.py."""

import pytest

from smp_exams.degree import (
    borderline_higher_boundary,
    can_graduate_at,
    can_progress_at,
    classify_degree_mark,
    compute_final_mark,
    compute_predominance,
    overflowing_levels,
    truncate_to_1dp,
)


def test_compute_final_mark_l3():
    assert compute_final_mark({1: 50, 2: 60, 3: 70}, 3) == pytest.approx(
        0.1 * 50 + 0.3 * 60 + 0.6 * 70)


def test_compute_final_mark_l4_missing_level_counts_as_zero():
    assert compute_final_mark({1: 50, 2: 60, 3: 70, 4: None}, 4) == \
        pytest.approx(0.05 * 50 + 0.15 * 60 + 0.3 * 70)


def test_compute_final_mark_unsupported_level():
    assert compute_final_mark({1: 50}, 2) is None


@pytest.mark.parametrize('x, expected', [
    (69.49, 69.4), (69.95, 69.9), (70.0, 70.0), (None, None),
])
def test_truncate_to_1dp(x, expected):
    assert truncate_to_1dp(x) == expected


@pytest.mark.parametrize('mark, expected', [
    (70, 'First'), (69.9, '2:1'), (60, '2:1'), (50, '2:2'), (40, 'Third'),
    (39.9, 'NA'), (0, 'NA'), (None, None),
])
def test_classify_degree_mark(mark, expected):
    assert classify_degree_mark(mark) == expected


@pytest.mark.parametrize('mark, expected', [
    (69.0, 70), (69.9, 70), (70.0, None), (68.9, None), (59.5, 60),
    (39.0, 40), (None, None),
])
def test_borderline_higher_boundary(mark, expected):
    assert borderline_higher_boundary(mark) == expected


def _mods(*marks_units):
    return [('X', m, u, 'P', m) for m, u in marks_units]


def test_predominance_yes_at_half():
    # L3 weights: L3 0.6. 60 CATS at >=70 and 60 below -> exactly half.
    lm = {3: _mods((72, 60), (65, 60))}
    assert compute_predominance(lm, 3, 70) == 'YES'


def test_predominance_no_below_half():
    lm = {2: _mods((75, 120)), 3: _mods((72, 40), (65, 80))}
    # weighted: L2 120*0.3=36 above; L3 40*0.6=24 above, 80*0.6=48 below
    # above = 60, total = 108 -> 0.556 >= 0.5 -> YES
    assert compute_predominance(lm, 3, 70) == 'YES'
    lm = {3: _mods((72, 40), (65, 80))}
    assert compute_predominance(lm, 3, 70) == 'NO'


def test_predominance_none_without_credits():
    assert compute_predominance({}, 3, 70) is None
    assert compute_predominance({3: [('X', 'ABS', None, None, None)]}, 3,
                                70) is None
    assert compute_predominance({}, 2, 70) is None


def _cats(l1=120, l2=120, l3=120, l4=120):
    return {1: l1, 2: l2, 3: l3, 4: l4}


@pytest.mark.parametrize('level, length, cats, expected', [
    (3, 3, _cats(l3=80), 'Y'),       # 320 exactly
    (3, 3, _cats(l3=79), 'N'),
    (3, 4, _cats(l3=80), 'Y'),       # early BSc exit
    (3, None, _cats(), 'N'),
    (4, 4, _cats(l4=80), 'Y'),       # 440 exactly
    (4, 4, _cats(l4=79), 'N'),
    (4, 3, _cats(), 'N'),
    (2, 3, _cats(), 'N'),
])
def test_can_graduate_at(level, length, cats, expected):
    assert can_graduate_at(level, length, cats) == expected


def test_can_graduate_placement_must_be_passed():
    assert can_graduate_at(3, 3, _cats(), is_placement=True,
                           placement_status='fail') == 'N'
    assert can_graduate_at(3, 3, _cats(), is_placement=True,
                           placement_status='pass') == 'Y'


@pytest.mark.parametrize('level, cats, failed, final, expected', [
    (1, _cats(l1=100), 20, None, 'Y'),
    (1, _cats(l1=99), 0, None, 'N'),
    (2, _cats(), 41, None, 'N'),
    (2, _cats(), 40, None, 'Y'),
    (3, _cats(), 0, 55.0, 'N'),      # strictly > 55
    (3, _cats(), 0, 55.01, 'Y'),
    (3, _cats(), 0, None, 'N'),
    (4, _cats(), 0, 80, 'N'),
])
def test_can_progress_at(level, cats, failed, final, expected):
    assert can_progress_at(level, cats, failed, final) == expected


def test_overflowing_levels():
    assert overflowing_levels({1: 120, 2: 140, 3: 130, 4: 200}, 3) == [2, 3]
    assert overflowing_levels({1: 120, 2: 120, 3: 0, 4: 0}, 2) == []
