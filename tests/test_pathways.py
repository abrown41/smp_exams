"""Unit tests for smp_exams/pathways.py."""

import pytest

from smp_exams.pathways import (
    OTHER_PROGRAMME,
    allowed_subjects_for_student,
    determine_course_length,
    excluded_modules_for_student,
    has_msci_equivalent,
    has_passed_placement,
    is_allowed_subject,
    is_excluded_module,
    is_on_placement_now,
    is_physics_pathway,
    is_placement_pathway,
    map_programme,
)


def _mod(subject, catalog, mark=None, mr=None, resit=None, rr=None):
    return {'subject': subject, 'catalog': catalog, 'mark_raw': mark,
            'markresult': mr, 'resit_raw': resit, 'resitresult': rr}


@pytest.mark.parametrize('plan, sub, expected', [
    ('BSc Mathematics with Placement', '', True),
    ('BSc Mathematics', 'Maths w Pl', True),
    ('MSci Mathematics with Place', None, True),
    ('BSc Mathematics', 'Pure', False),
    (None, None, False),
])
def test_is_placement_pathway(plan, sub, expected):
    assert is_placement_pathway(plan, sub) is expected


def test_has_passed_placement():
    assert has_passed_placement([_mod('MTH', '3099', 'P', 'P')]) == 'pass'
    assert has_passed_placement([_mod('PHY', '3099', None, 'F')]) == 'fail'
    assert has_passed_placement([_mod('MTH', '3011', 70, 'P')]) == \
        'not_on_file'


def test_is_on_placement_now():
    assert is_on_placement_now([_mod('MTH', '3099')]) is True
    assert is_on_placement_now([_mod('PHY', ' 3099 ', None, '  ')]) is True
    assert is_on_placement_now([_mod('MTH', '3099', None, 'P')]) is False
    assert is_on_placement_now([_mod('MTH', '3011')]) is False
    assert is_on_placement_now([]) is False


@pytest.mark.parametrize('plan, expected', [
    ('BSc Mathematics with French', False),
    ('BSc Mathematics with Spanish', False),
    ('BSc Mathematics with Finance', False),
    ('BSc Mathematics', True),
    ('MSci Mathematics', True),
])
def test_has_msci_equivalent(plan, expected):
    assert has_msci_equivalent(plan, '') is expected


@pytest.mark.parametrize('plan, expected', [
    ('BSc Applied Mathematics and Physics', True),
    ('MPhys Theoretical Physics', True),
    ('MSci Appl Math & Phys', True),
    ('BSc Mathematics', False),
])
def test_is_physics_pathway(plan, expected):
    assert is_physics_pathway(plan, None) is expected


@pytest.mark.parametrize('plan, expected', [
    ('BSc Mathematics', 3), ('MSci Mathematics', 4), ('MMath MSOR', 4),
    ('MPhys Theoretical Physics', 4), ('PhD', None), (None, None),
])
def test_determine_course_length(plan, expected):
    assert determine_course_length(plan) == expected


@pytest.mark.parametrize('plan, sub, expected', [
    ('BSc Applied Mathematics and Physics', '', 'B.Sc. Applied Mathematics'),
    ('BSc Theoretical Physics', '', 'B.Sc. Theoretical Physics'),
    ('BSc Mathematics and Computer Science', '', 'B.Sc. M + CS'),
    ('BSc Mathematics, Statistics & Op Research', '', 'B.Sc. MSOR'),
    ('BSc Mathematics with French', '', 'B.Sc. Maths + Language'),
    ('BSc Mathematics with Finance', '', 'B.Sc. Maths w Finance'),
    ('BSc Mathematics', '', 'B.Sc. Maths'),
    ('MSci Applied Mathematics and Physics', '', 'M.Sci. Applied Mathematics'),
    ('MPhys Theoretical Physics', '', 'M.Phys. Theoretical Physics'),
    ('MSci Mathematics and Computer Science', '', 'M.Sci. M + CS'),
    ('MMath Mathematics', 'Statistics & Op Research', 'M.Math. MSOR'),
    ('MMath Mathematics', '', 'M.Math. Maths'),
    ('BA History', '', OTHER_PROGRAMME),
])
def test_map_programme(plan, sub, expected):
    assert map_programme(plan, sub) == expected


def test_allowed_subjects_default():
    assert allowed_subjects_for_student('BSc Mathematics', '') == \
        {'SOR', 'MTH', 'PMA', 'AMA', 'PHY'}


def test_allowed_subjects_compsci_override():
    got = allowed_subjects_for_student(
        'BSc Mathematics and Computer Science', '')
    assert 'CSC' in got
    assert 'SOR' not in got and 'PHY' not in got


def test_allowed_subjects_french():
    got = allowed_subjects_for_student('BSc Mathematics with French', '')
    assert 'FRH' in got
    assert not {'PHY', 'SOR', 'CSC'} & got


def test_excluded_modules_physics_pathways():
    assert excluded_modules_for_student(
        'BSc Applied Mathematics and Physics', '') == \
        {('MTH', '1015'), ('MTH', '1025')}
    assert excluded_modules_for_student('BSc Mathematics', '') == set()


def test_is_allowed_subject_and_excluded_module():
    assert is_allowed_subject(' mth ', {'MTH'}) is True
    assert is_allowed_subject(None, {'MTH'}) is False
    assert is_excluded_module('mth', ' 1015', {('MTH', '1015')}) is True
    assert is_excluded_module('MTH', '1011', {('MTH', '1015')}) is False
    assert is_excluded_module('MTH', '1015', set()) is False
    assert is_excluded_module(None, '1015', {('MTH', '1015')}) is False
