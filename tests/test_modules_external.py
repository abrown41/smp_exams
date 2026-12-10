"""Unit tests for smp_exams/modules.py and the pure parts of
smp_exams/external.py."""

import pytest

from smp_exams.external import NUMERIC_WITH_EBN_RE, _derive_ext_ebn
from smp_exams.modules import format_module_list, parse_module_line


# ---------------------------------------------------------------------
# 'L<N> modules' cell format
# ---------------------------------------------------------------------

def test_format_module_list():
    items = [
        ('MTH1011', 72, 30, 'P', 72),
        ('MTH1015', 56, 10, 'PH', 40),
        ('MTH1021', 38.5, 30, 'F', 38.5),
        ('AMA1020', 'ABSMc', None, None, None),
        ('SOR1020', 45.0, 30, None, 45),
    ]
    assert format_module_list(items) == (
        'MTH1011 (72P)\nMTH1015 (56PH)\nMTH1021 (38.5F)\n'
        'AMA1020 (ABSMc)\nSOR1020 (45)')


def test_format_module_list_empty():
    assert format_module_list([]) == ''


@pytest.mark.parametrize('line, expected', [
    ('MTH1011 (72P)', ('MTH1011', 72, 'P')),
    ('MTH1015 (56PH)', ('MTH1015', 56, 'PH')),
    ('MTH1021 (38.5F)', ('MTH1021', 38.5, 'F')),
    ('  SOR1020 (45)  ', ('SOR1020', 45, '')),
    ('AMA1020 (ABSMc)', ('AMA1020', None, 'ABSMc')),
    ('garbage', (None, None, None)),
])
def test_parse_module_line(line, expected):
    assert parse_module_line(line) == expected


def test_format_parse_round_trip():
    items = [('MTH1011', 72, 30, 'P', 72), ('AMA1020', 'ABS', None, None, None)]
    lines = format_module_list(items).splitlines()
    assert [parse_module_line(l) for l in lines] == [
        ('MTH1011', 72, 'P'), ('AMA1020', None, 'ABS')]


# ---------------------------------------------------------------------
# External-summary cell grammar
# ---------------------------------------------------------------------

@pytest.mark.parametrize('cell, expected', [
    ('48PH', ('48', 'PH')),
    ('34.5F', ('34.5', 'F')),
    (' 38 P ', ('38', 'P')),
    ('-1F', ('-1', 'F')),
])
def test_numeric_with_ebn_matches(cell, expected):
    m = NUMERIC_WITH_EBN_RE.match(cell)
    assert m is not None
    assert m.groups() == expected


@pytest.mark.parametrize('cell', ['ABS', '48', 'PH48', '', '4 8PH'])
def test_numeric_with_ebn_no_match(cell):
    assert NUMERIC_WITH_EBN_RE.match(cell) is None


@pytest.mark.parametrize('mark, expected', [
    (40, 'P'), (39.5, 'F'), ('55', 'P'), ('12', 'F'), ('P', None),
    ('', None), (None, None), (True, None),
])
def test_derive_ext_ebn(mark, expected):
    assert _derive_ext_ebn(mark) == expected
