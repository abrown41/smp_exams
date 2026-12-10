import os
import sys

import pytest

# gender_analysis imports matplotlib.pyplot; never try to open a window.
os.environ.setdefault('MPLBACKEND', 'Agg')


@pytest.fixture
def run_cli(monkeypatch):
    """Call a CLI main() with the given argv, as if from the shell."""
    def _run(main, prog, *args):
        monkeypatch.setattr(sys, 'argv', [prog, *[str(a) for a in args]])
        main()
    return _run


def sheet_rows(path, sheet):
    """All rows of <sheet> as lists of values (row 1 first)."""
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    rows = [list(r) for r in wb[sheet].iter_rows(values_only=True)]
    wb.close()
    return rows


def sheet_dicts(path, sheet):
    """Rows of a table-shaped sheet as dicts keyed by the row-1 header."""
    rows = sheet_rows(path, sheet)
    header = rows[0]
    return [dict(zip(header, r)) for r in rows[1:]]
