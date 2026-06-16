#!/usr/bin/env python3
"""Top-level shim: forwards to `smp_exams.cli.populate_qsis:main`.

This lets `python populate_qsis.py ...` work without `pip install`
(useful during development). Once the package is installed, prefer
the `populate_qsis` console script that pip puts on your PATH.
"""

from smp_exams.cli.populate_qsis import main


if __name__ == '__main__':
    main()
