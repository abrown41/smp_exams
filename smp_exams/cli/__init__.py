"""Command-line entry points for the smp_exams workflow.

Each module here defines a `main()` function consumed by the
[project.scripts] entries in pyproject.toml. After `pip install`
they appear on PATH as:

    populate_qsis     -> smp_exams.cli.populate_qsis:main
    level_summary     -> smp_exams.cli.level_summary:main
    level_overview    -> smp_exams.cli.level_overview:main
    gender_analysis   -> smp_exams.cli.gender_analysis:main
"""
