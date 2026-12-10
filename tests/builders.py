"""Builders for synthetic input workbooks.

Every workbook the tests need is written into pytest's tmp_path at
test time, so no xlsx file is ever committed (the repo's .gitignore
excludes them, see CLAUDE.md > Confidentiality). Each builder mirrors
the real file layout documented in the matching smp_exams reader.

All data is invented: surnames are NATO-alphabet words and student
IDs are in the 49999xxx range (they must start with 4 and have 8
digits, or the readers skip the row).
"""

from openpyxl import Workbook

from smp_exams.qsis import (
    COL_ACAD_PROG, COL_ADMIT_TERM, COL_CATALOG, COL_FIRST, COL_GENDER,
    COL_ID, COL_LAST, COL_MARK, COL_MARKRESULT, COL_PLAN_DESCR, COL_RESIT,
    COL_RESITRESULT, COL_STRT_LEVEL, COL_SUBJECT, COL_SUBPLAN, COL_TERM,
    COL_UNIT_TAKEN,
)

CURRENT_TERM = '2251'
PREVIOUS_TERM = '2241'

_QSIS_HEADERS = {
    COL_LAST: 'Last', COL_FIRST: 'First', COL_ID: 'ID', COL_GENDER: 'Gender',
    COL_TERM: 'Term', COL_STRT_LEVEL: 'Strt Level', COL_SUBJECT: 'Subject',
    COL_CATALOG: 'Catalog', COL_MARK: 'Mark', COL_MARKRESULT: 'MarkResult',
    COL_RESIT: 'Resit', COL_RESITRESULT: 'ResitResult',
    COL_UNIT_TAKEN: 'Unit Taken', COL_ADMIT_TERM: 'Admit Term',
    COL_ACAD_PROG: 'Acad Prog', COL_PLAN_DESCR: 'Plan Descr',
    COL_SUBPLAN: 'Sub-Plan Descr',
}


def student(sid, last, first='Test', gender='M', plan='BSc Mathematics',
            subplan='', admit_term=PREVIOUS_TERM, strt_level='01'):
    """Per-student attributes shared by all of a student's QSIS rows."""
    return dict(sid=sid, last=last, first=first, gender=gender, plan=plan,
                subplan=subplan, admit_term=admit_term,
                strt_level=strt_level)


def mod(stu, code, mark=None, mr=None, resit=None, rr=None, unit=20,
        term=CURRENT_TERM, strt_level=None):
    """One QSIS row: <stu> from student(), <code> like 'MTH1011'."""
    subject, catalog = code[:3], code[3:]
    row = dict(stu)
    row.update(subject=subject, catalog=catalog, mark=mark, mr=mr,
               resit=resit, rr=rr, unit=unit, term=term)
    if strt_level is not None:
        row['strt_level'] = strt_level
    return row


def write_qsis(path, sheets, term=CURRENT_TERM):
    """Write a QSIS export. <sheets> maps 'L1'..'L4' to lists of mod()
    rows. Row 1 carries the 'Term=NNNN' metadata, row 2 the headers,
    data starts at row 3."""
    wb = Workbook()
    del wb['Sheet']
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        ws.cell(row=1, column=1, value=f'QSIS report Term={term}')
        for col, h in _QSIS_HEADERS.items():
            ws.cell(row=2, column=col, value=h)
        for r, m in enumerate(rows, start=3):
            values = {
                COL_LAST: m['last'], COL_FIRST: m['first'],
                COL_ID: m['sid'], COL_GENDER: m['gender'],
                COL_TERM: m['term'], COL_STRT_LEVEL: m['strt_level'],
                COL_SUBJECT: m['subject'], COL_CATALOG: m['catalog'],
                COL_MARK: m['mark'], COL_MARKRESULT: m['mr'],
                COL_RESIT: m['resit'], COL_RESITRESULT: m['rr'],
                COL_UNIT_TAKEN: m['unit'], COL_ADMIT_TERM: m['admit_term'],
                COL_PLAN_DESCR: m['plan'], COL_SUBPLAN: m['subplan'],
            }
            for col, v in values.items():
                ws.cell(row=r, column=col, value=v)
    wb.save(path)
    return path


def _write_roster_sheet(ws, code, components, students, extra_cols=()):
    ws['A1'] = code
    ws['A4'] = 'Assessment components'
    for c, h in enumerate(('Name', 'Weight', 'Range'), start=1):
        ws.cell(row=5, column=c, value=h)
    for r, (name, weight, rng) in enumerate(components, start=6):
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=weight)
        ws.cell(row=r, column=3, value=rng)
    header = ['Student name', 'Student No', 'Mark', 'EBN', 'Elmnt failed',
              'Anon code', 'Seat no', *extra_cols,
              *[name for name, _w, _r in components]]
    for c, h in enumerate(header, start=1):
        ws.cell(row=40, column=c, value=h)
    first_comp_col = 8 + len(extra_cols)
    for r, (sid, rec) in enumerate(students.items(), start=41):
        ws.cell(row=r, column=1, value=rec.get('name', 'Student'))
        ws.cell(row=r, column=2, value=sid)
        ws.cell(row=r, column=3, value=rec.get('mark'))
        ws.cell(row=r, column=4, value=rec.get('ebn'))
        for i, (name, _w, _r) in enumerate(components):
            ws.cell(row=r, column=first_comp_col + i,
                    value=rec.get('comps', {}).get(name))


def write_roster(path, code, components, main, supp_overrides=None):
    """Write a per-module roster with 'Main' and 'Supplementary' sheets.

    <components>: [(name, weight, range), ...]
    <main>: {sid: {'mark', 'ebn', 'comps': {name: value}}}
    <supp_overrides>: {sid: record} replacing that student's row on
    the Supplementary sheet, which otherwise starts as a copy of Main
    (as the real rosters do). Supplementary sheets carry extra
    'PH' / 'Supp' columns before the components."""
    wb = Workbook()
    _write_roster_sheet(wb.active, code, components, main)
    wb.active.title = 'Main'
    supp = {sid: dict(rec) for sid, rec in main.items()}
    supp.update(supp_overrides or {})
    _write_roster_sheet(wb.create_sheet('Supplementary'), code, components,
                        supp, extra_cols=('PH', 'Supp'))
    wb.create_sheet('qsis grade roster')
    wb.save(path)
    return path


def write_external(path, modules, rows, sheet='Summary'):
    """Write an external-summary workbook: header in row 1 (module
    codes from column 6), students from row 4. <rows> maps sid to
    {module_code: cell_value}."""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    for c, h in enumerate(['SIS User ID', 'Student', 'Pathway', 'sub-path',
                           None, *modules, 'Average'], start=1):
        ws.cell(row=1, column=c, value=h)
    for r, (sid, marks) in enumerate(rows.items(), start=4):
        ws.cell(row=r, column=1, value=sid)
        ws.cell(row=r, column=2, value='Student')
        for i, code in enumerate(modules):
            ws.cell(row=r, column=6 + i, value=marks.get(code))
    wb.save(path)
    return path
