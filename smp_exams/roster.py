"""
Per-module roster-file readers.

Rosters are the per-module grade-recording spreadsheets produced by
the School (e.g. 'MTH1011_GradeRoster_Jun26.xlsx'). They have a
fixed layout:

    A1              : module code
    Row 4           : 'Assessment components' marker
    Row 5           : component header row ('Name', 'Weight', 'Range')
    Row 6..N        : one component per row; Name in col A, Weight
                      in col B, Range in col C. The block ends at
                      the first row with no Name/Range.
    Row 40          : data header row -- fixed columns
                      A 'Student name' | B 'Student No' |
                      C 'Mark' | D 'EBN' | E 'Elmnt failed' |
                      F 'Anon code' | G 'Seat no' | then the
                      component columns labelled with their Name.
                      Supplementary sheets insert extra 'PH' / 'Supp'
                      columns between 'Seat no' and the components,
                      so the component columns are discovered by
                      header match rather than by position.
    Row 41+         : one row per student. Student No in col B is
                      the SIS User ID.
"""

from openpyxl import load_workbook


ROSTER_HEADER_ROW      = 40
ROSTER_FIRST_DATA_ROW  = 41
ROSTER_COL_STUDENT_NO  = 2
ROSTER_COMPONENTS_FIRST_ROW = 6

# Pass threshold applied to each component mark: a component is
# considered passed when its mark is at least this fraction of its
# Range. Any lower numeric mark is a 'failed' component; any non-
# numeric mark (ABS, AbsM, etc.) is treated as 'absent'.
COMPONENT_PASS_FRACTION = 0.4


def read_roster_components(path, sheet_name='Main'):
    """Read one sheet of a roster file.

    Returns a dict:

        {
          'module_code': str (from A1),
          'sheet':       str (the sheet actually read),
          'components':  list of {'name', 'weight', 'range'} dicts
                         in the order they appear in the roster,
          'students':    {sid: {component_name: mark_or_text}},
        }

    or None when the roster cannot be read (missing sheet, missing
    module code in A1, etc.)."""
    try:
        # Not read_only: we need random cell access (ws.cell(r, c))
        # and read-only mode makes that O(n) per lookup. Rosters are
        # small enough (~325 rows) that a regular open is faster.
        wb = load_workbook(path, data_only=True)
    except Exception as e:
        print(f"  Error opening {path}: {e}")
        return None
    if sheet_name not in wb.sheetnames:
        wb.close()
        return None
    ws = wb[sheet_name]

    module_code = ws['A1'].value
    if module_code is None:
        wb.close()
        return None
    module_code = str(module_code).strip().upper().replace(' ', '')

    # Read component definitions (rows 6..N; stop at blank Name).
    components = []
    r = ROSTER_COMPONENTS_FIRST_ROW
    while True:
        name  = ws.cell(row=r, column=1).value
        range_val = ws.cell(row=r, column=3).value
        if name is None or (isinstance(name, str) and name.strip() == ''):
            break
        # Guard against hitting a later section header like
        # 'Core module data' etc.
        name_low = str(name).strip().lower()
        if name_low in ('core module data', 'input results here'):
            break
        if range_val is None:
            break
        weight = ws.cell(row=r, column=2).value
        components.append({
            'name':   str(name).strip(),
            'weight': weight,
            'range':  range_val,
        })
        r += 1
        if r > 38:
            break   # don't walk into the data header area

    # Find each component's data column by matching the header row.
    header_row = [ws.cell(row=ROSTER_HEADER_ROW, column=c).value
                  for c in range(1, ws.max_column + 1)]
    name_to_col = {}
    for ci, h in enumerate(header_row, start=1):
        if not isinstance(h, str):
            continue
        h_norm = h.strip()
        for comp in components:
            if h_norm == comp['name']:
                name_to_col[comp['name']] = ci

    # Read per-student component marks.
    students = {}
    for row_r in range(ROSTER_FIRST_DATA_ROW, ws.max_row + 1):
        sno = ws.cell(row=row_r, column=ROSTER_COL_STUDENT_NO).value
        if sno is None:
            continue
        try:
            sid = int(str(sno).strip())
        except (TypeError, ValueError):
            continue
        marks = {}
        for comp_name, ci in name_to_col.items():
            marks[comp_name] = ws.cell(row=row_r, column=ci).value
        students[sid] = marks

    wb.close()
    return {
        'module_code': module_code,
        'sheet':       sheet_name,
        'components':  components,
        'students':    students,
    }


def classify_component(mark, range_val, pass_fraction=COMPONENT_PASS_FRACTION):
    """Classify one component's result for a student.

    Returns (status, display) where:
      status  is one of 'passed', 'failed', 'absent', 'empty'.
      display is the value to render in the report -- a number (int
              or float) for numeric marks, the original string for
              non-numeric marks, or None for empty cells.

    A component is 'passed' iff the mark is numeric AND >= the
    pass_fraction of its Range (default 40%). Any lower numeric mark
    is 'failed'. Non-numeric strings ('ABS', 'AbsM', 'NA', etc.) are
    'absent'. Empty cells are 'empty'. Both failed and absent
    components may be re-taken; passed components may not."""
    if mark is None:
        return 'empty', None
    if isinstance(mark, bool):
        return 'absent', str(mark)
    if isinstance(mark, (int, float)):
        display = int(mark) if mark == int(mark) else float(mark)
        if range_val in (None, 0):
            return 'empty', display
        try:
            if mark >= pass_fraction * float(range_val):
                return 'passed', display
            return 'failed', display
        except (TypeError, ValueError):
            return 'failed', display
    # Anything else is a string -- treat text entries as absent.
    s = str(mark).strip()
    if s == '':
        return 'empty', None
    # Numeric-string like '45' — coerce if possible.
    try:
        f = float(s)
        i = int(f)
        display = i if i == f else f
        if range_val in (None, 0):
            return 'empty', display
        if f >= pass_fraction * float(range_val):
            return 'passed', display
        return 'failed', display
    except ValueError:
        pass
    return 'absent', s


def can_retake(status):
    """Only passed components may NOT be retaken (per the regs)."""
    return status != 'passed'


def is_medical_absence(mark):
    """Return True if a component mark represents a medical absence
    (ABSMe, AbsM, etc.) rather than a plain / equipment absence.

    By School convention, 'ABS' followed by an 'M' or 'm' anywhere in
    the remainder of the string indicates a medical absence. Plain
    'ABS', 'ABSe' (equipment) and similar do not.

    Medical absences are treated as a non-attempt: the subsequent sit
    is NOT capped. Any other failure or non-medical absence caps a
    subsequent retake per the regulations."""
    if mark is None:
        return False
    if not isinstance(mark, str):
        return False
    s = mark.strip().upper()
    if not s.startswith('ABS'):
        return False
    return 'M' in s[3:]


def is_absence(mark):
    """Return True if a component mark is some flavour of absence
    (any string beginning with 'ABS'). Includes both medical and
    non-medical absences."""
    if not isinstance(mark, str):
        return False
    return mark.strip().upper().startswith('ABS')


def retake_capped(main_mark, main_status):
    """Decide whether a retake of this component would be capped
    based on the student's main-sitting attempt.

    Per regs, a retake is CAPPED (at the pass mark) when the student
    has already had a non-medical attempt -- i.e. a numeric fail or a
    non-medical absence. A medical absence (ABSm) is treated as 'did
    not attempt', so the retake is uncapped.

    Returns one of 'yes', 'no', 'n/a':
      'n/a' - no retake applies (the component was passed).
      'no'  - retake uncapped (main was ABSm, or there is no main
              attempt recorded at all).
      'yes' - retake capped (main was a failed numeric mark or a
              non-medical absence)."""
    if main_status == 'passed':
        return 'n/a'
    if main_status == 'failed':
        return 'yes'
    if main_status == 'absent':
        return 'no' if is_medical_absence(main_mark) else 'yes'
    # 'empty' - no main attempt recorded.
    return 'no'
