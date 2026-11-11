"""
QSIS-format reading utilities.

The qsis_report.xlsx export uses a fixed column layout. Every helper
here works on a single row (a tuple from openpyxl.iter_rows) or a small
set of raw cell values; nothing here reads a workbook on its own.

The module also owns the mark-extraction grammar -- the rules that
decide whether a Mark / MarkResult / Resit / ResitResult quad yields
a numeric mark, a pass-only (PH) override, an ABS note, or nothing at
all. The grammar is identical for every level, so it makes sense to
keep it next to the column constants.
"""

import re


# ---------------------------------------------------------------------
# Column layout (1-indexed, as used by openpyxl ws.cell(column=N))
# ---------------------------------------------------------------------

COL_LAST        = 1
COL_FIRST       = 2
COL_ID          = 3
COL_GENDER      = 4
COL_TERM        = 5   # per-row academic term (e.g. '2251')
COL_STRT_LEVEL  = 6
COL_SUBJECT     = 7
COL_CATALOG     = 8
COL_MARK        = 11
COL_MARKRESULT  = 12
COL_RESIT       = 13
COL_RESITRESULT = 14
COL_UNIT_TAKEN  = 15
COL_ADMIT_TERM  = 18
COL_ACAD_ORG    = 22
COL_ACAD_PROG   = 23
COL_PLAN_DESCR  = 27
COL_SUBPLAN     = 28

LEVEL_SHEETS      = ('L1', 'L2', 'L3', 'L4')
TOTAL_LEVEL_UNITS = 120   # denominator for the per-level weighted average

# Result codes that indicate the student was absent for the assessment.
# Any MarkResult / ResitResult starting with this prefix is treated as
# an absence note for display purposes.
ABSENT_RESULT_PREFIX = 'ABS'


# ---------------------------------------------------------------------
# Value-classification helpers
# ---------------------------------------------------------------------

def is_empty(value):
    """True when a cell value should be treated as empty (None or a
    string that is whitespace only)."""
    if value is None:
        return True
    if isinstance(value, str) and value.strip() == '':
        return True
    return False


def classify_value(v):
    """Classify a cell value as one of:
        ('empty', None)  -- blank / None
        ('num',   n)     -- a number (int or float)
        ('text',  s)     -- a non-numeric string
    Strings that parse as a number are returned as numbers."""
    if v is None:
        return ('empty', None)
    if isinstance(v, bool):
        return ('text', str(v))
    if isinstance(v, (int, float)):
        i = int(v)
        return ('num', i if i == v else float(v))
    if isinstance(v, str):
        s = v.strip()
        if s == '':
            return ('empty', None)
        try:
            f = float(s)
            i = int(f)
            return ('num', i if i == f else f)
        except ValueError:
            return ('text', s)
    return ('text', str(v))


def coerce_mark(value):
    """Normalise a mark value: a clean int when integer-valued, a float
    otherwise, the trimmed string when non-numeric, or None for empty
    cells. Used by populate_qsis when writing roster-side marks into
    the QSIS workbook."""
    if value is None:
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        i = int(value)
        return i if i == value else float(value)
    if isinstance(value, str):
        s = value.strip()
        if not s:
            return None
        try:
            f = float(s)
            i = int(f)
            return i if i == f else f
        except ValueError:
            return s
    return str(value)


def to_unit_number(v):
    """Coerce a Unit Taken cell to a number, or None if it cannot be."""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return v
    s = str(v).strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def level_num_from_strt_level(v):
    """Convert a 'Strt Level' cell ('01', 1, '1', ...) to a positive
    int, or None if it cannot be parsed."""
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, int):
        return v if v >= 1 else None
    if isinstance(v, float):
        i = int(v)
        return i if i >= 1 else None
    s = str(v).strip()
    if not s:
        return None
    try:
        i = int(s)
        return i if i >= 1 else None
    except ValueError:
        return None


def catalog_to_module_level(catalog):
    """Return the academic level a module belongs to, taken from the
    first digit of its catalog number (e.g. 1011 -> 1, 4023 -> 4)."""
    if catalog is None:
        return None
    s = str(catalog).strip()
    if not s:
        return None
    head = s[0]
    if not head.isdigit():
        return None
    n = int(head)
    return n if n >= 1 else None


def resolve_module_level(catalog, sheet_level, strt_level):
    """Decide which level's average a module should contribute to for
    a student who is currently in the given <sheet_level>.

    Rules:
        catalog 1xxx -> 1
        catalog 2xxx -> 2
        catalog 3xxx -> 3
        catalog 4xxx :
            L4 student + Strt Level 3 -> count toward L3
            L4 student + Strt Level >=4 -> count toward L4
            L3 (or lower) student -> count toward their sheet level
        catalog 5xxx+ : handled the same way as 4xxx.

    Returns 1..4 or None when the catalog can't be parsed."""
    cl = catalog_to_module_level(catalog)
    if cl is None:
        return None
    if cl in (1, 2, 3):
        return cl
    if sheet_level >= 4:
        if strt_level == 3:
            return 3
        return 4
    return sheet_level


# ---------------------------------------------------------------------
# Mark / EBN extraction
# ---------------------------------------------------------------------

def determine_module_mark(mark_raw, markresult, resit_raw, resitresult):
    """Apply the standard mark-extraction rules to a Mark / MarkResult
    / Resit / ResitResult quad. Returns:

        (final_mark, final_ebn)  - the numeric mark and its result code
        None                     - the row contributes nothing (e.g.
                                   pass/fail-only placement modules,
                                   blank rows)

    Behaviour:
      * both Mark and Resit empty -> None
      * PH override (MarkResult == 'PH' OR ResitResult == 'PH') ->
        returns (40, 'PH') regardless of the raw numeric value
      * non-numeric text in Mark/Resit with no numeric companion ->
        None
      * both numeric, both <= 40 -> take the higher value
      * otherwise the Resit takes precedence when present, else Mark"""
    m_type, m_val = classify_value(mark_raw)
    r_type, r_val = classify_value(resit_raw)

    if m_type == 'empty' and r_type == 'empty':
        return None

    if markresult == 'PH' or resitresult == 'PH':
        return (40, 'PH')

    if m_type == 'text' and (r_type == 'text' or r_type == 'empty'):
        return None

    if m_type == 'text' and r_type == 'num':
        return (r_val, str(resitresult))

    if m_type == 'num' and r_type == 'num':
        if m_val <= 40 and r_val <= 40:
            if r_val >= m_val:
                return (r_val, str(resitresult) if resitresult else '')
            return (m_val, str(markresult) if markresult else '')
        return (r_val, str(resitresult) if resitresult else '')

    if r_type == 'num':
        return (r_val, str(resitresult) if resitresult else '')
    if m_type == 'num':
        return (m_val, str(markresult) if markresult else '')

    return None


def classify_module_status(mark_raw, markresult, resit_raw, resitresult):
    """Categorise a module row as 'pass', 'fail' or 'not_attempted'.

      not_attempted : Mark, MarkResult, Resit and ResitResult all empty
      pass          : MarkResult or ResitResult is 'P' or 'PH'
      fail          : anything else"""
    def _norm(v):
        if v is None:
            return ''
        return str(v).strip().upper()

    mr_n = _norm(markresult)
    rr_n = _norm(resitresult)
    m_type, _ = classify_value(mark_raw)
    r_type, _ = classify_value(resit_raw)

    if m_type == 'empty' and r_type == 'empty' and not mr_n and not rr_n:
        return 'not_attempted'
    if mr_n in ('P', 'PH') or rr_n in ('P', 'PH'):
        return 'pass'
    return 'fail'


def extract_display_mark(mark_raw, markresult, resit_raw, resitresult,
                         avg_mark):
    """Return the numeric mark to *display* in the L# modules summary
    cell. Normally this is identical to the averaging mark, but when
    PH is present determine_module_mark caps the avg side at 40 -- we
    recover the actual recorded mark from the matching Mark or Resit
    cell so the cell shows e.g. 'MTH1015 (56PH)' instead of
    'MTH1015 (40PH)'. Falls back to <avg_mark> when no numeric mark
    backs the PH."""
    mr = (str(markresult).strip().upper() if markresult else '')
    rr = (str(resitresult).strip().upper() if resitresult else '')
    if mr != 'PH' and rr != 'PH':
        return avg_mark
    # PH on the Resit side wins when present (more recent in the row).
    if rr == 'PH':
        rt, rv = classify_value(resit_raw)
        if rt == 'num':
            return rv
    if mr == 'PH':
        mt, mv = classify_value(mark_raw)
        if mt == 'num':
            return mv
    return avg_mark


def is_resit_candidate(sid_modules, current_term=None):
    """True iff the student is participating in the resits this
    academic term.

    The check is per-module. A module qualifies as a 'current-term
    resit' if either of these applies:

      * the student has at least one row for that module dated to
        <current_term> whose MarkResult is 'F' or begins with 'ABS'
        -- i.e. they failed / were absent from the main sitting
        this year and are therefore booked into (or have already
        sat) the resit;

      * they had an F/ABS on the module in an earlier year that has
        never been resolved -- no row for that module has 'P' or
        'PH' in MarkResult OR ResitResult. Old unresolved fails
        still need clearing.

    A module whose old F/ABS was cleared by a pass in ANY earlier
    row (via a previous-year resit or a later fresh attempt) is
    NOT counted -- that student's participation in the older
    module is over.

    If <current_term> is None, the term check is skipped and the
    function falls back to the "any unresolved historical fail"
    rule alone.

    Used by the level_summary --resits-only filter to restrict the
    L#_summary sheets to the true resit cohort for this session."""
    from collections import defaultdict

    def _upper(v):
        return str(v or '').strip().upper()

    ct = str(current_term).strip() if current_term is not None else None

    by_module = defaultdict(list)
    for m in sid_modules:
        subj = m.get('subject')
        cat  = m.get('catalog')
        if subj is None or cat is None:
            continue
        key = (str(subj).strip().upper(), str(cat).strip())
        by_module[key].append(m)

    for rows in by_module.values():
        triggered_this_term = False
        triggered_ever      = False
        passed              = False
        for m in rows:
            mr = _upper(m.get('markresult'))
            rr = _upper(m.get('resitresult'))
            term = str(m.get('term') or '').strip()
            is_trigger = mr == 'F' or mr.startswith(ABSENT_RESULT_PREFIX)
            if is_trigger:
                triggered_ever = True
                if ct is not None and term == ct:
                    triggered_this_term = True
            if mr in ('P', 'PH') or rr in ('P', 'PH'):
                passed = True
        # Current-term fail/absence is always a resit case,
        # regardless of whether the resit has already been passed.
        if triggered_this_term:
            return True
        # Old fails still count as resit cases if never resolved.
        if triggered_ever and not passed:
            return True
    return False


def unresolved_fail_modules(sid_modules):
    """Return the list of (SUBJECT, CATALOG) tuples for modules where
    the student has at least one F / ABS* MarkResult and no row for
    the same module has 'P' or 'PH' in either MarkResult or
    ResitResult -- i.e. the module is still not completed.

    This is the per-module projection of the broader
    is_resit_candidate rule and is used by the resit-components
    report to drive the "which components may be resat" output."""
    from collections import defaultdict

    def _upper(v):
        return str(v or '').strip().upper()

    by_module = defaultdict(list)
    for m in sid_modules:
        subj = m.get('subject')
        cat  = m.get('catalog')
        if subj is None or cat is None:
            continue
        key = (str(subj).strip().upper(), str(cat).strip())
        by_module[key].append(m)

    out = []
    for key, rows in by_module.items():
        triggered = False
        passed = False
        for m in rows:
            mr = _upper(m.get('markresult'))
            rr = _upper(m.get('resitresult'))
            if mr == 'F' or mr.startswith(ABSENT_RESULT_PREFIX):
                triggered = True
            if mr in ('P', 'PH') or rr in ('P', 'PH'):
                passed = True
        if triggered and not passed:
            out.append(key)
    out.sort()
    return out


def abs_code_from_row(mod):
    """If a module row has no numeric mark in either the Mark or
    Resit column but carries an 'absent' exam-board note (MarkResult
    or ResitResult starting with ABSENT_RESULT_PREFIX), return the
    relevant result-code string. Otherwise return None.

    Resit side wins when both sides carry ABS notes (more recent
    within the row).

    <mod> is a dict carrying the four raw values under the keys
    'mark_raw', 'markresult', 'resit_raw', 'resitresult'."""
    r_type, _ = classify_value(mod.get('resit_raw'))
    rr = mod.get('resitresult')
    rr_s = str(rr).strip() if rr is not None else ''
    if r_type != 'num' and rr_s.upper().startswith(ABSENT_RESULT_PREFIX):
        return rr_s

    m_type, _ = classify_value(mod.get('mark_raw'))
    mr = mod.get('markresult')
    mr_s = str(mr).strip() if mr is not None else ''
    if m_type != 'num' and mr_s.upper().startswith(ABSENT_RESULT_PREFIX):
        return mr_s

    return None


# ---------------------------------------------------------------------
# Per-row reader
# ---------------------------------------------------------------------

VALID_SID_RE = re.compile(r'^4\d{7}$')


def looks_like_sid(value):
    """True if the value parses as an 8-digit '4xxxxxxx' student ID."""
    if value is None:
        return False
    try:
        sid = int(str(value).strip())
    except (TypeError, ValueError):
        return False
    return bool(VALID_SID_RE.match(str(sid)))


def collect_sheet_data(ws, sheet_level):
    """Walk one L<N> sheet of the qsis_report workbook and return:

        students  - ordered list of student IDs (first-seen order)
        info      - {sid: {'last','first','gender','plan','subplan',
                           'course_length'}}
        modules   - {sid: [dict per module row with keys
                     'subject','catalog','level','strt_level',
                     'unit_taken','mark_raw','markresult','resit_raw',
                     'resitresult']}

    The module 'level' is derived from the catalog number via
    resolve_module_level(); 'strt_level' is the value from the QSIS
    Strt Level column, kept for reference."""
    # Imported here to avoid a circular import (pathways needs us).
    from .pathways import determine_course_length

    students_order = []
    info = {}
    from collections import defaultdict
    modules = defaultdict(list)

    empty_streak = 0
    for row in ws.iter_rows(min_row=3, values_only=True):
        if row is None:
            empty_streak += 1
            if empty_streak > 200:
                break
            continue
        sid_val = row[COL_ID - 1] if len(row) >= COL_ID else None
        if sid_val is None or (isinstance(sid_val, str)
                               and sid_val.strip() == ''):
            empty_streak += 1
            if empty_streak > 200:
                break
            continue
        try:
            sid = int(str(sid_val).strip())
        except (TypeError, ValueError):
            empty_streak += 1
            continue
        if not VALID_SID_RE.match(str(sid)):
            empty_streak += 1
            continue
        empty_streak = 0

        if sid not in info:
            students_order.append(sid)
            info[sid] = {
                'last':    row[COL_LAST - 1]    if len(row) >= COL_LAST    else '',
                'first':   row[COL_FIRST - 1]   if len(row) >= COL_FIRST   else '',
                'gender':  row[COL_GENDER - 1]  if len(row) >= COL_GENDER  else '',
                'plan':    row[COL_PLAN_DESCR - 1]
                           if len(row) >= COL_PLAN_DESCR else '',
                'subplan': row[COL_SUBPLAN - 1]
                           if len(row) >= COL_SUBPLAN else '',
                'course_length': None,
            }
            info[sid]['course_length'] = determine_course_length(info[sid]['plan'])

        subject = row[COL_SUBJECT - 1] if len(row) >= COL_SUBJECT else None
        catalog = row[COL_CATALOG - 1] if len(row) >= COL_CATALOG else None
        strt_level_val = level_num_from_strt_level(
            row[COL_STRT_LEVEL - 1] if len(row) >= COL_STRT_LEVEL else None)
        modules[sid].append({
            'subject':     subject,
            'catalog':     catalog,
            'level':       resolve_module_level(catalog, sheet_level,
                                                strt_level_val),
            'strt_level':  strt_level_val,
            'term':        row[COL_TERM - 1]
                           if len(row) >= COL_TERM else None,
            'unit_taken':  to_unit_number(
                row[COL_UNIT_TAKEN - 1] if len(row) >= COL_UNIT_TAKEN else None),
            'mark_raw':    row[COL_MARK - 1]
                           if len(row) >= COL_MARK else None,
            'markresult':  row[COL_MARKRESULT - 1]
                           if len(row) >= COL_MARKRESULT else None,
            'resit_raw':   row[COL_RESIT - 1]
                           if len(row) >= COL_RESIT else None,
            'resitresult': row[COL_RESITRESULT - 1]
                           if len(row) >= COL_RESITRESULT else None,
        })

    return students_order, info, modules
