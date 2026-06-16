"""
Programme / pathway / placement detection.

Everything that interprets Plan Descr + Sub-Plan Descr lives here:

  * placement-year detection (`is_placement_pathway`,
    `is_on_placement_now`, `has_passed_placement`)
  * physics-pathway detection (`is_physics_pathway` -- required for the
    L1 progression rule and for the Overview's transfer-pool filter)
  * terminal-BSc detection (`has_msci_equivalent` -- BSc programmes
    with no 4-year equivalent cannot progress to L4)
  * coarse 3-yr / 4-yr split (`determine_course_length`)
  * programme bucketing into the manual-report labels
    (`map_programme` + the `PROGRAMME_PATTERNS` table)
  * per-student subject filtering for the level-summary computation
    (`allowed_subjects_for_student`, `excluded_modules_for_student`,
    `is_allowed_subject`, `is_excluded_module`)
"""

import re

from .qsis import classify_module_status


# ---------------------------------------------------------------------
# Placement-year detection
# ---------------------------------------------------------------------

PLACEMENT_KEYWORD_RE = re.compile(
    r'(?i)(?:\bplac|\bw\s+pl|\bwith\s+pl)'
)

# Modules that signal a student is on the year-in-industry / placement
# track. Maths students take MTH3099; Physics-stream students take
# PHY3099. Either is sufficient to trigger placement handling.
PLACEMENT_MODULE_CODES = frozenset({('MTH', '3099'), ('PHY', '3099')})


def _is_placement_module_row(mod):
    """True iff a module row refers to one of PLACEMENT_MODULE_CODES."""
    subj = mod.get('subject') if isinstance(mod, dict) else None
    cat  = mod.get('catalog') if isinstance(mod, dict) else None
    if subj is None or cat is None:
        return False
    return (str(subj).strip().upper(),
            str(cat).strip()) in PLACEMENT_MODULE_CODES


def is_placement_pathway(plan_descr, subplan_descr):
    """True if Plan Descr or Sub-Plan Descr says the student is on a
    'with placement' pathway -- handles the truncated/abbreviated
    forms (e.g. 'w Pl', 'with Place', 'with Placement')."""
    for v in (plan_descr, subplan_descr):
        if not v:
            continue
        if PLACEMENT_KEYWORD_RE.search(str(v)):
            return True
    return False


def has_passed_placement(sid_modules):
    """Look for any placement-module row (MTH3099 or PHY3099) on a
    student's record. Returns:
        'pass'         -- a placement-module row is graded as a pass
        'fail'         -- a placement-module row exists but is not yet
                          passed
        'not_on_file'  -- no placement-module row found at all"""
    seen = False
    for m in sid_modules:
        if not _is_placement_module_row(m):
            continue
        seen = True
        status = classify_module_status(
            m['mark_raw'], m['markresult'],
            m['resit_raw'], m['resitresult'])
        if status == 'pass':
            return 'pass'
    return 'fail' if seen else 'not_on_file'


def is_on_placement_now(sid_modules):
    """True iff the student is currently doing their placement year
    -- they have at least one placement-module row (MTH3099 or PHY3099)
    with no graded result (empty MarkResult AND empty ResitResult).
    Students who have finished the placement (any placement-module row
    with a grade) are not flagged; students with no placement-module
    row at all are also not flagged."""
    seen_any = False
    seen_ungraded = False
    for m in sid_modules:
        if not _is_placement_module_row(m):
            continue
        seen_any = True
        mr = m.get('markresult')
        rr = m.get('resitresult')
        mr_blank = mr is None or (isinstance(mr, str) and mr.strip() == '')
        rr_blank = rr is None or (isinstance(rr, str) and rr.strip() == '')
        if mr_blank and rr_blank:
            seen_ungraded = True
    return seen_any and seen_ungraded


# ---------------------------------------------------------------------
# Programme / pathway classification
# ---------------------------------------------------------------------

# BSc programmes with no MSci/MMath/MPhys equivalent. L3 students on
# these pathways cannot progress to L4; the 'can progress' column
# reports 'NA' (rather than 'N') for them, and they are also excluded
# from transfer-recommendation lists.
TERMINAL_BSC_RE = re.compile(
    r'(?i)bsc.*(?:with\s*(?:french|spanish)|finance)')

# Matches any plan/sub-plan combination that includes physics in the
# pathway -- Applied Maths & Physics (BSc/MSci, with or without
# placement) and Theoretical Physics (BSc/MSci/MPhys).
PHYSICS_PATHWAY_RE = re.compile(
    r'(?i)(?:and\s+physics|theoretical\s+physics|'
    r'appl(?:ied)?\s*math\w*\s+(?:and|&)\s*phy)')


def has_msci_equivalent(plan, subplan):
    """True iff the student's BSc pathway has a corresponding MSci/
    MMath/MPhys variant. False for the language and finance BSc
    programmes."""
    text = f"{plan or ''} {subplan or ''}"
    return not TERMINAL_BSC_RE.search(text)


def is_physics_pathway(plan, subplan):
    """True if Plan/Sub-Plan signals a physics-stream pathway -- L1
    progression then requires PHY1004 on top of the CATS rule."""
    text = f"{plan or ''} {subplan or ''}"
    return bool(PHYSICS_PATHWAY_RE.search(text))


def determine_course_length(plan_descr):
    """BSc -> 3, MSci/MMath/MPhys -> 4, else None."""
    if not plan_descr:
        return None
    if 'BSc' in plan_descr:
        return 3
    if 'MSci' in plan_descr or 'MMath' in plan_descr or 'MPhys' in plan_descr:
        return 4
    return None


# ---------------------------------------------------------------------
# Programme bucketing for the Level Overview report tables
# ---------------------------------------------------------------------

# (label, regex against 'plan + " " + subplan'). The first regex that
# matches wins, so order matters: more-specific patterns first.
PROGRAMME_PATTERNS = [
    ('B.Sc. Applied Mathematics',
        r'(?i)bsc.*applied\s*mathematics.*and\s+physics'),
    ('B.Sc. Theoretical Physics',
        r'(?i)bsc.*theoretical\s+physics'),
    ('B.Sc. M + CS',
        r'(?i)bsc.*mathematics.*(?:computer\s+science|compsci)'),
    ('B.Sc. MSOR',
        r'(?i)bsc.*mathematics.*statistics\s*&\s*op\s*research'),
    ('B.Sc. Maths + Language',
        r'(?i)bsc.*mathematics.*(?:french|spanish)'),
    ('B.Sc. Maths w Finance',
        r'(?i)bsc.*(?:mathemat\w*\s+with\s+finance|maths\s+w\s+finance)'),
    ('B.Sc. Maths',
        r'(?i)bsc.*mathematics'),
    ('M.Sci. Applied Mathematics',
        r'(?i)(?:msci|mphys).*(?:applied\s*math\w*|appl\s*math)'
        r'.*(?:and\s+phy|&\s*phy)'),
    ('M.Phys. Theoretical Physics',
        r'(?i)(?:mphys|msci).*theoretical\s+physics'),
    ('M.Sci. M + CS',
        r'(?i)msci.*(?:mathematics|maths).*(?:computer\s+science|compsci)'),
    ('M.Math. MSOR',
        r'(?i)(?:mmath|msci).*(?:mathematics|math)'
        r'.*(?:statistics\s*&\s*op\s*research|st\s*&\s*op\s*r)'),
    ('M.Math. Maths',
        r'(?i)(?:mmath|msci).*mathematics'),
]
OTHER_PROGRAMME = 'Other / Unclassified'

# Coarse splits used by the L2/L3 transfer-recommendation tables.
BSC_PROGRAMMES = {
    'B.Sc. Applied Mathematics', 'B.Sc. Theoretical Physics',
    'B.Sc. M + CS', 'B.Sc. MSOR', 'B.Sc. Maths + Language',
    'B.Sc. Maths w Finance', 'B.Sc. Maths',
}
# Only those BSc programmes that have a corresponding 4-year masters
# pathway. Maths + Language and Maths w Finance students cannot
# upgrade (no MSci variant exists) and are excluded from the
# transfer lists entirely.
TRANSFERABLE_BSC_PROGRAMMES = {
    'B.Sc. Applied Mathematics', 'B.Sc. Theoretical Physics',
    'B.Sc. M + CS', 'B.Sc. MSOR', 'B.Sc. Maths',
}
FOUR_YEAR_PROGRAMMES = {
    'M.Sci. Applied Mathematics', 'M.Phys. Theoretical Physics',
    'M.Sci. M + CS', 'M.Math. MSOR', 'M.Math. Maths',
}


def map_programme(plan, subplan):
    """Bucket a (Plan Descr, Sub-Plan Descr) pair into one of the
    PROGRAMME_PATTERNS labels, or OTHER_PROGRAMME for anything we
    can't classify."""
    text = f"{plan or ''} {subplan or ''}".strip()
    for label, pat in PROGRAMME_PATTERNS:
        if re.search(pat, text):
            return label
    return OTHER_PROGRAMME


# ---------------------------------------------------------------------
# Subject filtering for the per-student level-summary computation
# ---------------------------------------------------------------------

# Subjects that count toward every maths/physics pathway student's
# level average and CATS totals, regardless of their specific degree
# path.
UNIVERSAL_SUBJECTS = {'SOR', 'MTH', 'PMA', 'AMA', 'PHY'}

# Pathway-specific subjects: these only count if the student's Plan
# Descr or Sub-Plan Descr matches the corresponding pathway. The regex
# is matched (case-insensitive) against the concatenation of Plan +
# Sub-Plan.
PATHWAY_SUBJECT_PATTERNS = {
    'FIN': re.compile(r'(?i)finance'),
    'FRH': re.compile(r'(?i)french'),
    'SPA': re.compile(r'(?i)spanish'),
    'CSC': re.compile(r'(?i)(?:computer\s+science|compsci)'),
}

# Per-pathway *overrides* that remove subjects (or specific modules)
# from a student's totals even when those subjects would otherwise be
# allowed. Each entry is (label, pathway_regex, subjects_to_remove,
# modules_to_exclude) where modules_to_exclude is a set of
# (SUBJECT, CATALOG) string pairs.
PATHWAY_OVERRIDES = [
    ('mathcs',
        re.compile(r'(?i)(?:computer\s+science|compsci)'),
        {'SOR', 'PHY'},
        set()),
    ('amphys',
        re.compile(r'(?i)appl(?:ied)?\s*math\w*\s+(?:&|and)\s+phy'),
        {'SOR'},
        {('MTH', '1015'), ('MTH', '1025')}),
    ('thphys',
        re.compile(r'(?i)theoretical\s+phys'),
        {'SOR'},
        {('MTH', '1015'), ('MTH', '1025')}),
    ('frh',
        re.compile(r'(?i)french'),
        {'PHY', 'SOR', 'CSC'},
        set()),
    ('spa',
        re.compile(r'(?i)spanish'),
        {'PHY', 'SOR', 'CSC'},
        set()),
]


def _plan_text(plan_descr, subplan_descr):
    return ' '.join(str(v) for v in (plan_descr, subplan_descr) if v)


def allowed_subjects_for_student(plan_descr, subplan_descr):
    """Return the set of Subject prefixes that count toward this
    student's level averages and CATS totals."""
    allowed = set(UNIVERSAL_SUBJECTS)
    plan_text = _plan_text(plan_descr, subplan_descr)
    for subj, pat in PATHWAY_SUBJECT_PATTERNS.items():
        if pat.search(plan_text):
            allowed.add(subj)
    for _label, pat, remove_subjs, _exclude_mods in PATHWAY_OVERRIDES:
        if pat.search(plan_text):
            allowed -= remove_subjs
    return allowed


def excluded_modules_for_student(plan_descr, subplan_descr):
    """Return the set of (SUBJECT, CATALOG) tuples that should be
    filtered out for this student even when their Subject is otherwise
    allowed -- the module-level override (e.g. MTH1015/MTH1025 for
    Applied Math & Physics and Theoretical Physics students)."""
    excluded = set()
    plan_text = _plan_text(plan_descr, subplan_descr)
    for _label, pat, _remove_subjs, exclude_mods in PATHWAY_OVERRIDES:
        if pat.search(plan_text):
            excluded |= exclude_mods
    return excluded


def is_allowed_subject(subject, allowed_set):
    """True iff a module's Subject prefix is in <allowed_set>."""
    if subject is None:
        return False
    return str(subject).strip().upper() in allowed_set


def is_excluded_module(subject, catalog, excluded_modules):
    """True iff (SUBJECT, CATALOG) is in the per-student excluded-
    modules set. Subject and catalog are normalised the same way as
    is_allowed_subject."""
    if not excluded_modules:
        return False
    if subject is None or catalog is None:
        return False
    s = str(subject).strip().upper()
    c = str(catalog).strip()
    return (s, c) in excluded_modules
