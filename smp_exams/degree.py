"""
Degree-classification and progression logic.

  * compute_final_mark / truncate_to_1dp  -- the weighted average
    formulas for L3 (0.1/0.3/0.6) and L4 (0.05/0.15/0.3/0.5) and the
    truncation rule used to convert a final mark into the displayed
    degree mark.
  * classify_degree_mark / borderline_higher_boundary /
    compute_predominance -- the standard QUB classification table,
    plus the predominance rule that promotes a borderline mark to the
    next-higher band when at least half of the weighted credits are
    in the higher class.
  * can_graduate_at / can_progress_at -- the CATS-threshold rules
    that drive the L3/L4 'can graduate' and 'can progress' columns.
"""

import math


# ---------------------------------------------------------------------
# Weighted-mark calculation
# ---------------------------------------------------------------------

# Weighting of each level in the "final mark" sum, keyed by the level
# at which the final mark is being computed.
FINAL_MARK_WEIGHTS = {
    3: {1: 0.10, 2: 0.30, 3: 0.60},
    4: {1: 0.05, 2: 0.15, 3: 0.30, 4: 0.50},
}


def compute_final_mark(level_avgs, level_idx):
    """Weighted final mark at the end of <level_idx>. Any required
    level whose average is None is treated as 0, which means the L4
    final mark stays computable for students still in progress (their
    L4 marks may not yet be entered)."""
    if level_idx not in FINAL_MARK_WEIGHTS:
        return None
    weights = FINAL_MARK_WEIGHTS[level_idx]
    total = 0.0
    for L, w in weights.items():
        v = level_avgs.get(L)
        if v is None:
            v = 0.0
        total += w * v
    return total


def truncate_to_1dp(x):
    """Truncate (NOT round) a positive mark to one decimal place:
        69.49 -> 69.4
        69.95 -> 69.9
        70.0  -> 70.0
    Returns None when <x> is None."""
    if x is None:
        return None
    return math.floor(x * 10.0) / 10.0


# ---------------------------------------------------------------------
# Classification table + predominance rule
# ---------------------------------------------------------------------

# Ordered from highest class down. Each entry is (inclusive_lower,
# label). The lowest band is 'NA' rather than 'Fail' so that the
# downstream display can distinguish "did not achieve a class" from
# the various reasons (failed, absent, can't graduate -- the last is
# handled separately in write_summary_sheet).
CLASSIFICATIONS = [
    (70, 'First'),
    (60, '2:1'),
    (50, '2:2'),
    (40, 'Third'),
    (0,  'NA'),
]

# The boundaries that separate one class from the next-higher class.
# A degree mark within BORDERLINE_BAND below one of these is borderline.
HIGHER_BOUNDARIES = (70, 60, 50, 40)
BORDERLINE_BAND = 1.0
PREDOMINANCE_THRESHOLD = 0.5   # >= half of weighted credits in higher band


def classify_degree_mark(degree_mark):
    """Return 'First' / '2:1' / '2:2' / 'Third' / 'NA' for a
    (truncated) degree mark, or None if the mark is None."""
    if degree_mark is None:
        return None
    for lo, label in CLASSIFICATIONS:
        if degree_mark >= lo:
            return label
    return 'NA'


def borderline_higher_boundary(degree_mark):
    """If <degree_mark> sits in the borderline window [b - 1.0, b)
    for some classification boundary b, return that boundary.
    Otherwise return None.

    A mark of exactly 69.0 is borderline (in the window for 70);
    a mark of exactly 70.0 is not borderline (already a First)."""
    if degree_mark is None:
        return None
    for b in HIGHER_BOUNDARIES:
        if (b - BORDERLINE_BAND) <= degree_mark < b:
            return b
    return None


def compute_predominance(level_modules, level_idx, boundary):
    """Evaluate the predominance rule for a borderline degree mark.

    At least PREDOMINANCE_THRESHOLD (50%) of weighted credits
    contributing to the degree classification must be at marks >=
    <boundary> for the higher class to be awarded.

    Weighted credits are computed as sum over modules of
    (module_CATS * level_weight) using the L3 or L4 final-mark level
    weights. All modules that contributed to the level averages count
    toward the denominator; modules with mark >= boundary count toward
    the numerator.

    Returns 'YES' / 'NO', or None when no weighted credits exist
    (cannot evaluate)."""
    weights = FINAL_MARK_WEIGHTS.get(level_idx)
    if not weights:
        return None
    weighted_total = 0.0
    weighted_at_or_above = 0.0
    for L, w in weights.items():
        for code, _disp, unit, _ebn, mark in level_modules.get(L, []):
            if unit is None or mark is None:
                continue
            contrib = unit * w
            weighted_total += contrib
            if mark >= boundary:
                weighted_at_or_above += contrib
    if weighted_total <= 0:
        return None
    return 'YES' if weighted_at_or_above / weighted_total \
                   >= PREDOMINANCE_THRESHOLD else 'NO'


# ---------------------------------------------------------------------
# Graduation + progression rules
# ---------------------------------------------------------------------

# CATS thresholds for graduation (programmes total 120 per level ->
# 360/480). EARLY_BSC_THRESHOLD is the same number as the 3-yr
# graduation threshold but applies to 4-yr students who opt to exit
# with a BSc after L3.
GRAD_THRESHOLD_3YR  = 320   # out of 360
GRAD_THRESHOLD_4YR  = 440   # out of 480
EARLY_BSC_THRESHOLD = 320

# Progression thresholds.
MIN_CURRENT_LEVEL_CATS = 100  # must pass at least 100/120 at current level
MAX_FAILED_CATS_TOTAL  = 40   # must have failed <= 40 CATS overall
MIN_FINAL_MARK_L3_TO_L4 = 55  # strict > 55 rule for L3 -> L4


def can_graduate_at(level_idx, course_length, level_cats,
                    is_placement=False, placement_status=None):
    """Return 'Y' / 'N' for the 'can graduate' flag.

    L3:  3-yr student  -> Y iff total passed L1+L2+L3 >= 320
         4-yr student  -> Y iff total passed L1+L2+L3 >= 320 (early
                          BSc exit)
         else          -> N
    L4:  4-yr student  -> Y iff total passed L1..L4 >= 440
         else          -> N

    Additional rule: students on a 'with placement' pathway must
    have passed the placement module. If they haven't, can graduate
    is 'N' regardless of CATS."""
    if is_placement and placement_status != 'pass':
        return 'N'

    if level_idx == 3:
        total = sum(level_cats[L] for L in (1, 2, 3))
        if course_length in (3, 4) and total >= EARLY_BSC_THRESHOLD:
            return 'Y'
        return 'N'
    if level_idx == 4:
        total = sum(level_cats[L] for L in (1, 2, 3, 4))
        if course_length == 4 and total >= GRAD_THRESHOLD_4YR:
            return 'Y'
        return 'N'
    return 'N'


def can_progress_at(level_idx, level_cats, failed_total, final_mark):
    """Return 'Y' / 'N' for progression from <level_idx> to
    <level_idx>+1.

    Rules:
      * passed CATS at current level >= 100
      * failed CATS overall          <= 40
      * (L3 -> L4 only) final_mark   >  55  (strict, before rounding)"""
    if level_idx not in (1, 2, 3):
        return 'N'
    if level_cats[level_idx] < MIN_CURRENT_LEVEL_CATS:
        return 'N'
    if failed_total > MAX_FAILED_CATS_TOTAL:
        return 'N'
    if level_idx == 3:
        if final_mark is None or final_mark <= MIN_FINAL_MARK_L3_TO_L4:
            return 'N'
    return 'Y'


def overflowing_levels(level_units_total, level_idx):
    """Return the sorted list of levels (1..level_idx) whose post-
    filter total Unit Taken exceeds 120. Empty list means no overflow."""
    return [L for L in range(1, level_idx + 1)
            if level_units_total[L] > 120]
