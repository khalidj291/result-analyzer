"""
Grade → bucket mapping for the autonomous grading system.

Buckets:
  'E-P'  → C, P grades
  'D'    → B grade
  'C-O'  → B+, A, A+, O grades
  'F'    → Failed — grade is 'F', ends with 'F' (e.g. '07F'), or is '--'
  None   → Truly not applicable (blank cell, None, subject not taken)
"""

import re

GRADE_BUCKETS = {
    'O':  'C-O',
    'A+': 'C-O',
    'A':  'C-O',
    'B+': 'C-O',
    'B':  'D',
    'C':  'E-P',
    'P':  'E-P',
}

# '--' means failed, not skipped
FAILED_VALUES = {'--', 'F'}
# Truly blank/absent — subject not taken at all
SKIP_VALUES   = {'', 'NONE', 'N/A', 'NA', '-'}


def normalize_grade(raw_grade):
    if raw_grade is None:
        return ''
    g = str(raw_grade).strip()
    g = re.sub(r'^\((.+)\)$', r'\1', g).strip()
    return g


def get_bucket(raw_grade):
    """
    Returns: 'C-O' | 'D' | 'E-P' | 'F' | None

    None means the cell is genuinely blank — subject not applicable.
    'F' means the student appeared and failed.
    '--' is treated as 'F' (failed, not absent).
    """
    grade = normalize_grade(raw_grade).upper()

    if not grade or grade in SKIP_VALUES:
        return None   # blank cell — subject not taken

    if grade == '--':
        return 'F'    # failed

    if grade == 'F' or grade.endswith('F'):
        return 'F'    # failed

    bucket = GRADE_BUCKETS.get(grade)
    if bucket:
        return bucket

    import warnings
    warnings.warn(f"Unknown grade value encountered: '{grade}' — skipping.")
    return None