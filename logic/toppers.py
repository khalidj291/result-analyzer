"""
Computes:
  1. Overall top 3 students by EXAMTOTAL (cleaned)
  2. Top 3 students per subject by subject TOTAL marks
"""
import re as _re


def _clean_examtotal(value):
    """
    Cleans dirty EXAMTOTAL values like '539@1', '628@1' → 539, 628.
    Takes only the leading digits before any non-digit character.
    """
    s = str(value).strip()
    m = _re.match(r'^(\d+)', s)
    return int(m.group(1)) if m else 0


def get_overall_toppers(students, n=3):
    """
    Returns top n students sorted by cleaned EXAMTOTAL descending.
    Each entry: { rollno, name, division, examtotal }
    """
    scored = []
    for s in students:
        total = _clean_examtotal(s.get('examtotal', 0))
        if total > 0:
            scored.append((total, s))

    scored.sort(key=lambda x: x[0], reverse=True)

    result = []
    for total, s in scored[:n]:
        result.append({
            'rollno':    s['rollno'],
            'name':      s['name'],
            'division':  s.get('division', ''),
            'examtotal': total,
        })
    return result


def get_subject_toppers(students, subjects, n=3):
    """
    Returns top n students per subject by subject TOTAL marks.

    subjects: list of dicts [{'subject': name, ...}] (0-indexed → course_index 1-based)

    Returns: list of dicts:
    [
      {
        'course_index': 1,
        'subject_name': 'Engineering Mathematics III',
        'toppers': [
          { 'rank': 1, 'rollno': ..., 'name': ..., 'division': ..., 'marks': ... },
          ...
        ]
      },
      ...
    ]
    """
    num_courses = len(subjects)
    results = []

    for i in range(num_courses):
        course_idx = i + 1
        subject_name = subjects[i]['subject'] if i < len(subjects) else f'Course {course_idx}'

        entries = []
        for s in students:
            course_data = s['courses'].get(course_idx)
            if course_data is None:
                continue
            total = course_data.get('total')
            if total is None:
                continue
            try:
                marks = float(total)
                if marks > 0:
                    entries.append({'student': s, 'marks': marks})
            except (ValueError, TypeError):
                continue

        entries.sort(key=lambda x: x['marks'], reverse=True)
        toppers = []
        for rank, entry in enumerate(entries[:n], start=1):
            s = entry['student']
            toppers.append({
                'rank':     rank,
                'rollno':   s['rollno'],
                'name':     s['name'],
                'division': s.get('division', ''),
                'marks':    entry['marks'],
            })

        results.append({
            'course_index': course_idx,
            'subject_name': subject_name,
            'toppers':      toppers,
        })

    return results