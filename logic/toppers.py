"""
Computes:
  1. Overall top 6 students by EXAMTOTAL (cleaned)
  2. Top 6 students per subject by subject TOTAL marks

MDM support:
  When mdm_course_index and mdm_mapping are provided, the MDM slot is
  split into one topper section per minor track (e.g. SFDS and CM
  get separate top-6 lists since they're different subjects).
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


def get_overall_toppers(students, n=6):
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


def get_subject_toppers(students, subjects, n=6,
                         mdm_course_index=None, mdm_mapping=None, mdm_groups=None):
    """
    Returns top n students per subject by subject TOTAL marks.

    subjects: list of dicts [{'subject': name, ...}] (0-indexed → course_index 1-based)

    mdm_course_index : 1-based slot number that is MDM (e.g. 5)
    mdm_mapping      : dict from parse_mdm_mapping() {rollno -> {course_code, course_name}}
    mdm_groups       : ordered list of (course_code, course_name) from parse_mdm_mapping()

    Returns: list of dicts:
    [
      {
        'course_index': 1,
        'subject_name': 'AM-4',
        'toppers': [
          { 'rank': 1, 'rollno': ..., 'name': ..., 'division': ..., 'marks': ... },
          ...
        ]
      },
      ...
    ]
    For MDM, one entry per track instead of one combined entry.
    """
    num_courses = len(subjects)
    mdm_active  = bool(mdm_course_index and mdm_mapping)
    results     = []

    for i in range(num_courses):
        course_idx   = i + 1
        subject_name = subjects[i]['subject'] if i < len(subjects) else f'Course {course_idx}'

        # ── MDM slot: split into one section per track ────────────────────
        if mdm_active and course_idx == mdm_course_index:
            # Build per-track entry lists
            track_entries = {}  # course_code -> list of {student, marks}

            # Pre-populate in mdm_groups order so output is consistent
            ordered_codes = [code for code, _ in (mdm_groups or [])]
            track_names   = {code: name for code, name in (mdm_groups or [])}

            for s in students:
                course_data = s['courses'].get(course_idx)
                if course_data is None:
                    continue
                total = course_data.get('total')
                if total is None:
                    continue
                try:
                    marks = float(total)
                    if marks <= 0:
                        continue
                except (ValueError, TypeError):
                    continue

                rollno = str(s.get('rollno', '')).strip().upper()
                entry  = mdm_mapping.get(rollno)
                if entry is None:
                    code = '__unmapped__'
                    name = f'{subject_name} (Unmapped)'
                else:
                    code = entry['course_code']
                    name = entry['course_name']

                track_names.setdefault(code, name)
                track_entries.setdefault(code, []).append({'student': s, 'marks': marks})

                if code not in ordered_codes:
                    ordered_codes.append(code)

            # Build one topper section per track
            for code in ordered_codes:
                entries = track_entries.get(code, [])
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
                    'subject_name': track_names.get(code, code),
                    'toppers':      toppers,
                })
            continue  # skip the normal single-subject logic below

        # ── Normal subject ────────────────────────────────────────────────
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