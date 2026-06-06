"""
Computes per-subject result analysis for a given list of students (one division or overall).

Returns a list of subject result dicts:
[
  {
    'course_index': 1,
    'subject_name': 'Engineering Mathematics III',
    'teacher_name': 'Prof. XYZ',
    'e_p':          12,
    'd':            8,
    'c_o':          45,
    'total_pass':   65,
    'failed':       10,
    'appeared':     75,
    'pass_percent': 86.67,
  },
  ...
]
And a summary dict for the division:
{
  'appeared':     75,
  'passed':       65,
  'failed':       10,
  'pass_percent': 86.67,
  'kt_summary': {
    'all_clear': 55,
    'kt_1':      6,
    'kt_2':      2,
    'kt_3':      1,
    'kt_4':      1,
    'kt_5plus':  0,
  }
}
"""

from logic.grade_map import get_bucket


def is_pass(remark):
    """Student passes overall if REMARK is 'P', 'P*', or 'P@'."""
    return str(remark).strip().upper() in ('P', 'P*', 'P@')


def _count_subject_failures(student, num_courses):
    """
    Count how many subjects this student ultimately failed.
    A subject is failed if grade bucket == 'F' (includes '--').
    Blank/None grades (subject not applicable) are excluded.
    """
    failed_count = 0
    for course_idx_1based, course_data in student['courses'].items():
        idx = course_idx_1based - 1
        if idx < 0 or idx >= num_courses:
            continue
        grade  = course_data.get('grade')
        bucket = get_bucket(grade)
        if bucket == 'F':
            failed_count += 1
    return failed_count


def _build_kt_summary(students, num_courses):
    """
    For each student count their subject-level failures after reexam merge,
    then bucket into KT groups.

    Returns dict:
      all_clear, kt_1, kt_2, kt_3, kt_4, kt_5plus
    """
    kt = {
        'all_clear': 0,
        'kt_1':      0,
        'kt_2':      0,
        'kt_3':      0,
        'kt_4':      0,
        'kt_5plus':  0,
    }

    for student in students:
        failures = _count_subject_failures(student, num_courses)
        if failures == 0:
            kt['all_clear'] += 1
        elif failures == 1:
            kt['kt_1'] += 1
        elif failures == 2:
            kt['kt_2'] += 1
        elif failures == 3:
            kt['kt_3'] += 1
        elif failures == 4:
            kt['kt_4'] += 1
        else:
            kt['kt_5plus'] += 1

    return kt


def analyze_division(students, subjects, teachers):
    """
    students : list of student dicts for this division
    subjects : list of dicts [{'subject': name, 'is_elective': bool}, ...]
               index 0 → course_index 1
    teachers : list of teacher name strings, same order as subjects

    Returns (subject_results, summary)
    """
    num_courses = len(subjects)

    # ── Per-subject accumulators ──────────────────────────────────────────────
    subject_results = []
    for i in range(num_courses):
        subject_results.append({
            'course_index': i + 1,
            'subject_name': subjects[i]['subject'] if i < len(subjects) else f'Course {i+1}',
            'teacher_name': teachers[i] if i < len(teachers) else '',
            'e_p':      0,
            'd':        0,
            'c_o':      0,
            'total_pass': 0,
            'failed':   0,
            'appeared': 0,
        })

    # ── Division-level pass/fail (based on REMARK) ────────────────────────────
    total_appeared = len(students)
    total_passed   = sum(1 for s in students if is_pass(s['remark']))
    total_failed   = total_appeared - total_passed

    # ── Per-subject bucketing ─────────────────────────────────────────────────
    for student in students:
        for course_idx_1based, course_data in student['courses'].items():
            idx = course_idx_1based - 1
            if idx < 0 or idx >= num_courses:
                continue

            grade  = course_data.get('grade')
            bucket = get_bucket(grade)

            if bucket is None:
                continue   # subject not applicable for this student

            subject_results[idx]['appeared'] += 1

            if bucket == 'F':
                subject_results[idx]['failed'] += 1
            else:
                subject_results[idx]['total_pass'] += 1
                if bucket == 'E-P':
                    subject_results[idx]['e_p'] += 1
                elif bucket == 'D':
                    subject_results[idx]['d'] += 1
                elif bucket == 'C-O':
                    subject_results[idx]['c_o'] += 1

    # ── Pass percent per subject ──────────────────────────────────────────────
    for sr in subject_results:
        if sr['appeared'] > 0:
            sr['pass_percent'] = round(
                (sr['total_pass'] / sr['appeared']) * 100, 2
            )
        else:
            sr['pass_percent'] = 0.0

    # ── KT summary ────────────────────────────────────────────────────────────
    kt_summary = _build_kt_summary(students, num_courses)

    # ── Division summary ──────────────────────────────────────────────────────
    summary = {
        'appeared':     total_appeared,
        'passed':       total_passed,
        'failed':       total_failed,
        'pass_percent': round((total_passed / total_appeared) * 100, 2)
                        if total_appeared > 0 else 0.0,
        'kt_summary':   kt_summary,
    }

    return subject_results, summary