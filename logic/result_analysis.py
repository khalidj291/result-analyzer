"""
Computes per-subject result analysis for a given list of students (one division or overall).

Returns a list of subject result dicts and a summary dict.
KT is counted for THEORY subjects only (not practicals or electives).

ABSENT handling:
    A student with REMARK == 'ABS' (case-insensitive) did not attempt the
    exam at all — all their grades are '--' as a side effect of not sitting
    the exam, NOT because they failed. Such students are:
      - Excluded from every subject's 'appeared'/'failed'/pass-bucket counts
      - Excluded from the division's total_appeared/passed/failed
      - Excluded from KT counting entirely
      - Counted separately in each subject's 'absent' field and in the
        division summary's 'absent' field

MDM (Multidisciplinary Minor) support:
    From Sem 4 onwards, one theory course slot (mdm_course_index, 1-based)
    represents different actual subjects depending on the student's chosen
    minor track. The mapping of rollno -> (course_code, course_name) comes
    from parser/mdm_mapper.parse_mdm_mapping().

    When mdm_course_index + mdm_mapping are provided, that single course
    slot is expanded into one subject_results row per minor group that
    appears among `students` (plus an "(Unmapped)" row if any student's
    rollno isn't found in the mapping file). Each group's E-P/D/C-O/Pass/
    Fail/Appeared counts are computed independently.

    KT counting is unaffected: it counts theory-subject failures per
    student directly from student['courses'][idx]['grade'], independent
    of how that course is split for display purposes.
"""

from logic.grade_map import get_bucket

try:
    from parser.mdm_mapper import get_student_mdm_group
except ImportError:  # pragma: no cover - allows standalone testing
    def get_student_mdm_group(rollno, mapping):
        entry = mapping.get(str(rollno).strip().upper())
        if entry is None:
            return (None, None)
        return (entry['course_code'], entry['course_name'])


def is_pass(remark):
    """Student passes overall if REMARK is 'P', 'P*', or 'P@'."""
    return str(remark).strip().upper() in ('P', 'P*', 'P@')


def is_absent(remark):
    """
    Student was absent throughout the exam (didn't attempt any subject) if
    REMARK is 'ABS' (case-insensitive). These students are excluded from
    appeared/failed/KT counts and shown separately in the Absent column.
    """
    return str(remark).strip().upper() == 'ABS'


def _get_student_rollno(student):
    """
    Defensive lookup for a student's roll number, trying the common
    key names used across the codebase.
    """
    for key in ('rollno', 'ROLLNO', 'roll_no', 'prn', 'PRN'):
        if key in student and student[key] is not None:
            return student[key]
    return None


def _count_theory_failures(student, num_theory):
    """
    Count how many THEORY subjects this student ultimately failed.
    Only counts subjects with index < num_theory (0-based).
    """
    failed_count = 0
    for course_idx_1based, course_data in student['courses'].items():
        idx = course_idx_1based - 1
        if idx < 0 or idx >= num_theory:
            continue
        grade  = course_data.get('grade')
        bucket = get_bucket(grade)
        if bucket == 'F':
            failed_count += 1
    return failed_count


def _build_kt_summary(students, num_theory):
    """
    For each NON-ABSENT student, count their THEORY subject failures after
    reexam merge, then bucket into KT groups.

    Returns dict: all_clear, kt_1, kt_2, kt_3, kt_4, kt_5, kt_6plus
    """
    kt = {
        'all_clear': 0,
        'kt_1':      0,
        'kt_2':      0,
        'kt_3':      0,
        'kt_4':      0,
        'kt_5':      0,
        'kt_6plus':  0,
    }

    for student in students:
        if is_absent(student.get('remark', '')):
            continue  # absent students excluded from KT entirely

        failures = _count_theory_failures(student, num_theory)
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
        elif failures == 5:
            kt['kt_5'] += 1
        else:
            kt['kt_6plus'] += 1

    return kt


def _new_subject_accumulator(course_index, subject_name, teacher_name):
    return {
        'course_index': course_index,
        'subject_name': subject_name,
        'teacher_name': teacher_name,
        'e_p':        0,
        'd':          0,
        'c_o':        0,
        'total_pass': 0,
        'failed':     0,
        'appeared':   0,
        'absent':     0,
    }


def _build_mdm_slots(students, course_index, fallback_subject_name,
                     teacher_name, mdm_mapping, mdm_groups):
    """
    Determine which MDM group slots are needed for this set of students,
    and build their accumulators.

    Returns:
        slots_by_code: dict mapping
            course_code (or None for unmapped) -> accumulator dict
        student_group_cache: dict mapping rollno -> course_code (or None),
            so the bucketing loop doesn't need to re-look-up the mapping
    """
    present_codes = set()
    student_group_cache = {}

    for student in students:
        rollno = _get_student_rollno(student)
        code, _name = get_student_mdm_group(rollno, mdm_mapping)
        student_group_cache[rollno] = code
        present_codes.add(code)

    slots_by_code = {}

    # Preserve the order groups appear in the mapping file (e.g. SDC then CM)
    ordered_groups = mdm_groups or []
    for code, name in ordered_groups:
        if code in present_codes:
            slots_by_code[code] = _new_subject_accumulator(
                course_index, name, teacher_name
            )

    # Any group present in the students but not in mdm_groups (edge case -
    # e.g. mdm_groups wasn't passed) still gets a slot using its mapped name
    for student in students:
        rollno = _get_student_rollno(student)
        code = student_group_cache.get(rollno)
        if code is not None and code not in slots_by_code:
            _name = get_student_mdm_group(rollno, mdm_mapping)[1]
            slots_by_code[code] = _new_subject_accumulator(
                course_index, _name or fallback_subject_name, teacher_name
            )

    # Unmapped students (rollno not found in the mapping file at all)
    if None in present_codes:
        slots_by_code[None] = _new_subject_accumulator(
            course_index, f"{fallback_subject_name} (Unmapped)", teacher_name
        )

    return slots_by_code, student_group_cache


def analyze_division(students, subjects, teachers, num_theory=None,
                      mdm_course_index=None, mdm_mapping=None, mdm_groups=None):
    """
    students   : list of student dicts for this division
    subjects   : list of dicts [{'subject': name, 'is_elective': bool}, ...]
    teachers   : list of teacher name strings, same order as subjects
    num_theory : number of theory subjects (KT counted for these only)
                 if None, defaults to all non-elective subjects (fallback)

    mdm_course_index : 1-based course number that represents the MDM slot
                        (e.g. 5 for "COURSE-5"). If None, MDM splitting is
                        disabled and this course is treated normally.
    mdm_mapping      : dict from parser.mdm_mapper.parse_mdm_mapping(),
                        {rollno -> {'course_code', 'course_name', 'sheet'}}
    mdm_groups       : ordered list of (course_code, course_name) tuples
                        from parse_mdm_mapping(), used to order the output
                        rows consistently (e.g. SDC group before CM group)

    Returns (subject_results, summary)

    subject_results entries now include an 'absent' field (count of
    students with REMARK == 'ABS' for that subject's group).
    summary now includes an 'absent' field (division-level absent count).
    """
    num_courses = len(subjects)

    # Derive num_theory if not passed
    if num_theory is None:
        num_theory = sum(1 for s in subjects if not s.get('is_elective', False))

    mdm_active = bool(mdm_course_index and mdm_mapping)

    # ── Split students into absent vs non-absent ──────────────────────────
    # Absent students are excluded from all appeared/failed/pass counts and
    # from KT, but are tallied separately in the Absent column.
    absent_students    = [s for s in students if is_absent(s.get('remark', ''))]
    active_students    = [s for s in students if not is_absent(s.get('remark', ''))]
    total_absent_count = len(absent_students)

    # ── Per-subject accumulators ──────────────────────────────────────────────
    subject_results = []
    slot_lookup = {}
    mdm_student_group_cache = {}

    for i in range(num_courses):
        course_num = i + 1
        subject_name = subjects[i]['subject'] if i < len(subjects) else f'Course {course_num}'
        teacher_name = teachers[i] if i < len(teachers) else ''

        if mdm_active and course_num == mdm_course_index:
            # Build MDM slots using only active (non-absent) students —
            # absent students don't get a subject row contribution at all,
            # but we still want their absent count reflected. We handle
            # that by computing absent counts per-group separately below.
            slots_by_code, mdm_student_group_cache = _build_mdm_slots(
                active_students, course_num, subject_name, teacher_name,
                mdm_mapping, mdm_groups
            )
            slot_lookup[course_num] = slots_by_code
            ordered_codes = [c for c in slots_by_code if c is not None]
            if None in slots_by_code:
                ordered_codes.append(None)
            for code in ordered_codes:
                subject_results.append(slots_by_code[code])
        else:
            acc = _new_subject_accumulator(course_num, subject_name, teacher_name)
            slot_lookup[course_num] = acc
            subject_results.append(acc)

    # ── Division-level pass/fail/absent (based on REMARK) ──────────────────
    total_appeared = len(active_students)
    total_passed   = sum(1 for s in active_students if is_pass(s['remark']))
    total_failed   = total_appeared - total_passed

    # ── Per-subject bucketing (active students only) ───────────────────────
    for student in active_students:
        for course_idx_1based, course_data in student['courses'].items():
            idx = course_idx_1based - 1
            if idx < 0 or idx >= num_courses:
                continue

            grade  = course_data.get('grade')
            bucket = get_bucket(grade)

            if bucket is None:
                continue

            if mdm_active and course_idx_1based == mdm_course_index:
                rollno = _get_student_rollno(student)
                code = mdm_student_group_cache.get(rollno)
                acc = slot_lookup[course_idx_1based].get(code)
                if acc is None:
                    continue
            else:
                acc = slot_lookup[course_idx_1based]

            acc['appeared'] += 1

            if bucket == 'F':
                acc['failed'] += 1
            else:
                acc['total_pass'] += 1
                if bucket == 'E-P':
                    acc['e_p'] += 1
                elif bucket == 'D':
                    acc['d'] += 1
                elif bucket == 'C-O':
                    acc['c_o'] += 1

    # ── Distribute absent count across subject rows ────────────────────────
    # Each regular subject row gets the full division absent count (since
    # an absent student is absent for every subject). For MDM rows, the
    # absent student isn't assigned to any track (they have no grade to
    # determine their track from in this run) — so we attribute their
    # absence to ALL MDM groups' absent tally for visibility, OR — more
    # correctly — look them up in mdm_mapping directly since the mapping
    # itself doesn't depend on grades.
    for sr in subject_results:
        course_idx = sr['course_index']
        if mdm_active and course_idx == mdm_course_index:
            continue  # handled in the loop below
        sr['absent'] = total_absent_count

    if mdm_active:
        # For MDM rows, attribute each absent student to their actual
        # track (looked up from mdm_mapping, independent of grade data)
        mdm_slots = slot_lookup.get(mdm_course_index, {})
        for student in absent_students:
            rollno = _get_student_rollno(student)
            code, _name = get_student_mdm_group(rollno, mdm_mapping)
            acc = mdm_slots.get(code)
            if acc is not None:
                acc['absent'] += 1
            elif None in mdm_slots:
                # Unmapped absent student — count under unmapped slot if present
                mdm_slots[None]['absent'] += 1

    # ── Pass percent per subject (based on appeared, excluding absent) ─────
    for sr in subject_results:
        if sr['appeared'] > 0:
            sr['pass_percent'] = round(
                (sr['total_pass'] / sr['appeared']) * 100, 2
            )
        else:
            sr['pass_percent'] = 0.0

    # ── KT summary (theory subjects only, active students only) ────────────
    kt_summary = _build_kt_summary(students, num_theory)  # internally skips absent

    # ── Division summary ──────────────────────────────────────────────────────
    summary = {
        'appeared':     total_appeared,
        'passed':       total_passed,
        'failed':       total_failed,
        'absent':       total_absent_count,
        'pass_percent': round((total_passed / total_appeared) * 100, 2)
                        if total_appeared > 0 else 0.0,
        'kt_summary':   kt_summary,
    }

    return subject_results, summary