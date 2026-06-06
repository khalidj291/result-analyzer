"""
Merges reexam students into the main student list by ROLLNO.

Rules:
- Match by ROLLNO
- For each course where reexam student has a grade:
    - Strip parentheses: '(B+)' → 'B+'
    - Replace the main student's grade/total for that course
- If ROLLNO not in main list → add as new student
- Update REMARK from reexam if student now passes
"""

import re
from parser.sheet_parser import parse_sheet


def _strip_parens(grade_str):
    """'(B+)' → 'B+',  'B+' → 'B+',  None → None"""
    if grade_str is None:
        return None
    cleaned = str(grade_str).strip()
    cleaned = re.sub(r'^\((.+)\)$', r'\1', cleaned)
    return cleaned.strip()


def merge_reexam(main_students, reexam_file_buffer):
    """
    main_students      : list of student dicts from parse_sheet()
    reexam_file_buffer : file-like object for the reexam Excel

    Returns updated student list (in-place merge).
    """
    reexam_students, _ = parse_sheet(reexam_file_buffer)

    # Build lookup dict for main students
    main_lookup = {s['rollno']: s for s in main_students}

    for re_student in reexam_students:
        rollno = re_student['rollno']

        if rollno in main_lookup:
            main_s = main_lookup[rollno]

            # Merge course data: update grades that exist in reexam
            for course_idx, re_course in re_student['courses'].items():
                re_grade = _strip_parens(re_course.get('grade'))
                re_total = re_course.get('total')

                # Only update if reexam has a real grade (not None / '--')
                if re_grade and re_grade not in ('--', 'NONE', ''):
                    if course_idx in main_s['courses']:
                        main_s['courses'][course_idx]['grade'] = re_grade
                        if re_total is not None:
                            main_s['courses'][course_idx]['total'] = re_total
                    else:
                        main_s['courses'][course_idx] = re_course
                        main_s['courses'][course_idx]['grade'] = re_grade

            # Update remark and examtotal from reexam if provided
            if re_student['remark']:
                main_s['remark'] = re_student['remark']
            if re_student['examtotal'] and re_student['examtotal'] > 0:
                main_s['examtotal'] = re_student['examtotal']

        else:
            # Student only in reexam — strip parens on all grades and add
            for course_idx, course in re_student['courses'].items():
                course['grade'] = _strip_parens(course.get('grade'))
            main_students.append(re_student)
            main_lookup[rollno] = re_student

    return main_students
