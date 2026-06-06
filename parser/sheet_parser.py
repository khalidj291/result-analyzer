"""
Reads the autonomous exam Excel sheet and returns a list of student dicts.

Expected structure:
  Rows 0-3 : title / dashes / blank  (skip)
  Row  4   : column names
  Row  5   : COURSE-X labels
  Row  6   : ESE / ISE / MSE / TOTAL / CIAP / ESEP
  Row  7   : max marks
  Row  8   : pass marks
  Row  9+  : student data
"""

import openpyxl
from parser.course_extractor import extract_courses

# Fixed column indices (0-based)
COL_ROLLNO       = 4
COL_DIVISIONCODE = 5
COL_NAME         = 7
COL_EXAMTOTAL    = 8
COL_REMARK       = 9


def _cell_val(row, idx):
    """Safely get a cell value from a row list."""
    try:
        v = row[idx]
        return v if v is not None else ''
    except IndexError:
        return ''


def parse_sheet(file_buffer):
    """
    file_buffer : file-like object (BytesIO or file path)
    Returns     : (students, courses)
        students : list of dicts per student
        courses  : list of course dicts from extract_courses()
    """
    wb = openpyxl.load_workbook(file_buffer, data_only=True)
    ws = wb.active

    # Convert worksheet to list of lists (0-indexed rows, 0-indexed cols)
    all_rows = []
    for row in ws.iter_rows(values_only=True):
        all_rows.append(list(row))

    if len(all_rows) < 10:
        raise ValueError("Excel file has fewer rows than expected.")

    courses = extract_courses(all_rows)

    students = []
    for row in all_rows[9:]:   # data starts at row index 9
        rollno = str(_cell_val(row, COL_ROLLNO)).strip()
        if not rollno or rollno.upper() in ('', 'ROLLNO', 'NONE'):
            continue   # skip blank / header bleed rows

        division = str(_cell_val(row, COL_DIVISIONCODE)).strip()
        name     = str(_cell_val(row, COL_NAME)).strip()
        examtotal_raw = _cell_val(row, COL_EXAMTOTAL)
        remark   = str(_cell_val(row, COL_REMARK)).strip().upper()

        try:
            examtotal = float(examtotal_raw) if examtotal_raw not in ('', None) else 0.0
        except (ValueError, TypeError):
            examtotal = 0.0

        # Extract per-course marks and grades
        course_data = {}
        for c in courses:
            total_raw = _cell_val(row, c['total_col'])
            grade_raw = _cell_val(row, c['grade_col'])

            try:
                total_marks = float(total_raw) if total_raw not in ('', None) else None
            except (ValueError, TypeError):
                total_marks = None

            grade = str(grade_raw).strip() if grade_raw not in ('', None) else None

            course_data[c['course_index']] = {
                'total':  total_marks,
                'grade':  grade,
                'prefix': c['prefix'],
                'label':  c['label'],
            }

        students.append({
            'rollno':    rollno,
            'division':  division,
            'name':      name,
            'examtotal': examtotal,
            'remark':    remark,
            'courses':   course_data,
        })

    return students, courses
