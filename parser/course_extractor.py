"""
Detects TOTAL and GRADE column indices from the Excel header rows.

Row 5 (index 5) → COURSE-X labels
Row 6 (index 6) → ESE / ISE / MSE / TOTAL / CIAP / ESEP labels
Row 7 (index 7) → max marks
Row 8 (index 8) → pass marks
Row 4 (index 4) → column names (GRNO, CLASSCODE, ..., A_EXAM1, A_GRADE1, ...)
"""


def extract_courses(ws_rows):
    """
    ws_rows: list of lists (all rows from the worksheet, 0-indexed)
    Returns a list of dicts:
        [
          {
            'course_index': 1,            # 1-based course number
            'prefix':       'A_',         # 'A_' for theory, 'B_' for practicals
            'total_col':    12,           # 0-based column index of TOTAL
            'grade_col':    16,           # 0-based column index of GRADE
            'label':        'COURSE-1',   # from row 5
          },
          ...
        ]
    """
    sub_header_row = ws_rows[6]   # row index 6 → ESE/ISE/MSE/TOTAL labels
    col_name_row   = ws_rows[4]   # row index 4 → A_EXAM1, A_GRADE1, ...

    courses = []

    # Find all TOTAL columns in row 6
    total_cols = []
    for col_idx, cell_val in enumerate(sub_header_row):
        val = str(cell_val).strip().upper() if cell_val is not None else ''
        if val == 'TOTAL':
            total_cols.append(col_idx)

    for total_col in total_cols:
        # Find the next GRADE column after this TOTAL in col_name_row (row 4)
        grade_col = None
        for col_idx in range(total_col + 1, len(col_name_row)):
            header_val = str(col_name_row[col_idx]).strip().upper() if col_name_row[col_idx] is not None else ''
            if 'GRADE' in header_val:
                grade_col = col_idx
                break

        if grade_col is None:
            # fallback: check row 5 / row 6 for GRADE label
            for col_idx in range(total_col + 1, min(total_col + 5, len(sub_header_row))):
                val = str(sub_header_row[col_idx]).strip().upper() if sub_header_row[col_idx] is not None else ''
                if 'GRADE' in val:
                    grade_col = col_idx
                    break

        if grade_col is None:
            # Still not found — skip this TOTAL col
            continue

        # Determine prefix from col_name_row header of the total col
        header_val = str(col_name_row[total_col]).strip() if col_name_row[total_col] is not None else ''
        if header_val.startswith('B_'):
            prefix = 'B_'
        else:
            prefix = 'A_'

        # Course label from row 5
        label_row = ws_rows[5]
        label = str(label_row[total_col]).strip() if label_row[total_col] is not None else ''

        courses.append({
            'total_col': total_col,
            'grade_col': grade_col,
            'prefix':    prefix,
            'label':     label,
        })

    # Sort by total_col and assign 1-based course_index
    courses.sort(key=lambda x: x['total_col'])
    for i, c in enumerate(courses):
        c['course_index'] = i + 1

    return courses
