"""
Splits students into divisions using PRN lists uploaded per division.
Falls back to DIVISIONCODE from the sheet if no PRN lists provided.
"""


def split_by_prn_lists(students, divisions_prn):
    """
    students      : list of student dicts
    divisions_prn : list of dicts from session:
                    [{'division_name': 'A', 'prns': ['220400107001', ...]}, ...]

    Returns: dict { 'A': [students...], 'B': [students...], ... }
    """
    if not divisions_prn:
        return split_by_division_code(students)

    # Build rollno → division map
    rollno_to_div = {}
    for div_info in divisions_prn:
        div_name = div_info['division_name'].strip().upper()
        for prn in div_info['prns']:
            rollno_to_div[str(prn).strip()] = div_name

    result = {}
    unassigned = []

    for student in students:
        rollno = student['rollno']
        div = rollno_to_div.get(rollno)
        if div:
            result.setdefault(div, []).append(student)
        else:
            unassigned.append(student)

    # Fallback: unassigned students → try DIVISIONCODE
    for student in unassigned:
        div = str(student.get('division', '')).strip().upper() or 'UNKNOWN'
        result.setdefault(div, []).append(student)

    return result


def split_by_division_code(students):
    """
    Fallback: split purely by DIVISIONCODE from the sheet.
    Returns: dict { 'A': [...], 'B': [...], ... }
    """
    result = {}
    for student in students:
        div = str(student.get('division', '')).strip().upper() or 'UNKNOWN'
        result.setdefault(div, []).append(student)
    return result


def get_overall(students):
    """Returns the full student list (all divisions combined)."""
    return students
