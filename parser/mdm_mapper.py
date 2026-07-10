"""
parser/mdm_mapper.py

Parses the MDM (Multidisciplinary Minor) student-to-minor mapping Excel.

Expected format (one sheet per minor group, e.g. 'SDC', 'CM'):
    Rows 1-7ish: title/header info (school name, dept, minor name, AY, class) - skipped
    Header row: 'Sr No' | 'Roll Number' | 'Student Name' | 'Year' | 'Course Code' | 'Course Name'
    Data rows follow

Generic by design: doesn't hardcode sheet names, column positions, or number
of minor tracks. Locates the header row dynamically by searching for
'Roll Number' in any row (within the first 15 rows of each sheet).

Semester resolution:
    From Sem 5 onwards, no new mapping file is uploaded — the student's
    minor track (stored in the DB from Sem 4) is looked up and the subject
    name for the current semester is resolved via MDM_TRACK_SUBJECTS.
    parse_mdm_mapping() accepts an optional `semester` param for this.
"""

import openpyxl
from io import BytesIO


# ---------------------------------------------------------------------------
# Semester-to-subject mapping per minor track
# ---------------------------------------------------------------------------
# Key  : course_code from the mapping file (e.g. 'MDMC4021')
# Value: dict of {semester (int) -> subject_name (str)}
#
# Add new tracks here as they are introduced.

MDM_TRACK_SUBJECTS = {
    # Data Science minor
    'MDMC4021': {
        4: 'Statistical Foundation for Data Science',
        5: 'Data Analytics',
        6: 'Decision Making',
        7: 'Big Data',
    },
    # Management minor
    'MDMC4061': {
        4: 'Cost Management',
        5: 'Supply Chain Management',
        6: 'HR & Organisation',
        7: 'Marketing Management',
    },
    # Machine Learning minor
    'MDMC4011': {
        4: 'Artificial Intelligence',
        5: 'Machine Learning',
        6: 'Natural Language Processing',
        7: 'Deep Learning',
    },
    # Embedded Systems minor
    'MDMC4031': {
        4: 'Microprocessor & Microcontroller',
        5: 'Real-Time Operating Systems',
        6: 'Sensor Technology',
        7: 'Industrial IoT',
    },
    # Cyber Security minor
    'MDMC4041': {
        4: 'Computer Networks',
        5: 'Cryptography',
        6: 'Cloud Computing',
        7: 'Digital Forensics',
    },
    # System Programming minor
    'MDMC4051': {
        4: 'Advanced Data Structures',
        5: 'Advanced Algorithms',
        6: 'System Programming',
        7: 'Distributed Systems',
    },
}


def get_subject_for_semester(course_code, semester):
    """
    Given a course_code (e.g. 'MDMC4021') and semester number (4-7),
    return the correct subject name for that semester.

    Falls back to the course_code itself if the track isn't in
    MDM_TRACK_SUBJECTS (safe default for unknown/future tracks).
    """
    track = MDM_TRACK_SUBJECTS.get(str(course_code).strip().upper())
    if track is None:
        return course_code
    return track.get(int(semester), course_code)


def parse_mdm_mapping(filepath_or_bytes, semester=None):
    """
    Parse the MDM mapping workbook.

    Parameters
    ----------
    filepath_or_bytes : str or bytes
        File path string, or raw bytes from an uploaded file.
    semester : int or None
        If provided and > 4, subject names in the returned mapping are
        resolved to that semester's subject via MDM_TRACK_SUBJECTS.
        If None or 4, the course_name from the file is used as-is.

    Returns
    -------
    mapping : dict
        { rollno (str, upper/stripped) -> {
            'course_code': str,
            'course_name': str,   # semester-resolved if semester param given
            'sheet': str          # originating sheet name, for debugging
          }
        }
        If duplicate rollnos are found across sheets, the key
        '__duplicates__' holds a list of those rollnos.

    groups : list of (course_code, course_name) tuples
        Unique groups in first-seen order across sheets.
        Used to decide row order in the output Excel (e.g. SDC before CM).
    """
    if isinstance(filepath_or_bytes, (bytes, bytearray)):
        wb = openpyxl.load_workbook(BytesIO(filepath_or_bytes), data_only=True)
    else:
        wb = openpyxl.load_workbook(filepath_or_bytes, data_only=True)

    mapping = {}
    groups = []
    seen_groups = set()
    duplicates = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]

        # Locate header row dynamically (search first 15 rows)
        header_row_idx = None
        header = None
        for row_idx, row in enumerate(
            ws.iter_rows(min_row=1, max_row=15, values_only=True), start=1
        ):
            if row and any(
                isinstance(cell, str) and cell.strip() == "Roll Number"
                for cell in row
            ):
                header_row_idx = row_idx
                header = row
                break

        if header_row_idx is None:
            # Sheet doesn't look like a mapping sheet — skip
            continue

        # Map column names to indices
        col_idx = {}
        for idx, name in enumerate(header):
            if isinstance(name, str):
                col_idx[name.strip()] = idx

        roll_i  = col_idx.get("Roll Number")
        code_i  = col_idx.get("Course Code")
        cname_i = col_idx.get("Course Name")

        if roll_i is None:
            continue

        for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
            roll_val = row[roll_i] if roll_i < len(row) else None
            if roll_val is None or str(roll_val).strip() == "":
                continue

            rollno = str(roll_val).strip().upper()

            code = row[code_i] if code_i is not None and code_i < len(row) else None
            cname = row[cname_i] if cname_i is not None and cname_i < len(row) else None

            if code is not None:
                code = str(code).strip().upper()
            if cname is not None:
                cname = str(cname).strip()

            # Resolve subject name for the requested semester
            if semester is not None and int(semester) > 4 and code:
                cname = get_subject_for_semester(code, semester)

            if rollno in mapping:
                duplicates.append(rollno)

            mapping[rollno] = {
                "course_code": code,
                "course_name": cname,
                "sheet":       sheet_name,
            }

            group_key = (code, cname)
            if group_key not in seen_groups:
                seen_groups.add(group_key)
                groups.append(group_key)

    if duplicates:
        mapping["__duplicates__"] = duplicates

    return mapping, groups


def get_student_mdm_group(rollno, mapping):
    """
    Look up a student's MDM group given their roll number.

    Returns (course_code, course_name) or (None, None) if not found.
    """
    entry = mapping.get(str(rollno).strip().upper())
    if entry is None:
        return (None, None)
    return (entry["course_code"], entry["course_name"])


# ---------------------------------------------------------------------------
# CLI usage: python parser/mdm_mapper.py path/to/MDM_file.xlsx
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    import sys

    path = sys.argv[1] if len(sys.argv) > 1 else "MDM-SFDS_CM_Student_List.xlsx"
    sem  = int(sys.argv[2]) if len(sys.argv) > 2 else None

    mapping, groups = parse_mdm_mapping(path, semester=sem)
    dup = mapping.pop("__duplicates__", [])

    print(f"Total students mapped: {len(mapping)}")
    print(f"Groups found: {groups}")
    if dup:
        print(f"WARNING - duplicate rollnos across sheets: {dup}")

    print("\nSample entries:")
    for i, (rollno, info) in enumerate(mapping.items()):
        print(f"  {rollno}: {info}")
        if i >= 3:
            break