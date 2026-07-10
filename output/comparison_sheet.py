"""
Builds the Comparison sheet matching teacher's exact format (C&D SEM III sheet).

Layout:
  Row 1: "Result Analysis - SEM III"
  Row 4: "DEPARTMENT OF COMPUTER ENGINEERING"
  Row 5: "RESULT ANALYSIS"
  Row 6: "SECOND YEAR (SEM III) DEC - {year}"
  Row 9: Subject header | current batch header (NO. OF STUDENTS=X) | prev batch header | Change header
  Row 10: column sub-headers (40%-49% | 50%-59% | ABOVE 60% | TOTAL) x3
  Rows 11+: data rows — ALL current-year subjects shown; unmatched ones show N/A
            for previous year columns and change columns
  Blank rows
  Row 22: KT section headers (both years side by side)
  Row 23: KT column headers
  Row 24: KT data row (both years)
  Blank
  Row 26: % RESULT lines both years
  Blank rows
  Row 30: Signature row
"""

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

THIN   = Side(style='thin')
MEDIUM = Side(style='medium')


def _border(top=None, bottom=None, left=None, right=None):
    return Border(top=top, bottom=bottom, left=left, right=right)


def _style(cell, bold=False, fg="000000", bg=None,
           h='center', v='center', wrap=True, size=10, italic=False):
    cell.font      = Font(bold=bold, italic=italic, color=fg, size=size, name="Calibri")
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if bg:
        cell.fill = PatternFill("solid", fgColor=bg)


# ---------------------------------------------------------------------------
# Subject aliases — maps name variants to a canonical key for matching.
#
# Transition year (non-autonomous → autonomous):
#   e.g. EM-3 (old) matches AM-3 (new), DLCA matches DLCOA, EM4 matches AM-4
#
# MDM track aliases — each semester's subject maps to the same track key
# so year-on-year comparison works across the Sem 4→5→6→7 progression.
# ---------------------------------------------------------------------------
SUBJECT_ALIASES = {
    # ── Transition year (non-autonomous → autonomous) ──────────────────────
    'em-3':   'am-3',
    'em iii': 'am-3',
    'em-iii': 'am-3',
    'em3':    'am-3',
    'em 3':   'am-3',
    'dlca':   'dlcoa',
    'dlca ':  'dlcoa',

    'em-4':   'am-4',
    'em iv':  'am-4',
    'em-iv':  'am-4',
    'em4':    'am-4',
    'em 4':   'am-4',

    # ── MDM: Data Science track (Sem 4 → 5 → 6 → 7) ──────────────────────
    'statistical foundation for data science': 'mdm_datasci',
    'data analytics':                          'mdm_datasci',
    'decision making':                         'mdm_datasci',
    'big data':                                'mdm_datasci',

    # ── MDM: Management track ──────────────────────────────────────────────
    'cost management':          'mdm_mgmt',
    'supply chain management':  'mdm_mgmt',
    'hr & organisation':        'mdm_mgmt',
    'marketing management':     'mdm_mgmt',

    # ── MDM: Machine Learning track ───────────────────────────────────────
    'artificial intelligence':      'mdm_ml',
    'machine learning':             'mdm_ml',
    'natural language processing':  'mdm_ml',
    'deep learning':                'mdm_ml',

    # ── MDM: Embedded Systems track ───────────────────────────────────────
    'microprocessor & microcontroller': 'mdm_embedded',
    'real-time operating systems':      'mdm_embedded',
    'sensor technology':                'mdm_embedded',
    'industrial iot':                   'mdm_embedded',

    # ── MDM: Cyber Security track ─────────────────────────────────────────
    'computer networks':  'mdm_cyber',
    'cryptography':       'mdm_cyber',
    'cloud computing':    'mdm_cyber',
    'digital forensics':  'mdm_cyber',

    # ── MDM: System Programming track ────────────────────────────────────
    'advanced data structures':  'mdm_sysprog',
    'advanced algorithms':       'mdm_sysprog',
    'system programming':        'mdm_sysprog',
    'distributed systems':       'mdm_sysprog',
}


def _normalize(name):
    n = str(name).strip().lower()
    return SUBJECT_ALIASES.get(n, n)


def _to_pct(count, appeared):
    if appeared and appeared > 0:
        return round((count / appeared) * 100, 2)
    return 0.0


def _short_year(year_str):
    try:
        parts = year_str.split('-')
        return f"{parts[0][-2:]} - {parts[1]}"
    except:
        return year_str


def _get_prev_year(year_str):
    try:
        parts = year_str.split('-')
        start = int(parts[0]) - 1
        end   = int(parts[1]) - 1
        return f"{start}-{str(end).zfill(2)}"
    except:
        return "Previous Year"


def build_comparison_sheet(ws, semester, year, branch,
                            current_results, prev_autonomous, prev_non_autonomous,
                            overall_summary=None, prev_overall_summary=None):

    ws.title = "Comparison"

    prev_year       = _get_prev_year(year)
    year_short      = _short_year(year)
    prev_year_short = _short_year(prev_year)

    # Pick previous data source
    if prev_autonomous:
        prev_records = prev_autonomous
    elif prev_non_autonomous:
        prev_records = prev_non_autonomous
    else:
        prev_records = []

    prev_lookup = {_normalize(r.subject): r for r in prev_records}

    # ── Build a row for EVERY current-year subject ─────────────────────────
    # Matched subjects get real previous-year data; unmatched ones get N/A.
    rows_to_render = []
    for sr in current_results:
        prev_rec = prev_lookup.get(_normalize(sr['subject_name']))
        rows_to_render.append((sr, prev_rec))  # prev_rec is None if unmatched

    # Batch sizes
    curr_appeared = overall_summary['appeared'] if overall_summary else 204
    prev_appeared = prev_overall_summary.appeared if prev_overall_summary else 136

    # Column widths
    col_widths = {
        1: 18,   # A — subject name (current)
        2: 10,   # B — 40-49%
        3: 10,   # C — 50-59%
        4: 12,   # D — above 60%
        5: 10,   # E — total
        6: 18,   # F — subject name (previous)
        7: 10,   # G — 40-49%
        8: 10,   # H — 50-59%
        9: 12,   # I — above 60%
        10: 10,  # J — total
        11: 10,  # K — change A
        12: 10,  # L — change B
        13: 10,  # M — change C
        14: 10,  # N — change T
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    row = 1

    # ── Row 1: Title ──────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:N{row}")
    c = ws.cell(row=row, column=1, value=f"Result Analysis -  SEM {_roman(semester)}")
    _style(c, bold=True, size=13, h='center')
    ws.row_dimensions[row].height = 30
    row += 1

    # ── Rows 2-3: blank ───────────────────────────────────────────────────────
    row += 2

    # ── Row 4: Department ─────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:N{row}")
    c = ws.cell(row=row, column=1, value="DEPARTMENT OF COMPUTER ENGINEERING")
    _style(c, bold=True, size=12, h='center')
    row += 1

    # ── Row 5: Result Analysis ────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:N{row}")
    c = ws.cell(row=row, column=1, value="RESULT ANALYSIS")
    _style(c, bold=True, size=11, h='center')
    row += 1

    # ── Row 6: Batch label ────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:N{row}")
    c = ws.cell(row=row, column=1,
                value=f"SECOND YEAR (SEM {_roman(semester)}) DEC - {year}")
    _style(c, bold=True, size=11, h='center')
    row += 1

    # ── Rows 7-8: blank ───────────────────────────────────────────────────────
    row += 2

    # ── Row 9: Batch headers ──────────────────────────────────────────────────
    ws.row_dimensions[row].height = 30
    ws.merge_cells(f"B{row}:E{row}")
    c = ws.cell(row=row, column=2,
                value=f"{year_short}  BATCH PERCENTAGE OF STUDENTS SCORING IN THE RANGE OF (NO. OF STUDENTS = {curr_appeared})")
    _style(c, bold=True, size=9, h='center', wrap=True)
    c.border = _border(THIN, THIN, THIN, THIN)

    ws.merge_cells(f"G{row}:J{row}")
    c = ws.cell(row=row, column=7,
                value=f"{prev_year_short}  BATCH PERCENTAGE OF STUDENTS SCORING IN THE RANGE OF (NO. OF STUDENTS = {prev_appeared})")
    _style(c, bold=True, size=9, h='center', wrap=True)
    c.border = _border(THIN, THIN, THIN, THIN)

    ws.merge_cells(f"K{row}:N{row}")
    c = ws.cell(row=row, column=11, value="PERCENTAGE CHANGE (+/-)")
    _style(c, bold=True, size=9, h='center')
    c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # ── Row 10: Column sub-headers ────────────────────────────────────────────
    sub_headers = [
        ("A", 1, "NAME OF SUBJECT"),
        ("B", 2, "40%-49%"), ("C", 3, "50% - 59%"), ("D", 4, "ABOVE 60%"), ("E", 5, "TOTAL"),
        ("F", 6, "NAME OF SUBJECT"),
        ("G", 7, "40%- 49%"), ("H", 8, "50% - 59%"), ("I", 9, "ABOVE 60%"), ("J", 10, "TOTAL"),
        ("K", 11, "A"), ("L", 12, "B"), ("M", 13, "C"), ("N", 14, "T"),
    ]
    ws.row_dimensions[row].height = 25
    for _, col, hdr in sub_headers:
        c = ws.cell(row=row, column=col, value=hdr)
        _style(c, bold=True, size=9, h='center', wrap=True)
        c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # ── Data rows — ALL current subjects, N/A for unmatched previous year ──
    for sr, prev_rec in rows_to_render:
        # Current percentages (always available)
        curr_app  = sr['appeared'] if sr['appeared'] > 0 else 1
        curr_ep   = _to_pct(sr['e_p'], curr_app)
        curr_d    = _to_pct(sr['d'],   curr_app)
        curr_co   = _to_pct(sr['c_o'], curr_app)
        curr_tot  = round(curr_ep + curr_d + curr_co, 2)

        if prev_rec is not None:
            # Matched — compute real previous-year percentages and change
            prev_app  = prev_rec.appeared if prev_rec.appeared and prev_rec.appeared > 0 else 1
            prev_ep   = _to_pct(prev_rec.e_p, prev_app)
            prev_d    = _to_pct(prev_rec.d,   prev_app)
            prev_co   = _to_pct(prev_rec.c_o, prev_app)
            prev_tot  = round(prev_ep + prev_d + prev_co, 2)

            def fmt_chg(v):
                return f"+{v:.2f}" if v > 0 else f"{v:.2f}"

            row_vals = [
                sr['subject_name'],
                curr_ep, curr_d, curr_co, curr_tot,
                prev_rec.subject,
                prev_ep, prev_d, prev_co, prev_tot,
                fmt_chg(curr_ep  - prev_ep),
                fmt_chg(curr_d   - prev_d),
                fmt_chg(curr_co  - prev_co),
                fmt_chg(curr_tot - prev_tot),
            ]
        else:
            # Unmatched — no previous year equivalent, show N/A
            row_vals = [
                sr['subject_name'],
                curr_ep, curr_d, curr_co, curr_tot,
                'N/A', 'N/A', 'N/A', 'N/A', 'N/A',
                'N/A', 'N/A', 'N/A', 'N/A',
            ]

        ws.row_dimensions[row].height = 16
        for col_idx, val in enumerate(row_vals, start=1):
            c = ws.cell(row=row, column=col_idx, value=val)
            _style(c, h='left' if col_idx in (1, 6) else 'center', size=9)
            c.border = _border(THIN, THIN, THIN, THIN)
        row += 1

    # Note if there were no current subjects at all (edge case)
    if not rows_to_render:
        ws.merge_cells(f"A{row}:N{row}")
        c = ws.cell(row=row, column=1, value="No subjects found.")
        _style(c, italic=True, fg="595959", h='left', size=9)
        row += 1

    # ── Blank rows before KT section ─────────────────────────────────────────
    gap = 22 - row + 1
    row += max(gap, 3)

    # ── KT section ────────────────────────────────────────────────────────────
    kt_curr = overall_summary.get('kt_summary', {}) if overall_summary else {}
    curr_passed = overall_summary['passed'] if overall_summary else 0
    curr_failed = overall_summary['failed'] if overall_summary else 0

    # KT headers — current year | previous year side by side
    ws.merge_cells(f"A{row}:I{row}")
    c = ws.cell(row=row, column=1,
                value=f"{year_short}  BATCH NUMBER OF STUDENTS")
    _style(c, bold=True, size=10)
    c.border = _border(THIN, THIN, THIN, THIN)

    ws.merge_cells(f"J{row}:R{row}")
    c = ws.cell(row=row, column=10,
                value=f"{prev_year_short}  BATCH NUMBER OF STUDENTS")
    _style(c, bold=True, size=10)
    c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # KT column headers
    kt_col_headers = [
        "APPEARED", "FAILED", "ALL CLEAR", "1 KT", "2 KT", "3 KT", "4 KT", "5 KT ", "6KT",
        "APPEARED", "Failed", "All Clear", "1 KT", "2 KT", "3 KT", "4 KT", "5 KT ", "6 KT ",
    ]
    ws.row_dimensions[row].height = 18
    for i, hdr in enumerate(kt_col_headers):
        c = ws.cell(row=row, column=1 + i, value=hdr)
        _style(c, bold=True, size=9, h='center')
        c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # KT data row
    if prev_overall_summary:
        prev_appeared_kt  = prev_overall_summary.appeared or 0
        prev_failed_kt    = prev_overall_summary.failed   or 0
        prev_all_clear_kt = prev_overall_summary.passed   or 0

        def _kt_val(attr):
            v = getattr(prev_overall_summary, attr, None)
            return v if v is not None else 0

        prev_kt_vals = [
            prev_appeared_kt, prev_failed_kt, prev_all_clear_kt,
            _kt_val('kt_1'), _kt_val('kt_2'), _kt_val('kt_3'),
            _kt_val('kt_4'), _kt_val('kt_5'), _kt_val('kt_6plus'),
        ]
    else:
        prev_kt_vals = [0] * 9

    curr_kt_vals = [
        curr_appeared,
        curr_failed,
        curr_passed,
        kt_curr.get('kt_1',     0),
        kt_curr.get('kt_2',     0),
        kt_curr.get('kt_3',     0),
        kt_curr.get('kt_4',     0),
        kt_curr.get('kt_5',     0),
        kt_curr.get('kt_6plus', 0),
    ]

    ws.row_dimensions[row].height = 16
    for i, val in enumerate(curr_kt_vals + prev_kt_vals):
        c = ws.cell(row=row, column=1 + i, value=val)
        _style(c, size=9, h='center')
        c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # ── Blank row ─────────────────────────────────────────────────────────────
    row += 1

    # ── Pass% lines ───────────────────────────────────────────────────────────
    curr_pct = round(overall_summary['pass_percent'], 2) if overall_summary else 0.0
    prev_pct = round(float(prev_overall_summary.pass_percent), 2) \
               if prev_overall_summary and prev_overall_summary.pass_percent else 0.0

    ws.merge_cells(f"A{row}:I{row}")
    c = ws.cell(row=row, column=1,
                value=f"% RESULT OF {year_short} BATCH = {curr_pct}%")
    _style(c, bold=True, h='left', size=10)
    ws.row_dimensions[row].height = 20

    ws.merge_cells(f"J{row}:R{row}")
    c = ws.cell(row=row, column=10,
                value=f"% RESULT OF {prev_year_short} BATCH =  {prev_pct}%")
    _style(c, bold=True, h='left', size=10)
    row += 1

    # ── Blank rows before signature ───────────────────────────────────────────
    row += 3

    # ── Signature row ─────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:R{row}")
    sig_text = (
        "                RESULT ANALYSIS COORDINATOR"
        "                                                            HOD"
        "                                                                                                 PRINCIPAL                        "
    )
    c = ws.cell(row=row, column=1, value=sig_text)
    _style(c, bold=True, h='left', size=10)


def _roman(n):
    vals = [(1000,'M'),(900,'CM'),(500,'D'),(400,'CD'),(100,'C'),(90,'XC'),
            (50,'L'),(40,'XL'),(10,'X'),(9,'IX'),(5,'V'),(4,'IV'),(1,'I')]
    result = ''
    for val, sym in vals:
        while n >= val:
            result += sym
            n -= val
    return result