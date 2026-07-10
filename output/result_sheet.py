"""
Builds the Result Analysis sheet (Sheet 1).

Matches teacher's exact format:
- One sheet, all divisions stacked vertically
- Each division block has college headers, subject table, KT table, pass% lines, signature row
- Absent column always 0
- KT goes up to 6KT individually
- Overall pass% line shows all division names combined e.g. (C+D+E)
"""

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

THIN   = Side(style='thin')
MEDIUM = Side(style='medium')
THICK  = Side(style='thick')

# No background colors — plain white like teacher's format
CLR_HEADER_BG  = None
CLR_HEADER_FG  = "000000"
CLR_COL_HDR_BG = None
CLR_COL_HDR_FG = "000000"
CLR_ALT_ROW    = None
CLR_KT_HDR_BG  = None
CLR_KT_DATA_BG = None
CLR_SIG_BG     = None


def _border(top=None, bottom=None, left=None, right=None):
    return Border(top=top, bottom=bottom, left=left, right=right)

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _style(cell, bold=False, fg="000000", bg=None,
           h='center', v='center', wrap=True, size=10, italic=False):
    cell.font      = Font(bold=bold, italic=italic, color=fg, size=size, name="Calibri")
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if bg:
        cell.fill = _fill(bg)

def _border_range(ws, min_row, max_row, min_col, max_col, border):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            ws.cell(row=r, column=c).border = border

def _all_thin(ws, min_row, max_row, min_col, max_col):
    b = _border(THIN, THIN, THIN, THIN)
    _border_range(ws, min_row, max_row, min_col, max_col, b)


def build_result_sheet(ws, semester, branch, year,
                       division_results, overall_results,
                       overall_summary):
    """
    division_results : dict { 'C': (subject_results, summary), 'D': ..., 'E': ... }
    overall_results  : (subject_results, summary) for all students combined
    overall_summary  : same as overall_results[1]
    """
    ws.title = f"SEM-{semester}"

    # Column widths matching teacher's format (cols A-K used, A=empty buffer)
    col_widths = {
        1: 3,     # A — empty buffer
        2: 22,    # B — Subject name
        3: 22,    # C — Faculty name
        4: 11,    # D — 40-49%
        5: 11,    # E — 50-59%
        6: 14,    # F — Above 60%
        7: 10,    # G — Total Pass
        8: 8,     # H — Failed
        9: 12,    # I — Appeared
        10: 8,    # J — Absent
        11: 12,   # K — % Result
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    # Compute combined pass% for all divisions (for the "overall" line)
    div_names = list(division_results.keys())
    combined_label = '+'.join(div_names)   # e.g. "C+D+E"
    total_appeared_all = sum(s['appeared'] for _, s in division_results.values())
    total_passed_all   = sum(s['passed']   for _, s in division_results.values())
    overall_pct        = round((total_passed_all / total_appeared_all) * 100, 2) \
                         if total_appeared_all > 0 else 0.0

    row = 1

    # ── Write each division block ─────────────────────────────────────────
    for div_name, (subject_results, summary) in division_results.items():
        row = _write_division_block(
            ws, row, div_name, subject_results, summary,
            year, semester, combined_label, overall_pct
        )

    # no freeze panes — multiple divisions on one sheet


def _write_division_block(ws, start_row, div_name, subject_results,
                           summary, year, semester, combined_label, overall_pct):
    row = start_row
    year_short = _short_year(year)   # "2025-26" → "25 - 26"

    # ── Row 1: Result Analysis title ──────────────────────────────────────
    ws.merge_cells(f"B{row}:K{row}")
    c = ws.cell(row=row, column=2, value=f"Result Analysis -  SEM {_roman(semester)}")
    _style(c, bold=True, fg=CLR_HEADER_FG, bg=CLR_HEADER_BG, size=13)
    ws.row_dimensions[row].height = 38
    row += 1

    # ── Row 2: Department ─────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:K{row}")
    c = ws.cell(row=row, column=2, value="DEPARTMENT OF COMPUTER ENGINEERING")
    _style(c, bold=True, fg=CLR_HEADER_FG, bg=CLR_HEADER_BG, size=12)
    ws.row_dimensions[row].height = 35
    row += 1

    # ── Row 3: Division label ─────────────────────────────────────────────
    ws.merge_cells(f"B{row}:K{row}")
    c = ws.cell(row=row, column=2, value=f"RESULT ANALYSIS  SE - {div_name}")
    _style(c, bold=True, fg=CLR_HEADER_FG, bg=CLR_HEADER_BG, size=11)
    row += 1

    # ── Row 4: Batch label ────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:K{row}")
    c = ws.cell(row=row, column=2,
                value=f"SECOND YEAR SEM {_roman(semester)} 2ND HALF OF {year} BATCH RESULT")
    _style(c, bold=True, fg=CLR_HEADER_FG, bg=CLR_HEADER_BG, size=11)
    row += 1

    # ── Row 5: blank ──────────────────────────────────────────────────────
    row += 1

    # ── Row 6: blank merged ───────────────────────────────────────────────
    ws.merge_cells(f"B{row}:M{row}")
    row += 1

    # ── Row 7: Column headers ─────────────────────────────────────────────
    col_headers = [
        "Name of SUBJECT", "Name Of FACULTY",
        "40% - 49%  C & P", "50% - 59%  B", "ABOVE 60%  B+, A, A+, O",
        "TOTAL PASS", "FAILED", "No.of students appeared", "Absent", "% OF RESULT"
    ]
    ws.row_dimensions[row].height = 50
    for i, hdr in enumerate(col_headers):
        c = ws.cell(row=row, column=2 + i, value=hdr)
        _style(c, bold=True, fg=CLR_COL_HDR_FG, bg=CLR_COL_HDR_BG, size=10, wrap=True)
        c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # ── Subject rows ──────────────────────────────────────────────────────
    subj_start = row
    for i, sr in enumerate(subject_results):
        bg = CLR_ALT_ROW if i % 2 == 0 else None
        ws.row_dimensions[row].height = 17
        values = [
            sr['subject_name'],
            sr['teacher_name'],
            sr['e_p'],
            sr['d'],
            sr['c_o'],
            sr['total_pass'],
            sr['failed'],
            sr['appeared'],
            sr.get('absent', 0),   # Absent — real count from REMARK == 'ABS',   # Absent always 0
            round(sr['pass_percent'], 2),
        ]
        for j, val in enumerate(values):
            c = ws.cell(row=row, column=2 + j, value=val)
            _style(c, bg=bg, h='left' if j <= 1 else 'center', size=10)
            c.border = _border(THIN, THIN, THIN, THIN)
        row += 1

    # ── Blank rows before KT section ─────────────────────────────────────
    row += 2

    # ── KT section header ─────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:J{row}")
    c = ws.cell(row=row, column=2,
                value=f"{year} BATCH NUMBER OF STUDENTS")
    _style(c, bold=True, bg=CLR_KT_HDR_BG, size=10)
    c.border = _border(THIN, THIN, THIN, THIN)
    ws.row_dimensions[row].height = 16
    row += 1

    # ── KT column headers ─────────────────────────────────────────────────
    kt_headers = ["APPEARED", "FAILED", "PASS", "1KT", "2KT", "3KT", "4KT", "5KT", "6KT"]
    for i, hdr in enumerate(kt_headers):
        c = ws.cell(row=row, column=2 + i, value=hdr)
        _style(c, bold=True, bg=CLR_KT_HDR_BG, size=10)
        c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # ── KT data row ───────────────────────────────────────────────────────
    kt = summary.get('kt_summary', {})
    kt_values = [
        summary['appeared'],
        summary['failed'],
        summary['passed'],
        kt.get('kt_1',     0),
        kt.get('kt_2',     0),
        kt.get('kt_3',     0),
        kt.get('kt_4',     0),
        kt.get('kt_5',     0),   # 5KT
        kt.get('kt_6plus', 0),   # 6KT
    ]
    ws.row_dimensions[row].height = 16
    for i, val in enumerate(kt_values):
        c = ws.cell(row=row, column=2 + i, value=val)
        _style(c, bg=CLR_KT_DATA_BG, size=10)
        c.border = _border(THIN, THIN, THIN, THIN)
    row += 1

    # ── Blank row ─────────────────────────────────────────────────────────
    row += 1

    # ── Division pass% line ───────────────────────────────────────────────
    ws.merge_cells(f"B{row}:E{row}")
    pct_val = round(summary['pass_percent'], 2)
    c = ws.cell(row=row, column=2,
                value=f"% RESULT {div_name} division  of {year_short} BATCH = {pct_val}%")
    _style(c, bold=True, h='left', size=10)
    ws.row_dimensions[row].height = 23
    row += 1

    # ── Blank row ─────────────────────────────────────────────────────────
    row += 1

    # ── Overall combined pass% line ───────────────────────────────────────
    ws.merge_cells(f"B{row}:E{row}")
    c = ws.cell(row=row, column=2,
                value=f" % RESULT({combined_label}) division  of  {year_short} BATCH = {overall_pct}%")
    _style(c, bold=True, h='left', size=10)
    row += 1

    # ── Blank rows before signature ───────────────────────────────────────
    row += 2

    # ── Signature row ─────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:R{row}")
    sig_text = (
        "                RESULT ANALYSIS COORDINATOR"
        "                                    HOD"
        "                                                          PRINCIPAL"
        "                        "
    )
    c = ws.cell(row=row, column=1, value=sig_text)
    _style(c, bold=True, bg=CLR_SIG_BG, h='left', size=10)
    row += 1

    # ── Blank rows after signature (gap before next division) ─────────────
    row += 2

    return row


def _roman(n):
    """Convert integer semester to Roman numeral string."""
    vals = [(1000,'M'),(900,'CM'),(500,'D'),(400,'CD'),(100,'C'),(90,'XC'),
            (50,'L'),(40,'XL'),(10,'X'),(9,'IX'),(5,'V'),(4,'IV'),(1,'I')]
    result = ''
    for val, sym in vals:
        while n >= val:
            result += sym
            n -= val
    return result


def _short_year(year_str):
    """'2025-26' → '25 - 26'"""
    try:
        parts = year_str.split('-')
        return f"{parts[0][-2:]} - {parts[1]}"
    except Exception:
        return year_str