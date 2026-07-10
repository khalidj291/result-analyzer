"""
Builds the Toppers List sheet matching teacher's exact format.

Layout:
  Row 3: "SH {year}"
  Row 5: "Topper List"
  Row 7: headers — Sr. No. | Roll No. | Name of Student | SGPA | Total Marks
  Rows 8+: top 6 overall toppers
  Blank rows
  For each subject:
    Row N: subject name (centered in col D)
    Row N+1: headers — Sr. No. | Roll No. | Name of Student | Marks
    Rows N+2 to N+7: top 6 per subject
    Blank row
"""

from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

THIN = Side(style='thin')


def _style(cell, bold=False, fg="000000", h='center', v='center',
           wrap=True, size=10):
    cell.font      = Font(bold=bold, color=fg, size=size, name="Calibri")
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _border(top=None, bottom=None, left=None, right=None):
    return Border(top=top, bottom=bottom, left=left, right=right)


def build_toppers_sheet(ws, overall_toppers, subject_toppers, year=""):
    ws.title = "Topper List"

    # Column widths matching teacher's format
    ws.column_dimensions['A'].width = 9
    ws.column_dimensions['B'].width = 9
    ws.column_dimensions['C'].width = 16
    ws.column_dimensions['D'].width = 44
    ws.column_dimensions['E'].width = 12
    ws.column_dimensions['F'].width = 14

    # ── Row 3: Year label ─────────────────────────────────────────────────
    c = ws.cell(row=3, column=4, value=f"SH {year}" if year else "SH 2025")
    _style(c, bold=True, size=10, h='center')

    # ── Row 5: Title ──────────────────────────────────────────────────────
    c = ws.cell(row=5, column=4, value="Topper List")
    _style(c, bold=True, size=12, h='center')
    ws.row_dimensions[5].height = 15.6

    # ── Row 7: Overall headers ────────────────────────────────────────────
    overall_headers = [
        (2, "Sr. No."), (3, "Roll No."), (4, "Name of Student"),
        (5, "SGPA"), (6, "Total Marks")
    ]
    for col, hdr in overall_headers:
        c = ws.cell(row=7, column=col, value=hdr)
        _style(c, bold=True, size=10, h='center')
        c.border = _border(THIN, THIN, THIN, THIN)

    # ── Rows 8-13: Top 6 overall toppers ─────────────────────────────────
    for i in range(6):
        row = 8 + i
        ws.row_dimensions[row].height = 14.4
        if i < len(overall_toppers):
            t = overall_toppers[i]
            vals = [
                (2, i + 1),
                (3, t.get('rollno', '')),
                (4, t.get('name', '')),
                (5, ''),          # SGPA — not available, leave blank
                (6, t.get('examtotal', '')),
            ]
        else:
            vals = [(2, i + 1), (3, ''), (4, ''), (5, ''), (6, '')]

        for col, val in vals:
            c = ws.cell(row=row, column=col, value=val)
            _style(c, bold=(i < 2), size=10,
                   h='left' if col == 4 else 'center')
            c.border = _border(THIN, THIN, THIN, THIN)

    # ── Per-subject sections ──────────────────────────────────────────────
    row = 15   # start after blank rows (rows 14 blank)

    for subj_data in subject_toppers:
        subj_name = subj_data.get('subject_name', '')
        toppers   = subj_data.get('toppers', [])

        # Blank row before subject
        row += 1

        # Subject name row
        c = ws.cell(row=row, column=4, value=subj_name)
        _style(c, bold=True, size=10, h='center')
        row += 1

        # Subject headers
        subj_headers = [
            (2, "Sr. No."), (3, "Roll No."),
            (4, "Name of Student"), (5, "Marks")
        ]
        for col, hdr in subj_headers:
            c = ws.cell(row=row, column=col, value=hdr)
            _style(c, bold=True, size=10, h='center')
            c.border = _border(THIN, THIN, THIN, THIN)
        row += 1

        # Top 6 per subject
        for i in range(6):
            ws.row_dimensions[row].height = 14.4
            if i < len(toppers):
                t = toppers[i]
                vals = [
                    (2, i + 1),
                    (3, t.get('rollno', '')),
                    (4, t.get('name', '')),
                    (5, t.get('marks', '')),
                ]
            else:
                vals = [(2, i + 1), (3, ''), (4, ''), (5, '')]

            for col, val in vals:
                c = ws.cell(row=row, column=col, value=val)
                _style(c, size=10, h='left' if col == 4 else 'center')
                c.border = _border(THIN, THIN, THIN, THIN)
            row += 1