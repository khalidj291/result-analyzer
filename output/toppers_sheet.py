"""
Builds the Toppers List sheet (Sheet 3).

Layout:
  Section 1 — Overall Top 3 by EXAMTOTAL
  Section 2 — Top 3 per subject by subject TOTAL marks
"""

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

THIN   = Side(style='thin')
MEDIUM = Side(style='medium')

CLR_HEADER_BG  = "222222"
CLR_SECTION_BG = "444444"
CLR_COL_HDR_BG = "DDDDDD"
CLR_ALT        = "F7F7F7"
CLR_GOLD       = "E8E8E8"
CLR_SILVER     = "F0F0F0"
CLR_BRONZE     = "F7F7F7"

RANK_COLORS = {1: CLR_GOLD, 2: CLR_SILVER, 3: CLR_BRONZE}




def _border(top=None, bottom=None, left=None, right=None):
    return Border(top=top, bottom=bottom, left=left, right=right)


def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def _style_cell(cell, bold=False, fg="000000", bg=None,
                h='center', v='center', wrap=True, size=10):
    cell.font      = Font(bold=bold, color=fg, size=size, name="Calibri")
    cell.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    if bg:
        cell.fill = _fill(bg)


def build_toppers_sheet(ws, overall_toppers, subject_toppers):
    """
    ws               : openpyxl worksheet
    overall_toppers  : list of { rollno, name, division, examtotal }
    subject_toppers  : list of { course_index, subject_name, toppers: [...] }
    """
    ws.title = "Toppers List"

    # Column widths
    col_widths = [6, 20, 35, 10, 15]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 1

    # ── Section header ────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1, value="TOPPERS LIST")
    _style_cell(c, bold=True, fg="FFFFFF", bg=CLR_HEADER_BG, size=13)
    c.border = _border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)
    row += 1

    # ── Overall toppers ───────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1, value="Overall Top 3 — By Exam Total")
    _style_cell(c, bold=True, fg="FFFFFF", bg=CLR_SECTION_BG, size=11)
    c.border = _border(top=THIN, bottom=THIN, left=MEDIUM, right=MEDIUM)
    row += 1

    for hdr in ["Rank", "Roll No", "Name", "Division", "Exam Total"]:
        col = ["Rank", "Roll No", "Name", "Division", "Exam Total"].index(hdr) + 1
        c = ws.cell(row=row, column=col, value=hdr)
        _style_cell(c, bold=True, bg=CLR_COL_HDR_BG)
        c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
    row += 1

    for topper in overall_toppers:
        rank = topper.get('rank', overall_toppers.index(topper) + 1)
        rank_bg = RANK_COLORS.get(rank, None)
        vals = [rank, topper['rollno'], topper['name'],
                topper['division'], topper['examtotal']]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=row, column=col_idx, value=val)
            _style_cell(c, bg=rank_bg, h='left' if col_idx == 3 else 'center')
            c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
        row += 1

    row += 1  # gap

    # ── Per-subject toppers ───────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1, value="Top 3 Per Subject — By Subject Total Marks")
    _style_cell(c, bold=True, fg="FFFFFF", bg=CLR_SECTION_BG, size=11)
    c.border = _border(top=THIN, bottom=THIN, left=MEDIUM, right=MEDIUM)
    row += 1

    for subj_data in subject_toppers:
        # Subject label row
        ws.merge_cells(f"A{row}:E{row}")
        c = ws.cell(row=row, column=1,
                    value=f"Course {subj_data['course_index']} — {subj_data['subject_name']}")
        _style_cell(c, bold=True, fg="FFFFFF", bg="375623", size=10)
        c.border = _border(top=THIN, bottom=THIN, left=MEDIUM, right=MEDIUM)
        row += 1

        # Column headers
        for hdr_col, hdr in enumerate(["Rank", "Roll No", "Name", "Division", "Marks"], start=1):
            c = ws.cell(row=row, column=hdr_col, value=hdr)
            _style_cell(c, bold=True, bg=CLR_COL_HDR_BG)
            c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
        row += 1

        if not subj_data['toppers']:
            ws.merge_cells(f"A{row}:E{row}")
            c = ws.cell(row=row, column=1, value="No data available")
            _style_cell(c, h='center')
            c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
            row += 1
        else:
            for topper in subj_data['toppers']:
                rank = topper['rank']
                rank_bg = RANK_COLORS.get(rank, None)
                vals = [rank, topper['rollno'], topper['name'],
                        topper['division'], topper['marks']]
                for col_idx, val in enumerate(vals, start=1):
                    c = ws.cell(row=row, column=col_idx, value=val)
                    _style_cell(c, bg=rank_bg,
                                h='left' if col_idx == 3 else 'center')
                    c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
                row += 1

        row += 1  # gap between subjects
