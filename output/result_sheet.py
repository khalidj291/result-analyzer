"""
Builds the Result Analysis sheet (Sheet 1).

Layout per division:
  - Division header row
  - Column headers: Subject | Faculty | E-P | D | C-O | Total Pass | Failed | Appeared | % Result
  - One row per subject
  - Summary row:  Appeared / Passed / Failed / Pass%
  - KT row:       Appeared | Failed | All Clear | 1KT | 2KT | 3KT | 4KT | 5KT

After all divisions: OVERALL block (same structure)
"""

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# ── Colour palette ────────────────────────────────────────────────────────────
CLR_HEADER_BG   = "222222"
CLR_HEADER_FG   = "FFFFFF"
CLR_DIV_BG      = "444444"
CLR_DIV_FG      = "FFFFFF"
CLR_COL_HDR_BG  = "DDDDDD"
CLR_COL_HDR_FG  = "000000"
CLR_SUMMARY_BG  = "EEEEEE"
CLR_ALT_ROW     = "F7F7F7"
CLR_OVERALL_BG  = "333333"
CLR_OVERALL_FG  = "FFFFFF"
CLR_KT_BG       = "E0E0E0"   # slightly darker than summary — visually distinct

THIN   = Side(style='thin')
MEDIUM = Side(style='medium')


def _border(top=None, bottom=None, left=None, right=None):
    return Border(top=top, bottom=bottom, left=left, right=right)


def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def _font(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, size=size, name="Calibri")


def _align(h='center', v='center', wrap=True):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


def _style_cell(cell, bold=False, fg="000000", bg=None, h='center', v='center',
                wrap=True, size=10, border=None):
    cell.font      = _font(bold=bold, color=fg, size=size)
    cell.alignment = _align(h=h, v=v, wrap=wrap)
    if bg:
        cell.fill = _fill(bg)
    if border:
        cell.border = border


def build_result_sheet(ws, semester, branch, year,
                       division_results, overall_results,
                       overall_summary):
    """
    ws               : openpyxl worksheet object
    semester         : int
    branch           : str
    year             : str  e.g. "2024-25"
    division_results : dict { 'A': (subject_results, summary), ... }
    overall_results  : (subject_results, summary) for all students combined
    overall_summary  : summary dict for overall (already inside overall_results[1])
    """
    ws.title = f"SEM-{semester}"

    col_headers = [
        "Subject", "Faculty",
        "E-P (C,P)", "D (B)", "C-O (B+,A,A+,O)",
        "Total Pass", "Failed", "Appeared", "% Result"
    ]
    col_widths = [35, 25, 10, 8, 16, 11, 10, 10, 10]

    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 1

    # ── Main header ──────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:I{row}")
    c = ws.cell(row=row, column=1,
                value=f"Department of {branch} — Semester {semester} "
                      f"Result Analysis ({year})")
    _style_cell(c, bold=True, fg=CLR_HEADER_FG, bg=CLR_HEADER_BG, size=12)
    c.border = _border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)
    row += 1

    # ── Per division blocks ───────────────────────────────────────────────────
    for div_name, (subject_results, summary) in division_results.items():
        row = _write_division_block(
            ws, row, div_name, subject_results, summary,
            col_headers, is_overall=False
        )
        row += 1   # blank gap between divisions

    # ── Overall block ─────────────────────────────────────────────────────────
    overall_sr, overall_sum = overall_results
    row = _write_division_block(
        ws, row, "OVERALL", overall_sr, overall_sum,
        col_headers, is_overall=True
    )

    ws.freeze_panes = "A2"


# ─────────────────────────────────────────────────────────────────────────────

def _write_division_block(ws, start_row, div_name, subject_results,
                           summary, col_headers, is_overall=False):
    row = start_row

    # ── Division header ───────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:I{row}")
    label = "OVERALL — All Divisions Combined" if is_overall else f"Division {div_name}"
    bg    = CLR_OVERALL_BG if is_overall else CLR_DIV_BG
    fg    = CLR_OVERALL_FG if is_overall else CLR_DIV_FG
    c = ws.cell(row=row, column=1, value=label)
    _style_cell(c, bold=True, fg=fg, bg=bg, size=11)
    c.border = _border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)
    row += 1

    # ── Column headers ────────────────────────────────────────────────────────
    for col_idx, header in enumerate(col_headers, start=1):
        c = ws.cell(row=row, column=col_idx, value=header)
        _style_cell(c, bold=True, bg=CLR_COL_HDR_BG, size=10)
        c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
    row += 1

    # ── Subject rows ──────────────────────────────────────────────────────────
    for i, sr in enumerate(subject_results):
        bg = CLR_ALT_ROW if i % 2 == 0 else None
        values = [
            sr['subject_name'],
            sr['teacher_name'],
            sr['e_p'],
            sr['d'],
            sr['c_o'],
            sr['total_pass'],
            sr['failed'],
            sr['appeared'],
            f"{sr['pass_percent']:.2f}%",
        ]
        for col_idx, val in enumerate(values, start=1):
            c = ws.cell(row=row, column=col_idx, value=val)
            _style_cell(c, bg=bg, h='left' if col_idx <= 2 else 'center')
            c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
        row += 1

    # ── Summary row ───────────────────────────────────────────────────────────
    row = _write_summary_row(ws, row, summary)

    # ── KT row ────────────────────────────────────────────────────────────────
    row = _write_kt_row(ws, row, summary)

    return row


def _write_summary_row(ws, row, summary):
    """
    Appeared | Passed | Failed | Pass%  spread across the 9 columns.
    Columns A-B merged as label, C=Appeared, D=Passed, E=Failed, F=Pass%
    """
    ws.merge_cells(f"A{row}:B{row}")
    c = ws.cell(row=row, column=1, value="Division Summary")
    _style_cell(c, bold=True, bg=CLR_SUMMARY_BG)
    c.border = _border(top=THIN, bottom=MEDIUM, left=MEDIUM, right=THIN)

    summary_vals = {
        3: summary['appeared'],
        4: summary['passed'],
        5: summary['failed'],
        6: f"{summary['pass_percent']:.2f}%",
    }

    for col_idx in range(3, 10):
        c = ws.cell(row=row, column=col_idx)
        if col_idx in summary_vals:
            c.value = summary_vals[col_idx]
        _style_cell(c, bold=True, bg=CLR_SUMMARY_BG)
        c.border = _border(
            top=THIN, bottom=MEDIUM,
            left=THIN, right=MEDIUM if col_idx == 9 else THIN
        )

    return row + 1


def _write_kt_row(ws, row, summary):
    """
    KT distribution row immediately below the summary row.

    Layout (spans 9 columns to match the table above):
      Col A   : "KT Distribution" label
      Col B   : Appeared  (value)
      Col C   : Failed    (value)
      Col D   : All Clear (value)
      Col E   : 1 KT      (value)
      Col F   : 2 KT      (value)
      Col G   : 3 KT      (value)
      Col H   : 4 KT      (value)
      Col I   : 5+ KT     (value)

    Header labels are written in italic above values on the SAME row using
    a two-sub-row approach would need more space; instead we write label+value
    in one cell using newline (wrap_text=True).
    """
    kt = summary.get('kt_summary', {})

    # Each cell: bold label on top line, plain value below (wrap_text)
    kt_cols = [
        ("KT\nDistribution",  None),                        # A — label only
        ("Appeared\n"  + str(summary['appeared']),          summary['appeared']),
        ("Failed\n"    + str(summary['failed']),            summary['failed']),
        ("All Clear\n" + str(kt.get('all_clear', 0)),       kt.get('all_clear', 0)),
        ("1 KT\n"      + str(kt.get('kt_1',      0)),       kt.get('kt_1', 0)),
        ("2 KT\n"      + str(kt.get('kt_2',      0)),       kt.get('kt_2', 0)),
        ("3 KT\n"      + str(kt.get('kt_3',      0)),       kt.get('kt_3', 0)),
        ("4 KT\n"      + str(kt.get('kt_4',      0)),       kt.get('kt_4', 0)),
        ("5+ KT\n"     + str(kt.get('kt_5plus',  0)),       kt.get('kt_5plus', 0)),
    ]

    ws.row_dimensions[row].height = 28   # taller row for two lines of text

    for col_idx, (label_val, _) in enumerate(kt_cols, start=1):
        c = ws.cell(row=row, column=col_idx, value=label_val)
        is_label_col = col_idx == 1
        _style_cell(
            c,
            bold=True,
            bg=CLR_KT_BG,
            h='center',
            v='center',
            wrap=True,
            size=9,
        )
        c.border = _border(
            top=THIN,
            bottom=MEDIUM,
            left=MEDIUM if col_idx == 1 else THIN,
            right=MEDIUM if col_idx == 9 else THIN,
        )

    return row + 1