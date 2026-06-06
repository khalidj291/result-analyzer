"""
Builds the Comparison sheet.

Grade bucket columns show PERCENTAGES (not raw counts) so batches of
different sizes are fairly comparable year-on-year.

Formula:  bucket_pct = (bucket_count / appeared) * 100

Change column = current_pct - prev_pct  (percentage points)

KT section at the bottom:
  - Current year: full breakdown (Appeared / Failed / All Clear / 1KT … 5+KT)
  - Previous year (non-autonomous): only Appeared / Failed / All Clear — no KT
    breakdown was tracked, so those cells show N/A
  - Next year onwards (autonomous vs autonomous): full breakdown both sides
"""

from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

THIN   = Side(style='thin')
MEDIUM = Side(style='medium')

CLR_HEADER_BG  = "222222"
CLR_SECTION_BG = "444444"
CLR_COL_HDR_BG = "DDDDDD"
CLR_CURR_BG    = "F0F0F0"
CLR_PREV_BG    = "E8E8E8"
CLR_ALT        = "F7F7F7"
CLR_KT_CURR_BG = "E4E4E4"
CLR_KT_PREV_BG = "D8D8D8"
CLR_KT_HDR_BG  = "CCCCCC"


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


def _normalize(name):
    return str(name).strip().lower()


def _get_prev_year(year_str):
    try:
        parts = year_str.split('-')
        start = int(parts[0]) - 1
        end   = int(parts[1]) - 1
        return f"{start}-{str(end).zfill(2)}"
    except Exception:
        return "Previous Year"


def _to_pct(count, appeared):
    """Convert raw count to percentage string, safe divide."""
    if appeared and appeared > 0:
        return round((count / appeared) * 100, 2)
    return 0.0


def _fmt_change(val):
    """Format a numeric change value with + prefix if positive."""
    if val > 0:
        return f"+{val:.2f}%"
    return f"{val:.2f}%"


def build_comparison_sheet(ws, semester, year, branch,
                            current_results, prev_autonomous, prev_non_autonomous,
                            overall_summary=None, prev_overall_summary=None):
    """
    ws                   : openpyxl worksheet
    semester             : int
    year                 : str  e.g. "2024-25"
    branch               : str
    current_results      : list of subject result dicts from analyze_division (overall)
    prev_autonomous      : list of GradeReportAutonomous ORM rows (may be empty)
    prev_non_autonomous  : list of GradeReportNonAutonomous ORM rows (may be empty)
    overall_summary      : summary dict for current year overall (has kt_summary)
    prev_overall_summary : ResultSummary ORM row for previous year overall (may be None)
    """
    ws.title = "Comparison"

    prev_year = _get_prev_year(year)

    # ── Pick previous year data source ────────────────────────────────────────
    if prev_autonomous:
        prev_records      = prev_autonomous
        prev_label        = f"{prev_year} (Autonomous)"
        prev_is_autonomous = True
    elif prev_non_autonomous:
        prev_records      = prev_non_autonomous
        prev_label        = f"{prev_year} (Non-Autonomous)"
        prev_is_autonomous = False
    else:
        prev_records      = []
        prev_label        = "N/A"
        prev_is_autonomous = False

    prev_lookup = {_normalize(r.subject): r for r in prev_records}
    has_prev    = bool(prev_lookup)

    # ── Column widths ─────────────────────────────────────────────────────────
    # A=Subject, B-E=current, F-I=previous, J-M=change
    col_widths = [32, 10, 8, 12, 10, 10, 8, 12, 10, 10, 8, 12, 10]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    row = 1

    # ── Main header ──────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:M{row}")
    c = ws.cell(row=row, column=1,
                value=f"{branch} — Sem {semester} Year-on-Year Comparison")
    _style_cell(c, bold=True, fg="FFFFFF", bg=CLR_HEADER_BG, size=11)
    c.border = _border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)
    row += 1

    # ── Batch sub-headers ─────────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:E{row}")
    c = ws.cell(row=row, column=2, value=f"Current: {year} — % of Students Scoring in Range")
    _style_cell(c, bold=True, bg=CLR_CURR_BG, size=9)
    c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)

    ws.merge_cells(f"F{row}:I{row}")
    c = ws.cell(row=row, column=6, value=f"Previous: {prev_label} — % of Students Scoring in Range")
    _style_cell(c, bold=True, bg=CLR_PREV_BG, size=9)
    c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)

    ws.merge_cells(f"J{row}:M{row}")
    c = ws.cell(row=row, column=10, value="Change (+/-  percentage points)")
    _style_cell(c, bold=True, bg=CLR_COL_HDR_BG, size=9)
    c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
    row += 1

    # ── Column headers ────────────────────────────────────────────────────────
    headers = [
        "Subject",
        "40-49%", "50-59%", "Above 60%", "Pass%",   # current
        "40-49%", "50-59%", "Above 60%", "Pass%",   # previous
        "40-49%", "50-59%", "Above 60%", "Pass%",   # change
    ]
    for col_idx, hdr in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col_idx, value=hdr)
        _style_cell(c, bold=True, bg=CLR_COL_HDR_BG, size=9)
        c.border = _border(top=THIN, bottom=MEDIUM, left=THIN, right=THIN)
    row += 1

    # ── Data rows ─────────────────────────────────────────────────────────────
    for i, sr in enumerate(current_results):
        bg       = CLR_ALT if i % 2 == 0 else None
        prev_rec = prev_lookup.get(_normalize(sr['subject_name']))

        # Current percentages — divide by subject-level appeared
        curr_appeared = sr['appeared'] if sr['appeared'] > 0 else 1
        curr_ep_pct   = _to_pct(sr['e_p'],        curr_appeared)
        curr_d_pct    = _to_pct(sr['d'],           curr_appeared)
        curr_co_pct   = _to_pct(sr['c_o'],         curr_appeared)
        curr_pass_pct = sr['pass_percent']

        if prev_rec:
            prev_appeared = prev_rec.appeared if prev_rec.appeared and prev_rec.appeared > 0 else 1
            prev_ep_pct   = _to_pct(prev_rec.e_p,  prev_appeared)
            prev_d_pct    = _to_pct(prev_rec.d,     prev_appeared)
            prev_co_pct   = _to_pct(prev_rec.c_o,   prev_appeared)
            prev_pass_pct = float(prev_rec.pass_percent) if prev_rec.pass_percent else 0.0

            row_vals = [
                sr['subject_name'],
                f"{curr_ep_pct:.2f}%",
                f"{curr_d_pct:.2f}%",
                f"{curr_co_pct:.2f}%",
                f"{curr_pass_pct:.2f}%",
                f"{prev_ep_pct:.2f}%",
                f"{prev_d_pct:.2f}%",
                f"{prev_co_pct:.2f}%",
                f"{prev_pass_pct:.2f}%",
                _fmt_change(curr_ep_pct   - prev_ep_pct),
                _fmt_change(curr_d_pct    - prev_d_pct),
                _fmt_change(curr_co_pct   - prev_co_pct),
                _fmt_change(curr_pass_pct - prev_pass_pct),
            ]
        else:
            row_vals = [
                sr['subject_name'],
                f"{curr_ep_pct:.2f}%",
                f"{curr_d_pct:.2f}%",
                f"{curr_co_pct:.2f}%",
                f"{curr_pass_pct:.2f}%",
                "N/A", "N/A", "N/A", "N/A",
                "N/A", "N/A", "N/A", "N/A",
            ]

        for col_idx, val in enumerate(row_vals, start=1):
            c = ws.cell(row=row, column=col_idx, value=val)
            _style_cell(c, bg=bg, h='left' if col_idx == 1 else 'center', size=9)
            c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
        row += 1

    # ── KT section ────────────────────────────────────────────────────────────
    row += 1   # blank gap before KT section
    row = _write_kt_comparison(
        ws, row, year, prev_label, prev_is_autonomous,
        overall_summary, prev_overall_summary
    )

    # ── No previous data note ─────────────────────────────────────────────────
    if not has_prev:
        row += 1
        ws.merge_cells(f"A{row}:M{row}")
        c = ws.cell(row=row, column=1,
                    value=f"No previous year data found for {branch} Sem {semester} "
                          f"({prev_year}). Upload via /upload_previous.")
        _style_cell(c, fg="595959", h='left', size=9)


# ─────────────────────────────────────────────────────────────────────────────

def _write_kt_comparison(ws, row, curr_year, prev_label, prev_is_autonomous,
                          overall_summary, prev_overall_summary):
    """
    Writes the KT comparison table at the bottom of the comparison sheet.

    Columns (A–I for current, blank, J–R for previous — but we reuse A–M):

    Layout:
      Row 1: section header  "KT Distribution — {year}"  |  "KT Distribution — {prev_year}"
      Row 2: col headers     Appeared | Failed | All Clear | 1KT | 2KT | 3KT | 4KT | 5+KT
      Row 3: data            values                        | values (or N/A if non-autonomous)

    We use columns A–I for current, J blank, K–S for previous.
    Since the sheet is 13 cols wide (A–M), we fit both side-by-side across A–M:
      A=label, B=Appeared, C=Failed, D=AllClear, E=1KT, F=2KT, G=3KT, H=4KT, I=5+KT
      (previous same offset but shown in a second row for clarity)
    """

    kt_curr = overall_summary.get('kt_summary', {}) if overall_summary else {}
    curr_appeared  = overall_summary['appeared'] if overall_summary else 0
    curr_failed    = overall_summary['failed']   if overall_summary else 0

    # ── Section header ────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:M{row}")
    c = ws.cell(row=row, column=1, value="KT Distribution")
    _style_cell(c, bold=True, fg="FFFFFF", bg=CLR_SECTION_BG, size=10)
    c.border = _border(top=MEDIUM, bottom=MEDIUM, left=MEDIUM, right=MEDIUM)
    row += 1

    # ── Column headers row ────────────────────────────────────────────────────
    kt_col_labels = [
        "", "Appeared", "Failed", "All Clear",
        "1 KT", "2 KT", "3 KT", "4 KT", "5+ KT"
    ]
    for col_idx, label in enumerate(kt_col_labels, start=1):
        c = ws.cell(row=row, column=col_idx, value=label)
        _style_cell(c, bold=True, bg=CLR_KT_HDR_BG, size=9)
        c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
    row += 1

    # ── Current year data row ─────────────────────────────────────────────────
    curr_vals = [
        curr_year,
        curr_appeared,
        curr_failed,
        kt_curr.get('all_clear', 0),
        kt_curr.get('kt_1',      0),
        kt_curr.get('kt_2',      0),
        kt_curr.get('kt_3',      0),
        kt_curr.get('kt_4',      0),
        kt_curr.get('kt_5plus',  0),
    ]
    for col_idx, val in enumerate(curr_vals, start=1):
        c = ws.cell(row=row, column=col_idx, value=val)
        _style_cell(c, bg=CLR_KT_CURR_BG, bold=(col_idx == 1),
                    h='left' if col_idx == 1 else 'center', size=9)
        c.border = _border(top=THIN, bottom=THIN, left=THIN, right=THIN)
    row += 1

    # ── Previous year data row ────────────────────────────────────────────────
    if prev_overall_summary:
        prev_appeared = prev_overall_summary.appeared or 0
        prev_failed   = prev_overall_summary.failed   or 0
        prev_passed   = prev_overall_summary.passed   or 0

        # KT columns are populated for autonomous years, NULL for non-autonomous
        def _kt_val(attr):
            v = getattr(prev_overall_summary, attr, None)
            return v if v is not None else "N/A"

        prev_vals = [
            prev_label,
            prev_appeared,
            prev_failed,
            _kt_val('kt_all_clear') if _kt_val('kt_all_clear') != "N/A" else prev_passed,
            _kt_val('kt_1'),
            _kt_val('kt_2'),
            _kt_val('kt_3'),
            _kt_val('kt_4'),
            _kt_val('kt_5plus'),
        ]
    else:
        prev_vals = [prev_label] + ["N/A"] * 8

    for col_idx, val in enumerate(prev_vals, start=1):
        c = ws.cell(row=row, column=col_idx, value=val)
        _style_cell(c, bg=CLR_KT_PREV_BG, bold=(col_idx == 1),
                    h='left' if col_idx == 1 else 'center', size=9)
        c.border = _border(top=THIN, bottom=MEDIUM, left=THIN, right=THIN)
    row += 1

    return row