"""
Orchestrates the full Excel output with 3 sheets:
  Sheet 1: SEM-{semester}   → Result Analysis
  Sheet 2: Comparison       → Year-on-year comparison
  Sheet 3: Toppers List     → Overall + per-subject toppers

Returns a BytesIO object ready for send_file().
"""

from io import BytesIO
import openpyxl

from output.result_sheet     import build_result_sheet
from output.comparison_sheet import build_comparison_sheet
from output.toppers_sheet    import build_toppers_sheet


def build_excel(semester, branch, year,
                division_results, overall_results,
                overall_toppers, subject_toppers,
                prev_autonomous, prev_non_autonomous,
                overall_summary=None,
                prev_overall_summary=None):
    """
    Parameters
    ----------
    semester             : int
    branch               : str
    year                 : str
    division_results     : dict { 'A': (subject_results, summary), ... }
    overall_results      : tuple (subject_results, summary)
    overall_toppers      : list from toppers.get_overall_toppers()
    subject_toppers      : list from toppers.get_subject_toppers()
    prev_autonomous      : list of GradeReportAutonomous ORM objects or []
    prev_non_autonomous  : list of GradeReportNonAutonomous ORM objects or []
    overall_summary      : summary dict for current year overall (has kt_summary)
    prev_overall_summary : ResultSummary ORM row for previous year overall (may be None)

    Returns
    -------
    BytesIO
    """
    wb = openpyxl.Workbook()

    # Sheet 1 — Result Analysis
    ws1 = wb.active
    build_result_sheet(
        ws=ws1,
        semester=semester,
        branch=branch,
        year=year,
        division_results=division_results,
        overall_results=overall_results,
        overall_summary=overall_results[1],
    )

    # Sheet 2 — Comparison
    ws2 = wb.create_sheet("Comparison")
    build_comparison_sheet(
        ws=ws2,
        semester=semester,
        year=year,
        branch=branch,
        current_results=overall_results[0],
        prev_autonomous=prev_autonomous,
        prev_non_autonomous=prev_non_autonomous,
        overall_summary=overall_summary or overall_results[1],
        prev_overall_summary=prev_overall_summary,
    )

    # Sheet 3 — Toppers List
    ws3 = wb.create_sheet("Toppers List")
    for i, t in enumerate(overall_toppers):
        t['rank'] = i + 1
    build_toppers_sheet(
        ws=ws3,
        overall_toppers=overall_toppers,
        subject_toppers=subject_toppers,
        year=year,
    )

    # Save to BytesIO
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output