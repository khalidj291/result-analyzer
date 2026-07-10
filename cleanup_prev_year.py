"""
Cleans up stale previous year data in GradeReportNonAutonomous
and re-seeds with correct data from teacher's 2024 result sheet.
Run once: python cleanup_prev_year.py
"""
from app import create_app
from models import db, GradeReportNonAutonomous, ResultSummary

YEAR     = "2024-25"
SEMESTER = 3
BRANCH   = "CE"

app = create_app()
with app.app_context():
    # Delete ALL existing 2024-25 non-autonomous records for this branch/sem
    deleted = GradeReportNonAutonomous.query.filter_by(
        academic_year=YEAR, semester=SEMESTER,
        branch=BRANCH, division='OVERALL'
    ).delete()
    db.session.commit()
    print(f"Deleted {deleted} stale records from GradeReportNonAutonomous")

    # Re-seed with correct data from teacher's 2024 result sheet
    # Div C + Div D combined (136 students)
    SUBJECTS = [
        ("EM-3",  8+5,  5+5,  55+55, 68+65, 0+3,  68+68, round((68+65)/(68+68)*100,2)),
        ("DSGT",  3+2,  4+6,  61+58, 68+66, 0+2,  68+68, round((68+66)/(68+68)*100,2)),
        ("DS",    6+15, 5+17, 54+34, 65+66, 3+2,  68+68, round((65+66)/(68+68)*100,2)),
        ("DLCA",  8+13, 16+10,42+43, 66+66, 2+2,  68+68, round((66+66)/(68+68)*100,2)),
        ("CG",    8+10, 13+17,47+37, 68+64, 0+4,  68+68, round((68+64)/(68+68)*100,2)),
    ]

    for subj_name, ep, d, co, total_pass, failed, appeared, pass_pct in SUBJECTS:
        db.session.add(GradeReportNonAutonomous(
            academic_year=YEAR, semester=SEMESTER,
            branch=BRANCH, division='OVERALL', subject=subj_name,
            e_p=ep, d=d, c_o=co,
            total_pass=total_pass, failed=failed,
            appeared=appeared, pass_percent=pass_pct,
        ))
        print(f"  Saved {subj_name}: E-P={ep} D={d} C-O={co} Pass={total_pass} Fail={failed} App={appeared} Pass%={pass_pct}%")

    # Update ResultSummary
    existing = ResultSummary.query.filter_by(
        academic_year=YEAR, semester=SEMESTER,
        branch=BRANCH, division='OVERALL'
    ).first()
    if existing:
        existing.appeared=136; existing.passed=124; existing.failed=12
        existing.pass_percent=91.17
        existing.kt_all_clear=124; existing.kt_1=9; existing.kt_2=1
        existing.kt_3=0; existing.kt_4=1; existing.kt_5=1; existing.kt_6plus=0
    else:
        db.session.add(ResultSummary(
            academic_year=YEAR, semester=SEMESTER,
            branch=BRANCH, division='OVERALL',
            appeared=136, passed=124, failed=12, pass_percent=91.17,
            kt_all_clear=124, kt_1=9, kt_2=1, kt_3=0,
            kt_4=1, kt_5=1, kt_6plus=0,
        ))

    db.session.commit()
    print("\nResultSummary updated.")
    print("Done! Now re-run the pipeline to get correct KT counts for current year.")