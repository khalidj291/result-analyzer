"""
One-time script to seed 2024-25 Sem 3 previous year data into DB.
Data sourced from teacher's Result_Analysis_SEM__III_SH_2024.xlsx
which has divisions C and D (136 students total).

Run once: python seed_previous_raw.py
"""

from app import create_app
from models import db, GradeReportNonAutonomous, ResultSummary

app = create_app()

YEAR     = "2024-25"
SEMESTER = 3
BRANCH   = "CE"

# Subject data aggregated from both divisions C and D
# Format: (subject_name, e_p, d, c_o, total_pass, failed, appeared, pass_pct)
SUBJECTS = [
    # Div C + Div D combined
    ("EM-3",  8+5,  5+5,  55+55, 68+65, 0+3, 68+68, round((68+65)/(68+68)*100,2)),
    ("DSGT",  3+2,  4+6,  61+58, 68+66, 0+2, 68+68, round((68+66)/(68+68)*100,2)),
    ("DS",    6+15, 5+17, 54+34, 65+66, 3+2, 68+68, round((65+66)/(68+68)*100,2)),
    ("DLCA",  8+13, 16+10,42+43, 66+66, 2+2, 68+68, round((66+66)/(68+68)*100,2)),
    ("CG",    8+10, 13+17,47+37, 68+64, 0+4, 68+68, round((68+64)/(68+68)*100,2)),
]

# KT data from C&D comparison sheet row 24
# 136 appeared, 12 failed, 124 all_clear, 1KT=9, 2KT=1, 3KT=0, 4KT=1, 5KT=1, 6KT=0
KT = {
    'appeared':  136,
    'passed':    124,
    'failed':    12,
    'pass_pct':  91.17,
    'all_clear': 124,
    'kt_1': 9,
    'kt_2': 1,
    'kt_3': 0,
    'kt_4': 1,
    'kt_5': 1,
    'kt_6plus': 0,
}

with app.app_context():
    # Save subject rows
    for subj_name, ep, d, co, total_pass, failed, appeared, pass_pct in SUBJECTS:
        existing = GradeReportNonAutonomous.query.filter_by(
            academic_year=YEAR, semester=SEMESTER,
            branch=BRANCH, division='OVERALL', subject=subj_name
        ).first()
        if existing:
            existing.e_p=ep; existing.d=d; existing.c_o=co
            existing.total_pass=total_pass; existing.failed=failed
            existing.appeared=appeared; existing.pass_percent=pass_pct
        else:
            db.session.add(GradeReportNonAutonomous(
                academic_year=YEAR, semester=SEMESTER,
                branch=BRANCH, division='OVERALL', subject=subj_name,
                e_p=ep, d=d, c_o=co,
                total_pass=total_pass, failed=failed,
                appeared=appeared, pass_percent=pass_pct,
            ))
        print(f"  Saved {subj_name}: E-P={ep} D={d} C-O={co} Pass={total_pass} Fail={failed} App={appeared} Pass%={pass_pct}%")

    # Save ResultSummary
    existing_summary = ResultSummary.query.filter_by(
        academic_year=YEAR, semester=SEMESTER,
        branch=BRANCH, division='OVERALL'
    ).first()
    if existing_summary:
        existing_summary.appeared     = KT['appeared']
        existing_summary.passed       = KT['passed']
        existing_summary.failed       = KT['failed']
        existing_summary.pass_percent = KT['pass_pct']
        existing_summary.kt_all_clear = KT['all_clear']
        existing_summary.kt_1         = KT['kt_1']
        existing_summary.kt_2         = KT['kt_2']
        existing_summary.kt_3         = KT['kt_3']
        existing_summary.kt_4         = KT['kt_4']
        existing_summary.kt_5         = KT['kt_5']
        existing_summary.kt_6plus     = KT['kt_6plus']
    else:
        db.session.add(ResultSummary(
            academic_year=YEAR, semester=SEMESTER,
            branch=BRANCH, division='OVERALL',
            appeared=KT['appeared'], passed=KT['passed'],
            failed=KT['failed'], pass_percent=KT['pass_pct'],
            kt_all_clear=KT['all_clear'],
            kt_1=KT['kt_1'], kt_2=KT['kt_2'], kt_3=KT['kt_3'],
            kt_4=KT['kt_4'], kt_5=KT['kt_5'], kt_6plus=KT['kt_6plus'],
        ))

    db.session.commit()
    print(f"\nSaved ResultSummary: appeared={KT['appeared']} passed={KT['passed']} "
          f"failed={KT['failed']} pass%={KT['pass_pct']}%")
    print(f"KT: all_clear={KT['all_clear']} 1KT={KT['kt_1']} 2KT={KT['kt_2']} "
          f"3KT={KT['kt_3']} 4KT={KT['kt_4']} 5KT={KT['kt_5']} 6KT+={KT['kt_6plus']}")
    print("\nDone!")