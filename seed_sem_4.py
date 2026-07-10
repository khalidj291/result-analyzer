"""
One-time seed script: 2024-25 Sem 4 CE previous year data.

Reads the teacher's formatted result sheet
(new_Result_Analysis_SEM__IV_2025.xlsx — Div C and Div D blocks)
and inserts/updates GradeReportNonAutonomous + ResultSummary directly,
since the file's column layout doesn't match the generic
_handle_previous_upload() parser (subject name is in col 1, not col 0,
and the KT EXTERNAL/INTERNAL split is laid out differently).

Run once:
    python seed_sem4_2024_25.py
"""

from app import create_app
from models import db, GradeReportNonAutonomous, ResultSummary

app = create_app()

YEAR     = "2024-25"
SEMESTER = 4
BRANCH   = "CE"

# ── Subject data: Div C + Div D, aggregated into OVERALL ──────────────────
# (subject_name, e_p, d, c_o, total_pass, failed, appeared)  — per division
DIV_C_SUBJECTS = [
    ("EM4",  4,  12, 52, 68, 0, 68),
    ("AOA",  7,  12, 48, 67, 1, 68),
    ("DBMS", 8,   6, 54, 68, 0, 68),
    ("OS",   2,   9, 56, 67, 1, 68),
    ("MP",  22,  13, 28, 63, 5, 68),
]

DIV_D_SUBJECTS = [
    ("EM4",  6,   5, 54, 65, 3, 68),
    ("AOA",  5,  13, 48, 66, 2, 68),
    ("DBMS", 7,   8, 52, 67, 1, 68),
    ("OS",   1,  13, 53, 67, 1, 68),
    ("MP",   5,  14, 44, 63, 5, 68),
]

# ── KT data per division: (appeared, failed, all_clear, kt1, kt2, kt3, kt4, kt5, kt6) ──
# EXTERNAL row only (per your existing convention — Internal KT is skipped)
DIV_C_KT = {
    'appeared': 68, 'failed': 7, 'all_clear': 61,
    'kt1': 4, 'kt2': 0, 'kt3': 1, 'kt4': 0, 'kt5': 0, 'kt6': 0,
}
DIV_D_KT = {
    'appeared': 68, 'failed': 6, 'all_clear': 62,
    'kt1': 2, 'kt2': 1, 'kt3': 0, 'kt4': 0, 'kt5': 0, 'kt6': 0,
}


def aggregate_subjects():
    """Combine Div C + Div D subject rows into OVERALL totals by subject name."""
    combined = {}
    for subj_list in (DIV_C_SUBJECTS, DIV_D_SUBJECTS):
        for name, e_p, d, c_o, total_pass, failed, appeared in subj_list:
            if name not in combined:
                combined[name] = {'e_p': 0, 'd': 0, 'c_o': 0,
                                  'total_pass': 0, 'failed': 0, 'appeared': 0}
            combined[name]['e_p']        += e_p
            combined[name]['d']          += d
            combined[name]['c_o']        += c_o
            combined[name]['total_pass'] += total_pass
            combined[name]['failed']     += failed
            combined[name]['appeared']   += appeared

    # Compute pass_percent per subject
    for name, s in combined.items():
        s['pass_percent'] = round((s['total_pass'] / s['appeared']) * 100, 2) \
                            if s['appeared'] > 0 else 0.0

    return combined


def aggregate_kt():
    """Combine Div C + Div D KT data into OVERALL totals."""
    total_appeared  = DIV_C_KT['appeared']  + DIV_D_KT['appeared']
    total_failed    = DIV_C_KT['failed']    + DIV_D_KT['failed']
    total_all_clear = DIV_C_KT['all_clear'] + DIV_D_KT['all_clear']
    total_kt1       = DIV_C_KT['kt1']       + DIV_D_KT['kt1']
    total_kt2       = DIV_C_KT['kt2']       + DIV_D_KT['kt2']
    total_kt3       = DIV_C_KT['kt3']       + DIV_D_KT['kt3']
    total_kt4       = DIV_C_KT['kt4']       + DIV_D_KT['kt4']
    total_kt5       = DIV_C_KT['kt5']       + DIV_D_KT['kt5']
    total_kt6       = DIV_C_KT['kt6']       + DIV_D_KT['kt6']
    pass_pct = round((total_all_clear / total_appeared) * 100, 2) if total_appeared else 0.0

    return {
        'appeared': total_appeared, 'failed': total_failed,
        'all_clear': total_all_clear, 'pass_percent': pass_pct,
        'kt1': total_kt1, 'kt2': total_kt2, 'kt3': total_kt3,
        'kt4': total_kt4, 'kt5': total_kt5, 'kt6': total_kt6,
    }


def seed():
    with app.app_context():
        subjects = aggregate_subjects()
        kt       = aggregate_kt()

        print(f"Seeding {BRANCH} Sem {SEMESTER} {YEAR} (non-autonomous, OVERALL)...")
        print(f"Aggregated subjects: {list(subjects.keys())}")
        print(f"Aggregated KT: {kt}")

        # ── Save subject rows ───────────────────────────────────────────────
        for subject, s in subjects.items():
            existing = GradeReportNonAutonomous.query.filter_by(
                academic_year=YEAR, semester=SEMESTER,
                branch=BRANCH, division='OVERALL', subject=subject
            ).first()
            if existing:
                existing.e_p          = s['e_p']
                existing.d            = s['d']
                existing.c_o          = s['c_o']
                existing.total_pass   = s['total_pass']
                existing.failed       = s['failed']
                existing.appeared     = s['appeared']
                existing.pass_percent = s['pass_percent']
                print(f"  Updated: {subject}")
            else:
                db.session.add(GradeReportNonAutonomous(
                    academic_year=YEAR, semester=SEMESTER,
                    branch=BRANCH, division='OVERALL', subject=subject,
                    e_p=s['e_p'], d=s['d'], c_o=s['c_o'],
                    total_pass=s['total_pass'], failed=s['failed'],
                    appeared=s['appeared'], pass_percent=s['pass_percent'],
                ))
                print(f"  Inserted: {subject}")

        db.session.commit()

        # ── Save ResultSummary ──────────────────────────────────────────────
        existing_summary = ResultSummary.query.filter_by(
            academic_year=YEAR, semester=SEMESTER,
            branch=BRANCH, division='OVERALL'
        ).first()

        if existing_summary:
            existing_summary.appeared     = kt['appeared']
            existing_summary.passed       = kt['all_clear']
            existing_summary.failed       = kt['failed']
            existing_summary.pass_percent = kt['pass_percent']
            existing_summary.kt_all_clear = kt['all_clear']
            existing_summary.kt_1         = kt['kt1']
            existing_summary.kt_2         = kt['kt2']
            existing_summary.kt_3         = kt['kt3']
            existing_summary.kt_4         = kt['kt4']
            existing_summary.kt_5         = kt['kt5']
            existing_summary.kt_6plus     = kt['kt6']
            print("  Updated ResultSummary")
        else:
            db.session.add(ResultSummary(
                academic_year=YEAR, semester=SEMESTER,
                branch=BRANCH, division='OVERALL',
                appeared=kt['appeared'], passed=kt['all_clear'],
                failed=kt['failed'], pass_percent=kt['pass_percent'],
                kt_all_clear=kt['all_clear'],
                kt_1=kt['kt1'], kt_2=kt['kt2'], kt_3=kt['kt3'],
                kt_4=kt['kt4'], kt_5=kt['kt5'], kt_6plus=kt['kt6'],
            ))
            print("  Inserted ResultSummary")

        db.session.commit()
        print("\n✅ Seeding complete!")


if __name__ == "__main__":
    seed()