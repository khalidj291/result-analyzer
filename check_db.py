from app import create_app
from models import ResultSummary, GradeReportNonAutonomous

app = create_app()
with app.app_context():
    print("=== ResultSummary table ===")
    rows = ResultSummary.query.all()
    if not rows:
        print("EMPTY — no rows at all")
    for r in rows:
        print(f"year={r.academic_year} sem={r.semester} branch={r.branch} div={r.division} "
              f"appeared={r.appeared} failed={r.failed} passed={r.passed} "
              f"kt_all_clear={r.kt_all_clear} kt_1={r.kt_1} kt_2={r.kt_2} "
              f"kt_3={r.kt_3} kt_4={r.kt_4} kt_5plus={r.kt_5plus}")

    print()
    print("=== GradeReportNonAutonomous table ===")
    rows2 = GradeReportNonAutonomous.query.all()
    if not rows2:
        print("EMPTY — no rows at all")
    for r in rows2:
        print(f"year={r.academic_year} sem={r.semester} branch={r.branch} "
              f"div={r.division} subject={r.subject} appeared={r.appeared}")