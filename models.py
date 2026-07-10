from flask_sqlalchemy import SQLAlchemy

db = SQLAlchemy()


class GradeReportAutonomous(db.Model):
    __tablename__ = 'grade_report_autonomous'

    id            = db.Column(db.Integer, primary_key=True)
    academic_year = db.Column(db.String(10), nullable=False)
    semester      = db.Column(db.Integer, nullable=False)
    branch        = db.Column(db.String(10), nullable=False)
    division      = db.Column(db.String(10), nullable=False)
    subject       = db.Column(db.String(100), nullable=False)

    e_p          = db.Column(db.Integer, default=0)
    d            = db.Column(db.Integer, default=0)
    c_o          = db.Column(db.Integer, default=0)
    total_pass   = db.Column(db.Integer, default=0)
    failed       = db.Column(db.Integer, default=0)
    appeared     = db.Column(db.Integer, default=0)
    pass_percent = db.Column(db.Float, default=0.0)


class GradeReportNonAutonomous(db.Model):
    __tablename__ = 'grade_report_non_autonomous'

    id            = db.Column(db.Integer, primary_key=True)
    academic_year = db.Column(db.String(10), nullable=False)
    semester      = db.Column(db.Integer, nullable=False)
    branch        = db.Column(db.String(10), nullable=False)
    division      = db.Column(db.String(10), nullable=False)
    subject       = db.Column(db.String(100), nullable=False)

    e_p          = db.Column(db.Integer, default=0)
    d            = db.Column(db.Integer, default=0)
    c_o          = db.Column(db.Integer, default=0)
    total_pass   = db.Column(db.Integer, default=0)
    failed       = db.Column(db.Integer, default=0)
    appeared     = db.Column(db.Integer, default=0)
    pass_percent = db.Column(db.Float, default=0.0)


class ResultSummary(db.Model):
    __tablename__ = 'result_summary'

    id            = db.Column(db.Integer, primary_key=True)
    academic_year = db.Column(db.String(10), nullable=False)
    semester      = db.Column(db.Integer, nullable=False)
    branch        = db.Column(db.String(10), nullable=False)
    division      = db.Column(db.String(10), nullable=False)

    appeared     = db.Column(db.Integer, default=0)
    passed       = db.Column(db.Integer, default=0)
    failed       = db.Column(db.Integer, default=0)
    pass_percent = db.Column(db.Float, default=0.0)

    # KT breakdown — populated for autonomous years only
    # For non-autonomous previous year data these stay NULL (shown as N/A)
    kt_all_clear = db.Column(db.Integer, nullable=True)
    kt_1         = db.Column(db.Integer, nullable=True)
    kt_2         = db.Column(db.Integer, nullable=True)
    kt_3         = db.Column(db.Integer, nullable=True)
    kt_4         = db.Column(db.Integer, nullable=True)
    kt_5         = db.Column(db.Integer, nullable=True)
    kt_6plus     = db.Column(db.Integer, nullable=True)


class StudentMDMTrack(db.Model):
    """
    Stores each student's chosen MDM (Multidisciplinary Minor) track.

    Populated once at Sem 4 from the MDM mapping Excel uploaded by the teacher.
    Used automatically for Sem 5, 6, 7 — no re-upload needed.

    academic_year here is the year the student STARTED the minor (i.e. their
    Sem 4 year, e.g. '2025-26'). This stays fixed across all 4 semesters
    so we can always look up the track regardless of which sem is being processed.
    """
    __tablename__ = 'student_mdm_track'

    id            = db.Column(db.Integer, primary_key=True)
    rollno        = db.Column(db.String(20), nullable=False)
    branch        = db.Column(db.String(10), nullable=False)
    minor_code    = db.Column(db.String(20), nullable=False)   # e.g. 'MDMC4021'
    minor_name    = db.Column(db.String(100), nullable=False)  # e.g. 'Statistical Foundation for Data Science'
    academic_year = db.Column(db.String(10), nullable=False)   # Sem 4 start year, e.g. '2025-26'

    __table_args__ = (
        db.UniqueConstraint('rollno', 'branch', 'academic_year',
                            name='uq_student_mdm_track'),
    )