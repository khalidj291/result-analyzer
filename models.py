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
    # For non-autonomous previous year these stay NULL (shown as N/A in comparison sheet)
    kt_all_clear = db.Column(db.Integer, nullable=True)
    kt_1         = db.Column(db.Integer, nullable=True)
    kt_2         = db.Column(db.Integer, nullable=True)
    kt_3         = db.Column(db.Integer, nullable=True)
    kt_4         = db.Column(db.Integer, nullable=True)
    kt_5plus     = db.Column(db.Integer, nullable=True)