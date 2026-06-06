"""
Main Flask application entry point.
"""

import os
import uuid
import tempfile
from io import BytesIO

from flask import (Flask, render_template, request, session,
                   redirect, url_for, send_file, flash, jsonify)
from flask_sqlalchemy import SQLAlchemy
from dotenv import load_dotenv

from models import db, GradeReportAutonomous, ResultSummary
from parser.sheet_parser   import parse_sheet
from parser.reexam_merger  import merge_reexam
from logic.division_splitter import split_by_prn_lists
from logic.result_analysis   import analyze_division
from logic.toppers           import get_overall_toppers, get_subject_toppers
from output.build_excel      import build_excel
from models import db, GradeReportAutonomous, GradeReportNonAutonomous, ResultSummary

import openpyxl

load_dotenv()

UPLOAD_TEMP_DIR = tempfile.gettempdir()
SESSION_DIR = os.path.join(tempfile.gettempdir(), "result_analyzer_sessions")
os.makedirs(SESSION_DIR, exist_ok=True)


def create_app():
    app = Flask(__name__)

    app.secret_key = os.environ.get("SECRET_KEY", "dev-secret-change-me")

    # Server-side filesystem sessions (no 4KB cookie limit)
    app.config["SESSION_TYPE"]       = "filesystem"
    app.config["SESSION_FILE_DIR"]   = SESSION_DIR
    app.config["SESSION_PERMANENT"]  = False
    app.config["SESSION_USE_SIGNER"] = True

    from flask_session import Session
    Session(app)

    db_user = os.environ.get("DB_USER", "postgres")
    db_pass = os.environ.get("DB_PASS", "")
    db_host = os.environ.get("DB_HOST", "localhost")
    db_name = os.environ.get("DB_NAME", "result_analyzer")

    app.config["SQLALCHEMY_DATABASE_URI"] = (
        f"postgresql://{db_user}:{db_pass}@{db_host}/{db_name}"
    )
    app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
    app.config["MAX_CONTENT_LENGTH"] = 32 * 1024 * 1024

    db.init_app(app)

    with app.app_context():
        db.create_all()

    @app.route("/", methods=["GET", "POST"])
    def index():
        if request.method == "POST":
            try:
                _handle_form(request)
                return redirect(url_for("process"))
            except Exception as e:
                import traceback
                traceback.print_exc()
                flash(f"Error processing form: {str(e)}", "error")
                return redirect(url_for("index"))
        return render_template("form.html")

    @app.route("/process")
    def process():
        return render_template("index.html")

    @app.route("/convert_excel", methods=["POST"])
    def convert_excel():
        try:
            result_file, filename = _run_pipeline()
            return send_file(
                result_file,
                as_attachment=True,
                download_name=filename,
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception as e:
            import traceback
            traceback.print_exc()
            return jsonify({"error": str(e)}), 500
    @app.route("/upload_previous", methods=["GET", "POST"])

    def upload_previous():
        if request.method == "POST":
            try:
                _handle_previous_upload(request)
                flash("Previous year data saved successfully.", "success")
            except Exception as e:
                import traceback
                traceback.print_exc()
                flash(f"Error: {str(e)}", "error")
        return render_template("upload_previous.html")

    return app


def _handle_form(request):
    session['year']     = request.form.get("year", "").strip()
    session['semester'] = int(request.form.get("semester", 3))
    session['branch']   = request.form.get("branch", "").strip().upper()

    no_of_div = int(request.form.get("no_of_divisions", 1))
    session['no_of_divisions'] = no_of_div

    divisions_prn = []
    for i in range(1, no_of_div + 1):
        div_name = request.form.get(f"division_{i}_name", f"DIV{i}").strip().upper()
        prn_file = request.files.get(f"prn_file_{i}")
        prns = []
        if prn_file and prn_file.filename:
            prns = _read_prn_file(prn_file.read())
        divisions_prn.append({"division_name": div_name, "prns": prns})
    session['divisions_prn'] = divisions_prn

    num_theory    = int(request.form.get("num_theory", 5))
    num_practical = int(request.form.get("num_practical", 5))
    num_elective  = int(request.form.get("num_elective", 1))
    total_subjects = num_theory + num_practical + num_elective

    subjects = []
    for i in range(1, total_subjects + 1):
        name = request.form.get(f"subject_{i}", f"Subject {i}").strip()
        is_elective = (i > num_theory + num_practical)
        subjects.append({"subject": name, "is_elective": is_elective})
    session['subjects'] = subjects

    for i in range(1, no_of_div + 1):
        teachers = []
        for j in range(1, total_subjects + 1):
            t = request.form.get(f"teacher_div{i}_{j}", "").strip()
            teachers.append(t)
        session[f'teachers_div{i}'] = teachers

    main_file = request.files.get("main_excel")
    if not main_file or not main_file.filename:
        raise ValueError("Main exam Excel file is required.")
    main_tmp = os.path.join(UPLOAD_TEMP_DIR, f"main_{uuid.uuid4().hex}.xlsx")
    main_file.save(main_tmp)
    session['main_excel_path'] = main_tmp

    reexam_file = request.files.get("reexam_excel")
    if reexam_file and reexam_file.filename:
        reexam_tmp = os.path.join(UPLOAD_TEMP_DIR, f"reexam_{uuid.uuid4().hex}.xlsx")
        reexam_file.save(reexam_tmp)
        session['reexam_excel_path'] = reexam_tmp
    else:
        session.pop('reexam_excel_path', None)


def _read_prn_file(file_bytes):
    try:
        wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        ws = wb.active
        prns = []
        for row in ws.iter_rows(values_only=True):
            for cell in row:
                if cell is not None:
                    val = str(cell).strip()
                    if val and val.upper() not in ('ROLLNO', 'PRN', 'SR NO', ''):
                        prns.append(val)
        return prns
    except Exception:
        return []


def _run_pipeline():
    year      = session['year']
    semester  = session['semester']
    branch    = session['branch']
    subjects  = session['subjects']
    divisions_prn = session['divisions_prn']
    no_of_div = session['no_of_divisions']

    main_path = session.get('main_excel_path')
    if not main_path or not os.path.exists(main_path):
        raise ValueError("Main exam file not found. Please re-upload and try again.")
    students, courses = parse_sheet(main_path)

    reexam_path = session.get('reexam_excel_path')
    if reexam_path and os.path.exists(reexam_path):
        students = merge_reexam(students, reexam_path)

    division_map = split_by_prn_lists(students, divisions_prn)

    division_results = {}
    for i, (div_name, div_students) in enumerate(division_map.items(), start=1):
        teachers = session.get(f'teachers_div{i}', [''] * len(subjects))
        subject_results, summary = analyze_division(div_students, subjects, teachers)
        division_results[div_name] = (subject_results, summary)

    teachers_overall = session.get('teachers_div1', [''] * len(subjects))
    overall_sr, overall_sum = analyze_division(students, subjects, teachers_overall)
    overall_results = (overall_sr, overall_sum)

    _save_to_db(year, semester, branch, division_results, overall_results)

    prev_year = _get_prev_year(year)
    prev_autonomous = GradeReportAutonomous.query.filter_by(
        academic_year=prev_year, semester=semester,
        branch=branch, division='OVERALL'
    ).all()

    prev_non_autonomous = []
    if not prev_autonomous:
        prev_non_autonomous = GradeReportNonAutonomous.query.filter_by(
            academic_year=prev_year, semester=semester,
            branch=branch, division='OVERALL'
        ).all()
        
    prev_overall_summary = ResultSummary.query.filter_by(
    academic_year=prev_year, semester=semester,
    branch=branch, division='OVERALL'
    ).first()

    overall_toppers = get_overall_toppers(students)
    subject_toppers = get_subject_toppers(students, subjects)

    excel_buffer = build_excel(
        semester=semester,
        branch=branch,
        year=year,
        division_results=division_results,
        overall_results=overall_results,
        overall_toppers=overall_toppers,
        subject_toppers=subject_toppers,
        prev_autonomous=prev_autonomous,
        prev_non_autonomous=prev_non_autonomous,
        overall_summary=overall_sum,               # ← add this
        prev_overall_summary=prev_overall_summary,
    )

    filename = f"Result_{branch}_Sem{semester}_{year}.xlsx"
    return excel_buffer, filename


def _save_to_db(year, semester, branch, division_results, overall_results):
    def _upsert_grade(div_name, sr):
        existing = GradeReportAutonomous.query.filter_by(
            academic_year=year, semester=semester, branch=branch,
            division=div_name, subject=sr['subject_name']
        ).first()
        if existing:
            existing.e_p = sr['e_p']; existing.d = sr['d']; existing.c_o = sr['c_o']
            existing.total_pass = sr['total_pass']; existing.failed = sr['failed']
            existing.appeared = sr['appeared']; existing.pass_percent = sr['pass_percent']
        else:
            db.session.add(GradeReportAutonomous(
                academic_year=year, semester=semester, branch=branch,
                division=div_name, subject=sr['subject_name'],
                e_p=sr['e_p'], d=sr['d'], c_o=sr['c_o'],
                total_pass=sr['total_pass'], failed=sr['failed'],
                appeared=sr['appeared'], pass_percent=sr['pass_percent'],
            ))

    def _upsert_summary(div_name, summary):
        kt = summary.get('kt_summary', {})
        existing = ResultSummary.query.filter_by(
            academic_year=year, semester=semester, branch=branch, division=div_name
        ).first()
        if existing:
            existing.appeared     = summary['appeared']
            existing.passed       = summary['passed']
            existing.failed       = summary['failed']
            existing.pass_percent = summary['pass_percent']
            existing.kt_all_clear = kt.get('all_clear')
            existing.kt_1         = kt.get('kt_1')
            existing.kt_2         = kt.get('kt_2')
            existing.kt_3         = kt.get('kt_3')
            existing.kt_4         = kt.get('kt_4')
            existing.kt_5plus     = kt.get('kt_5plus')
        else:
            db.session.add(ResultSummary(
                academic_year=year, semester=semester, branch=branch, division=div_name,
                appeared=summary['appeared'], passed=summary['passed'],
                failed=summary['failed'],     pass_percent=summary['pass_percent'],
                kt_all_clear=kt.get('all_clear'),
                kt_1=kt.get('kt_1'),
                kt_2=kt.get('kt_2'),
                kt_3=kt.get('kt_3'),
                kt_4=kt.get('kt_4'),
                kt_5plus=kt.get('kt_5plus'),
            ))

    for div_name, (subject_results, summary) in division_results.items():
        for sr in subject_results:
            _upsert_grade(div_name, sr)
        _upsert_summary(div_name, summary)

    overall_sr, overall_sum = overall_results
    for sr in overall_sr:
        _upsert_grade('OVERALL', sr)
    _upsert_summary('OVERALL', overall_sum)

    db.session.commit()

    def _upsert_summary(div_name, summary):
        existing = ResultSummary.query.filter_by(
            academic_year=year, semester=semester, branch=branch, division=div_name
        ).first()
        if existing:
            existing.appeared = summary['appeared']; existing.passed = summary['passed']
            existing.failed = summary['failed']; existing.pass_percent = summary['pass_percent']
        else:
            db.session.add(ResultSummary(
                academic_year=year, semester=semester, branch=branch, division=div_name,
                appeared=summary['appeared'], passed=summary['passed'],
                failed=summary['failed'], pass_percent=summary['pass_percent'],
            ))

    for div_name, (subject_results, summary) in division_results.items():
        for sr in subject_results:
            _upsert_grade(div_name, sr)
        _upsert_summary(div_name, summary)

    overall_sr, overall_sum = overall_results
    for sr in overall_sr:
        _upsert_grade('OVERALL', sr)
    _upsert_summary('OVERALL', overall_sum)

    db.session.commit()


def _handle_previous_upload(request):
    year     = request.form.get("year", "").strip()
    semester = int(request.form.get("semester", 3))
    branch   = request.form.get("branch", "").strip().upper()

    prev_file = request.files.get("prev_excel")
    if not prev_file or not prev_file.filename:
        raise ValueError("Please upload an Excel file.")

    wb = openpyxl.load_workbook(BytesIO(prev_file.read()), data_only=True)
    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))

    saved        = 0
    # We accumulate KT rows across all divisions and sum them for OVERALL
    kt_rows      = []   # list of (appeared, failed, all_clear, kt1, kt2, kt3, kt4, kt5)
    expect_kt    = False  # True when we've just seen an 'Appeared' header row

    # Track subject data — use subject name as key, accumulate across divisions
    subject_map  = {}   # subject_name -> {e_p, d, c_o, total_pass, failed, appeared, pass_pct}

    for row in all_rows:
        col0 = str(row[0]).strip() if row[0] is not None else ''
        col1 = str(row[1]).strip() if row[1] is not None else ''

        # ── Detect KT header row ──────────────────────────────────────────
        if col0.lower() == 'appeared' and col1.lower() == 'failed':
            expect_kt = True
            continue

        # ── Detect KT data row (External only — skip Internal) ────────────
        if expect_kt:
            col8 = str(row[8]).strip() if row[8] is not None else ''
            if col8.lower() == 'internal':
                expect_kt = False
                continue
            try:
                appeared   = int(row[0])
                failed     = int(row[1]) if row[1] is not None else 0
                all_clear  = int(row[2]) if row[2] is not None else 0
                kt1        = int(row[3]) if row[3] is not None else 0
                kt2        = int(row[4]) if row[4] is not None else 0
                kt3        = int(row[5]) if row[5] is not None else 0
                kt4        = int(row[6]) if row[6] is not None else 0
                kt5        = int(row[7]) if row[7] is not None else 0
                kt_rows.append((appeared, failed, all_clear, kt1, kt2, kt3, kt4, kt5))
                expect_kt = False
                continue
            except (ValueError, TypeError):
                expect_kt = False
                continue

        # ── Skip header/label/blank rows ──────────────────────────────────
        if not col0 or col0.lower() in ('subject', 'none', '', 'appeared'):
            continue

        # ── Subject data row ──────────────────────────────────────────────
        try:
            e_p        = int(row[2]) if row[2] is not None else 0
            d          = int(row[3]) if row[3] is not None else 0
            c_o        = int(row[4]) if row[4] is not None else 0
            total_pass = int(row[5]) if row[5] is not None else 0
            failed     = int(row[6]) if row[6] is not None else 0
            appeared   = int(row[7]) if row[7] is not None else 0
            pass_pct   = float(row[8]) if row[8] is not None else 0.0
        except (ValueError, TypeError):
            continue

        subject = col0

        # Accumulate across divisions (same subject appears once per division)
        if subject in subject_map:
            s = subject_map[subject]
            s['e_p']        += e_p
            s['d']          += d
            s['c_o']        += c_o
            s['total_pass'] += total_pass
            s['failed']     += failed
            s['appeared']   += appeared
            s['pass_pct']    = round(
                (s['total_pass'] / s['appeared']) * 100, 2
            ) if s['appeared'] > 0 else 0.0
        else:
            subject_map[subject] = {
                'e_p': e_p, 'd': d, 'c_o': c_o,
                'total_pass': total_pass, 'failed': failed,
                'appeared': appeared, 'pass_pct': pass_pct,
            }

    # ── Save subject rows to GradeReportNonAutonomous ─────────────────────
    for subject, s in subject_map.items():
        existing = GradeReportNonAutonomous.query.filter_by(
            academic_year=year, semester=semester,
            branch=branch, division='OVERALL', subject=subject
        ).first()
        if existing:
            existing.e_p = s['e_p']; existing.d = s['d']; existing.c_o = s['c_o']
            existing.total_pass = s['total_pass']; existing.failed = s['failed']
            existing.appeared = s['appeared']; existing.pass_percent = s['pass_pct']
        else:
            db.session.add(GradeReportNonAutonomous(
                academic_year=year, semester=semester,
                branch=branch, division='OVERALL', subject=subject,
                e_p=s['e_p'], d=s['d'], c_o=s['c_o'],
                total_pass=s['total_pass'], failed=s['failed'],
                appeared=s['appeared'], pass_percent=s['pass_pct'],
            ))
        saved += 1

    db.session.commit()

    if saved == 0:
        raise ValueError("No subject rows found. Check the file format.")

    # ── Save ResultSummary with aggregated KT data ────────────────────────
    if kt_rows:
        total_appeared  = sum(r[0] for r in kt_rows)
        total_failed    = sum(r[1] for r in kt_rows)
        total_all_clear = sum(r[2] for r in kt_rows)
        total_kt1       = sum(r[3] for r in kt_rows)
        total_kt2       = sum(r[4] for r in kt_rows)
        total_kt3       = sum(r[5] for r in kt_rows)
        total_kt4       = sum(r[6] for r in kt_rows)
        total_kt5       = sum(r[7] for r in kt_rows)
        pass_pct        = round((total_all_clear / total_appeared) * 100, 2) if total_appeared else 0.0

        existing_summary = ResultSummary.query.filter_by(
            academic_year=year, semester=semester,
            branch=branch, division='OVERALL'
        ).first()
        if existing_summary:
            existing_summary.appeared     = total_appeared
            existing_summary.passed       = total_all_clear
            existing_summary.failed       = total_failed
            existing_summary.pass_percent = pass_pct
            existing_summary.kt_all_clear = total_all_clear
            existing_summary.kt_1         = total_kt1
            existing_summary.kt_2         = total_kt2
            existing_summary.kt_3         = total_kt3
            existing_summary.kt_4         = total_kt4
            existing_summary.kt_5plus     = total_kt5
        else:
            db.session.add(ResultSummary(
                academic_year=year, semester=semester,
                branch=branch, division='OVERALL',
                appeared=total_appeared,
                passed=total_all_clear,
                failed=total_failed,
                pass_percent=pass_pct,
                kt_all_clear=total_all_clear,
                kt_1=total_kt1,
                kt_2=total_kt2,
                kt_3=total_kt3,
                kt_4=total_kt4,
                kt_5plus=total_kt5,
            ))
        db.session.commit()

def _get_prev_year(year_str):
    try:
        parts = year_str.split('-')
        start = int(parts[0]) - 1
        end   = int(parts[1]) - 1
        return f"{start}-{str(end).zfill(2)}"
    except Exception:
        return ""