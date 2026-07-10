"""
Main Flask application entry point.
"""
import re
import os
import uuid
import tempfile
from io import BytesIO

from flask import (Flask, render_template, request, session,
                   redirect, url_for, send_file, flash, jsonify)
from flask_sqlalchemy import SQLAlchemy
from dotenv import load_dotenv

from models import db, GradeReportAutonomous, GradeReportNonAutonomous, ResultSummary, StudentMDMTrack
from parser.sheet_parser   import parse_sheet
from parser.reexam_merger  import merge_reexam
from parser.mdm_mapper     import parse_mdm_mapping, get_subject_for_semester
from logic.division_splitter import split_by_prn_lists
from logic.result_analysis   import analyze_division
from logic.toppers           import get_overall_toppers, get_subject_toppers
from output.build_excel      import build_excel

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
    @app.route("/instructions")
    def instructions():
        return render_template("instructions.html")

    @app.route("/about")
    def about():
        return render_template("about.html")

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


# ─────────────────────────────────────────────────────────────────────────────
# Form handler
# ─────────────────────────────────────────────────────────────────────────────

def _handle_form(request):
    # ── Year validation ─────────────────────────────────────────────────────
    year_val = request.form.get("year", "").strip()
    if not re.match(r'^\d{4}-\d{2}$', year_val):
        raise ValueError("Year must be in format YYYY-YY, e.g. 2025-26")
    session['year'] = year_val

    session['semester'] = int(request.form.get("semester", 3))
    session['branch']   = request.form.get("branch", "").strip().upper()

    no_of_div = int(request.form.get("no_of_divisions", 1))
    session['no_of_divisions'] = no_of_div

    # ── Roll list upload (auto-splits divisions) ───────────────────────────
    roll_list_file = request.files.get("roll_list_excel")
    if roll_list_file and roll_list_file.filename:
        divisions_prn = _parse_roll_list(roll_list_file.read())
    else:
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

    # MDM is always one of the theory slots — store which 1-based slot it is.
    # The form sends mdm_course_index (e.g. "5"). If blank or 0, MDM is disabled.
    mdm_course_index_raw = request.form.get("mdm_course_index", "").strip()
    mdm_course_index = int(mdm_course_index_raw) if mdm_course_index_raw.isdigit() else 0
    session['mdm_course_index'] = mdm_course_index  # 0 = not applicable this semester

    session['num_theory']    = num_theory
    session['num_practical'] = num_practical
    session['num_elective']  = num_elective

    # ── Subject names (fallback to "Subject N" if blank) ──────────────────
    subjects = []
    for i in range(1, total_subjects + 1):
        name = request.form.get(f"subject_{i}", "").strip()
        if not name:
            name = f"Subject {i}"
        is_elective = (i > num_theory + num_practical)
        subjects.append({"subject": name, "is_elective": is_elective})
    session['subjects'] = subjects

    for i in range(1, no_of_div + 1):
        teachers = []
        for j in range(1, total_subjects + 1):
            t = request.form.get(f"teacher_div{i}_{j}", "").strip()
            teachers.append(t)
        session[f'teachers_div{i}'] = teachers

    # ── Main exam Excel ────────────────────────────────────────────────────
    main_file = request.files.get("main_excel")
    if not main_file or not main_file.filename:
        raise ValueError("Main exam Excel file is required.")
    orig_ext = os.path.splitext(main_file.filename)[-1].lower()  # .xls or .xlsx
    main_tmp = os.path.join(UPLOAD_TEMP_DIR, f"main_{uuid.uuid4().hex}{orig_ext}")
    main_file.save(main_tmp)
    session['main_excel_path'] = main_tmp

    # ── Reexam Excel (optional) ────────────────────────────────────────────
    reexam_file = request.files.get("reexam_excel")
    if reexam_file and reexam_file.filename:
        orig_ext_re = os.path.splitext(reexam_file.filename)[-1].lower()
        reexam_tmp = os.path.join(UPLOAD_TEMP_DIR, f"reexam_{uuid.uuid4().hex}{orig_ext_re}")
        reexam_file.save(reexam_tmp)
        session['reexam_excel_path'] = reexam_tmp
    else:
        session.pop('reexam_excel_path', None)

    # ── MDM mapping Excel (required if mdm_course_index > 0) ──────────────
    # For Sem 4: teacher uploads the mapping file → we save it to disk AND
    #            persist every student's track to the DB for future semesters.
    # For Sem 5+: no upload needed — we rebuild the mapping from the DB.
    mdm_file = request.files.get("mdm_excel")
    if mdm_course_index > 0:
        semester  = session['semester']
        branch    = session['branch']
        year      = session['year']

        if mdm_file and mdm_file.filename:
            mdm_tmp = os.path.join(UPLOAD_TEMP_DIR, f"mdm_{uuid.uuid4().hex}.xlsx")
            mdm_file_bytes = mdm_file.read()
            with open(mdm_tmp, 'wb') as f:
                f.write(mdm_file_bytes)
            session['mdm_excel_path'] = mdm_tmp

            # Validate the file actually has readable students BEFORE saving
            # to DB, so a malformed file doesn't silently write nothing.
            mapping_check, _ = parse_mdm_mapping(mdm_file_bytes, semester=4)
            mapping_check.pop('__duplicates__', None)
            if not mapping_check or len(mapping_check) == 0:
                raise ValueError(
                    "Could not read any students from the MDM file. "
                    "Check that it has a 'Roll Number' column header."
                )

            # Persist tracks to DB so Sem 5/6/7 don't need a re-upload.
            _save_mdm_tracks_to_db(mdm_file_bytes, branch, year)

        else:
            # No file uploaded — try to load the mapping from DB (Sem 5/6/7)
            session.pop('mdm_excel_path', None)
    else:
        session.pop('mdm_excel_path', None)


# ─────────────────────────────────────────────────────────────────────────────
# MDM DB persistence
# ─────────────────────────────────────────────────────────────────────────────

def _save_mdm_tracks_to_db(file_bytes, branch, academic_year):
    """
    Parse the MDM mapping file and upsert each student's track into
    the student_mdm_track table.

    Called once at Sem 4 upload time. Idempotent — safe to call again
    if the teacher re-uploads a corrected file.
    """
    mapping, _groups = parse_mdm_mapping(file_bytes, semester=4)

    for rollno, info in mapping.items():
        if rollno == '__duplicates__':
            continue
        existing = StudentMDMTrack.query.filter_by(
            rollno=rollno, branch=branch, academic_year=academic_year
        ).first()
        if existing:
            existing.minor_code = info['course_code']
            existing.minor_name = info['course_name']
        else:
            db.session.add(StudentMDMTrack(
                rollno        = rollno,
                branch        = branch,
                minor_code    = info['course_code'],
                minor_name    = info['course_name'],
                academic_year = academic_year,
            ))

    db.session.commit()


def _load_mdm_mapping_from_db(branch, academic_year, semester):
    """
    Reconstruct the mdm_mapping dict from the student_mdm_track DB table.

    Used for Sem 5/6/7 when no mapping file is uploaded — the teacher
    uploaded it once at Sem 4 and it's stored permanently.

    Returns (mapping, groups) in the same format as parse_mdm_mapping().
    """
    records = StudentMDMTrack.query.filter_by(
        branch=branch, academic_year=academic_year
    ).all()

    if not records:
        return {}, []

    mapping = {}
    seen_codes = {}

    for rec in records:
        subject_name = get_subject_for_semester(rec.minor_code, semester)
        mapping[rec.rollno.strip().upper()] = {
            'course_code': rec.minor_code,
            'course_name': subject_name,
            'sheet':       rec.minor_code,
        }
        if rec.minor_code not in seen_codes:
            seen_codes[rec.minor_code] = subject_name

    groups = [(code, name) for code, name in sorted(seen_codes.items())]
    return mapping, groups


# ─────────────────────────────────────────────────────────────────────────────
# Roll list / PRN helpers
# ─────────────────────────────────────────────────────────────────────────────

def _parse_roll_list(file_bytes):
    """
    Parses a roll list Excel with ROLLNO (col 2) and DIVISION (col 3) — 0-based.
    Returns divisions_prn list:
      [{'division_name': 'C', 'prns': ['225A1001', ...]}, ...]
    """
    try:
        wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
        ws = wb.active
        div_map = {}

        for row in ws.iter_rows(values_only=True):
            if row[2] is None or row[3] is None:
                continue
            rollno = str(row[2]).strip()
            div    = str(row[3]).strip().upper()
            if rollno.upper() in ('ROLLNO', 'ROLL NO', 'PRN', '') or div in ('DIVISION', ''):
                continue
            div_map.setdefault(div, []).append(rollno)

        return [
            {'division_name': div_name, 'prns': div_map[div_name]}
            for div_name in sorted(div_map.keys())
        ] or []
    except Exception:
        return []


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


# ─────────────────────────────────────────────────────────────────────────────
# Pipeline
# ─────────────────────────────────────────────────────────────────────────────

def _run_pipeline():
    # ── Guard against expired/missing session ─────────────────────────────
    required_keys = ['year', 'semester', 'branch', 'subjects',
                     'divisions_prn', 'no_of_divisions', 'main_excel_path']
    missing = [k for k in required_keys if k not in session]
    if missing:
        raise ValueError(
            "Session expired or incomplete. Please go back to the form and resubmit."
        )

    year      = session['year']
    semester  = session['semester']
    branch    = session['branch']
    subjects  = session['subjects']
    divisions_prn    = session['divisions_prn']
    no_of_div        = session['no_of_divisions']
    num_theory       = session.get('num_theory', 5)
    mdm_course_index = session.get('mdm_course_index', 0)

    # ── Parse main exam sheet ──────────────────────────────────────────────
    main_path = session.get('main_excel_path')
    if not main_path or not os.path.exists(main_path):
        raise ValueError("Main exam file not found. Please go back and re-upload.")
    students, courses = parse_sheet(main_path)

    if not students:
        raise ValueError("No student data found in the uploaded Excel. Check the file format.")

    # ── Merge reexam ───────────────────────────────────────────────────────
    reexam_path = session.get('reexam_excel_path')
    if reexam_path and os.path.exists(reexam_path):
        students = merge_reexam(students, reexam_path)

    # ── Resolve MDM mapping ────────────────────────────────────────────────
    mdm_mapping = None
    mdm_groups  = None

    if mdm_course_index > 0:
        mdm_excel_path = session.get('mdm_excel_path')

        if mdm_excel_path and os.path.exists(mdm_excel_path):
            # Sem 4: mapping file was uploaded this session
            with open(mdm_excel_path, 'rb') as f:
                mdm_file_bytes = f.read()
            mdm_mapping, mdm_groups = parse_mdm_mapping(mdm_file_bytes, semester=semester)
        else:
            # Sem 5/6/7: rebuild from DB using the Sem 4 start year
            sem4_start_year = _get_sem4_start_year(year, semester)
            mdm_mapping, mdm_groups = _load_mdm_mapping_from_db(
                branch, sem4_start_year, semester
            )

        if not mdm_mapping:
            print(f"WARNING: No MDM mapping found for {branch} {year} Sem {semester}. "
                  f"MDM slot will be treated as a single subject.")
            mdm_course_index = 0

    # ── Split students by division ─────────────────────────────────────────
    division_map = split_by_prn_lists(students, divisions_prn)

    if not division_map:
        raise ValueError("No students could be assigned to any division. Check the roll list.")

    # ── Analyze each division ──────────────────────────────────────────────
    division_results = {}
    for i, (div_name, div_students) in enumerate(division_map.items(), start=1):
        teachers = session.get(f'teachers_div{i}', [''] * len(subjects))
        subject_results, summary = analyze_division(
            div_students, subjects, teachers,
            num_theory       = num_theory,
            mdm_course_index = mdm_course_index or None,
            mdm_mapping      = mdm_mapping,
            mdm_groups       = mdm_groups,
        )
        division_results[div_name] = (subject_results, summary)

    # ── Overall (all divisions combined) ───────────────────────────────────
    teachers_overall = session.get('teachers_div1', [''] * len(subjects))
    overall_sr, overall_sum = analyze_division(
        students, subjects, teachers_overall,
        num_theory       = num_theory,
        mdm_course_index = mdm_course_index or None,
        mdm_mapping      = mdm_mapping,
        mdm_groups       = mdm_groups,
    )
    overall_results = (overall_sr, overall_sum)

    # ── Save to DB ─────────────────────────────────────────────────────────
    _save_to_db(year, semester, branch, division_results, overall_results)

    # ── Fetch previous year for comparison ─────────────────────────────────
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

    # ── Toppers ────────────────────────────────────────────────────────────
    overall_toppers = get_overall_toppers(students)
    subject_toppers = get_subject_toppers(
        students, subjects,
        mdm_course_index = mdm_course_index or None,
        mdm_mapping      = mdm_mapping,
        mdm_groups       = mdm_groups,
    )

    # ── Build Excel output ─────────────────────────────────────────────────
    excel_buffer = build_excel(
        semester         = semester,
        branch           = branch,
        year             = year,
        division_results = division_results,
        overall_results  = overall_results,
        overall_toppers  = overall_toppers,
        subject_toppers  = subject_toppers,
        prev_autonomous      = prev_autonomous,
        prev_non_autonomous  = prev_non_autonomous,
        overall_summary      = overall_sum,
        prev_overall_summary = prev_overall_summary,
    )

    filename = f"Result_{branch}_Sem{semester}_{year}.xlsx"
    return excel_buffer, filename


def _get_sem4_start_year(current_year, semester):
    """
    Given the current academic year and semester, derive the year
    the student's MDM track was first registered (always Sem 4).

    Example: current_year='2026-27', semester=5 → '2025-26'
             current_year='2025-26', semester=4 → '2025-26'
    """
    try:
        parts = current_year.split('-')
        start = int(parts[0])
        end_short = parts[1]
        sems_back  = semester - 4
        sem4_start = start - sems_back
        sem4_end   = int(end_short) - sems_back
        return f"{sem4_start}-{str(sem4_end).zfill(2)}"
    except Exception:
        return current_year


# ─────────────────────────────────────────────────────────────────────────────
# DB save
# ─────────────────────────────────────────────────────────────────────────────

def _save_to_db(year, semester, branch, division_results, overall_results):

    def _upsert_grade(div_name, sr):
        existing = GradeReportAutonomous.query.filter_by(
            academic_year=year, semester=semester, branch=branch,
            division=div_name, subject=sr['subject_name']
        ).first()
        if existing:
            existing.e_p          = sr['e_p']
            existing.d            = sr['d']
            existing.c_o          = sr['c_o']
            existing.total_pass   = sr['total_pass']
            existing.failed       = sr['failed']
            existing.appeared     = sr['appeared']
            existing.pass_percent = sr['pass_percent']
        else:
            db.session.add(GradeReportAutonomous(
                academic_year = year,
                semester      = semester,
                branch        = branch,
                division      = div_name,
                subject       = sr['subject_name'],
                e_p           = sr['e_p'],
                d             = sr['d'],
                c_o           = sr['c_o'],
                total_pass    = sr['total_pass'],
                failed        = sr['failed'],
                appeared      = sr['appeared'],
                pass_percent  = sr['pass_percent'],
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
            existing.kt_5         = kt.get('kt_5')
            existing.kt_6plus     = kt.get('kt_6plus')
        else:
            db.session.add(ResultSummary(
                academic_year = year,
                semester      = semester,
                branch        = branch,
                division      = div_name,
                appeared      = summary['appeared'],
                passed        = summary['passed'],
                failed        = summary['failed'],
                pass_percent  = summary['pass_percent'],
                kt_all_clear  = kt.get('all_clear'),
                kt_1          = kt.get('kt_1'),
                kt_2          = kt.get('kt_2'),
                kt_3          = kt.get('kt_3'),
                kt_4          = kt.get('kt_4'),
                kt_5          = kt.get('kt_5'),
                kt_6plus      = kt.get('kt_6plus'),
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


# ─────────────────────────────────────────────────────────────────────────────
# Previous year upload handler
# ─────────────────────────────────────────────────────────────────────────────

def _handle_previous_upload(request):
    year     = request.form.get("year", "").strip()
    semester = int(request.form.get("semester", 3))
    branch   = request.form.get("branch", "").strip().upper()

    if not year or not branch:
        raise ValueError("Year and branch are required.")

    prev_file = request.files.get("prev_excel")
    if not prev_file or not prev_file.filename:
        raise ValueError("Please upload an Excel file.")

    wb = openpyxl.load_workbook(BytesIO(prev_file.read()), data_only=True)
    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))

    saved        = 0
    kt_rows      = []
    expect_kt    = False
    subject_map  = {}

    for row in all_rows:
        col0 = str(row[0]).strip() if row[0] is not None else ''
        col1 = str(row[1]).strip() if row[1] is not None else ''

        if col0.lower() == 'appeared' and col1.lower() == 'failed':
            expect_kt = True
            continue

        if expect_kt:
            col8 = str(row[8]).strip() if len(row) > 8 and row[8] is not None else ''
            if col8.lower() == 'internal':
                expect_kt = False
                continue
            try:
                appeared  = int(row[0])
                failed    = int(row[1]) if row[1] is not None else 0
                all_clear = int(row[2]) if row[2] is not None else 0
                kt1       = int(row[3]) if row[3] is not None else 0
                kt2       = int(row[4]) if row[4] is not None else 0
                kt3       = int(row[5]) if row[5] is not None else 0
                kt4       = int(row[6]) if row[6] is not None else 0
                kt5       = int(row[7]) if row[7] is not None else 0
                kt_rows.append((appeared, failed, all_clear, kt1, kt2, kt3, kt4, kt5))
                expect_kt = False
                continue
            except (ValueError, TypeError):
                expect_kt = False
                continue

        if not col0 or col0.lower() in ('subject', 'none', '', 'appeared'):
            continue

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
            existing_summary.kt_5         = total_kt5
        else:
            db.session.add(ResultSummary(
                academic_year=year, semester=semester,
                branch=branch, division='OVERALL',
                appeared=total_appeared, passed=total_all_clear,
                failed=total_failed,    pass_percent=pass_pct,
                kt_all_clear=total_all_clear,
                kt_1=total_kt1, kt_2=total_kt2, kt_3=total_kt3,
                kt_4=total_kt4, kt_5=total_kt5,
            ))
        db.session.commit()


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def _get_prev_year(year_str):
    try:
        parts = year_str.split('-')
        start = int(parts[0]) - 1
        end   = int(parts[1]) - 1
        return f"{start}-{str(end).zfill(2)}"
    except Exception:
        return ""