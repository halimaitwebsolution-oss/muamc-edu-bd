"""
HSC Academic Management System — Python Flask Backend
Moinuddin Adarsha Mohila College, Sylhet
Uses PostgreSQL Database with SQLAlchemy ORM

Run:
    pip install -r requirements.txt
    python app.py

The server starts at http://localhost:5000
Open the HTML file served at http://localhost:5000/
"""

import os
import time
import uuid
import base64
import secrets
import functools
from datetime import datetime
from werkzeug.utils import secure_filename

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass   # python-dotenv optional; fallback to defaults below

try:
    from openpyxl import load_workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

from flask import Flask, request, jsonify, send_from_directory, abort, session, Response, redirect
from flask_cors import CORS
from flask_limiter import Limiter
from flask_limiter.util import get_remote_address

from models import db, Student, Mark, Teacher, Setting, Archive, PromotionLog, AdmissionApplication, ExamRoutine, SubjectTeacher

# ─────────────────────────────────────────────
# App Setup
# ─────────────────────────────────────────────
app = Flask(__name__, static_folder='static')
app.url_map.strict_slashes = False
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Database Configuration
# Priority: DATABASE_URL env var → local SQLite fallback
# DATABASE_URL is loaded from .env if python-dotenv is installed.
_db_raw_url = os.environ.get('DATABASE_URL')
_db_url = None

if _db_raw_url:
    # Normalise legacy Heroku-style URL
    if _db_raw_url.startswith('postgres://'):
        _db_raw_url = _db_raw_url.replace('postgres://', 'postgresql://', 1)

    if _db_raw_url.startswith('postgresql'):
        # IMPORTANT: Force psycopg2 dialect explicitly.
        # SQLAlchemy 2.x defaults to psycopg (v3) for plain postgresql:// URLs.
        # We ship psycopg2-binary, NOT psycopg v3, so we must pin the driver.
        if '+' not in _db_raw_url.split('://')[0]:
            _db_raw_url = _db_raw_url.replace('postgresql://', 'postgresql+psycopg2://', 1)

        # Add sslmode=require for Render-hosted PostgreSQL if not already present
        if 'sslmode' not in _db_raw_url:
            _db_raw_url += '?sslmode=require'
        try:
            from sqlalchemy import create_engine, text
            # Increased timeout: Render cold starts can be slow
            _test_engine = create_engine(_db_raw_url, connect_args={'connect_timeout': 15})
            with _test_engine.connect() as _c:
                _c.execute(text("SELECT 1"))
            _test_engine.dispose()
            _db_url = _db_raw_url
            print(f"[DB] Successfully connected to PostgreSQL database.")
        except Exception as _err:
            # IMPORTANT: Do NOT silently fall back to SQLite when DATABASE_URL is explicitly set.
            # A silent fallback means Render shows 0 students (empty SQLite) instead of crashing
            # with a meaningful error. Crashing loudly is safer and easier to debug.
            print(f"[DB] FATAL: DATABASE_URL is set but PostgreSQL connection failed: {_err}")
            raise SystemExit(
                f"[DB] Cannot connect to PostgreSQL. Check DATABASE_URL and network access. Error: {_err}"
            )

if not _db_url:
    # No DATABASE_URL configured — use local SQLite for development only
    _db_url = f"sqlite:///{os.path.join(BASE_DIR, 'hsc_academy.db')}"
    print("[DB] No DATABASE_URL set — using local SQLite (development mode).")

app.config['SQLALCHEMY_DATABASE_URI'] = _db_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

# pool_size / max_overflow are not supported by SQLite — only set for PostgreSQL
if _db_url.startswith('postgresql'):
    app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
        'pool_size': 10,
        'max_overflow': 20,
        'pool_recycle': 3600,
        'pool_pre_ping': True,
    }

# Secret key for server-side session (session cookie auth)
app.secret_key = os.environ.get('SECRET_KEY') or secrets.token_hex(32)

app.config['SESSION_COOKIE_SECURE']    = os.environ.get('COOKIE_SECURE', 'false').lower() == 'true'
app.config['SESSION_COOKIE_HTTPONLY']  = True   # Prevent JS access
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'  # CSRF protection
app.config['PERMANENT_SESSION_LIFETIME'] = 28800  # 8-hour session timeout

# ── CORS — restrict to known origins (ISSUE-007) ───────────────────
_allowed_origins_raw = os.environ.get('ALLOWED_ORIGINS', '')
_allowed_origins = [o.strip() for o in _allowed_origins_raw.split(',') if o.strip()]
if not _allowed_origins:
    # Default: same-origin only (localhost for dev, + auto-detected Render URL)
    _allowed_origins = ['http://localhost:5000', 'http://127.0.0.1:5000']
    # Render automatically sets RENDER_EXTERNAL_URL — add it if present
    _render_url = os.environ.get('RENDER_EXTERNAL_URL', '').rstrip('/')
    if _render_url:
        _allowed_origins.append(_render_url)
    # Also support the known production domain directly as a safety net
    _allowed_origins.append('https://muamc-edu-bd.onrender.com')
CORS(app,
     origins=_allowed_origins,
     supports_credentials=True,
     allow_headers=['Content-Type'])

# ── Rate limiter — prevents brute-force on /api/login (ISSUE-003) ──
limiter = Limiter(
    app=app,
    key_func=get_remote_address,
    default_limits=[],           # No global limit; apply per-route only
    storage_uri='memory://',
)

@app.after_request
def add_security_headers(response):
    """Add security headers to every response."""
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-Frame-Options']         = 'SAMEORIGIN'
    response.headers['Referrer-Policy']          = 'strict-origin-when-cross-origin'
    response.headers['Content-Security-Policy'] = (
        "default-src 'self'; "
        "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com https://cdnjs.cloudflare.com; "
        "font-src 'self' https://fonts.gstatic.com https://cdnjs.cloudflare.com; "
        "script-src 'self' 'unsafe-inline' https://cdnjs.cloudflare.com; "
        "img-src 'self' data: blob: https:; "
        "connect-src 'self';"
    )
    return response

# Initialize database
db.init_app(app)

# ─────────────────────────────────────────────
# Auto-create tables + run safe column migrations at startup.
# db.create_all() only creates MISSING tables — it never alters existing ones.
# We run ALTER TABLE ... ADD COLUMN IF NOT EXISTS for columns added after the
# initial deployment. IF NOT EXISTS makes every statement safe to re-run.
# ─────────────────────────────────────────────
_COLUMN_MIGRATIONS = [
    # (table, column, column_definition)
    ("students", "optional_subjects", "VARCHAR(50) DEFAULT ''"),
    ("students", "session",           "VARCHAR(50) DEFAULT ''"),
    ("students", "year",              "VARCHAR(10) DEFAULT ''"),
    ("students", "photo",             "TEXT DEFAULT ''"),
    ("students", "section",           "VARCHAR(50) DEFAULT ''"),
    ("students", "father",            "VARCHAR(255) DEFAULT ''"),
    ("students", "mother",            "VARCHAR(255) DEFAULT ''"),
    ("students", "dob",               "VARCHAR(50) DEFAULT ''"),
    ("students", "phone",             "VARCHAR(20) DEFAULT ''"),
    ("students", "religion",          "VARCHAR(50) DEFAULT ''"),
    ("students", "reg",               "VARCHAR(50) DEFAULT ''"),
    ("teachers", "empid",             "VARCHAR(50) DEFAULT ''"),
    ("teachers", "joining",           "VARCHAR(50) DEFAULT ''"),
    ("teachers", "address",           "TEXT DEFAULT ''"),
    ("marks",    "selected_optional", "VARCHAR(50) DEFAULT ''"),
    ("students", "student_submitted", "BOOLEAN DEFAULT FALSE"),
    ("students", "photo_base64",      "TEXT DEFAULT ''"),
    ("archive",  "photo_base64",      "TEXT DEFAULT ''"),
    ("marks",    "absent",            "BOOLEAN DEFAULT FALSE"),
    ("students", "humanities_main_subjects", "VARCHAR(100) DEFAULT ''"),
    ("admission_applications", "humanities_main_subjects", "VARCHAR(100) DEFAULT ''"),
    ("admission_applications", "ssc_group", "VARCHAR(50) DEFAULT ''"),
    ("exam_routines", "group_name",  "VARCHAR(50) DEFAULT ''"),
    ("exam_routines", "entries",     "TEXT DEFAULT '[]'"),
    ("exam_routines", "uploaded_at", "TIMESTAMP DEFAULT CURRENT_TIMESTAMP"),
]

with app.app_context():
    from sqlalchemy import text as _text
    try:
        db.create_all()
        print("[DB] Tables verified/created successfully.")
        print(f"[DB] Connected to: ...@{_db_url.split('@')[-1] if '@' in _db_url else _db_url}")
    except Exception as _e:
        print(f"[DB] WARNING: Could not create tables: {_e}")

    # Run safe column migrations
    try:
        with db.engine.connect() as _conn:
            # Drop global unique roll constraint to allow non-globally unique roll numbers (PostgreSQL & SQLite)
            if app.config.get('SQLALCHEMY_DATABASE_URI', '').startswith('postgresql'):
                try:
                    _conn.execute(_text("ALTER TABLE students DROP CONSTRAINT IF EXISTS students_roll_key;"))
                    _conn.commit()
                    print("[DB] Dropped global unique roll constraint successfully.")
                except Exception as _ce:
                    pass
            elif 'sqlite' in app.config.get('SQLALCHEMY_DATABASE_URI', ''):
                try:
                    _row = _conn.execute(_text("SELECT sql FROM sqlite_master WHERE type='table' AND name='students'")).fetchone()
                    if _row and 'UNIQUE (roll)' in _row[0]:
                        print("[DB] Removing legacy UNIQUE (roll) constraint from SQLite students table...")
                        _conn.execute(_text("PRAGMA foreign_keys = OFF;"))
                        _conn.execute(_text("BEGIN TRANSACTION;"))
                        _conn.execute(_text('''
                            CREATE TABLE students_new (
                                id VARCHAR(50) NOT NULL, name VARCHAR(255) NOT NULL, roll VARCHAR(50) NOT NULL, 
                                reg VARCHAR(50), cls VARCHAR(50) NOT NULL, "group" VARCHAR(50) NOT NULL, 
                                section VARCHAR(50), father VARCHAR(255), mother VARCHAR(255), dob VARCHAR(50), 
                                phone VARCHAR(20), religion VARCHAR(50), year VARCHAR(10), session VARCHAR(50), 
                                photo VARCHAR(500), optional_subjects VARCHAR(50), created_at DATETIME, 
                                student_submitted BOOLEAN DEFAULT 0, photo_base64 TEXT DEFAULT '', 
                                humanities_main_subjects VARCHAR(100) DEFAULT '', PRIMARY KEY (id)
                            );
                        '''))
                        _conn.execute(_text('INSERT INTO students_new SELECT id, name, roll, reg, cls, "group", section, father, mother, dob, phone, religion, year, session, photo, optional_subjects, created_at, student_submitted, photo_base64, humanities_main_subjects FROM students;'))
                        _conn.execute(_text("DROP TABLE students;"))
                        _conn.execute(_text("ALTER TABLE students_new RENAME TO students;"))
                        _conn.execute(_text('CREATE INDEX IF NOT EXISTS ix_students_roll_cls_group ON students (roll, cls, "group", session);'))
                        _conn.commit()
                        _conn.execute(_text("PRAGMA foreign_keys = ON;"))
                        print("[DB] SQLite legacy UNIQUE (roll) constraint removed successfully.")
                except Exception as _se:
                    print(f"[DB] SQLite roll constraint check note: {_se}")

            if app.config.get('SQLALCHEMY_DATABASE_URI', '').startswith('postgresql'):
                # PostgreSQL: batch all migrations in one transaction for speed
                try:
                    for _tbl, _col, _col_def in _COLUMN_MIGRATIONS:
                        _conn.execute(_text(f"ALTER TABLE {_tbl} ADD COLUMN IF NOT EXISTS {_col} {_col_def};"))
                    _conn.commit()
                    print(f"[DB] Column migrations applied ({len(_COLUMN_MIGRATIONS)} columns checked).")
                except Exception as _me:
                    try:
                        _conn.rollback()
                    except Exception:
                        pass
                    print(f"[DB] Column migration batch warning: {_me}")
            else:
                # SQLite: apply individually (no IF NOT EXISTS support)
                for _tbl, _col, _col_def in _COLUMN_MIGRATIONS:
                    try:
                        _conn.execute(_text(f"ALTER TABLE {_tbl} ADD COLUMN {_col} {_col_def};"))
                        _conn.commit()
                    except Exception as _me:
                        try:
                            _conn.rollback()
                        except Exception:
                            pass

            # Ensure photo column is TEXT type in PostgreSQL
            if app.config.get('SQLALCHEMY_DATABASE_URI', '').startswith('postgresql'):
                for _tbl in ["students", "archive"]:
                    try:
                        _conn.execute(_text(f"ALTER TABLE {_tbl} ALTER COLUMN photo TYPE TEXT;"))
                        _conn.commit()
                    except Exception:
                        try:
                            _conn.rollback()
                        except Exception:
                            pass
    except Exception as _m_err:
        print(f"[DB] WARNING: Column migrations skipped: {_m_err}")

    # Ensure performance indexes exist (safe to re-run)
    try:
        with db.engine.connect() as _conn:
            if app.config.get('SQLALCHEMY_DATABASE_URI', '').startswith('postgresql'):
                _conn.execute(_text("CREATE INDEX IF NOT EXISTS ix_students_cls_group_session ON students (cls, \"group\", session);"))
                _conn.execute(_text("CREATE INDEX IF NOT EXISTS ix_students_session ON students (session);"))
                _conn.execute(_text("CREATE INDEX IF NOT EXISTS ix_students_year ON students (year);"))
                _conn.execute(_text("CREATE INDEX IF NOT EXISTS ix_marks_exam_subj_student ON marks (exam_type, subject_code, student_id);"))
                _conn.commit()
                print("[DB] Performance indexes verified.")
    except Exception as _idx_err:
        print(f"[DB] Index creation note: {_idx_err}")

# ─────────────────────────────────────────────
# Credentials — read from .env; never hard-coded
# Create a .env file:  ADMIN_UID=admin  ADMIN_PW=yourPassword
# ─────────────────────────────────────────────
ADMIN_UID = os.environ.get('ADMIN_UID', 'admin')
ADMIN_PW  = os.environ.get('ADMIN_PW',  'admin1234')

# Credentials for Marks Entry only user
MARKS_UID = os.environ.get('MARKS_UID', 'teacher')
MARKS_PW  = os.environ.get('MARKS_PW',  'teacher123')

# ─────────────────────────────────────────────
# Auth decorator — protects all /api/* routes
# ─────────────────────────────────────────────
def require_auth(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('authenticated'):
            return jsonify({'ok': False, 'message': 'Unauthorized. Please log in.'}), 401
        return f(*args, **kwargs)
    return decorated

def require_admin(f):
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('authenticated') or session.get('role') != 'admin':
            return jsonify({'ok': False, 'message': 'Forbidden. Admin access required.'}), 403
        return f(*args, **kwargs)
    return decorated

# ─────────────────────────────────────────────
# File paths (for photo storage only)
# ─────────────────────────────────────────────
PHOTOS_DIR = os.path.join(BASE_DIR, 'photos')
os.makedirs(PHOTOS_DIR, exist_ok=True)


# Photos stored directly in the database as base64 data URLs to prevent loss
# on ephemeral hosting environments (e.g. Render, Heroku).
# ─────────────────────────────────────────────
def _save_photo_file(student_id: str, data_url: str) -> str:
    """
    Save photo data URL directly to database (and optionally backup to file).
    Returns the relative URL path to store in the DB.
    """
    if not data_url:
        return ''
    if not data_url.startswith('data:'):
        return data_url
    try:
        header, encoded = data_url.split(',', 1)
        mime = header.split(';')[0].split(':')[1]
        ext_map = {'image/jpeg': '.jpg', 'image/png': '.png',
                   'image/gif': '.gif', 'image/webp': '.webp'}
        ext = ext_map.get(mime, '.jpg')
        filename = secure_filename(f'{student_id}{ext}')
        filepath = os.path.join(PHOTOS_DIR, filename)
        with open(filepath, 'wb') as f:
            f.write(base64.b64decode(encoded))
        return f'/photos/{filename}'
    except Exception:
        pass
    return ''


def _delete_photo_file(photo_url: str):
    if not photo_url or not photo_url.startswith('/photos/'):
        return
    filename = secure_filename(os.path.basename(photo_url))
    filepath = os.path.join(PHOTOS_DIR, filename)
    try:
        if os.path.exists(filepath):
            os.remove(filepath)
    except OSError:
        pass


# ─────────────────────────────────────────────
# Serve static files
# ─────────────────────────────────────────────
@app.route('/photos/<string:filename>')
def serve_photo(filename):
    safe_name = secure_filename(filename)
    if not safe_name or safe_name != filename:
        abort(400)
    filepath = os.path.join(PHOTOS_DIR, safe_name)
    student_id = safe_name.split('.')[0]
    if not os.path.exists(filepath):
        # File missing on disk (e.g., ephemeral hosting container restart).
        # Lazy-restore from DB photo_base64
        student = Student.query.filter_by(id=student_id).first()
        b64_data = ''
        if student and student.photo_base64:
            b64_data = student.photo_base64
        else:
            archived = Archive.query.filter_by(id=student_id).first()
            if archived and archived.photo_base64:
                b64_data = archived.photo_base64
            else:
                admission_app = AdmissionApplication.query.filter_by(application_no=student_id).first()
                if admission_app and admission_app.photo_base64:
                    b64_data = admission_app.photo_base64
        
        if b64_data and b64_data.startswith('data:'):
            try:
                header, encoded = b64_data.split(',', 1)
                os.makedirs(PHOTOS_DIR, exist_ok=True)
                with open(filepath, 'wb') as f:
                    f.write(base64.b64decode(encoded))
            except Exception:
                pass

    return send_from_directory(PHOTOS_DIR, safe_name)


# ─────────────────────────────────────────────
# Serve HTML pages
# Use send_from_directory only — prevents path traversal
# ─────────────────────────────────────────────
def _serve_html(name, inject_api=True):
    html_path = os.path.join(BASE_DIR, name)
    if not os.path.exists(html_path):
        abort(404, description=f'{name} not found')
    try:
        with open(html_path, 'r', encoding='utf-8') as f:
            html = f.read()
    except UnicodeDecodeError:
        with open(html_path, 'r', encoding='utf-8', errors='replace') as f:
            html = f.read()


    if inject_api:
        inject = (
            '<script>'
            'window.USE_API = true; window.API_BASE = "";'
            'window.escHtml = function(s) {'
            '  if (s == null) return "";'
            '  return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;")'
            '    .replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/\'/g,"&#39;");'
            '};'
            '</script>'
        )
        html = html.replace('</head>', inject + '\n</head>', 1)
    return Response(html, mimetype='text/html')


@app.route('/')
def index():
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('index.html')

@app.route('/login')
def login_page():
    return _serve_html('login.html', inject_api=False)

@app.route('/FL_Over Building.jpg')
@app.route('/FL_Over%20Building.jpg')
def fl_over_building_image():
    return send_from_directory(BASE_DIR, 'FL_Over Building.jpg')

@app.route('/result')
def result_page():
    return _serve_html('result.html')

@app.route('/marks-entry.html')
def marks_entry_page():
    return _serve_html('marks-entry.html')

@app.route('/marks-input.html')
def marks_input_page():
    return _serve_html('marks-input.html')

@app.route('/index.html')
def index_html_page():
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('index.html')

@app.route('/teacher-input.html')
def teacher_input_page():
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('teacher-input.html')

# ── Extracted standalone pages (formerly inline tabs) ────────────────────────

@app.route('/Teachers.html')
def teachers_page():
    """Standalone Teachers management page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('Teachers.html')

@app.route('/Result-card.html')
def result_card_page():
    """Standalone Result Card page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('Result-card.html')

@app.route('/Admit-card.html')
def admit_card_page():
    """Standalone Admit Card page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('Admit-card.html')

@app.route('/bulk-photo.html')
def bulk_photo_page():
    """Bulk Photo Upload page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('bulk-photo.html')


@app.route('/exam_attt_sheet.html')
def exam_attendance_sheet_page():
    """Exam Attendance Sheet page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('exam_attt_sheet.html')

@app.route('/analytics')
def analytics_page():
    return _serve_html('analytics.html')

@app.route('/result-presentation.html')
@app.route('/result-presentation')
def result_presentation_page():
    """Public Result Analytics Presentation — charts, graphs, failure analysis, leaderboard (no auth required)."""
    return _serve_html('result-presentation.html')


@app.route('/result_analytics.html')
def result_analytics_page():
    """Result Analytics — tabulation sheet generator page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('result_analytics.html')

@app.route('/result_summery.html')
def result_summery_page():
    """Public result summary page — accessible via QR code scan, no auth required."""
    return _serve_html('result_summery.html', inject_api=False)

@app.route('/student-portal')
def student_portal_page():
    """Public student self-service portal — no authentication required."""
    return _serve_html('student-portal.html', inject_api=False)

@app.route('/admission', methods=['GET', 'POST'])
def admission_portal_page():
    """Public admission application page — no authentication required."""
    return _serve_html('admission.html', inject_api=True)

@app.route('/admission.html', methods=['GET', 'POST'])
def admission_page_route():
    """Public admission application page — no authentication required."""
    return _serve_html('admission.html', inject_api=True)

@app.route('/admission-admin.html')
def admission_admin_page():
    """Admin admission submissions management page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('admission-admin.html', inject_api=True)

@app.route('/application-copy')
@app.route('/application-copy.html')
def application_copy_page():
    """Public printable admission application copy — student can view/print their admission form."""
    return _serve_html('application-copy.html', inject_api=True)

@app.route('/teacher-login')
@app.route('/teacher-login.html')
def teacher_login_route():
    """Subject Teacher Login page."""
    return _serve_html('teacher-login.html', inject_api=False)

@app.route('/teacher_panel_update')
@app.route('/teacher_panel_update.html')
def teacher_panel_update_route():
    """Admin Subject Teachers Management page."""
    if not session.get('authenticated'):
        return redirect('/login')
    if session.get('role') != 'admin':
        return redirect('/teacher-panel.html' if session.get('role') == 'teacher' else '/login')
    return _serve_html('teacher_panel_update.html', inject_api=True)

@app.route('/teacher-panel')
@app.route('/teacher-panel.html')
def teacher_panel_route():
    """Subject Teacher Batch Marks Input Panel."""
    if not session.get('authenticated'):
        return redirect('/teacher-login.html')
    if session.get('role') not in ('teacher', 'admin'):
        return redirect('/teacher-login.html')
    return _serve_html('teacher-panel.html', inject_api=True)

@app.route('/<path:page>')
def html_pages(page):
    # Only serve .html files from BASE_DIR; prevent directory traversal
    if not page.endswith('.html') or '/' in page or '..' in page:
        abort(404)
    # Auth-gate any .html page that is not public
    public_pages = ('login.html', 'teacher-login.html', 'student-portal.html', 'result_summery.html', 'std_result_view.html', 'admission.html', 'application-copy.html')
    if page not in public_pages and not session.get('authenticated'):
        return redirect('/login')
    # If teacher role tries to access admin-only pages, redirect to teacher panel
    if session.get('role') == 'teacher' and page not in ('teacher-panel.html', 'login.html', 'teacher-login.html'):
        return redirect('/teacher-panel.html')
    # Use _serve_html to ensure the global font and API scripts are correctly injected
    return _serve_html(page, inject_api=(page not in ('login.html', 'teacher-login.html', 'student-portal.html', 'result_summery.html', 'std_result_view.html')))


# ─────────────────────────────────────────────
# RESULT ANALYTICS — Tabulation Sheet API
# ─────────────────────────────────────────────

@app.route('/api/tabulation-sheet/filters', methods=['GET'])
@require_auth
def tabulation_filters():
    """
    Return distinct sessions, exam_types and subject list for a cls + group.
    Used to populate cascading filter dropdowns on the Result Analytics page.
    Query params: cls, group
    """
    cls_val   = (request.args.get('cls')   or '').strip()
    group_val = (request.args.get('group') or '').strip()

    if not cls_val or not group_val:
        return jsonify({'ok': False, 'message': 'cls and group are required'}), 400

    import copy as _copy

    # Distinct sessions from matching students
    students = Student.query.filter_by(cls=cls_val, group=group_val).all()
    sessions_set = set()
    for s in students:
        val = (s.session or s.year or '').strip()
        if val:
            sessions_set.add(val)
    sessions = sorted(sessions_set, reverse=True)

    # Distinct exam_types from marks of these students
    student_ids = [s.id for s in students]
    exam_types_set = set()
    if student_ids:
        marks_rows = Mark.query.filter(Mark.student_id.in_(student_ids)).all()
        for m in marks_rows:
            if m.exam_type:
                exam_types_set.add(m.exam_type)
    exam_types = sorted(exam_types_set)

    # Subject list filtered by paper (same logic used everywhere in codebase)
    raw_subs = _copy.deepcopy(SUBJECT_LIST.get(group_val, []))
    if cls_val == 'Class-XI':
        raw_subs = [s for s in raw_subs if not ('2nd' in s['name'] or '2nd Paper' in s['name'] or s['name'].endswith(' 2nd'))]
    elif cls_val == 'Class-XII':
        raw_subs = [s for s in raw_subs if not ('1st' in s['name'] or '1st Paper' in s['name'] or s['name'].endswith(' 1st'))]
    temp = []
    for sub in raw_subs:
        s = _copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls_val == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        temp.append(s)

    return jsonify({
        'ok': True,
        'sessions':   sessions,
        'exam_types': exam_types,
        'subjects':   [{'name': s['name'], 'code': s['code'], 'hasPrac': s.get('hasPrac', False)} for s in temp],
    })


@app.route('/api/tabulation-sheet', methods=['GET'])
@require_auth
def get_tabulation_sheet():
    """
    Return all data required to render one tabulation sheet for a specific
    class / group / session / exam_type / subject_code combination.

    Query params:
        cls          — e.g. 'Class-XI'
        group        — 'Science' | 'Humanities' | 'Business'
        session      — e.g. '2024-2025'
        exam_type    — e.g. 'First Terminal'
        subject_code — e.g. '101'
    """
    cls_val      = (request.args.get('cls')          or '').strip()
    group_val    = (request.args.get('group')         or '').strip()
    session_val  = (request.args.get('session')       or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    exam_type    = (request.args.get('exam_type')     or '').strip()
    subject_code = (request.args.get('subject_code')  or '').strip()

    if not all([cls_val, group_val, session_val, exam_type, subject_code]):
        return jsonify({'ok': False,
                        'message': 'cls, group, session, exam_type and subject_code are all required'}), 400

    import copy as _copy

    # Resolve subject metadata from the canonical SUBJECT_LIST
    raw_subs = _copy.deepcopy(SUBJECT_LIST.get(group_val, []))
    if cls_val == 'Class-XI':
        raw_subs = [s for s in raw_subs if not ('2nd' in s['name'] or '2nd Paper' in s['name'] or s['name'].endswith(' 2nd'))]
    elif cls_val == 'Class-XII':
        raw_subs = [s for s in raw_subs if not ('1st' in s['name'] or '1st Paper' in s['name'] or s['name'].endswith(' 1st'))]
    temp = []
    for sub in raw_subs:
        s = _copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls_val == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        temp.append(s)

    subject_meta = next((s for s in temp if s['code'] == subject_code), None)
    if subject_meta is None:
        return jsonify({'ok': False,
                        'message': f'Subject code {subject_code} not found for {group_val} / {cls_val}'}), 404

    # Fetch students sorted by roll number
    students = Student.query.filter_by(cls=cls_val, group=group_val).filter(
        (Student.session == session_val) | (Student.year == session_val)
    ).all()

    # Sort numerically where possible, then alphabetically
    def _roll_key(s):
        try:
            return (0, int(s.roll))
        except (ValueError, TypeError):
            return (1, s.roll or '')

    students = sorted(students, key=_roll_key)

    # For Humanities, filter to only students who take this subject
    if group_val == 'Humanities':
        students = [s for s in students if _is_humanities_subject_applicable(s, subject_code) is True]

    # For Business, filter optional subjects to only students who chose that optional pair
    if group_val == 'Business' and subject_meta.get('optional'):
        students = [
            s for s in students
            if subject_code in [c.strip() for c in (getattr(s, 'optional_subjects', '') or '').split('/') if c.strip()]
        ]

    if not students:
        college_setting = Setting.query.filter_by(key='collegeName').first()
        return jsonify({
            'ok': True,
            'rows': [],
            'summary': {'total_students': 0, 'total_appeared': 0, 'passed': 0, 'failed': 0, 'absent': 0},
            'subject': subject_meta,
            'cls': cls_val, 'group': group_val,
            'session': session_val, 'exam_type': exam_type,
            'college_name': (college_setting.value if college_setting else '') or 'Moinuddin Adarsha Mohila College, Sylhet',
        })

    student_ids = [s.id for s in students]

    # Fetch marks for this exam_type + subject_code only (efficient single query)
    mark_rows = Mark.query.filter(
        Mark.student_id.in_(student_ids),
        Mark.exam_type    == exam_type,
        Mark.subject_code == subject_code,
    ).all()
    mark_map = {m.student_id: m for m in mark_rows}

    cq_max   = subject_meta.get('cqMax',  70)
    mcq_max  = subject_meta.get('mcqMax', 30)
    has_prac = bool(subject_meta.get('hasPrac'))

    rows = []
    total_appeared = passed = failed = absent_count = 0

    for idx, stu in enumerate(students, 1):
        m = mark_map.get(stu.id)

        # Absent if: no mark row, explicit absent flag, or cq+mcq both empty
        if m is None:
            is_absent = True
        elif m.absent:
            is_absent = True
        elif str(m.cq or '') == '' and str(m.mcq or '') == '':
            is_absent = True
        else:
            is_absent = False

        if is_absent:
            absent_count += 1
            rows.append({
                'sl': idx, 'roll': stu.roll, 'name': stu.name,
                'cq': None, 'mcq': None, 'prac': None,
                'total': None, 'gpa': None, 'grade': 'Ab', 'absent': True,
            })
            continue

        total_appeared += 1
        cq   = min(int(m.cq   or 0), cq_max)
        mcq  = min(int(m.mcq  or 0), mcq_max)
        prac = min(int(m.prac or 0), 25) if has_prac else 0
        total = cq + mcq + prac
        grade_letter, gpa_point = _grade_letter(total)

        # A subject is failed if the student gets an F total OR fails any
        # individual component (CQ / MCQ / Practical) below its pass mark.
        sub_passed = _subject_passed(cq, mcq, prac, has_prac, cq_max, mcq_max)
        if not sub_passed:
            grade_letter = 'F'
            gpa_point = 0.0

        if grade_letter == 'F':
            failed += 1
        else:
            passed += 1

        rows.append({
            'sl': idx, 'roll': stu.roll, 'name': stu.name,
            'cq': cq, 'mcq': mcq,
            'prac': prac if has_prac else None,
            'total': total, 'gpa': gpa_point, 'grade': grade_letter,
            'absent': False,
        })

    college_setting = Setting.query.filter_by(key='collegeName').first()
    college_name = (college_setting.value if college_setting else '') or \
                   'Moinuddin Adarsha Mohila College, Sylhet'

    return jsonify({
        'ok':           True,
        'college_name': college_name,
        'cls':          cls_val,
        'group':        group_val,
        'session':      session_val,
        'exam_type':    exam_type,
        'subject':      subject_meta,
        'summary': {
            'total_students': len(students),
            'total_appeared': total_appeared,
            'passed':         passed,
            'failed':         failed,
            'absent':         absent_count,
        },
        'rows': rows,
    })


# ─────────────────────────────────────────────
# GROUP-WISE RESULTS API
# ─────────────────────────────────────────────

@app.route('/group-results.html')
def group_results_page():
    """Group-wise Results — full class/group result matrix page."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('group-results.html')


@app.route('/seat-plan.html')
def seat_plan_page():
    """Seat Plan Generator — exam hall seat assignment, sticker printing, room sheets, and center summary."""
    if not session.get('authenticated'):
        return redirect('/login')
    return _serve_html('seat-plan.html')


CANONICAL_EXAMS = ['First Terminal', 'Half Yearly', 'Annual', 'Pre-Test', 'Test']


def normalize_exam_type(val):
    if not val:
        return ''
    s = str(val).strip()
    norm = s.lower().replace('-', ' ').replace('_', ' ').strip()
    if norm in ('pre test', 'pretest'):
        return 'Pre-Test'
    elif norm in ('half yearly', 'halfyearly'):
        return 'Half Yearly'
    elif norm in ('first terminal', 'firstterminal', '1st terminal'):
        return 'First Terminal'
    elif norm == 'annual':
        return 'Annual'
    elif norm == 'test':
        return 'Test'
    elif norm == 'hsc':
        return 'HSC'
    return s


@app.route('/api/presentation/filters', methods=['GET'])
def presentation_filters():
    """Public filter metadata for the standalone Result Presentation page (no auth required)."""
    return group_results_filters.__wrapped__()


@app.route('/api/presentation/results', methods=['GET'])
def presentation_results():
    """Public group results for the standalone Result Presentation page (no auth required)."""
    return get_group_results.__wrapped__()


@app.route('/api/presentation/stats', methods=['GET'])
def presentation_stats():
    """Public aggregate stats for the standalone Result Presentation page (no auth required)."""
    return get_stats.__wrapped__()


@app.route('/api/presentation/settings', methods=['GET'])
def presentation_settings():
    """Public display settings for the standalone Result Presentation page (no auth required)."""
    return get_settings.__wrapped__()


@app.route('/api/group-results/filters', methods=['GET'])
@require_auth
def group_results_filters():
    """
    Return distinct sessions, exam_types and subject list for a cls + group.
    Used to populate cascading filter dropdowns on the Group-wise Results page.
    Query params: cls, group
    """
    import copy as _copy

    cls_val   = (request.args.get('cls')   or '').strip()
    group_val = (request.args.get('group') or '').strip()

    if not cls_val or not group_val:
        return jsonify({'ok': False, 'message': 'cls and group are required'}), 400

    students = Student.query.filter_by(cls=cls_val, group=group_val).all()
    sessions_set = set()
    for s in students:
        val = (s.session or s.year or '').strip().replace('\u2013', '-').replace('\u2014', '-')
        if val:
            sessions_set.add(val)
    sessions = sorted(sessions_set, reverse=True)
    if not sessions:
        sessions = ['2025-2026', '2024-2025']

    student_ids = [s.id for s in students]
    exam_types_set = set(CANONICAL_EXAMS)
    if student_ids:
        marks_rows = Mark.query.filter(Mark.student_id.in_(student_ids)).all()
        for m in marks_rows:
            if m.exam_type:
                exam_types_set.add(normalize_exam_type(m.exam_type))

    def _exam_sort_key(e):
        try:
            return (0, CANONICAL_EXAMS.index(e))
        except ValueError:
            return (1, e)
    exam_types = sorted(exam_types_set, key=_exam_sort_key)

    # Build subject list filtered by class (1st/2nd paper)
    raw_subs = _copy.deepcopy(SUBJECT_LIST.get(group_val, []))
    if cls_val == 'Class-XI':
        raw_subs = [s for s in raw_subs if not ('2nd' in s['name'] or '2nd Paper' in s['name'] or s['name'].endswith(' 2nd'))]
    elif cls_val == 'Class-XII':
        raw_subs = [s for s in raw_subs if not ('1st' in s['name'] or '1st Paper' in s['name'] or s['name'].endswith(' 1st'))]
    temp = []
    for sub in raw_subs:
        s = _copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls_val == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        temp.append(s)

    return jsonify({
        'ok': True,
        'sessions':   sessions,
        'exam_types': exam_types,
        'subjects':   [{'name': s['name'], 'code': s['code'], 'hasPrac': s.get('hasPrac', False), 'optional': s.get('optional', False)} for s in temp],
    })


@app.route('/api/group-results', methods=['GET'])
@require_auth
def get_group_results():
    """
    Return the full marks matrix for all students in a class/group/session/exam_type.

    Query params:
        cls        — e.g. 'Class-XI'
        group      — 'Science' | 'Humanities' | 'Business'
        session    — e.g. '2024-2025'
        exam_type  — e.g. 'First Terminal'

    Response:
        subjects  — ordered list of subjects with hasPrac flag
        students  — list of {roll, name, reg, id}
        marks_map — {student_id: {subject_code: {cq, mcq, prac, absent}}}
    """
    import copy as _copy

    cls_val     = (request.args.get('cls')       or '').strip()
    group_val   = (request.args.get('group')     or '').strip()
    session_val = (request.args.get('session')   or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    exam_type   = (request.args.get('exam_type') or '').strip()

    if not all([cls_val, group_val, session_val, exam_type]):
        return jsonify({'ok': False, 'message': 'cls, group, session and exam_type are all required'}), 400

    # Build canonical subject list
    raw_subs = _copy.deepcopy(SUBJECT_LIST.get(group_val, []))
    if cls_val == 'Class-XI':
        raw_subs = [s for s in raw_subs if not ('2nd' in s['name'] or '2nd Paper' in s['name'] or s['name'].endswith(' 2nd'))]
    elif cls_val == 'Class-XII':
        raw_subs = [s for s in raw_subs if not ('1st' in s['name'] or '1st Paper' in s['name'] or s['name'].endswith(' 1st'))]
    subjects = []
    for sub in raw_subs:
        s = _copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls_val == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        subjects.append(s)

    # Fetch students sorted by roll (support hyphen and dash variants in session)
    session_variants = [session_val, session_val.replace('-', '\u2013'), session_val.replace('-', '\u2014')]
    students = Student.query.filter_by(cls=cls_val, group=group_val).filter(
        Student.session.in_(session_variants) | Student.year.in_(session_variants)
    ).all()

    def _roll_key(st):
        try:
            return (0, int(st.roll))
        except (ValueError, TypeError):
            return (1, st.roll or '')

    students = sorted(students, key=_roll_key)

    if not students:
        return jsonify({'ok': True, 'subjects': subjects, 'students': [], 'marks_map': {}})

    student_ids = [s.id for s in students]

    # Fetch all marks for this exam_type in a single query (case/hyphen-insensitive)
    from sqlalchemy import func
    all_codes = [sub['code'] for sub in subjects]
    norm_exam = exam_type.lower().replace('-', ' ').replace('_', ' ').strip()
    mark_rows = Mark.query.filter(
        Mark.student_id.in_(student_ids),
        func.lower(func.replace(func.replace(Mark.exam_type, '-', ' '), '_', ' ')) == norm_exam,
        Mark.subject_code.in_(all_codes),
    ).all()

    # Build a nested map: marks_map[student_id][subject_code] = {cq, mcq, prac, absent, total, grade}
    sub_by_code = {s['code']: s for s in subjects}
    marks_map = {}
    for m in mark_rows:
        sub_meta = sub_by_code.get(m.subject_code, {})
        is_abs = bool(m.absent) or (m.cq is None and m.mcq is None)
        if is_abs:
            sub_tot = None
            sub_lg = 'Ab' if m.absent else '—'
        else:
            _cq   = min(int(m.cq or 0), sub_meta.get('cqMax', 70))
            _mcq  = min(int(m.mcq or 0), sub_meta.get('mcqMax', 30))
            _prac = min(int(m.prac or 0), 25) if sub_meta.get('hasPrac') else 0
            sub_tot = _cq + _mcq + _prac
            sub_lg, _ = _grade_letter(sub_tot)
            if not _subject_passed(
                _cq, _mcq, _prac,
                bool(sub_meta.get('hasPrac')),
                sub_meta.get('cqMax', 70),
                sub_meta.get('mcqMax', 30),
            ):
                sub_lg = 'F'
        marks_map.setdefault(m.student_id, {})[m.subject_code] = {
            'cq':     m.cq   if m.cq   is not None else None,
            'mcq':    m.mcq  if m.mcq  is not None else None,
            'prac':   m.prac if m.prac is not None else None,
            'absent': bool(m.absent),
            'total':  sub_tot,
            'grade':  sub_lg,
        }

    # For Humanities: annotate each student with the subject codes applicable to them
    humanities_applicable = {}
    if group_val == 'Humanities':
        for stu in students:
            applicable = {}
            for sub in subjects:
                res = _is_humanities_subject_applicable(stu, sub['code'])
                applicable[sub['code']] = res  # True / False / None
            humanities_applicable[stu.id] = applicable

    students_out = []
    for stu in students:
        entry = {
            'id':   stu.id,
            'roll': stu.roll,
            'name': stu.name,
            'reg':  stu.reg or '',
        }
        if group_val == 'Humanities':
            entry['humanities_applicable'] = humanities_applicable.get(stu.id, {})
        elif group_val == 'Business':
            entry['optional_subjects'] = getattr(stu, 'optional_subjects', '') or ''

        # Calculate overall marks, gpa, grade
        stu_marks = marks_map.get(stu.id, {})
        optional_subject = getattr(stu, 'optional_subjects', '') or ''
        opt_codes = [c.strip() for c in (optional_subject or '').split('/') if c.strip()]

        total_gpa = 0.0
        cnt = 0
        fail_cnt = 0
        total_mark = 0
        has_absent = False
        has_fail = False

        for sub in subjects:
            if group_val == 'Humanities':
                applicable = humanities_applicable.get(stu.id, {}).get(sub['code'])
                if applicable is False:
                    continue
                is_optional = (sub['code'] in opt_codes) or any(x in opt_codes for x in HUMANITIES_SUBJECT_PAIR_MAP.get(sub['code'], []))
            else:
                is_optional = sub.get('optional', False) and (sub['code'] in opt_codes)
                if sub.get('optional', False) and not (sub['code'] in opt_codes):
                    continue

            m = stu_marks.get(sub['code'])
            absent = (not m) or m.get('absent', False) or \
                     (str(m.get('cq', '')) == '' and str(m.get('mcq', '')) == '')

            if absent:
                if not is_optional:
                    has_absent = True
                continue

            cq   = min(int(m.get('cq')  or 0), sub.get('cqMax', 70))
            mcq  = min(int(m.get('mcq') or 0), sub.get('mcqMax', 30))
            prac = min(int(m.get('prac') or 0), 25) if sub.get('hasPrac') else 0
            tot  = cq + mcq + prac

            lg, gp = _grade_letter(tot)
            sub_passed = _subject_passed(
                cq, mcq, prac,
                bool(sub.get('hasPrac')),
                sub.get('cqMax', 70),
                sub.get('mcqMax', 30),
            )
            if not sub_passed:
                lg = 'F'
                gp = 0.0

            if not is_optional:
                if lg == 'F':
                    has_fail = True

            if is_optional:
                if gp > 2.0:
                    total_gpa += (gp - 2.0)
            else:
                total_gpa += gp
                cnt += 1
                if lg == 'F':
                    fail_cnt += 1

            total_mark += tot

        if fail_cnt > 0 or has_absent or has_fail:
            avg = 0.0
        else:
            avg = min(round(total_gpa / cnt, 2), 5.0) if cnt else 0.0

        if avg >= 5.0:
            g_letter = 'A+'
        elif avg >= 4.0:
            g_letter = 'A'
        elif avg >= 3.5:
            g_letter = 'A-'
        elif avg >= 3.0:
            g_letter = 'B'
        elif avg >= 2.0:
            g_letter = 'C'
        elif avg >= 1.0:
            g_letter = 'D'
        else:
            g_letter = 'F'

        entry['total_mark'] = total_mark
        entry['gpa'] = avg
        entry['grade'] = g_letter

        students_out.append(entry)

    college_setting = Setting.query.filter_by(key='collegeName').first()
    college_name = (college_setting.value if college_setting else '') or \
                   'Moinuddin Adarsha Mohila College, Sylhet'

    return jsonify({
        'ok':           True,
        'college_name': college_name,
        'cls':          cls_val,
        'group':        group_val,
        'session':      session_val,
        'exam_type':    exam_type,
        'subjects':     subjects,
        'students':     students_out,
        'marks_map':    marks_map,
    })


# ─────────────────────────────────────────────
# HEALTH CHECK  (no auth — for deployment diagnosis)
# ─────────────────────────────────────────────
# ─────────────────────────────────────────────
# HEALTH CHECK
# ─────────────────────────────────────────────
@app.route('/api/health', methods=['GET'])
def health_check():
    """Public health check — returns only pass/fail. No internal details."""
    try:
        from sqlalchemy import text
        with db.engine.connect() as conn:
            conn.execute(text('SELECT 1'))
        return jsonify({'ok': True, 'status': 'healthy'}), 200
    except Exception:
        return jsonify({'ok': False, 'status': 'unhealthy'}), 503


@app.route('/api/health/detail', methods=['GET'])
@require_admin
def health_check_detail():
    """Admin-only detailed health check."""
    try:
        from sqlalchemy import text
        with db.engine.connect() as conn:
            conn.execute(text('SELECT 1'))
        safe_url = _db_url.split('@')[-1] if '@' in _db_url else _db_url
        return jsonify({
            'ok': True,
            'status': 'healthy',
            'database': {
                'connected': True,
                'host': safe_url,
                'students': Student.query.count(),
                'teachers': Teacher.query.count(),
                'marks_entries': Mark.query.count(),
            },
            'version': '1.0.0',
            'timestamp': datetime.utcnow().isoformat() + 'Z',
        }), 200
    except Exception as e:
        return jsonify({'ok': False, 'status': 'unhealthy', 'error': str(e)}), 503


# ─────────────────────────────────────────────
# AUTH
# ─────────────────────────────────────────────
@app.route('/api/login', methods=['POST'])
@limiter.limit("10 per minute")
def login():
    body = request.get_json(force=True, silent=True) or {}
    uid = body.get('uid', '').strip()
    pw = body.get('pw', '')

    # Admin Login: BOTH UID and password required
    if uid == ADMIN_UID and pw == ADMIN_PW:
        session['authenticated'] = True
        session['role'] = 'admin'
        session.permanent = False
        return jsonify({'ok': True, 'role': 'admin', 'message': 'Admin login successful'})
    
    # Marks Entry Login: Needs both ID and Password
    if uid == MARKS_UID and pw == MARKS_PW:
        session['authenticated'] = True
        session['role'] = 'marks_entry'
        session.permanent = False
        return jsonify({'ok': True, 'role': 'marks_entry', 'message': 'Marks entry login successful'})

    return jsonify({'ok': False, 'message': 'Invalid credentials'}), 401


@app.route('/api/logout', methods=['POST'])
def logout():
    session.clear()
    return jsonify({'ok': True, 'message': 'Logged out'})


@app.route('/api/auth-status', methods=['GET'])
def auth_status():
    return jsonify({
        'authenticated': session.get('authenticated', False),
        'role': session.get('role', None),
        'teacherName': session.get('teacher_name', ''),
        'subjectName': session.get('teacher_subject', '')
    })


# ─────────────────────────────────────────────
# SUBJECT TEACHER AUTH & MANAGEMENT API
# ─────────────────────────────────────────────

TEACHER_CANONICAL_SUBJECTS = {
    'Bangla': {
        'name': 'Bangla',
        'groups': ['Science', 'Humanities', 'Business'],
        'papers': {
            'Class-XI':  {'name': 'Bangla 1st Paper', 'code': '101', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Bangla 2nd Paper', 'code': '102', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0},
        }
    },
    'English': {
        'name': 'English',
        'groups': ['Science', 'Humanities', 'Business'],
        'papers': {
            'Class-XI':  {'name': 'English 1st Paper', 'code': '107', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0},
            'Class-XII': {'name': 'English 2nd Paper', 'code': '108', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0},
        }
    },
    'Information & Communication Technology (ICT)': {
        'name': 'Information & Communication Technology (ICT)',
        'groups': ['Science', 'Humanities', 'Business'],
        'papers': {
            'Class-XI':  {'name': 'Information & Communication Technology (ICT)', 'code': '275', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Information & Communication Technology (ICT)', 'code': '275', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'ICT': {
        'name': 'Information & Communication Technology (ICT)',
        'groups': ['Science', 'Humanities', 'Business'],
        'papers': {
            'Class-XI':  {'name': 'Information & Communication Technology (ICT)', 'code': '275', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Information & Communication Technology (ICT)', 'code': '275', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Physics': {
        'name': 'Physics',
        'groups': ['Science'],
        'papers': {
            'Class-XI':  {'name': 'Physics 1st Paper', 'code': '174', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Physics 2nd Paper', 'code': '175', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Chemistry': {
        'name': 'Chemistry',
        'groups': ['Science'],
        'papers': {
            'Class-XI':  {'name': 'Chemistry 1st Paper', 'code': '176', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Chemistry 2nd Paper', 'code': '177', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Biology': {
        'name': 'Biology',
        'groups': ['Science'],
        'papers': {
            'Class-XI':  {'name': 'Biology 1st Paper', 'code': '178', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Biology 2nd Paper', 'code': '179', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Higher Mathematics': {
        'name': 'Higher Mathematics',
        'groups': ['Science'],
        'papers': {
            'Class-XI':  {'name': 'Higher Math 1st Paper', 'code': '265', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Higher Math 2nd Paper', 'code': '266', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Higher Math': {
        'name': 'Higher Mathematics',
        'groups': ['Science'],
        'papers': {
            'Class-XI':  {'name': 'Higher Math 1st Paper', 'code': '265', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Higher Math 2nd Paper', 'code': '266', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Civics & Good Governance': {
        'name': 'Civics & Good Governance',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Civics & Good Governance 1st', 'code': '269', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Civics & Good Governance 2nd', 'code': '270', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Civics': {
        'name': 'Civics & Good Governance',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Civics & Good Governance 1st', 'code': '269', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Civics & Good Governance 2nd', 'code': '270', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Economics': {
        'name': 'Economics',
        'groups': ['Humanities', 'Business'],
        'papers': {
            'Class-XI':  {'name': 'Economics 1st Paper', 'code': '109', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Economics 2nd Paper', 'code': '110', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Sociology': {
        'name': 'Sociology',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Sociology 1st Paper', 'code': '116', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Sociology 2nd Paper', 'code': '116', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Social Work': {
        'name': 'Social Work',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Social Work 1st Paper', 'code': '271', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Social Work 2nd Paper', 'code': '272', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Islamic History & Culture': {
        'name': 'Islamic History & Culture',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Islamic History & Culture 1st Paper', 'code': '267', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Islamic History & Culture 2nd Paper', 'code': '267', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Islamic History': {
        'name': 'Islamic History & Culture',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Islamic History & Culture 1st Paper', 'code': '267', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Islamic History & Culture 2nd Paper', 'code': '267', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Logic': {
        'name': 'Logic',
        'groups': ['Humanities'],
        'papers': {
            'Class-XI':  {'name': 'Logic 1st Paper', 'code': '121', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Logic 2nd Paper', 'code': '122', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Home Science': {
        'name': 'Home Science',
        'groups': ['Humanities', 'Business'],
        'papers': {
            'Class-XI':  {'name': 'Home Science 1st Paper', 'code': '273', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
            'Class-XII': {'name': 'Home Science 2nd Paper', 'code': '274', 'hasPrac': True, 'cqMax': 50, 'mcqMax': 25},
        }
    },
    'Accounting': {
        'name': 'Accounting',
        'groups': ['Business'],
        'papers': {
            'Class-XI':  {'name': 'Accounting 1st Paper', 'code': '253', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Accounting 2nd Paper', 'code': '254', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Business Organization & Management': {
        'name': 'Business Organization & Management',
        'groups': ['Business'],
        'papers': {
            'Class-XI':  {'name': 'Business Org. & Mgmt 1st', 'code': '277', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Business Org. & Mgmt 2nd', 'code': '278', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Business Organization': {
        'name': 'Business Organization & Management',
        'groups': ['Business'],
        'papers': {
            'Class-XI':  {'name': 'Business Org. & Mgmt 1st', 'code': '277', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Business Org. & Mgmt 2nd', 'code': '278', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Finance, Banking & Insurance': {
        'name': 'Finance, Banking & Insurance',
        'groups': ['Business'],
        'papers': {
            'Class-XI':  {'name': 'Finance, Banking & Insurance 1st', 'code': '292', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Finance, Banking & Insurance 2nd', 'code': '293', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    },
    'Finance': {
        'name': 'Finance, Banking & Insurance',
        'groups': ['Business'],
        'papers': {
            'Class-XI':  {'name': 'Finance, Banking & Insurance 1st', 'code': '292', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
            'Class-XII': {'name': 'Finance, Banking & Insurance 2nd', 'code': '293', 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        }
    }
}

def _resolve_teacher_subject_info(subject_name, cls_val=None, group_val=None):
    """Resolve paper metadata and authorized codes for a subject."""
    sub_key = (subject_name or '').strip()
    match_entry = None
    for k, v in TEACHER_CANONICAL_SUBJECTS.items():
        if k.lower() == sub_key.lower():
            match_entry = v
            break
    if not match_entry:
        for k, v in TEACHER_CANONICAL_SUBJECTS.items():
            if k.lower() in sub_key.lower() or sub_key.lower() in k.lower():
                match_entry = v
                break

    auth_codes = set()
    if match_entry:
        for p in match_entry.get('papers', {}).values():
            if p.get('code'):
                auth_codes.add(str(p['code']))
        groups = match_entry.get('groups', ['Science', 'Humanities', 'Business'])
        paper = match_entry.get('papers', {}).get(cls_val) if cls_val else None
        return {
            'canonicalName': match_entry['name'],
            'groups': groups,
            'paper': paper,
            'authorizedCodes': list(auth_codes)
        }

    # Fallback to direct lookup across SUBJECT_LIST
    for grp, s_list in SUBJECT_LIST.items():
        for s in s_list:
            if s['name'].lower() == sub_key.lower() or s['code'] == sub_key or sub_key.lower() in s['name'].lower():
                auth_codes.add(str(s['code']))
    
    return {
        'canonicalName': sub_key,
        'groups': ['Science', 'Humanities', 'Business'],
        'paper': {'name': sub_key, 'code': sub_key, 'hasPrac': False, 'cqMax': 70, 'mcqMax': 30},
        'authorizedCodes': list(auth_codes) or [sub_key]
    }


@app.route('/api/teacher/login', methods=['POST'])
@limiter.limit("20 per minute")
def teacher_login():
    """Subject Teacher Login endpoint."""
    body = request.get_json(force=True, silent=True) or {}
    subject = (body.get('subject') or body.get('subjectName') or '').strip()
    pw = (body.get('password') or body.get('pw') or '').strip()

    if not subject or not pw:
        return jsonify({'ok': False, 'message': 'Please enter both Subject and Password.'}), 400

    teacher = SubjectTeacher.query.filter(
        db.func.lower(SubjectTeacher.subject_name) == subject.lower(),
        SubjectTeacher.password == pw
    ).first()

    if not teacher:
        return jsonify({'ok': False, 'message': 'Invalid Subject or Password. Please try again.'}), 401

    session['authenticated'] = True
    session['role'] = 'teacher'
    session['teacher_id'] = teacher.id
    session['teacher_name'] = teacher.teacher_name
    session['teacher_subject'] = teacher.subject_name
    session.permanent = False

    return jsonify({
        'ok': True,
        'role': 'teacher',
        'teacherName': teacher.teacher_name,
        'subjectName': teacher.subject_name,
        'redirect': '/teacher-panel.html',
        'message': 'Login successful'
    })


@app.route('/api/teacher/session-info', methods=['GET'])
def teacher_session_info():
    """Return currently logged-in teacher info."""
    if not session.get('authenticated'):
        return jsonify({'ok': False, 'authenticated': False}), 401
    return jsonify({
        'ok': True,
        'authenticated': True,
        'role': session.get('role'),
        'teacherName': session.get('teacher_name') or 'Administrator',
        'subjectName': session.get('teacher_subject') or ''
    })


@app.route('/api/teacher/subjects-list', methods=['GET'])
def teacher_subjects_list():
    """Return list of distinct subjects for teacher login dropdown."""
    teachers = SubjectTeacher.query.order_by(SubjectTeacher.subject_name.asc()).all()
    subjects = []
    seen = set()
    for t in teachers:
        name = (t.subject_name or '').strip()
        if name and name.lower() not in seen:
            seen.add(name.lower())
            subjects.append(name)
    return jsonify({'ok': True, 'subjects': subjects})


@app.route('/api/admin/subject-teachers', methods=['GET', 'POST'])
@require_admin
def admin_subject_teachers():
    """Admin CRUD: list and create subject teachers."""
    if request.method == 'GET':
        teachers = SubjectTeacher.query.order_by(SubjectTeacher.subject_name.asc()).all()
        return jsonify({'ok': True, 'data': [t.to_dict() for t in teachers]})

    # POST - Add new subject teacher
    data = request.get_json(force=True, silent=True) or {}
    name = (data.get('teacherName') or data.get('teacher_name') or '').strip()
    subject = (data.get('subjectName') or data.get('subject_name') or '').strip()
    password = (data.get('password') or '').strip()
    phone = (data.get('phone') or '').strip()
    email = (data.get('email') or '').strip()

    if not name or not subject or not password:
        return jsonify({'ok': False, 'message': 'Teacher Name, Subject, and Password are required.'}), 400

    new_id = f"ST_{int(time.time() * 1000)}"
    st = SubjectTeacher(
        id=new_id,
        teacher_name=name,
        subject_name=subject,
        password=password,
        phone=phone,
        email=email
    )
    db.session.add(st)
    db.session.commit()
    return jsonify({'ok': True, 'data': st.to_dict(), 'message': 'Subject teacher created successfully.'})


@app.route('/api/admin/subject-teachers/<string:tid>', methods=['PUT', 'DELETE'])
@require_admin
def admin_subject_teacher_detail(tid):
    """Admin CRUD: update or delete a subject teacher."""
    st = SubjectTeacher.query.filter_by(id=tid).first()
    if not st:
        return jsonify({'ok': False, 'message': 'Subject teacher not found.'}), 404

    if request.method == 'DELETE':
        db.session.delete(st)
        db.session.commit()
        return jsonify({'ok': True, 'message': 'Subject teacher deleted successfully.'})

    # PUT
    data = request.get_json(force=True, silent=True) or {}
    name = (data.get('teacherName') or data.get('teacher_name') or '').strip()
    subject = (data.get('subjectName') or data.get('subject_name') or '').strip()
    password = (data.get('password') or '').strip()
    phone = (data.get('phone') or '').strip()
    email = (data.get('email') or '').strip()

    if name:
        st.teacher_name = name
    if subject:
        st.subject_name = subject
    if password:
        st.password = password
    if 'phone' in data:
        st.phone = phone
    if 'email' in data:
        st.email = email

    db.session.commit()
    return jsonify({'ok': True, 'data': st.to_dict(), 'message': 'Subject teacher updated successfully.'})


@app.route('/api/teacher/meta', methods=['GET'])
@require_auth
def get_teacher_meta():
    """Return subject meta, allowed groups, papers, and sessions for the teacher panel."""
    # Determine subject: if teacher role, use session; if admin role, allow subject query param
    subject_name = session.get('teacher_subject') or request.args.get('subject') or ''
    cls_val = (request.args.get('cls') or 'Class-XI').strip()
    group_val = (request.args.get('group') or 'Science').strip()

    info = _resolve_teacher_subject_info(subject_name, cls_val, group_val)

    # Distinct sessions from students
    sessions = [row[0] for row in db.session.query(Student.session).distinct().all() if row[0]]
    if not sessions:
        sessions = [row[0] for row in db.session.query(Student.year).distinct().all() if row[0]]
    sessions = sorted(list(set(s.replace('–', '-').replace('\u2013', '-') for s in sessions if s)), reverse=True)

    return jsonify({
        'ok': True,
        'teacherName': session.get('teacher_name') or 'Teacher',
        'subjectName': subject_name,
        'canonicalName': info['canonicalName'],
        'groups': info['groups'],
        'paper': info['paper'],
        'authorizedCodes': info['authorizedCodes'],
        'sessions': sessions or ['2024-2025', '2025-2026']
    })


@app.route('/api/teacher/students-and-marks', methods=['GET'])
@require_auth
def get_teacher_students_and_marks():
    """Fetch students and their existing marks for the teacher's subject."""
    cls_val      = (request.args.get('cls') or '').strip()
    group_val    = (request.args.get('group') or '').strip()
    session_val  = (request.args.get('session') or '').strip().replace('–', '-').replace('\u2013', '-')
    exam_type    = (request.args.get('exam_type') or '').strip()
    subject_code = (request.args.get('subject_code') or '').strip()

    if not all([cls_val, group_val, session_val, exam_type, subject_code]):
        return jsonify({'ok': False, 'message': 'cls, group, session, exam_type, and subject_code are all required.'}), 400

    # Authorization check for teacher role
    if session.get('role') == 'teacher':
        teacher_subject = session.get('teacher_subject') or ''
        info = _resolve_teacher_subject_info(teacher_subject)
        if subject_code not in info['authorizedCodes']:
            return jsonify({'ok': False, 'message': 'Forbidden: You are not authorized for this subject code.'}), 403

    # Query students
    students = Student.query.filter_by(cls=cls_val, group=group_val).filter(
        (Student.session == session_val) | (Student.year == session_val)
    ).all()

    # Filter humanities students who are assigned this subject
    filtered_students = []
    unassigned_count = 0
    for s in students:
        if group_val == 'Humanities':
            status = _is_humanities_subject_applicable(s, subject_code)
            if status is True:
                filtered_students.append(s)
            elif status is None:
                unassigned_count += 1
                filtered_students.append(s) # Show but flagged
        else:
            filtered_students.append(s)

    # Sort students by roll
    def _roll_key(st):
        try:
            return int(st.roll)
        except (ValueError, TypeError):
            return 999999
    filtered_students.sort(key=_roll_key)

    student_ids = [s.id for s in filtered_students]
    existing_marks = {}
    if student_ids:
        marks_rows = Mark.query.filter(
            Mark.student_id.in_(student_ids),
            Mark.exam_type == exam_type,
            Mark.subject_code == subject_code
        ).all()
        for m in marks_rows:
            existing_marks[m.student_id] = {
                'cq': m.cq,
                'mcq': m.mcq,
                'prac': m.prac,
                'absent': bool(m.absent),
                'selectedOptional': m.selected_optional or ''
            }

    data = []
    for s in filtered_students:
        m = existing_marks.get(s.id, {})
        data.append({
            'id': s.id,
            'roll': s.roll,
            'name': s.name,
            'optionalSubjects': s.optional_subjects or '',
            'humanitiesMainSubjects': getattr(s, 'humanities_main_subjects', '') or '',
            'existingMark': m
        })

    return jsonify({
        'ok': True,
        'students': data,
        'totalStudents': len(data),
        'unassignedCount': unassigned_count
    })


@app.route('/api/teacher/save-marks', methods=['POST'])
@require_auth
def save_teacher_marks():
    """Save batch marks submitted by subject teacher."""
    body = request.get_json(force=True, silent=True) or {}
    subject_code = body.get('subjectCode')
    exam_type = body.get('examType')
    year = body.get('year')
    entries = body.get('entries', [])

    if not subject_code or not exam_type or not year:
        return jsonify({'ok': False, 'message': 'subjectCode, examType, and year are required.'}), 400

    # Authorization check for teacher role
    if session.get('role') == 'teacher':
        teacher_subject = session.get('teacher_subject') or ''
        info = _resolve_teacher_subject_info(teacher_subject)
        if str(subject_code) not in info['authorizedCodes']:
            return jsonify({'ok': False, 'message': 'Forbidden: You are only authorized to save marks for your assigned subject.'}), 403

    try:
        saved_count = 0
        cleared_count = 0
        for entry in entries:
            sid = entry.get('studentId')
            if not sid:
                continue

            cq_raw = entry.get('cq')
            mcq_raw = entry.get('mcq')
            prac_raw = entry.get('prac')
            is_absent = bool(entry.get('absent', False))

            is_empty = (not is_absent) and \
                       (cq_raw == '' or cq_raw is None) and \
                       (mcq_raw == '' or mcq_raw is None) and \
                       (prac_raw == '' or prac_raw is None)

            # Remove previous mark row
            Mark.query.filter_by(student_id=sid, exam_type=exam_type, subject_code=str(subject_code)).delete()

            if not is_empty:
                try:
                    cq   = 0 if is_absent else int(float(cq_raw or 0))
                    mcq  = 0 if is_absent else int(float(mcq_raw or 0))
                    prac = 0 if is_absent else int(float(prac_raw or 0))
                except (ValueError, TypeError):
                    return jsonify({'ok': False, 'message': f'Invalid mark format for student {sid}. Marks must be numeric.'}), 400

                selected_optional = entry.get('selectedOptional')
                if selected_optional is None:
                    existing = Mark.query.filter_by(student_id=sid, exam_type=exam_type).first()
                    selected_optional = existing.selected_optional if existing else ''

                mark = Mark(
                    student_id=sid,
                    exam_type=exam_type,
                    year=str(year).strip().replace('–', '-').replace('\u2013', '-'),
                    subject_code=str(subject_code),
                    cq=cq,
                    mcq=mcq,
                    prac=prac,
                    absent=is_absent,
                    selected_optional=selected_optional or ''
                )
                db.session.add(mark)
                saved_count += 1
            else:
                cleared_count += 1

        db.session.commit()
        return jsonify({
            'ok': True,
            'savedCount': saved_count,
            'clearedCount': cleared_count,
            'message': f'Marks successfully saved for {saved_count} student(s).'
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500



# ─────────────────────────────────────────────
# STUDENT PORTAL  (public — no auth required)
# ─────────────────────────────────────────────

@app.route('/api/student-portal/lookup', methods=['GET'])
def student_portal_lookup():
    """
    Public endpoint: find a student by class + group + session + roll.
    Returns minimal info (name, submission status) — no sensitive data.
    """
    cls_val     = (request.args.get('cls') or '').strip()
    group_val   = (request.args.get('group') or '').strip()
    session_val = (request.args.get('session') or '').strip().replace('–', '-').replace('\u2013', '-')
    roll_val    = (request.args.get('roll') or '').strip()

    if not cls_val or not group_val or not session_val or not roll_val:
        return jsonify({'ok': False, 'message': 'All fields are required: cls, group, session, roll'}), 400

    student = Student.query.filter_by(
        cls=cls_val,
        group=group_val,
        roll=roll_val,
    ).filter(
        (Student.session == session_val) | (Student.year == session_val)
    ).first()

    if not student:
        return jsonify({'ok': False, 'message': 'No student found with the provided information. Please check your details and try again.'}), 404

    submitted = bool(student.student_submitted)
    return jsonify({
        'ok':        True,
        'id':        student.id,
        'name':      student.name,
        'cls':       student.cls,
        'group':     student.group,
        'session':   student.session or student.year,
        'roll':      student.roll,
        'submitted': submitted,
        # If already submitted, show current values so student can view them
        'photo':              student.photo if submitted else None,
        'optionalSubjects':   student.optional_subjects,
    })


@app.route('/api/student-portal/submit/<sid>', methods=['POST'])
def student_portal_submit(sid):
    """
    Public endpoint: student uploads photo + selects optional subject.
    One-time only — sets student_submitted = True after first save.
    """
    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    if student.student_submitted:
        return jsonify({
            'ok':      False,
            'message': 'You have already submitted your information. Please contact the college administration to make changes.',
            'already_submitted': True,
        }), 409

    body             = request.get_json(force=True, silent=True) or {}
    optional_subject = (body.get('optional_subject') or '').strip()
    photo_data       = body.get('photo', '')

    if not optional_subject and not photo_data:
        return jsonify({'ok': False, 'message': 'Please upload a photo and/or select an optional subject.'}), 400

    # Save photo if provided
    if photo_data and photo_data.startswith('data:'):
        _delete_photo_file(student.photo)
        student.photo_base64 = photo_data
        new_photo = _save_photo_file(student.id, photo_data)
        if new_photo:
            student.photo = new_photo

    # Save optional subject if provided
    if optional_subject:
        student.optional_subjects = optional_subject

    # Lock: prevent further student edits
    student.student_submitted = True

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500

    return jsonify({
        'ok':      True,
        'message': 'Your information has been saved successfully. You cannot make further changes.',
        'photo':   student.photo,
        'optionalSubjects': student.optional_subjects,
    })


# ─────────────────────────────────────────────
# ADMISSION SYSTEM  (/api/admission/*)
# ─────────────────────────────────────────────

def _generate_application_no():
    """Generate unique application number formatted as ADM-YYYY-XXXX."""
    curr_year = datetime.utcnow().strftime('%Y')
    prefix = f"ADM-{curr_year}-"
    last_app = AdmissionApplication.query.filter(
        AdmissionApplication.application_no.like(f"{prefix}%")
    ).order_by(AdmissionApplication.id.desc()).first()

    seq = 1
    if last_app and last_app.application_no.startswith(prefix):
        try:
            seq = int(last_app.application_no.split('-')[-1]) + 1
        except Exception:
            seq = AdmissionApplication.query.count() + 1
    else:
        seq = AdmissionApplication.query.count() + 1

    app_no = f"{prefix}{seq:04d}"
    while AdmissionApplication.query.filter_by(application_no=app_no).first():
        seq += 1
        app_no = f"{prefix}{seq:04d}"
    return app_no


def _get_next_serial_roll(cls_val, group_val, session_val):
    """
    Auto-generate the next serial roll number for the given class, group, and session.
    Standard Group Starting Ranges:
      - Science: 01, 02, ... (leading 0 for < 10)
      - Humanities: 201, 202, ...
      - Business Studies: 701, 702, ...
      - Others: 1, 2, ...
    Roll increments sequentially from the highest existing roll for this class + group + session.
    """
    students = Student.query.filter_by(
        cls=cls_val,
        group=group_val
    ).filter(
        (Student.session == session_val) | (Student.year == session_val)
    ).all()

    numeric_rolls = []
    for s in students:
        try:
            numeric_rolls.append(int(s.roll))
        except (ValueError, TypeError):
            pass

    grp_lower = (group_val or '').lower()
    if grp_lower.startswith('hum'):
        base = 201
    elif grp_lower.startswith('bus'):
        base = 701
    elif grp_lower.startswith('sci'):
        base = 1
    else:
        base = 1

    if numeric_rolls:
        next_num = max(numeric_rolls) + 1
        if next_num < base:
            next_num = base
    else:
        next_num = base

    # Ensure roll number uniqueness loop
    while True:
        if grp_lower.startswith('sci') and next_num < 10:
            candidate_roll = f"{next_num:02d}"
        else:
            candidate_roll = str(next_num)

        exists = Student.query.filter_by(
            roll=candidate_roll,
            cls=cls_val,
            group=group_val
        ).filter(
            (Student.session == session_val) | (Student.year == session_val)
        ).first()

        if not exists:
            return candidate_roll
        next_num += 1


@app.route('/api/admission/next-roll', methods=['GET'])
@require_auth
def get_next_admission_roll():
    """Admin endpoint: preview next auto-generated roll for class, group, and session."""
    cls_val = (request.args.get('cls') or '').strip()
    group_val = (request.args.get('group') or '').strip()
    session_val = (request.args.get('session') or '').strip().replace('–', '-').replace('\u2013', '-')
    if not cls_val or not group_val:
        return jsonify({'ok': False, 'message': 'Class and Group/Department are required'}), 400
    roll = _get_next_serial_roll(cls_val, group_val, session_val)
    return jsonify({'ok': True, 'roll': roll})


@app.route('/api/admission/apply', methods=['POST'])
@limiter.limit("100 per hour")
def submit_admission_application():
    """
    Public endpoint: submit admission application without prior authentication.
    Generates unique application number and saves to admission_applications table.
    """
    body = request.get_json(force=True, silent=True) or {}

    name = (body.get('name') or '').strip()
    cls_val = (body.get('cls') or '').strip()
    group_val = (body.get('group') or '').strip()
    session_val = (body.get('session') or body.get('year') or '').strip().replace('–', '-').replace('\u2013', '-')
    phone_val = (body.get('phone') or '').strip()

    if not name or not cls_val or not group_val:
        return jsonify({'ok': False, 'message': 'Student Name, Class, and Group/Department are required.'}), 400

    if not session_val:
        session_val = f"{datetime.utcnow().year}-{datetime.utcnow().year + 1}"

    # Field length validation
    _adm_max_lengths = {
        'name': 255, 'father': 255, 'mother': 255, 'roll': 50, 'reg': 50,
        'phone': 20, 'guardian_phone': 20, 'guardian_name': 255, 'address': 1000,
        'ssc_roll': 50, 'ssc_reg': 50, 'ssc_gpa': 10, 'ssc_passing_year': 10,
        'religion': 50, 'nationality': 50,
    }
    for field_name, max_len in _adm_max_lengths.items():
        val = body.get(field_name)
        if val and isinstance(val, str) and len(val.strip()) > max_len:
            clean_label = field_name.replace("_", " ").title()
            return jsonify({'ok': False, 'message': f'{clean_label} exceeds maximum length of {max_len} characters.'}), 400

    # Duplicate detection: Block duplicate applications with same phone number in same session
    if phone_val:
        existing_dup = AdmissionApplication.query.filter_by(
            phone=phone_val,
            session=session_val
        ).first()
        if existing_dup:
            return jsonify({
                'ok': False,
                'message': f'An application with mobile number "{phone_val}" has already been submitted for session {session_val} (Application No: {existing_dup.application_no}). Please use "Track Application Status" to check your status.'
            }), 409

    photo_b64 = body.get('photo', '')
    optional_sub = (body.get('optional_subject') or body.get('optionalSubjects') or '').strip()
    humanities_main = (body.get('humanities_main_subjects') or body.get('humanitiesMainSubjects') or '').strip()

    # Retry loop for application generation to prevent race condition collision
    max_retries = 3
    for attempt in range(max_retries):
        app_no = _generate_application_no()
        photo_url = ''
        if photo_b64 and photo_b64.startswith('data:'):
            photo_url = _save_photo_file(app_no, photo_b64)

        application = AdmissionApplication(
            application_no=app_no,
            name=name,
            roll=(body.get('roll') or '').strip(),
            reg=(body.get('reg') or '').strip(),
            cls=cls_val,
            group=group_val,
            section=(body.get('section') or '').strip(),
            father=(body.get('father') or '').strip(),
            mother=(body.get('mother') or '').strip(),
            dob=(body.get('dob') or '').strip(),
            phone=phone_val,
            religion=(body.get('religion') or '').strip(),
            year=(body.get('year') or '').strip(),
            session=session_val,
            photo=photo_url,
            photo_base64=photo_b64 if photo_b64 and photo_b64.startswith('data:') else '',
            optional_subjects=optional_sub,
            humanities_main_subjects=humanities_main,
            gender=(body.get('gender') or '').strip(),
            blood_group=(body.get('blood_group') or body.get('bloodGroup') or '').strip(),
            nationality=(body.get('nationality') or 'Bangladeshi').strip(),
            address=(body.get('address') or '').strip(),
            guardian_name=(body.get('guardian_name') or body.get('guardianName') or '').strip(),
            guardian_phone=(body.get('guardian_phone') or body.get('guardianPhone') or '').strip(),
            ssc_roll=(body.get('ssc_roll') or body.get('sscRoll') or '').strip(),
            ssc_reg=(body.get('ssc_reg') or body.get('sscReg') or '').strip(),
            ssc_board=(body.get('ssc_board') or body.get('sscBoard') or '').strip(),
            ssc_gpa=(body.get('ssc_gpa') or body.get('sscGpa') or '').strip(),
            ssc_passing_year=(body.get('ssc_passing_year') or body.get('sscPassingYear') or '').strip(),
            ssc_group=(body.get('ssc_group') or body.get('sscGroup') or '').strip(),
            status='pending',
            submitted_at=datetime.utcnow(),
        )

        db.session.add(application)
        try:
            db.session.commit()
            return jsonify({
                'ok': True,
                'message': 'Application submitted successfully',
                'applicationNo': app_no,
                'data': application.to_dict()
            }), 201
        except Exception as e:
            db.session.rollback()
            if attempt < max_retries - 1:
                continue
            return jsonify({'ok': False, 'message': f'Failed to submit application: {str(e)}'}), 500


@app.route('/api/admission/status/<string:app_no>', methods=['GET'])
def get_admission_status(app_no):
    """
    Public endpoint: check admission application status by application number.
    Returns status and basic application details for the student.
    """
    clean_no = app_no.strip()
    app_record = AdmissionApplication.query.filter_by(application_no=clean_no).first()
    if not app_record:
        return jsonify({'ok': False, 'message': f'No application found with Application Number "{clean_no}".'}), 404

    return jsonify({
        'ok': True,
        'data': app_record.to_dict()
    })


@app.route('/api/admission/applications', methods=['GET'])
@require_auth
def list_admission_applications():
    """
    Admin endpoint: list all admission applications with optional filtering.
    Filters: status, cls, group, session, q (search).
    """
    status_filter = (request.args.get('status') or '').strip().lower()
    cls_filter = (request.args.get('cls') or '').strip()
    group_filter = (request.args.get('group') or '').strip()
    session_val = (request.args.get('session') or '').strip().replace('–', '-').replace('\u2013', '-')
    q = (request.args.get('q') or '').strip().lower()

    query = AdmissionApplication.query

    if status_filter and status_filter != 'all':
        query = query.filter(AdmissionApplication.status == status_filter)
    if cls_filter:
        query = query.filter(AdmissionApplication.cls == cls_filter)
    if group_filter:
        query = query.filter(AdmissionApplication.group == group_filter)
    if session_val:
        query = query.filter(AdmissionApplication.session == session_val)

    if q:
        search_pattern = f"%{q}%"
        query = query.filter(
            AdmissionApplication.application_no.ilike(search_pattern) |
            AdmissionApplication.name.ilike(search_pattern) |
            AdmissionApplication.phone.ilike(search_pattern) |
            AdmissionApplication.roll.ilike(search_pattern) |
            AdmissionApplication.ssc_roll.ilike(search_pattern)
        )

    records = query.order_by(AdmissionApplication.id.desc()).all()

    # Get overall counts
    total_cnt = AdmissionApplication.query.count()
    pending_cnt = AdmissionApplication.query.filter_by(status='pending').count()
    approved_cnt = AdmissionApplication.query.filter_by(status='approved').count()
    rejected_cnt = AdmissionApplication.query.filter_by(status='rejected').count()

    return jsonify({
        'ok': True,
        'data': [r.to_dict() for r in records],
        'counts': {
            'total': total_cnt,
            'pending': pending_cnt,
            'approved': approved_cnt,
            'rejected': rejected_cnt
        }
    })


@app.route('/api/admission/applications/<int:app_id>', methods=['GET'])
@require_auth
def get_admission_application(app_id):
    """Admin endpoint: get detailed application by ID."""
    app_record = db.session.get(AdmissionApplication, app_id)
    if not app_record:
        return jsonify({'ok': False, 'message': 'Application not found'}), 404
    return jsonify({'ok': True, 'data': app_record.to_dict()})


@app.route('/api/admission/applications/<int:app_id>', methods=['PUT'])
@require_auth
def update_admission_application(app_id):
    """Admin endpoint: edit application data before or after review."""
    app_record = db.session.get(AdmissionApplication, app_id)
    if not app_record:
        return jsonify({'ok': False, 'message': 'Application not found'}), 404

    body = request.get_json(force=True, silent=True) or {}

    # Update allowed fields
    field_mappings = [
        ('name', 'name'),
        ('roll', 'roll'),
        ('reg', 'reg'),
        ('cls', 'cls'),
        ('group', 'group'),
        ('section', 'section'),
        ('father', 'father'),
        ('mother', 'mother'),
        ('dob', 'dob'),
        ('phone', 'phone'),
        ('religion', 'religion'),
        ('year', 'year'),
        ('session', 'session'),
        ('gender', 'gender'),
        ('blood_group', 'blood_group'),
        ('nationality', 'nationality'),
        ('address', 'address'),
        ('guardian_name', 'guardian_name'),
        ('guardian_phone', 'guardian_phone'),
        ('ssc_roll', 'ssc_roll'),
        ('ssc_reg', 'ssc_reg'),
        ('ssc_board', 'ssc_board'),
        ('ssc_gpa', 'ssc_gpa'),
        ('ssc_passing_year', 'ssc_passing_year'),
        ('ssc_group', 'ssc_group'),
        ('admin_remarks', 'admin_remarks'),
    ]

    for body_key, attr_name in field_mappings:
        if body_key in body:
            val = body[body_key]
            if isinstance(val, str):
                val = val.strip()
            setattr(app_record, attr_name, val)

    # CamelCase aliases
    if 'bloodGroup' in body:
        app_record.blood_group = (body['bloodGroup'] or '').strip()
    if 'guardianName' in body:
        app_record.guardian_name = (body['guardianName'] or '').strip()
    if 'guardianPhone' in body:
        app_record.guardian_phone = (body['guardianPhone'] or '').strip()
    if 'sscRoll' in body:
        app_record.ssc_roll = (body['sscRoll'] or '').strip()
    if 'sscReg' in body:
        app_record.ssc_reg = (body['sscReg'] or '').strip()
    if 'sscBoard' in body:
        app_record.ssc_board = (body['sscBoard'] or '').strip()
    if 'sscGpa' in body:
        app_record.ssc_gpa = (body['sscGpa'] or '').strip()
    if 'sscPassingYear' in body:
        app_record.ssc_passing_year = (body['sscPassingYear'] or '').strip()
    if 'sscGroup' in body:
        app_record.ssc_group = (body['sscGroup'] or '').strip()
    if 'adminRemarks' in body:
        app_record.admin_remarks = (body['adminRemarks'] or '').strip()
    if 'optionalSubjects' in body:
        app_record.optional_subjects = (body['optionalSubjects'] or '').strip()
    elif 'optional_subject' in body:
        app_record.optional_subjects = (body['optional_subject'] or '').strip()
    if 'humanitiesMainSubjects' in body:
        app_record.humanities_main_subjects = (body['humanitiesMainSubjects'] or '').strip()
    elif 'humanities_main_subjects' in body:
        app_record.humanities_main_subjects = (body['humanities_main_subjects'] or '').strip()

    # Update photo if new base64 provided
    photo_b64 = body.get('photo', '')
    if photo_b64 and photo_b64.startswith('data:'):
        _delete_photo_file(app_record.photo)
        app_record.photo_base64 = photo_b64
        new_url = _save_photo_file(app_record.application_no, photo_b64)
        if new_url:
            app_record.photo = new_url

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Failed to update application: {str(e)}'}), 500

    return jsonify({'ok': True, 'message': 'Application updated successfully', 'data': app_record.to_dict()})


@app.route('/api/admission/applications/<int:app_id>/approve', methods=['POST'])
@require_auth
def approve_admission_application(app_id):
    """
    Admin endpoint: approve admission application and transfer student data to main student database.
    Transfers data organized by class, group (department), session, and roll number.
    """
    app_record = db.session.get(AdmissionApplication, app_id)
    if not app_record:
        return jsonify({'ok': False, 'message': 'Application not found'}), 404

    if app_record.status == 'approved':
        return jsonify({
            'ok': False,
            'message': 'This application has already been approved and enrolled.'
        }), 409

    body = request.get_json(force=True, silent=True) or {}

    # Target assignment fields (admin can override during approval)
    target_cls = (body.get('cls') or app_record.cls or '').strip()
    target_group = (body.get('group') or app_record.group or '').strip()
    target_session = (body.get('session') or app_record.session or app_record.year or '').strip().replace('–', '-').replace('\u2013', '-')
    target_section = (body.get('section') if 'section' in body else app_record.section or '').strip()
    target_roll = (body.get('roll') or app_record.roll or '').strip()

    if not target_cls or not target_group:
        return jsonify({'ok': False, 'message': 'Class and Group/Department are required for approval.'}), 400

    # Auto-generate next serial roll number for this class + group + session if not assigned
    if not target_roll:
        target_roll = _get_next_serial_roll(target_cls, target_group, target_session)

    # Verify roll uniqueness within class + group + session
    existing = Student.query.filter_by(
        roll=target_roll,
        cls=target_cls,
        group=target_group,
    ).filter(
        (Student.session == target_session) | (Student.year == target_session)
    ).first()

    if existing:
        return jsonify({
            'ok': False,
            'message': f'Roll number "{target_roll}" already exists in {target_cls} ({target_group}) for session {target_session}. Please assign a unique roll number.'
        }), 409

    # Generate unique student ID (16 hex chars, matching existing system)
    student_id = str(uuid.uuid4().hex[:16])

    # Handle photo transfer
    student_photo_url = ''
    student_photo_b64 = app_record.photo_base64 or ''
    if student_photo_b64 and student_photo_b64.startswith('data:'):
        student_photo_url = _save_photo_file(student_id, student_photo_b64)
    elif app_record.photo:
        student_photo_url = app_record.photo

    # Clean up old admission photo file if re-saved with student_id
    if app_record.photo and student_photo_url and app_record.photo != student_photo_url and app_record.application_no in app_record.photo:
        _delete_photo_file(app_record.photo)

    # Create Student in main database
    new_student = Student(
        id=student_id,
        name=app_record.name,
        roll=target_roll,
        reg=app_record.reg or '',
        cls=target_cls,
        group=target_group,
        section=target_section,
        father=app_record.father or '',
        mother=app_record.mother or '',
        dob=app_record.dob or '',
        phone=app_record.phone or '',
        religion=app_record.religion or '',
        year=app_record.year or (target_session.split('-')[0] if '-' in target_session else target_session),
        session=target_session,
        photo=student_photo_url,
        photo_base64=student_photo_b64,
        optional_subjects=app_record.optional_subjects or '',
        humanities_main_subjects=app_record.humanities_main_subjects or '',
        student_submitted=True,
    )

    # Update application record
    app_record.roll = target_roll
    app_record.cls = target_cls
    app_record.group = target_group
    app_record.session = target_session
    app_record.section = target_section
    app_record.status = 'approved'
    app_record.approved_student_id = student_id
    app_record.reviewed_at = datetime.utcnow()
    if 'adminRemarks' in body or 'admin_remarks' in body:
        app_record.admin_remarks = (body.get('adminRemarks') or body.get('admin_remarks') or '').strip()

    db.session.add(new_student)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Failed to approve application: {str(e)}'}), 500

    return jsonify({
        'ok': True,
        'message': f'Application approved successfully! Student {new_student.name} enrolled with Roll {target_roll}.',
        'student': new_student.to_dict(),
        'application': app_record.to_dict()
    })


@app.route('/api/admission/applications/<int:app_id>/reject', methods=['POST'])
@require_auth
def reject_admission_application(app_id):
    """Admin endpoint: mark application as rejected with optional remarks."""
    app_record = db.session.get(AdmissionApplication, app_id)
    if not app_record:
        return jsonify({'ok': False, 'message': 'Application not found'}), 404

    body = request.get_json(force=True, silent=True) or {}
    remarks = (body.get('remarks') or body.get('adminRemarks') or body.get('admin_remarks') or '').strip()

    # If previously approved, remove enrolled student from main database
    if app_record.approved_student_id:
        enrolled_student = db.session.get(Student, app_record.approved_student_id)
        if enrolled_student:
            if enrolled_student.photo and app_record.approved_student_id in enrolled_student.photo:
                _delete_photo_file(enrolled_student.photo)
            db.session.delete(enrolled_student)
        app_record.approved_student_id = ''

    app_record.status = 'rejected'
    if remarks:
        app_record.admin_remarks = remarks
    app_record.reviewed_at = datetime.utcnow()

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Failed to reject application: {str(e)}'}), 500

    return jsonify({
        'ok': True,
        'message': 'Application marked as rejected.',
        'data': app_record.to_dict()
    })


@app.route('/api/admission/applications/<int:app_id>', methods=['DELETE'])
@require_auth
def delete_admission_application(app_id):
    """Admin endpoint: delete an application."""
    app_record = db.session.get(AdmissionApplication, app_id)
    if not app_record:
        return jsonify({'ok': False, 'message': 'Application not found'}), 404

    # If application was approved and student exists in database, delete student as well
    if app_record.approved_student_id:
        enrolled_student = db.session.get(Student, app_record.approved_student_id)
        if enrolled_student:
            if enrolled_student.photo and app_record.approved_student_id in enrolled_student.photo:
                _delete_photo_file(enrolled_student.photo)
            db.session.delete(enrolled_student)

    # If photo exists on disk and is named after this application, remove it
    if app_record.photo and app_record.application_no in app_record.photo:
        _delete_photo_file(app_record.photo)

    db.session.delete(app_record)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Failed to delete application: {str(e)}'}), 500

    return jsonify({'ok': True, 'message': 'Application deleted successfully.'})


# ─────────────────────────────────────────────
# STUDENTS  (/api/students)
# ─────────────────────────────────────────────

@app.route('/api/students', methods=['GET'])
@require_auth
def get_students():
    cls_filter   = request.args.get('cls')
    group_filter = request.args.get('group')
    session_val  = request.args.get('session')
    if session_val:
        session_val = session_val.strip().replace('–', '-').replace('\u2013', '-')
    q            = (request.args.get('q') or '').lower()

    query = Student.query

    if cls_filter:
        query = query.filter_by(cls=cls_filter)
    if group_filter:
        query = query.filter_by(group=group_filter)
    if session_val:
        query = query.filter(
            (Student.session == session_val) | (Student.year == session_val)
        )
    if q:
        query = query.filter(
            (Student.name.ilike(f'%{q}%')) |
            (Student.roll.ilike(f'%{q}%'))
        )

    try:
        students = [s.to_dict() for s in query.all()]
        return jsonify({'ok': True, 'data': students})
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500


@app.route('/api/students', methods=['POST'])
@require_auth
def add_student():
    body = request.get_json(force=True, silent=True) or {}
    required = ['name', 'roll', 'cls', 'group']
    for field in required:
        if not body.get(field):
            return jsonify({'ok': False, 'message': f'Field "{field}" is required'}), 400

    # Input length validation (ISSUE-024)
    _MAX_LENGTHS = {
        'name': 255, 'roll': 50, 'reg': 50, 'cls': 50, 'group': 50,
        'section': 50, 'father': 255, 'mother': 255, 'dob': 50,
        'phone': 20, 'religion': 50, 'year': 10, 'session': 50,
    }
    for _field, _max_len in _MAX_LENGTHS.items():
        _val = body.get(_field, '')
        if _val and len(str(_val)) > _max_len:
            return jsonify({'ok': False, 'message': f'Field "{_field}" exceeds maximum length of {_max_len} characters'}), 400

    # Scope roll uniqueness check to same class, group and session (ISSUE-011)
    _session_val = (body.get('session') or body.get('year') or '').strip().replace('–', '-').replace('\u2013', '-')
    _existing = Student.query.filter_by(
        roll=body['roll'],
        cls=body['cls'],
        group=body['group'],
    ).filter(
        (Student.session == _session_val) | (Student.year == _session_val)
    ).first()
    if _existing:
        return jsonify({'ok': False, 'message': f'Roll {body["roll"]} already exists in {body["cls"]} / {body["group"]} for session {_session_val}'}), 409

    student_id   = str(uuid.uuid4().hex[:16])
    photo_b64    = body.get('photo', '')
    photo_url    = _save_photo_file(student_id, photo_b64)

    student = Student(
        id=student_id,
        name=body.get('name', ''),
        roll=body.get('roll', ''),
        reg=body.get('reg', ''),
        cls=body.get('cls', ''),
        group=body.get('group', ''),
        section=body.get('section', ''),
        father=body.get('father', ''),
        mother=body.get('mother', ''),
        dob=body.get('dob', ''),
        phone=body.get('phone', ''),
        religion=body.get('religion', ''),
        year=(body.get('year') or '').strip().replace('–', '-').replace('\u2013', '-'),
        session=(body.get('session') or body.get('year') or '').strip().replace('–', '-').replace('\u2013', '-'),
        photo=photo_url,
        photo_base64=photo_b64,
        optional_subjects=body.get('optional_subject', ''),
        humanities_main_subjects=body.get('humanities_main_subjects') or body.get('humanitiesMainSubjects') or '',
    )
    db.session.add(student)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'data': student.to_dict()}), 201


@app.route('/api/students/<sid>', methods=['GET'])
@require_auth
def get_student(sid):
    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404
    return jsonify({'ok': True, 'data': student.to_dict()})


def _resolve_optional_subjects(group: str, optional_subject: str) -> list:
    """
    Return the resolved subject list for a student, substituting the generic
    'optional' placeholder entries with the student's specific chosen codes.

    optional_subject format: "CODE1/CODE2"  e.g. "178/179" or "265/266"

    Science vs Business distinction:
    - Science:   student picks ONE pair as the 4th/optional subject; the OTHER pair
                 stays in the list as a COMPULSORY main subject (both pairs always present).
    - Business:  student picks ONE pair to study; the OTHER pair is dropped entirely
                 from the subject list (student does not study it at all).
    """
    import copy
    opt_codes = [c.strip() for c in (optional_subject or '').split('/') if c.strip()]
    base = copy.deepcopy(SUBJECT_LIST.get(group, []))

    if not opt_codes:
        # No optional specified — return base list as-is (caller handles placeholders)
        return base

    # Code→name lookup (extend as needed)
    OPT_NAMES = {
        '178': 'Biology 1st Paper',           '179': 'Biology 2nd Paper',
        '265': 'Higher Mathematics 1st Paper','266': 'Higher Mathematics 2nd Paper',
        '121': 'Logic 1st Paper',             '122': 'Logic 2nd Paper',
        '273': 'Home Science 1st Paper',      '274': 'Home Science 2nd Paper',
        '109': 'Economics 1st Paper',         '110': 'Economics 2nd Paper',
    }

    # For Business: the unchosen optional pair is completely excluded.
    # For Science (and others): the unchosen optional pair becomes a compulsory main subject.
    business_exclusive = (group == 'Business')

    resolved = []
    for sub in base:
        if not sub.get('optional'):
            resolved.append(sub)
            continue
        if sub['code'] in opt_codes:
            # Chosen optional: include as the 4th/optional subject
            resolved.append({**sub, 'name': OPT_NAMES.get(sub['code'], sub['name'])})
        elif not business_exclusive:
            # Science: unchosen optional pair is kept as a compulsory main subject
            resolved.append({**sub, 'name': OPT_NAMES.get(sub['code'], sub['name']), 'optional': False})
        # else (Business): unchosen optional pair is silently dropped
    return resolved


@app.route('/api/students/<sid>/subjects', methods=['GET'])
@require_auth
def get_student_subjects(sid):
    """Return the resolved subject list for a student, respecting their optional_subject."""
    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404
    if student.group == 'Humanities':
        subjects = _get_humanities_subject_list(student)
        if subjects is None:
            subjects = []
    else:
        subjects = _resolve_optional_subjects(student.group, getattr(student, 'optional_subjects', '') or '')
    cls = student.cls or 'Class-XI'
    if cls == 'Class-XI':
        subjects = [sub for sub in subjects if not ('2nd' in sub['name'] or '2nd Paper' in sub['name'] or sub['name'].endswith(' 2nd'))]
    elif cls == 'Class-XII':
        subjects = [sub for sub in subjects if not ('1st' in sub['name'] or '1st Paper' in sub['name'] or sub['name'].endswith(' 1st'))]

    # Dynamically rename Sociology (116) and Islamic History & Culture (267) to append paper number
    import copy
    temp_subs = []
    for sub in subjects:
        s = copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        temp_subs.append(s)
    subjects = temp_subs

    return jsonify({'ok': True, 'data': subjects, 'optional_subject': getattr(student, 'optional_subjects', '')})


@app.route('/api/students/<sid>', methods=['PUT'])
@require_admin
def update_student(sid):
    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    body    = request.get_json(force=True, silent=True) or {}
    allowed = ['name', 'roll', 'reg', 'cls', 'group', 'section', 'father', 'mother',
               'dob', 'phone', 'religion', 'year', 'session', 'photo', 'optional_subjects', 'humanities_main_subjects']

    # Also accept the 'optional_subject' alias (without the trailing 's') that the frontend sends
    if 'optional_subject' in body and 'optional_subjects' not in body:
        body['optional_subjects'] = body['optional_subject']

    # Also accept the camelCase 'humanitiesMainSubjects' field and map it
    if 'humanitiesMainSubjects' in body and 'humanities_main_subjects' not in body:
        body['humanities_main_subjects'] = body['humanitiesMainSubjects']

    for key in allowed:
        if key not in body:
            continue
        if key == 'photo':
            val = body[key]
            if val and val.startswith('data:'):
                _delete_photo_file(student.photo)
                student.photo_base64 = val
                student.photo = _save_photo_file(sid, val)
            elif val == '':
                _delete_photo_file(student.photo)
                student.photo_base64 = ''
                student.photo = ''
        else:
            val = body[key]
            if key in ('session', 'year') and isinstance(val, str):
                val = val.strip().replace('–', '-').replace('\u2013', '-')
            setattr(student, key, val)

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'data': student.to_dict()})


@app.route('/api/students/<sid>', methods=['DELETE'])
@require_admin
def delete_student(sid):
    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    _delete_photo_file(student.photo)
    # cascade='all, delete-orphan' on the relationship automatically removes marks
    db.session.delete(student)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'message': 'Student deleted'})


# ─────────────────────────────────────────────
# STUDENT IMPORT
# Photo column removed — upload photos individually per student
# ─────────────────────────────────────────────
def _parse_excel_file(file):
    if not HAS_OPENPYXL:
        return None, "openpyxl not installed. Run: pip install openpyxl"
    try:
        wb = load_workbook(file)
        ws = wb.active
        headers = []
        for cell in ws[1]:
            headers.append(cell.value.lower().replace(' ', '').strip() if cell.value else '')

        column_map = {
            'name': 'name', 'roll': 'roll', 'registration': 'reg',
            'class': 'cls', 'group': 'group', 'section': 'section',
            'father': 'father', 'mother': 'mother', 'dob': 'dob',
            'phone': 'phone', 'religion': 'religion', 'session': 'session',
            'year': 'year', 'optionalsubject': 'optional_subject',
            'optional': 'optional_subject',
        }
        col_indices = {}
        for expected, field in column_map.items():
            for i, header in enumerate(headers):
                if expected in header:
                    col_indices[field] = i
                    break

        students, preview_samples = [], []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or all(cell is None for cell in row):
                continue
            student = {}
            for field, col_idx in col_indices.items():
                if col_idx < len(row) and row[col_idx] is not None:
                    student[field] = str(row[col_idx]).strip()
            if student.get('name') and student.get('roll'):
                students.append(student)
                if len(preview_samples) < 3:
                    preview_samples.append(student)
        return students, preview_samples
    except Exception as e:
        return None, f"Failed to parse Excel: {str(e)}"


@app.route('/api/students/import/preview', methods=['POST'])
@require_auth
def import_preview():
    if 'file' not in request.files:
        return jsonify({'ok': False, 'message': 'No file provided'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'ok': False, 'message': 'No file selected'}), 400
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'ok': False, 'message': 'Only Excel files (.xlsx, .xls) are supported'}), 400
    students, preview = _parse_excel_file(file)
    if students is None:
        return jsonify({'ok': False, 'message': preview}), 400
    return jsonify({'ok': True, 'data': students,
                    'preview': {'rows': len(students), 'samples': preview}})


@app.route('/api/students/import', methods=['POST'])
@app.route('/api/students/bulk-import', methods=['POST'])  # Alias for frontend consistency
@require_auth
def import_students():
    body        = request.get_json(force=True, silent=True) or {}
    import_list = body.get('students', [])
    if not import_list:
        return jsonify({'ok': False, 'message': 'No students provided'}), 400

    # Scope roll uniqueness to (roll, cls, group, session) so the same roll in different years is allowed
    existing_rolls = set()
    for _s in db.session.query(Student.roll, Student.cls, Student.group, Student.session).all():
        existing_rolls.add((_s[0], _s[1], _s[2], _s[3]))
    imported = skipped = 0

    for student_data in import_list:
        if not student_data.get('name') or not student_data.get('roll'):
            skipped += 1
            continue
        _imp_roll = student_data['roll']
        _imp_cls = student_data.get('cls', 'Class-XI')
        _imp_group = student_data.get('group', 'Science')
        _imp_session = (student_data.get('session') or student_data.get('year', '')).strip().replace('\u2013', '-').replace('\u2013', '-')
        if (_imp_roll, _imp_cls, _imp_group, _imp_session) in existing_rolls:
            skipped += 1
            continue

        # FIX: use uuid to guarantee unique IDs even in rapid bulk imports
        student = Student(
            id=uuid.uuid4().hex[:16],
            name=student_data.get('name', ''),
            roll=student_data.get('roll', ''),
            reg=student_data.get('reg', ''),
            cls=_imp_cls,
            group=_imp_group,
            section=student_data.get('section', ''),
            father=student_data.get('father', ''),
            mother=student_data.get('mother', ''),
            dob=student_data.get('dob', ''),
            phone=student_data.get('phone', ''),
            religion=student_data.get('religion', ''),
            year=student_data.get('year', '').strip().replace('\u2013', '-').replace('\u2013', '-'),
            session=_imp_session,
            photo='',
            optional_subjects=(
                student_data.get('optional_subject') or
                student_data.get('optional_subjects') or
                student_data.get('optionalSubjects') or
                ''
            ),
            humanities_main_subjects=(
                student_data.get('humanities_main_subjects') or
                student_data.get('humanitiesMainSubjects') or
                ''
            ),
        )
        db.session.add(student)
        existing_rolls.add((_imp_roll, _imp_cls, _imp_group, _imp_session))
        imported += 1

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error during import: {str(e)}'}), 500
    return jsonify({'ok': True, 'imported': imported, 'skipped': skipped,
                    'message': f'Successfully imported {imported} students'})


@app.route('/api/students/humanities-subjects-bulk/preview', methods=['POST'])
@require_auth
def bulk_humanities_subjects_preview():
    if 'file' not in request.files:
        return jsonify({'ok': False, 'message': 'No file provided'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'ok': False, 'message': 'No file selected'}), 400

    filename = file.filename.lower()
    rows = []

    if filename.endswith('.csv'):
        import csv
        import io
        try:
            stream = io.StringIO(file.stream.read().decode("utf-8"), newline=None)
            reader = csv.reader(stream)
            header = next(reader, None)
            if not header:
                return jsonify({'ok': False, 'message': 'File is empty'}), 400

            # Normalize header keys to match client-side expectations (lowercase, no spaces, no underscores)
            norm_header = [h.lower().replace(' ', '').replace('_', '').strip() for h in header]
            
            for row in reader:
                if not row or all(cell.strip() == '' for cell in row):
                    continue
                item = {}
                for idx, h in enumerate(norm_header):
                    if idx < len(row):
                        item[h] = row[idx].strip()
                rows.append(item)
        except Exception as e:
            return jsonify({'ok': False, 'message': f'Failed to parse CSV: {str(e)}'}), 400
    elif filename.endswith(('.xlsx', '.xls')):
        if not HAS_OPENPYXL:
            return jsonify({'ok': False, 'message': 'openpyxl not installed on server'}), 400
            
        try:
            # Import locally to be safe
            from openpyxl import load_workbook
            wb = load_workbook(file)
            ws = wb.active
            header_cells = [cell.value for cell in ws[1]]
            norm_header = [str(h).lower().replace(' ', '').replace('_', '').strip() if h is not None else '' for h in header_cells]
            
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or all(cell is None for cell in row):
                    continue
                item = {}
                for idx, h in enumerate(norm_header):
                    if idx < len(row) and row[idx] is not None:
                        item[h] = str(row[idx]).strip()
                rows.append(item)
        except Exception as e:
            return jsonify({'ok': False, 'message': f'Failed to parse Excel: {str(e)}'}), 400
    else:
        return jsonify({'ok': False, 'message': 'Only Excel (.xlsx, .xls) and CSV (.csv) files are supported'}), 400

    return jsonify({'ok': True, 'data': rows})


@app.route('/api/students/humanities-subjects-bulk', methods=['POST'])
@require_auth
def bulk_humanities_subjects():
    body = request.get_json(force=True, silent=True) or {}
    cls = body.get('cls')
    session = body.get('session')
    entries = body.get('entries', [])

    if not cls or not session:
        return jsonify({'ok': False, 'message': 'Class and Session are required'}), 400
    if not entries:
        return jsonify({'ok': False, 'message': 'No entries provided'}), 400

    saved = 0
    not_found = 0
    skipped = 0
    total = len(entries)
    results = []

    for entry in entries:
        roll = str(entry.get('roll') or '').strip()
        main_subs = str(entry.get('mainSubjects') or '').strip()
        optional = str(entry.get('optional') or '').strip()

        if not roll:
            continue

        # Look up student by cls, session, and roll
        stu = Student.query.filter_by(cls=cls, roll=roll).filter(
            (Student.session == session) | (Student.year == session)
        ).first()
        if not stu:
            not_found += 1
            results.append({
                'roll': roll,
                'status': 'not_found',
                'message': 'Student not found in this class/session'
            })
            continue

        if stu.group != 'Humanities':
            skipped += 1
            results.append({
                'roll': roll,
                'status': 'skipped',
                'message': f'Student is in {stu.group} group, not Humanities'
            })
            continue

        # Assign subjects
        stu.humanities_main_subjects = main_subs
        stu.optional_subjects = optional
        db.session.add(stu)
        saved += 1
        results.append({
            'roll': roll,
            'status': 'saved'
        })

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error during assignment: {str(e)}'}), 500

    return jsonify({
        'ok': True,
        'saved': saved,
        'not_found': not_found,
        'skipped': skipped,
        'total': total,
        'results': results
    })



# ─────────────────────────────────────────────
# TEACHERS  (/api/teachers)
# ─────────────────────────────────────────────
@app.route('/api/teachers', methods=['GET'])
@require_auth
def get_teachers():
    q     = (request.args.get('q') or '').lower()
    query = Teacher.query

    if q:
        query = query.filter(
            (Teacher.name.ilike(f'%{q}%')) |
            (Teacher.email.ilike(f'%{q}%')) |
            (Teacher.subject.ilike(f'%{q}%'))
        )

    teachers = [t.to_dict() for t in query.all()]
    return jsonify({'ok': True, 'data': teachers})


@app.route('/api/teachers', methods=['POST'])
@require_admin
def add_teacher():
    body     = request.get_json(force=True, silent=True) or {}
    required = ['name', 'email', 'phone', 'subject', 'qualification']
    for field in required:
        if not body.get(field):
            return jsonify({'ok': False, 'message': f'Field "{field}" is required'}), 400

    teacher = Teacher(
        id='T' + uuid.uuid4().hex[:14],
        name=body.get('name', ''),
        email=body.get('email', ''),
        phone=body.get('phone', ''),
        subject=body.get('subject', ''),
        classes=body.get('classes', '—'),
        qualification=body.get('qualification', ''),
        experience=int(body.get('experience', 0) or 0),
        empid=body.get('empid', ''),
        joining=body.get('joining', ''),
        address=body.get('address', ''),
    )
    db.session.add(teacher)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'data': teacher.to_dict()}), 201


@app.route('/api/teachers/<tid>', methods=['PUT'])
@require_admin
def update_teacher(tid):
    teacher = Teacher.query.filter_by(id=tid).first()
    if not teacher:
        return jsonify({'ok': False, 'message': 'Teacher not found'}), 404

    body    = request.get_json(force=True, silent=True) or {}
    allowed = ['name', 'email', 'phone', 'subject', 'classes', 'qualification',
               'experience', 'empid', 'joining', 'address']
    for key in allowed:
        if key in body:
            setattr(teacher, key, body[key])

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'data': teacher.to_dict()})


@app.route('/api/teachers/<tid>', methods=['DELETE'])
@require_admin
def delete_teacher(tid):
    teacher = Teacher.query.filter_by(id=tid).first()
    if not teacher:
        return jsonify({'ok': False, 'message': 'Teacher not found'}), 404

    db.session.delete(teacher)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'message': 'Teacher deleted'})


# ─────────────────────────────────────────────
# MARKS  (/api/marks)
# ─────────────────────────────────────────────
def _get_marks_dict(student_id=None):
    """Convert database marks to the hierarchical JSON format used by frontend.
    Format: {student_id: {exam_type: {subject_code: {cq,mcq,prac,ey,examType,year},
                                      selectedOptional: str}}}
    """
    result = {}

    if student_id:
        if isinstance(student_id, (list, tuple, set)):
            marks = Mark.query.filter(Mark.student_id.in_(student_id)).all()
        else:
            marks = Mark.query.filter_by(student_id=student_id).all()
    else:
        marks = Mark.query.all()

    for mark in marks:
        sid      = mark.student_id
        raw_exam = mark.exam_type or ''
        canon    = normalize_exam_type(raw_exam)
        subj     = mark.subject_code

        result.setdefault(sid, {}).setdefault(canon, {})

        entry = {
            'cq':       mark.cq,
            'mcq':      mark.mcq,
            'prac':     mark.prac,
            'absent':   mark.absent or False,
            'ey':       mark.year,
            'examType': canon,
            'year':     mark.year,
        }
        result[sid][canon][subj] = entry

        if mark.selected_optional:
            result[sid][canon]['selectedOptional'] = mark.selected_optional

        # Standard aliases so frontend lookups succeed with both variations
        if canon == 'Pre-Test':
            result[sid].setdefault('Pre-test', result[sid][canon])
        elif canon == 'Half Yearly':
            result[sid].setdefault('Half-Yearly', result[sid][canon])
        if raw_exam and raw_exam != canon:
            result[sid].setdefault(raw_exam, result[sid][canon])

    return result


@app.route('/api/marks', methods=['GET'])
@require_auth
def get_all_marks():
    return jsonify({'ok': True, 'data': _get_marks_dict()})


@app.route('/api/marks', methods=['DELETE'])
@require_admin
def clear_all_marks():
    count = Mark.query.count()
    Mark.query.delete()
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'message': f'All {count} mark records cleared'})


@app.route('/api/marks/<sid>', methods=['GET'])
@require_auth
def get_marks(sid):
    result = {}
    for mark in Mark.query.filter_by(student_id=sid).all():
        raw_exam = mark.exam_type or ''
        canon    = normalize_exam_type(raw_exam)
        subj     = mark.subject_code

        result.setdefault(canon, {})
        entry = {
            'cq':       mark.cq,
            'mcq':      mark.mcq,
            'prac':     mark.prac,
            'absent':   mark.absent or False,
            'ey':       mark.year,
            'examType': canon,
            'year':     mark.year,
        }
        result[canon][subj] = entry

        if mark.selected_optional:
            result[canon]['selectedOptional'] = mark.selected_optional

        # Standard aliases
        if canon == 'Pre-Test':
            result.setdefault('Pre-test', result[canon])
        elif canon == 'Half Yearly':
            result.setdefault('Half-Yearly', result[canon])
        if raw_exam and raw_exam != canon:
            result.setdefault(raw_exam, result[canon])

    return jsonify({'ok': True, 'data': result})


@app.route('/api/students/bulk-photo', methods=['POST'])
@require_auth
def bulk_photo_upload():
    """
    Bulk photo upload endpoint.
    Receives a list of { roll, photo } entries, matches each roll to a student
    (filtered by cls + group + optional session), saves photo using _save_photo_file.

    Request body:
    {
      "cls":     "Class-XI",
      "group":   "Science",
      "session": "2024-2025",   // optional
      "entries": [
        { "roll": "5",  "photo": "data:image/jpeg;base64,..." },
        { "roll": "12", "photo": "data:image/jpeg;base64,..." }
      ]
    }
    """
    body    = request.get_json(force=True, silent=True) or {}
    cls     = (body.get('cls')     or '').strip()
    group   = (body.get('group')   or '').strip()
    ses     = (body.get('session') or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    entries = body.get('entries', [])

    if not cls or not group:
        return jsonify({'ok': False, 'message': 'cls and group are required'}), 400
    if not entries:
        return jsonify({'ok': False, 'message': 'No entries provided'}), 400

    results    = []
    saved_cnt  = 0
    notfnd_cnt = 0

    for entry in entries:
        roll      = str(entry.get('roll') or '').strip()
        photo_b64 = entry.get('photo', '')

        if not roll:
            results.append({'roll': roll, 'name': None, 'status': 'invalid', 'message': 'No roll number'})
            continue

        # Find student: cls + group, optionally + session
        query = Student.query.filter_by(cls=cls, group=group)
        if ses:
            query = query.filter(
                (Student.session == ses) | (Student.year == ses)
            )
        students = query.all()
        student = None
        for s in students:
            r1 = str(s.roll or '').strip().lstrip('0')
            r2 = str(roll or '').strip().lstrip('0')
            if r1 == r2:
                student = s
                break
            if (s.roll or '').strip().isdigit() and roll.isdigit():
                if int(s.roll) == int(roll):
                    student = s
                    break

        if not student:
            results.append({'roll': roll, 'name': None, 'status': 'not_found',
                            'message': f'No student with roll {roll} in {cls} / {group}'})
            notfnd_cnt += 1
            continue

        if not photo_b64 or not photo_b64.startswith('data:'):
            results.append({'roll': roll, 'name': student.name, 'status': 'error',
                            'message': 'Invalid photo data'})
            continue

        had_photo = bool(student.photo)
        _delete_photo_file(student.photo)                          # delete old photo file
        new_url = _save_photo_file(student.id, photo_b64)         # save new photo file
        if not new_url:
            results.append({'roll': roll, 'name': student.name, 'status': 'error',
                            'message': 'Failed to save photo file'})
            continue

        student.photo_base64 = photo_b64
        student.photo = new_url
        try:
            db.session.commit()
        except Exception as e:
            db.session.rollback()
            results.append({'roll': roll, 'name': student.name, 'status': 'error',
                            'message': f'DB error: {str(e)}'})
            continue

        status = 'replaced' if had_photo else 'saved'
        saved_cnt += 1
        results.append({
            'roll':     roll,
            'name':     student.name,
            'status':   status,
            'message':  'Photo replaced' if had_photo else 'Photo saved',
            'photoUrl': new_url,
        })

    return jsonify({
        'ok':        True,
        'results':   results,
        'saved':     saved_cnt,
        'not_found': notfnd_cnt,
        'total':     len(entries),
    })


@app.route('/api/public/result-summary', methods=['GET'])
def public_result_summary():
    """
    Public endpoint — no auth required. Called by result_summery.html (QR code page).
    Returns full result data for a student given sid + exam type.
    Wrapped in a global try/except so unexpected errors return clean JSON (not HTML 500).
    """
    try:
        return _public_result_summary_inner()
    except Exception as _ex:
        import traceback
        print(f'[result-summary] Unexpected error: {_ex}')
        traceback.print_exc()
        return jsonify({'ok': False, 'message': f'Server error: {str(_ex)}'}), 500


def _public_result_summary_inner():
    sid       = (request.args.get('sid') or '').strip()
    exam_type = (request.args.get('exam') or '').strip()

    if not sid:
        return jsonify({'ok': False, 'message': 'Missing sid parameter'}), 400

    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    # Get all marks for this student
    marks_data = _get_marks_dict(student.id)
    stu_marks_all = marks_data.get(student.id, {})

    # Resolve exam type — use provided or latest
    if exam_type and exam_type in stu_marks_all:
        resolved_exam = exam_type
    elif stu_marks_all:
        resolved_exam = list(stu_marks_all.keys())[-1]
    else:
        return jsonify({'ok': False, 'message': 'No marks found for this student'}), 404

    stu_marks = stu_marks_all[resolved_exam]

    # Resolve subjects for this student's group+class
    import copy
    cls = student.cls or 'Class-XI'
    group = student.group or 'Science'
    optional_subject = getattr(student, 'optional_subjects', '') or ''
    if group == 'Humanities':
        subs = _get_humanities_subject_list(student, cls)
        if subs is None:
            subs = []
    else:
        subs = _resolve_optional_subjects(group, optional_subject)
    if cls == 'Class-XI':
        subs = [s for s in subs if not ('2nd' in s['name'] or '2nd Paper' in s['name'] or s['name'].endswith(' 2nd'))]
    elif cls == 'Class-XII':
        subs = [s for s in subs if not ('1st' in s['name'] or '1st Paper' in s['name'] or s['name'].endswith(' 1st'))]
    temp_subs = []
    for sub in subs:
        s = copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        temp_subs.append(s)
    subs = temp_subs

    # Resolve optional codes
    opt_codes = [c.strip() for c in (optional_subject or '').split('/') if c.strip()]
    selected_optional = stu_marks.get('selectedOptional', '')
    if opt_codes:
        LEGACY_CODE_MAP = {
            'Science': {'178': 'scienceBio', '179': 'scienceBio', '265': 'scienceMath', '266': 'scienceMath'},
            'Humanities': {'121': 'humLogic', '122': 'humLogic', '273': 'humHome', '274': 'humHome'},
            'Business': {'109': 'busEcon', '110': 'busEcon', '273': 'busHome', '274': 'busHome'},
        }
        for c in opt_codes:
            if c in LEGACY_CODE_MAP.get(group, {}):
                selected_optional = LEGACY_CODE_MAP[group][c]
                break
    elif selected_optional:
        LEGACY_MAP = {
            'scienceBio': ['178', '179'], 'scienceMath': ['265', '266'],
            'humLogic': ['121', '122'],   'humHome': ['273', '274'],
            'busEcon': ['109', '110'],    'busHome': ['273', '274'],
        }
        opt_codes = LEGACY_MAP.get(selected_optional, [])

    # Compute per-subject marks and totals
    subject_rows = []
    total_gpa = cnt = fail_cnt = total_mark = 0
    has_absent = False
    has_fail = False

    # Compute highest marks across all peers in same class+group.
    # Fetch all peer marks in a SINGLE query to avoid N+1 DB hits.
    peers = Student.query.filter_by(cls=cls, group=group).all()
    peer_ids = [p.id for p in peers]
    all_peer_marks = _get_marks_dict(peer_ids)
    highest_marks = {}
    try:
        for sub in subs:
            max_mark = 0
            for p in peers:
                pm = (all_peer_marks.get(p.id) or {}).get(resolved_exam, {})
                mm = pm.get(sub['code'], {})
                pcq  = min(int(mm.get('cq')  or 0), sub.get('cqMax', 70))
                pmcq = min(int(mm.get('mcq') or 0), sub.get('mcqMax', 30))
                pprac = min(int(mm.get('prac') or 0), 25) if sub.get('hasPrac') else 0
                ptot = pcq + pmcq + pprac
                if ptot > max_mark:
                    max_mark = ptot
            highest_marks[sub['code']] = max_mark
    except Exception:
        highest_marks = {}

    for sub in subs:
        if group == 'Humanities':
            is_optional = sub.get('optional', False)
        else:
            is_optional = sub.get('optional', False) and (sub['code'] in opt_codes)
        m = stu_marks.get(sub['code'], {})
        # Absent = no mark row, explicit absent flag, or both cq/mcq empty
        absent = (not m) or m.get('absent', False) or \
                 (str(m.get('cq', '')) == '' and str(m.get('mcq', '')) == '')
        if absent:
            if not is_optional:
                has_absent = True
            cq = mcq = prac = tot = 0
            lg, gp = 'Ab', 0.0
            sub_passed = True  # absent — does not count as component-level fail
        else:
            cq   = min(int(m.get('cq')  or 0), sub.get('cqMax', 70))
            mcq  = min(int(m.get('mcq') or 0), sub.get('mcqMax', 30))
            prac = min(int(m.get('prac') or 0), 25) if sub.get('hasPrac') else 0
            tot  = cq + mcq + prac
            lg, gp = _grade_letter(tot)
            # Check component-level pass marks (applies to optional subjects too,
            # but optional subject failure does NOT cause overall failure)
            sub_passed = _subject_passed(
                cq, mcq, prac,
                bool(sub.get('hasPrac')),
                sub.get('cqMax', 70),
                sub.get('mcqMax', 30),
            )
            if not sub_passed:
                lg = 'F'
                gp = 0.0

            if not is_optional:
                if lg == 'F':
                    has_fail = True

        if not absent:
            if is_optional:
                if gp > 2.0:
                    total_gpa += (gp - 2.0)
            else:
                total_gpa += gp
                cnt += 1
                if lg == 'F':
                    fail_cnt += 1   # F grade OR component-level fail
            total_mark += tot

        subject_rows.append({
            'name':        sub['name'],
            'code':        sub['code'],
            'cq':          '' if absent else cq,
            'mcq':         '' if absent else mcq,
            'prac':        ('' if absent else prac) if sub.get('hasPrac') else None,
            'total':       '' if absent else tot,
            'highest':     highest_marks.get(sub['code'], 0),
            'gpa':         round(gp, 2),
            'lg':          lg,
            'is_optional': is_optional,
            'has_prac':    bool(sub.get('hasPrac')),
            'absent':      absent,
            'sub_passed':  None if absent else bool(sub_passed),
        })

    # GPA = 0 if any compulsory subject failed; absent subjects excluded from GPA
    avg = 0.0 if (fail_cnt > 0 or has_absent or has_fail) else (min(round(total_gpa / cnt, 2), 5.0) if cnt else 0.0)
    # passed: no F-grade failures AND appeared in at least 1 subject
    passed = (fail_cnt == 0 and cnt > 0 and not has_absent and not has_fail)
    # mMax counts only non-absent subjects
    mMax = sum(
        (s.get('cqMax', 70) + s.get('mcqMax', 30) + (25 if s.get('hasPrac') else 0))
        for s in subs
        if not (stu_marks.get(s['code'], {}) and
                (stu_marks.get(s['code'], {}).get('absent', False) or
                 (str(stu_marks.get(s['code'], {}).get('cq', '')) == '' and
                  str(stu_marks.get(s['code'], {}).get('mcq', '')) == '')))
        and stu_marks.get(s['code'])
    )
    if mMax == 0:  # fallback for display if all absent
        mMax = sum((s.get('cqMax', 70) + s.get('mcqMax', 30) + (25 if s.get('hasPrac') else 0)) for s in subs)

    # Merit position — sorted by GPA descending, then total marks descending as
    # tiebreaker, matching the Result-card.html front-end logic exactly.
    # Evaluates each peer using their own subject configuration.
    merit_pos   = None
    merit_total = len(peers)
    try:
        peer_scores = []
        for p in peers:
            p_total, p_gpa, _ = _compute_student_result(
                p.id, all_peer_marks, getattr(p, "group", "Science") or "Science",
                getattr(p, "optional_subjects", "") or "",
                cls=getattr(p, "cls", "Class-XI") or "Class-XI",
                exam_type=resolved_exam, student_obj=p
            )
            peer_scores.append((p.id, p_gpa, p_total))
        # Sort: GPA descending first, then total marks descending (same as Result-card.html)
        peer_scores.sort(key=lambda x: (-x[1], -x[2]))
        merit_pos = next((i + 1 for i, ps in enumerate(peer_scores) if ps[0] == student.id), None)
    except Exception:
        merit_pos   = None
        merit_total = None

    # Resolve optional subject label
    OPTIONAL_SUBJECTS_LABELS = {
        'Science':     [{'id':'scienceBio','codes':['178','179'],'label':'Biology (1st & 2nd Paper)'},{'id':'scienceMath','codes':['265','266'],'label':'Higher Mathematics (1st & 2nd Paper)'}],
        'Humanities':  [{'id':'humLogic', 'codes':['121','122'],'label':'Logic (1st & 2nd Paper)'},  {'id':'humHome',  'codes':['273','274'],'label':'Home Science (1st & 2nd Paper)'}],
        'Business':    [{'id':'busEcon',  'codes':['109','110'],'label':'Economics (1st & 2nd Paper)'},{'id':'busHome', 'codes':['273','274'],'label':'Home Science (1st & 2nd Paper)'}],
    }
    opt_label = 'N/A'
    if opt_codes:
        for o in OPTIONAL_SUBJECTS_LABELS.get(group, []):
            if any(c in o.get('codes', []) for c in opt_codes):
                opt_label = o['label']
                break
    if opt_label == 'N/A' and selected_optional:
        for o in OPTIONAL_SUBJECTS_LABELS.get(group, []):
            if o['id'] == selected_optional:
                opt_label = o['label']
                break

    ey = ''
    for v in stu_marks.values():
        if isinstance(v, dict) and v.get('ey'):
            ey = v['ey']
            break
    if not ey:
        ey = student.year or student.session or ''

    return jsonify({
        'ok': True,
        'student': student.to_dict(),
        'exam_type': resolved_exam,
        'exam_year': ey,
        'subject_rows': subject_rows,
        'total_mark': total_mark,
        'max_mark': mMax,
        'gpa': avg,
        'passed': passed,
        'fail_count': fail_cnt,
        'merit_position': merit_pos,
        'merit_total': merit_total,
        'optional_label': opt_label,
    })


@app.route('/api/public/result', methods=['GET'])
def public_result_search():
    cls  = request.args.get('cls')
    grp  = request.args.get('group')
    roll = request.args.get('roll')
    ses  = (request.args.get('session') or request.args.get('year') or '').strip().replace('\u2013', '-').replace('\u2013', '-')

    if not cls or not grp or not roll:
        return jsonify({'ok': False, 'message': 'Missing search parameters'}), 400

    # Scope student lookup by session/year when provided to handle same roll across years
    query = Student.query.filter_by(cls=cls, group=grp, roll=roll)
    if ses:
        query = query.filter(
            (Student.session == ses) | (Student.year == ses)
        )
    student = query.first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found with provided details.'}), 404

    # Get marks for this student
    marks_data = _get_marks_dict(student.id)

    # Compute merit position (rank within same cls + group + session)
    peer_query = Student.query.filter_by(cls=student.cls, group=student.group)
    stu_session = (student.session or student.year or '').strip()
    if stu_session:
        peer_query = peer_query.filter(
            (Student.session == stu_session) | (Student.year == stu_session)
        )
    peers = peer_query.all()
    peer_ids = [p.id for p in peers]
    all_marks = _get_marks_dict(peer_ids)
    peer_scores = []
    for peer in peers:
        t, g, _ = _compute_student_result(
            peer.id, all_marks, getattr(peer, "group", "Science") or "Science",
            getattr(peer, "optional_subjects", "") or "",
            cls=getattr(peer, "cls", "Class-XI") or "Class-XI",
            student_obj=peer
        )
        peer_scores.append((peer.id, g, t))
    peer_scores.sort(key=lambda x: (-x[1], -x[2]))
    merit_position = next((i + 1 for i, ps in enumerate(peer_scores) if ps[0] == student.id), None)

    return jsonify({
        'ok': True,
        'student': student.to_dict(),
        'marks': marks_data.get(student.id, {}),
        'merit_position': merit_position,
        'total_peers': len(peers),
    })


@app.route('/api/marks/<sid>', methods=['POST'])
@require_auth
def save_marks(sid):
    body          = request.get_json(force=True, silent=True) or {}
    exam_type     = body.get('examType')
    subject_marks = body.get('marks', {})

    if not exam_type:
        return jsonify({'ok': False, 'message': 'examType is required'}), 400

    if not Student.query.filter_by(id=sid).first():
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    # Delete existing marks for this student and exam type
    Mark.query.filter_by(student_id=sid, exam_type=exam_type).delete()

    selected_optional = subject_marks.get('selectedOptional', '')

    for subject_code, marks_data in subject_marks.items():
        if subject_code == 'selectedOptional':
            continue

        # FIX: Validate and safely convert mark values
        try:
            # If subject is marked absent, store zeros and flag
            is_absent = bool(marks_data.get('absent', False))
            cq   = 0 if is_absent else int(float(marks_data.get('cq')  or 0))
            mcq  = 0 if is_absent else int(float(marks_data.get('mcq') or 0))
            prac = 0 if is_absent else int(float(marks_data.get('prac') or 0))
        except (ValueError, TypeError):
            return jsonify({'ok': False, 'message': f'Invalid mark format for subject {subject_code}. Marks must be numeric.'}), 400

        mark = Mark(
            student_id=sid,
            exam_type=exam_type,
            year=str(marks_data.get('year') or body.get('year') or '').strip().replace('–', '-').replace('\u2013', '-'),
            subject_code=subject_code,
            cq=cq,
            mcq=mcq,
            prac=prac,
            absent=is_absent,
            selected_optional=selected_optional,
        )
        db.session.add(mark)

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    
    return jsonify({'ok': True, 'message': 'Marks saved successfully'})


@app.route('/api/marks/batch', methods=['GET', 'POST'])
@require_auth
def get_batch_marks():
    # Support both GET (legacy, short lists) and POST (large student lists).
    # GET with 250+ student IDs produces a ~4800-char URL which exceeds server
    # limits (414 Too Long). POST sends ids in the request body to avoid this.
    if request.method == 'POST':
        body = request.get_json(force=True, silent=True) or {}
        ids_str = ','.join(body.get('ids', []))
        year_filter = (body.get('year') or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    else:
        ids_str = request.args.get('ids', '')
        year_filter = (request.args.get('year') or '').strip().replace('\u2013', '-').replace('\u2014', '-')

    if not ids_str:
        return jsonify({'ok': True, 'data': {}})
    sids = [sid.strip() for sid in ids_str.split(',') if sid.strip()]
    if not sids:
        return jsonify({'ok': True, 'data': {}})

    marks = _get_marks_dict(sids)

    # If a specific year/session is requested, filter marks to only that year.
    # This prevents marks from different sessions (e.g. 2024-2025 vs 2025-2026)
    # from colliding and overwriting each other in the dict.
    if year_filter:
        filtered = {}
        for sid, exams in marks.items():
            filtered_exams = {}
            for exam_type, subjects in exams.items():
                filtered_subjects = {}
                for key, val in subjects.items():
                    if key == 'selectedOptional':
                        filtered_subjects[key] = val
                    elif isinstance(val, dict) and val.get('year') == year_filter:
                        filtered_subjects[key] = val
                if filtered_subjects:
                    filtered_exams[exam_type] = filtered_subjects
            if filtered_exams:
                filtered[sid] = filtered_exams
        marks = filtered

    return jsonify({'ok': True, 'data': marks})

@app.route('/api/marks/batch-subject', methods=['POST'])
@require_auth
def save_batch_subject_marks():

    body = request.get_json(force=True, silent=True) or {}
    subject_code = body.get('subjectCode')
    exam_type = body.get('examType')
    year = body.get('year')
    entries = body.get('entries', [])

    if not subject_code or not exam_type or not year:
        return jsonify({'ok': False, 'message': 'subjectCode, examType, and year are required'}), 400

    try:
        all_sids = [e.get('studentId') for e in entries if e.get('studentId')]
        if not all_sids:
            return jsonify({'ok': True, 'message': 'No entries to save'})

        # Single bulk DELETE instead of N individual deletes
        Mark.query.filter(
            Mark.student_id.in_(all_sids),
            Mark.exam_type == exam_type,
            Mark.subject_code == subject_code
        ).delete(synchronize_session='fetch')

        # Pre-fetch selected_optional for entries that don't provide it
        existing_opts = {}
        needs_opt_lookup = [e.get('studentId') for e in entries
                            if e.get('studentId') and e.get('selectedOptional') is None]
        if needs_opt_lookup:
            opt_rows = Mark.query.filter(
                Mark.student_id.in_(needs_opt_lookup),
                Mark.exam_type == exam_type
            ).all()
            for m in opt_rows:
                if m.student_id not in existing_opts:
                    existing_opts[m.student_id] = m.selected_optional or ''

        for entry in entries:
            sid = entry.get('studentId')
            if not sid:
                continue

            cq_raw = entry.get('cq')
            mcq_raw = entry.get('mcq')
            prac_raw = entry.get('prac')
            is_absent = bool(entry.get('absent', False))

            is_empty = (not is_absent) and \
                       (cq_raw == '' or cq_raw is None) and \
                       (mcq_raw == '' or mcq_raw is None) and \
                       (prac_raw == '' or prac_raw is None)

            if not is_empty:
                try:
                    cq   = 0 if is_absent else int(float(cq_raw or 0))
                    mcq  = 0 if is_absent else int(float(mcq_raw or 0))
                    prac = 0 if is_absent else int(float(prac_raw or 0))
                except (ValueError, TypeError):
                    return jsonify({'ok': False, 'message': f'Invalid mark format for student {sid}. Marks must be numeric.'}), 400

                selected_optional = entry.get('selectedOptional')
                if selected_optional is None:
                    selected_optional = existing_opts.get(sid, '')

                mark = Mark(
                    student_id=sid,
                    exam_type=exam_type,
                    year=str(year).strip().replace('–', '-').replace('\u2013', '-'),
                    subject_code=subject_code,
                    cq=cq,
                    mcq=mcq,
                    prac=prac,
                    absent=is_absent,
                    selected_optional=selected_optional or ''
                )
                db.session.add(mark)

        db.session.commit()
        return jsonify({'ok': True, 'message': 'Batch marks saved successfully'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500


@app.route('/api/marks/import', methods=['POST'])
@require_auth
def import_marks():
    """Bulk import marks from Excel rows."""
    body = request.get_json(force=True, silent=True) or {}
    rows = body.get('rows', [])

    if not isinstance(rows, list) or not rows:
        return jsonify({'ok': False, 'message': 'No mark rows provided'}), 400

    # Build roll-to-id mapping keyed by (roll, cls, group) to avoid collisions
    # when the same roll number exists across different classes/years.
    _all_students = Student.query.all()
    roll_cls_group_to_id = {}
    roll_to_id_fallback = {}
    for s in _all_students:
        roll_cls_group_to_id[(s.roll, s.cls, s.group)] = s.id
        roll_to_id_fallback[s.roll] = s.id  # fallback: last-wins (legacy compat)
    imported = skipped = 0
    warnings = []

    for row in rows:
        if not isinstance(row, dict):
            skipped += 1
            continue

        roll      = str(row.get('Roll') or row.get('roll') or '').strip()
        exam_type = str(row.get('Exam Type') or row.get('examType') or row.get('exam') or '').strip()
        year      = str(row.get('Year') or row.get('year') or '').strip().replace('–', '-').replace('\u2013', '-')

        if not roll or not exam_type or not year:
            skipped += 1
            continue

        # Try composite key first (cls + group from row), then fall back to roll-only
        _row_cls = str(row.get('Class') or row.get('cls') or '').strip()
        _row_grp = str(row.get('Group') or row.get('group') or '').strip()
        student_id = None
        if _row_cls and _row_grp:
            student_id = roll_cls_group_to_id.get((roll, _row_cls, _row_grp))
        if not student_id:
            student_id = roll_to_id_fallback.get(roll)
        if not student_id:
            skipped += 1
            warnings.append(f'Student roll not found: {roll}')
            continue

        Mark.query.filter_by(student_id=student_id, exam_type=exam_type).delete()

        for key, value in row.items():
            if key in ['Roll', 'roll', 'Exam Type', 'examType', 'Year', 'year']:
                continue
            if value is None or value == '':
                continue

            mark_str = str(value).strip()
            parts    = [p.strip() for p in mark_str.split('/') if p.strip()]
            if len(parts) < 2:
                continue

            try:
                cq   = int(float(parts[0]))
                mcq  = int(float(parts[1]))
                prac = int(float(parts[2])) if len(parts) > 2 else 0
            except ValueError:
                continue

            mark = Mark(
                student_id=student_id,
                exam_type=exam_type,
                year=year,
                subject_code=key.strip(),
                cq=cq,
                mcq=mcq,
                prac=prac,
            )
            db.session.add(mark)

        imported += 1

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error during marks import: {str(e)}'}), 500
    return jsonify({'ok': True, 'imported': imported, 'skipped': skipped,
                     'warnings': warnings,
                    'message': f'{imported} rows imported, {skipped} rows skipped'})


@app.route('/api/marks/bulk-import', methods=['POST'])
@require_auth
def bulk_import_marks():
    """Bulk import marks from the frontend Excel parser."""
    body    = request.get_json(force=True, silent=True) or {}
    entries = body.get('entries', [])

    if not isinstance(entries, list) or not entries:
        return jsonify({'ok': False, 'message': 'No entries provided'}), 400

    # Pre-validate: collect all student IDs referenced
    valid_student_ids = {r[0] for r in db.session.query(Student.id).all()}

    imported = 0
    skipped  = 0

    for entry in entries:
        student_id = entry.get('studentId', '')
        exam_type  = entry.get('examType', '')
        year       = str(entry.get('year') or '').strip().replace('–', '-').replace('\u2013', '-')
        marks_data = entry.get('marks', {})

        if not student_id or not exam_type:
            skipped += 1
            continue

        if student_id not in valid_student_ids:
            skipped += 1
            continue

        # Delete existing marks for this student + exam type (replace strategy)
        Mark.query.filter_by(student_id=student_id, exam_type=exam_type).delete()

        selected_optional = marks_data.get('selectedOptional', '')

        for subject_code, mark_obj in marks_data.items():
            if subject_code == 'selectedOptional':
                continue
            if not isinstance(mark_obj, dict):
                continue

            try:
                cq   = int(float(mark_obj.get('cq') or 0))
                mcq  = int(float(mark_obj.get('mcq') or 0))
                prac = int(float(mark_obj.get('prac') or 0))
            except (ValueError, TypeError):
                continue   # skip invalid marks silently

            mark = Mark(
                student_id=student_id,
                exam_type=exam_type,
                year=str(mark_obj.get('year') or year).strip().replace('–', '-').replace('\u2013', '-'),
                subject_code=subject_code,
                cq=cq,
                mcq=mcq,
                prac=prac,
                selected_optional=selected_optional,
            )
            db.session.add(mark)

        imported += 1

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False,
                        'message': f'Database error during bulk marks import: {str(e)}'}), 500

    return jsonify({'ok': True, 'imported': imported, 'skipped': skipped,
                    'message': f'{imported} student marks saved to PostgreSQL, {skipped} skipped'})


@app.route('/api/marks/<sid>/<exam_type>', methods=['DELETE'])
@require_auth
def delete_marks(sid, exam_type):
    Mark.query.filter_by(student_id=sid, exam_type=exam_type).delete()
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'message': 'Marks deleted'})


# ─────────────────────────────────────────────
# DASHBOARD STATS
# ─────────────────────────────────────────────
@app.route('/api/stats', methods=['GET'])
@require_auth
def get_stats():
    students = Student.query.all()
    marks    = Mark.query.all()
    teachers = Teacher.query.all()

    stats = {
        'total':       len(students),
        'classXI':     sum(1 for s in students if s.cls == 'Class-XI'),
        'classXII':    sum(1 for s in students if s.cls == 'Class-XII'),
        'science':     sum(1 for s in students if s.group == 'Science'),
        'humanities':  sum(1 for s in students if s.group == 'Humanities'),
        'business':    sum(1 for s in students if s.group == 'Business'),
        'withResults': len({m.student_id for m in marks}),
        'withPhotos':  sum(1 for s in students if s.photo),
        'teachers':    len(teachers),
    }
    return jsonify({'ok': True, 'data': stats})


# ─────────────────────────────────────────────
# SETTINGS
# ─────────────────────────────────────────────
@app.route('/api/settings', methods=['GET'])
@require_auth
def get_settings():
    settings = {s.key: s.value for s in Setting.query.all()}
    return jsonify({'ok': True, 'data': settings})


@app.route('/api/settings', methods=['POST'])
@require_auth
def save_settings():
    body = request.get_json(force=True, silent=True) or {}

    for key, value in body.items():
        setting = Setting.query.filter_by(key=key).first()
        if setting:
            setting.value = value
        else:
            db.session.add(Setting(key=key, value=value))

    db.session.commit()
    return jsonify({'ok': True, 'message': 'Settings saved'})


# ─────────────────────────────────────────────
# RESULT PUBLISH STATUS  (global toggle)
# ─────────────────────────────────────────────
@app.route('/api/result-publish-status', methods=['GET'])
def get_result_publish_status():
    """
    Public endpoint — no auth required.
    Returns whether results are globally published (visible on std_result_view.html).
    """
    setting = Setting.query.filter_by(key='result_published').first()
    published = (setting.value == 'true') if setting else False
    return jsonify({'ok': True, 'published': published})


@app.route('/api/result-publish-status', methods=['POST'])
@require_auth
def set_result_publish_status():
    """
    Auth-protected endpoint.
    Body: {"published": true | false}
    Upserts the result_published setting key.
    """
    body = request.get_json(force=True, silent=True) or {}
    published = bool(body.get('published', False))
    value_str = 'true' if published else 'false'

    setting = Setting.query.filter_by(key='result_published').first()
    if setting:
        setting.value = value_str
    else:
        db.session.add(Setting(key='result_published', value=value_str))
    db.session.commit()
    return jsonify({'ok': True, 'published': published, 'message': f'Result publish status set to {value_str}'})


# ─────────────────────────────────────────────
# ANALYTICS — Promotion & Bulk Deletion APIs
# ─────────────────────────────────────────────

@app.route('/api/analytics/promote', methods=['POST'])
@require_admin
def analytics_promote():
    """
    Promote a list of Class-XI students to Class-XII.
    Roll number, group, and session remain unchanged.

    Request body:
        { "student_ids": ["id1", "id2", ...] }

    Response:
        { ok: true, promoted: N, skipped: [{id, reason}] }
    """
    body = request.get_json(force=True, silent=True) or {}
    student_ids = body.get('student_ids', [])

    if not student_ids or not isinstance(student_ids, list):
        return jsonify({'ok': False, 'message': 'student_ids list is required'}), 400

    promoted_count = 0
    skipped = []

    for sid in student_ids:
        stu = Student.query.filter_by(id=str(sid)).first()
        if not stu:
            skipped.append({'id': sid, 'reason': 'Student not found'})
            continue
        if stu.cls != 'Class-XI':
            skipped.append({'id': sid, 'reason': f'Student is already in {stu.cls}'})
            continue

        # Promote: only change the class; roll, group, session stay the same
        stu.cls = 'Class-XII'
        promoted_count += 1

        # Create an audit log entry
        log_entry = PromotionLog(
            student_id=stu.id,
            name=stu.name,
            old_roll=stu.roll,
            new_roll=stu.roll,   # roll is unchanged
            gpa=0.0,
            total_marks=0,
        )
        db.session.add(log_entry)

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500

    return jsonify({'ok': True, 'promoted': promoted_count, 'skipped': skipped})


@app.route('/api/analytics/deletion-count', methods=['GET'])
@require_admin
def analytics_deletion_count():
    """
    Preview how many records would be deleted before committing.

    Query params:
        mode      — 'marks' | 'students'
        cls       — e.g. 'Class-XI'
        group     — 'Science' | 'Humanities' | 'Business'
        session   — e.g. '2024-2025'
        exam_type — e.g. 'Annual'  (only relevant when mode='marks')

    Response:
        { ok: true, count: N }
    """
    mode      = (request.args.get('mode')      or '').strip()
    cls_val   = (request.args.get('cls')       or '').strip()
    group_val = (request.args.get('group')     or '').strip()
    sess_val  = (request.args.get('session')   or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    exam_val  = (request.args.get('exam_type') or '').strip()

    if mode not in ('marks', 'students'):
        return jsonify({'ok': False, 'message': "mode must be 'marks' or 'students'"}), 400
    if not cls_val or not group_val:
        return jsonify({'ok': False, 'message': 'cls and group are required'}), 400

    # Build student query
    q = Student.query.filter_by(cls=cls_val, group=group_val)
    if sess_val:
        dash_sess = sess_val.replace('-', '–')
        q = q.filter(
            (Student.session == sess_val) | (Student.year == sess_val) |
            (Student.session == dash_sess) | (Student.year == dash_sess)
        )
    student_ids = [s.id for s in q.with_entities(Student.id).all()]

    if not student_ids:
        return jsonify({'ok': True, 'count': 0})

    if mode == 'students':
        return jsonify({'ok': True, 'count': len(student_ids)})

    # mode == 'marks'
    mq = Mark.query.filter(Mark.student_id.in_(student_ids))
    if exam_val and exam_val not in ('__ALL__', 'all', 'All Exams'):
        from sqlalchemy import func
        norm_exam = exam_val.replace('-', ' ').strip().lower()
        mq = mq.filter(func.lower(func.replace(Mark.exam_type, '-', ' ')) == norm_exam)
    count = mq.count()
    return jsonify({'ok': True, 'count': count})


@app.route('/api/analytics/marks-bulk', methods=['DELETE'])
@require_admin
def analytics_delete_marks_bulk():
    """
    Delete marks for all students matching cls + group + session (+ optional exam_type).

    Query params:
        cls, group, session, exam_type (optional)

    Response:
        { ok: true, deleted: N }
    """
    cls_val   = (request.args.get('cls')       or '').strip()
    group_val = (request.args.get('group')     or '').strip()
    sess_val  = (request.args.get('session')   or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    exam_val  = (request.args.get('exam_type') or '').strip()

    if not cls_val or not group_val or not sess_val:
        return jsonify({'ok': False, 'message': 'cls, group and session are required'}), 400

    q = Student.query.filter_by(cls=cls_val, group=group_val)
    dash_sess = sess_val.replace('-', '–')
    q = q.filter(
        (Student.session == sess_val) | (Student.year == sess_val) |
        (Student.session == dash_sess) | (Student.year == dash_sess)
    )
    student_ids = [s.id for s in q.with_entities(Student.id).all()]

    if not student_ids:
        return jsonify({'ok': True, 'deleted': 0})

    mq = Mark.query.filter(Mark.student_id.in_(student_ids))
    if exam_val and exam_val not in ('__ALL__', 'all', 'All Exams'):
        from sqlalchemy import func
        norm_exam = exam_val.replace('-', ' ').strip().lower()
        mq = mq.filter(func.lower(func.replace(Mark.exam_type, '-', ' ')) == norm_exam)

    deleted = mq.count()
    mq.delete(synchronize_session=False)
    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500

    return jsonify({'ok': True, 'deleted': deleted})


@app.route('/api/analytics/students-bulk', methods=['DELETE'])
@require_admin
def analytics_delete_students_bulk():
    """
    Delete student records (and cascade their marks) for a cls + group + session.

    Query params:
        cls, group, session

    Response:
        { ok: true, deleted: N }
    """
    cls_val   = (request.args.get('cls')     or '').strip()
    group_val = (request.args.get('group')   or '').strip()
    sess_val  = (request.args.get('session') or '').strip().replace('\u2013', '-').replace('\u2014', '-')

    if not cls_val or not group_val or not sess_val:
        return jsonify({'ok': False, 'message': 'cls, group and session are required'}), 400

    q = Student.query.filter_by(cls=cls_val, group=group_val)
    dash_sess = sess_val.replace('-', '–')
    q = q.filter(
        (Student.session == sess_val) | (Student.year == sess_val) |
        (Student.session == dash_sess) | (Student.year == dash_sess)
    )
    students_to_delete = q.all()

    if not students_to_delete:
        return jsonify({'ok': True, 'deleted': 0})

    count = len(students_to_delete)
    for stu in students_to_delete:
        _delete_photo_file(stu.photo)
        db.session.delete(stu)  # cascade deletes marks automatically

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500

    return jsonify({'ok': True, 'deleted': count})


# ─────────────────────────────────────────────
# RESULT DETAILS  (pass/fail breakdown per exam)
# ─────────────────────────────────────────────
@app.route('/api/result-details', methods=['GET'])
@require_auth
def get_result_details():
    """
    Auth-protected endpoint.
    Returns grouped pass/fail lists for a given class/group/session/exam_type.

    Query params:
        cls        — e.g. 'Class-XI'
        group      — 'Science' | 'Humanities' | 'Business'
        session    — e.g. '2024-2025'
        exam_type  — e.g. 'Annual'

    Response contains:
        passed_all  — students who passed every compulsory subject
        failed_1    — students who failed exactly 1 compulsory subject
        failed_2    — students who failed exactly 2 compulsory subjects
        failed_3    — students who failed exactly 3 compulsory subjects
        failed_all  — students whose overall GPA=0 (failed all / grade F)
        top10       — top 10 passing students by GPA desc, total_mark desc
    """
    import copy as _copy

    cls_val     = (request.args.get('cls')       or '').strip()
    group_val   = (request.args.get('group')     or '').strip()
    session_val = (request.args.get('session')   or '').strip().replace('\u2013', '-').replace('\u2014', '-')
    exam_type   = (request.args.get('exam_type') or '').strip()

    if not all([cls_val, group_val, session_val, exam_type]):
        return jsonify({'ok': False, 'message': 'cls, group, session, and exam_type are all required'}), 400

    # Fetch students
    students = Student.query.filter_by(cls=cls_val, group=group_val).filter(
        (Student.session == session_val) | (Student.year == session_val)
    ).all()

    if not students:
        return jsonify({
            'ok': True,
            'passed_all': [], 'failed_1': [], 'failed_2': [], 'failed_3': [],
            'failed_4': [], 'failed_5': [], 'failed_6': [],
            'failed_all': [], 'absent': [], 'top10': [],
            'summary': {'total': 0, 'passed': 0, 'failed': 0, 'absent': 0},
        })

    # Sort students numerically by roll
    def _roll_key(s):
        try:
            return (0, int(s.roll))
        except (ValueError, TypeError):
            return (1, s.roll or '')
    students = sorted(students, key=_roll_key)

    student_ids = [s.id for s in students]
    all_marks = _get_marks_dict(student_ids)

    LEGACY_MAP = {
        'scienceBio': ['178', '179'], 'scienceMath': ['265', '266'],
        'humLogic': ['121', '122'],   'humHome': ['273', '274'],
        'busEcon': ['109', '110'],    'busHome': ['273', '274'],
    }

    passed_all = []
    failed_1   = []
    failed_2   = []
    failed_3   = []
    failed_4   = []
    failed_5   = []
    failed_6   = []
    failed_all = []
    absent_list = []
    absent_cnt = 0

    for stu in students:
        stu_marks_all = all_marks.get(stu.id, {})
        stu_marks = stu_marks_all.get(exam_type, {})

        # If student has no marks for this exam, treat as absent
        if not stu_marks:
            absent_cnt += 1
            absent_list.append({'roll': stu.roll, 'name': stu.name})
            continue

        # Resolve subject list
        optional_subject = getattr(stu, 'optional_subjects', '') or ''
        if group_val == 'Humanities':
            subs = _get_humanities_subject_list(stu, cls_val)
            if subs is None:
                subs = []
        else:
            subs = _resolve_optional_subjects(group_val, optional_subject)

        # Filter by class paper
        if cls_val == 'Class-XI':
            subs = [s for s in subs if not ('2nd' in s['name'] or '2nd Paper' in s['name'] or s['name'].endswith(' 2nd'))]
        elif cls_val == 'Class-XII':
            subs = [s for s in subs if not ('1st' in s['name'] or '1st Paper' in s['name'] or s['name'].endswith(' 1st'))]

        # Rename Sociology/Islamic History
        temp_subs = []
        for sub in subs:
            s = _copy.deepcopy(sub)
            if s['code'] in ['116', '267']:
                suffix = ' 1st Paper' if cls_val == 'Class-XI' else ' 2nd Paper'
                s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
            temp_subs.append(s)
        subs = temp_subs

        # Resolve optional codes
        selected_optional = stu_marks.get('selectedOptional', '')
        opt_codes = [c.strip() for c in (optional_subject or '').split('/') if c.strip()]
        if not opt_codes and selected_optional:
            opt_codes = LEGACY_MAP.get(selected_optional, [])

        # Compute per-subject result
        total_gpa = cnt = fail_cnt = total_mark = 0
        has_absent = False
        has_fail   = False
        failed_subjects = []

        for sub in subs:
            if group_val == 'Humanities':
                is_optional = sub.get('optional', False)
            else:
                is_optional = sub.get('optional', False) and (sub['code'] in opt_codes)

            m = stu_marks.get(sub['code'], {})
            absent = (not m) or m.get('absent', False) or \
                     (str(m.get('cq', '')) == '' and str(m.get('mcq', '')) == '')

            if absent:
                if not is_optional:
                    has_absent = True
                continue

            cq   = min(int(m.get('cq')  or 0), sub.get('cqMax', 70))
            mcq  = min(int(m.get('mcq') or 0), sub.get('mcqMax', 30))
            prac = min(int(m.get('prac') or 0), 25) if sub.get('hasPrac') else 0
            tot  = cq + mcq + prac
            lg, gp = _grade_letter(tot)

            sub_passed = _subject_passed(
                cq, mcq, prac,
                bool(sub.get('hasPrac')),
                sub.get('cqMax', 70),
                sub.get('mcqMax', 30),
            )
            if not sub_passed:
                lg = 'F'
                gp = 0.0

            if not is_optional:
                if lg == 'F':
                    has_fail = True
                    failed_subjects.append({'name': sub['name'], 'code': sub['code']})

            if is_optional:
                if gp > 2.0:
                    total_gpa += (gp - 2.0)
            else:
                total_gpa += gp
                cnt += 1
                if lg == 'F':
                    fail_cnt += 1

            total_mark += tot

        avg = 0.0 if (fail_cnt > 0 or has_absent or has_fail) else (min(round(total_gpa / cnt, 2), 5.0) if cnt else 0.0)
        passed = (fail_cnt == 0 and cnt > 0 and not has_absent and not has_fail)
        gpa_is_zero = (avg == 0.0)

        entry = {
            'roll': stu.roll,
            'name': stu.name,
            'gpa': avg,
            'total_mark': total_mark,
            'fail_count': fail_cnt,
            'failed_subjects': failed_subjects,
        }

        if passed:
            passed_all.append(entry)
        elif fail_cnt == 1:
            failed_1.append(entry)
        elif fail_cnt == 2:
            failed_2.append(entry)
        elif fail_cnt == 3:
            failed_3.append(entry)
        elif fail_cnt == 4:
            failed_4.append(entry)
        elif fail_cnt == 5:
            failed_5.append(entry)
        elif fail_cnt == 6:
            failed_6.append(entry)
        else:
            # fail_cnt >= 7, or has_absent with gpa=0:
            # "Failed all" = overall GPA is 0 (result is F)
            failed_all.append(entry)

    # Top 10 from passed_all only, sorted by GPA desc then total_mark desc
    top10_pool = sorted(passed_all, key=lambda x: (-x['gpa'], -x['total_mark']))
    top10 = []
    for rank, e in enumerate(top10_pool[:10], 1):
        top10.append({
            'rank': rank,
            'roll': e['roll'],
            'name': e['name'],
            'gpa': e['gpa'],
            'total_mark': e['total_mark'],
        })

    total_count = len(students)
    passed_count = len(passed_all)
    failed_count = len(failed_1) + len(failed_2) + len(failed_3) + len(failed_4) + len(failed_5) + len(failed_6) + len(failed_all)

    return jsonify({
        'ok': True,
        'passed_all': passed_all,
        'failed_1': failed_1,
        'failed_2': failed_2,
        'failed_3': failed_3,
        'failed_4': failed_4,
        'failed_5': failed_5,
        'failed_6': failed_6,
        'failed_all': failed_all,
        'absent': absent_list,
        'top10': top10,
        'summary': {
            'total': total_count,
            'passed': passed_count,
            'failed': failed_count,
            'absent': absent_cnt,
        },
    })


# ─────────────────────────────────────────────
# GRADING  helpers
# ─────────────────────────────────────────────
def _grade_letter(total):
    """Return (letter_grade, gpa_point) for a given theory total."""
    if total >= 80: return 'A+', 5.0
    if total >= 70: return 'A',  4.0
    if total >= 60: return 'A-', 3.5
    if total >= 50: return 'B',  3.0
    if total >= 40: return 'C',  2.0
    if total >= 33: return 'D',  1.0
    return 'F', 0.0


def _subject_passed(cq, mcq, prac, has_prac, cq_max=70, mcq_max=30):
    """
    Determine whether a student passed a subject based on component-level pass marks.

    Rules:
      - CQ-only subjects (mcq_max == 0, e.g. English 1st/2nd Paper, 100 marks):
            CQ pass mark = 33 out of 100
      - Subjects WITHOUT practical (has_prac=False, cqMax=70, mcqMax=30):
            CQ pass mark  = 23 out of 70
            MCQ pass mark = 10 out of 30
      - Subjects WITH practical (has_prac=True, cqMax=50, mcqMax=25, pracMax=25):
            CQ pass mark          = 17 out of 50
            MCQ pass mark         =  8 out of 25
            Practical pass mark   =  8 out of 25

    Returns True only when ALL applicable components meet their pass mark.
    A student who fails ANY component fails the subject regardless of total.
    """
    if mcq_max == 0:
        # CQ-only subject (English 1st/2nd Paper — 100 marks, no MCQ)
        return cq >= 33
    if has_prac:
        # Subject with practical: CQ(50) + MCQ(25) + Practical(25)
        return cq >= 17 and mcq >= 8 and prac >= 8
    # Subject without practical: CQ(70) + MCQ(30)
    return cq >= 23 and mcq >= 10


SUBJECT_LIST = {
    'Science': [
        {'name': 'Bangla 1st Paper',      'code': '101', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Bangla 2nd Paper',      'code': '102', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0 , 'optional': False},
        {'name': 'English 1st Paper',     'code': '107', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0,  'optional': False},
        {'name': 'English 2nd Paper',     'code': '108', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0,  'optional': False},
        {'name': 'ICT',                   'code': '275', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Physics 1st Paper',     'code': '174', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Physics 2nd Paper',     'code': '175', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Chemistry 1st Paper',   'code': '176', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Chemistry 2nd Paper',   'code': '177', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Biology 1st Paper',     'code': '178', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
        {'name': 'Biology 2nd Paper',     'code': '179', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
        {'name': 'Higher Math 1st Paper', 'code': '265', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
        {'name': 'Higher Math 2nd Paper', 'code': '266', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
    ],
    'Humanities': [
        {'name': 'Bangla 1st Paper',             'code': '101', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Bangla 2nd Paper',             'code': '102', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0 , 'optional': False},
        {'name': 'English 1st Paper',            'code': '107', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0,  'optional': False},
        {'name': 'English 2nd Paper',            'code': '108', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0,  'optional': False},
        {'name': 'ICT',                          'code': '275', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Civics & Good Governance 1st', 'code': '269', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Civics & Good Governance 2nd', 'code': '270', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Economics 1st Paper',          'code': '109', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Economics 2nd Paper',          'code': '110', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Sociology',                    'code': '116', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Social Work 1st Paper',        'code': '271', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Social Work 2nd Paper',        'code': '272', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Islamic History & Culture',    'code': '267', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Logic 1st Paper',              'code': '121', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': True},
        {'name': 'Logic 2nd Paper',              'code': '122', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': True},
        {'name': 'Home Science 1st Paper',       'code': '273', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
        {'name': 'Home Science 2nd Paper',       'code': '274', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
    ],
    'Business': [
        {'name': 'Bangla 1st Paper',                 'code': '101', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Bangla 2nd Paper',                 'code': '102', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0 , 'optional': False},
        {'name': 'English 1st Paper',                'code': '107', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0,  'optional': False},
        {'name': 'English 2nd Paper',                'code': '108', 'hasPrac': False, 'cqMax': 100, 'mcqMax': 0,  'optional': False},
        {'name': 'ICT',                              'code': '275', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': False},
        {'name': 'Accounting 1st Paper',             'code': '253', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Accounting 2nd Paper',             'code': '254', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Business Org. & Mgmt 1st',         'code': '277', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Business Org. & Mgmt 2nd',         'code': '278', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Finance, Banking & Insurance 1st', 'code': '292', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Finance, Banking & Insurance 2nd', 'code': '293', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': False},
        {'name': 'Economics 1st Paper',              'code': '109', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': True},
        {'name': 'Economics 2nd Paper',              'code': '110', 'hasPrac': False, 'cqMax': 70,  'mcqMax': 30, 'optional': True},
        {'name': 'Home Science 1st Paper',           'code': '273', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
        {'name': 'Home Science 2nd Paper',           'code': '274', 'hasPrac': True,  'cqMax': 50,  'mcqMax': 25, 'optional': True},
    ],
}


# ─────────────────────────────────────────────
# HUMANITIES PER-STUDENT SUBJECT ASSIGNMENT
# ─────────────────────────────────────────────
# Common subjects that ALL Humanities students always take
HUMANITIES_COMMON_CODES = {'101', '102', '107', '108', '275'}

# Map any single subject code → all codes in that subject pair (1st + 2nd paper)
HUMANITIES_SUBJECT_PAIR_MAP = {
    '269': ['269', '270'],   # Civics & Good Governance
    '270': ['269', '270'],
    '109': ['109', '110'],   # Economics
    '110': ['109', '110'],
    '116': ['116'],          # Sociology (single code, both classes)
    '271': ['271', '272'],   # Social Work
    '272': ['271', '272'],
    '267': ['267'],          # Islamic History & Culture (single code, both classes)
    '121': ['121', '122'],   # Logic
    '122': ['121', '122'],
    '273': ['273', '274'],   # Home Science
    '274': ['273', '274'],
}


def _is_humanities_subject_applicable(student, subject_code):
    """Check whether a given subject_code is applicable for a Humanities student.

    Returns:
        True  — subject is applicable (common, main, or optional)
        False — subject is NOT applicable (student has assignments but not this subject)
        None  — student has NO subject assignment at all
    """
    if subject_code in HUMANITIES_COMMON_CODES:
        return True

    main_str = getattr(student, 'humanities_main_subjects', '') or ''
    opt_str  = getattr(student, 'optional_subjects', '') or ''

    if not main_str.strip():
        return None  # no assignment — caller decides how to handle

    all_input_codes = [c.strip() for c in (main_str + '/' + opt_str).split('/') if c.strip()]
    applicable_codes = set()
    for c in all_input_codes:
        applicable_codes.update(HUMANITIES_SUBJECT_PAIR_MAP.get(c, [c]))

    return subject_code in applicable_codes


def _get_humanities_subject_list(student, cls=None):
    """Return the filtered subject list for a Humanities student with assigned subjects.

    For a Humanities student whose humanities_main_subjects is set:
      Returns only: common subjects + main group subjects + optional subjects
      from the full SUBJECT_LIST['Humanities'] list.

    For students with no assignment (empty humanities_main_subjects):
      Returns None — caller should use full group subject list or show a warning.

    For non-Humanities students:
      Returns None — caller should use standard SUBJECT_LIST logic.
    """
    if not student or getattr(student, 'group', '') != 'Humanities':
        return None

    main_str = getattr(student, 'humanities_main_subjects', '') or ''
    if not main_str.strip():
        return None

    import copy
    if cls is None:
        cls = getattr(student, 'cls', 'Class-XI') or 'Class-XI'

    # Build the set of all applicable subject codes for this student
    opt_str = getattr(student, 'optional_subjects', '') or ''
    all_input_codes = [c.strip() for c in (main_str + '/' + opt_str).split('/') if c.strip()]
    applicable_codes = set(HUMANITIES_COMMON_CODES)
    for c in all_input_codes:
        applicable_codes.update(HUMANITIES_SUBJECT_PAIR_MAP.get(c, [c]))

    # Filter the base Humanities subject list
    base = copy.deepcopy(SUBJECT_LIST.get('Humanities', []))
    filtered = [sub for sub in base if sub['code'] in applicable_codes]

    # Mark optional subjects: if a subject's code is in the student's optional_subjects
    opt_codes = [c.strip() for c in opt_str.split('/') if c.strip()]
    opt_expanded = set()
    for c in opt_codes:
        opt_expanded.update(HUMANITIES_SUBJECT_PAIR_MAP.get(c, [c]))

    for sub in filtered:
        if sub['code'] in opt_expanded:
            sub['optional'] = True
        elif sub['code'] not in HUMANITIES_COMMON_CODES:
            sub['optional'] = False  # main group subject — not optional

    return filtered

# ─────────────────────────────────────────────
# EXPORT CSV
# ─────────────────────────────────────────────
@app.route('/api/export/csv', methods=['GET'])
@require_auth
def export_csv():
    import io, csv

    students     = Student.query.all()
    marks        = _get_marks_dict()
    cls_filter   = request.args.get('cls', '')
    group_filter = request.args.get('group', '')
    exam_filter  = request.args.get('examType', '')

    if cls_filter:
        students = [s for s in students if s.cls == cls_filter]
    if group_filter:
        students = [s for s in students if s.group == group_filter]

    output = io.StringIO()
    writer = csv.writer(output)
    groups  = [group_filter] if group_filter else ['Science', 'Humanities', 'Business']
    classes = [cls_filter]   if cls_filter   else ['Class-XI', 'Class-XII']

    for g in groups:
        for c in classes:
            grp_students = [s for s in students if s.group == g and s.cls == c]
            if not grp_students:
                continue

            # Filter subjects based on class (Class-XI -> 1st Paper; Class-XII -> 2nd Paper)
            subs = SUBJECT_LIST.get(g, [])
            if c == 'Class-XI':
                subs = [sub for sub in subs if not ('2nd' in sub['name'] or '2nd Paper' in sub['name'] or sub['name'].endswith(' 2nd'))]
            elif c == 'Class-XII':
                subs = [sub for sub in subs if not ('1st' in sub['name'] or '1st Paper' in sub['name'] or sub['name'].endswith(' 1st'))]

            # Dynamically rename Sociology (116) and Islamic History & Culture (267) to append paper number
            import copy
            temp_subs = []
            for sub in subs:
                s = copy.deepcopy(sub)
                if s['code'] in ['116', '267']:
                    suffix = ' 1st Paper' if c == 'Class-XI' else ' 2nd Paper'
                    s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
                temp_subs.append(s)
            subs = temp_subs

            writer.writerow([f'{g} Group — {c}'])
            header = ['#', 'Name', 'Roll Number', 'Registration']
            for sub in subs:
                nm = sub['name']
                header += [f'{nm} (CQ)', f'{nm} (MCQ)',
                           f'{nm} (PR)' if sub['hasPrac'] else f'{nm} (—)']
            header += ['Total Marks', 'GPA', 'Result']
            writer.writerow(header)

            for i, stu in enumerate(grp_students, 1):
                sid       = stu.id
                exam_keys = list(marks.get(sid, {}).keys())
                tgt       = exam_filter or (exam_keys[-1] if exam_keys else None)
                stu_marks = marks.get(sid, {}).get(tgt, {}) if tgt else {}
                optional_selected = stu_marks.get('selectedOptional')
                opt_subject_str = getattr(stu, 'optional_subjects', '') or ''
                opt_codes = [code.strip() for code in opt_subject_str.split('/') if code.strip()]

                total_gpa = cnt = fail_cnt = total_mark = 0
                has_absent = False
                has_fail = False
                row = [i, stu.name, stu.roll, stu.reg or '']

                # Resolve optional codes
                student_opt_codes = opt_codes
                if not student_opt_codes and optional_selected:
                    LEGACY_MAP = {
                        'scienceBio': ['178', '179'],
                        'scienceMath': ['265', '266'],
                        'humLogic': ['121', '122'],
                        'humHome': ['273', '274'],
                        'busEcon': ['109', '110'],
                        'busHome': ['273', '274'],
                    }
                    student_opt_codes = LEGACY_MAP.get(optional_selected, [])

                student_subs_map = {}
                if g == 'Humanities':
                    student_subs = _get_humanities_subject_list(stu, c) or []
                    student_subs_map = {s['code']: s for s in student_subs}

                for sub in subs:
                    if g == 'Humanities':
                        s_sub = student_subs_map.get(sub['code'])
                        if not s_sub:
                            # Not applicable to this student — leave columns blank
                            row += ['', '', '']
                            continue
                        is_optional = s_sub.get('optional', False)
                    else:
                        is_optional = sub.get('optional', False) and (sub['code'] in student_opt_codes)

                    m      = stu_marks.get(sub['code'], {})
                    # Absent = no mark row, explicit absent flag, or both cq/mcq empty
                    absent = (not m) or m.get('absent', False) or \
                             (m.get('cq', '') == '' and m.get('mcq', '') == '')
                    if absent:
                        if not is_optional:
                            has_absent = True
                        cq = mcq = prac = tot = 0
                        lg, gp = 'Ab', 0.0
                        sub_passed = True  # absent — does not count as component-level fail
                    else:
                        cq     = min(int(m.get('cq')  or 0), sub['cqMax'])
                        mcq    = min(int(m.get('mcq') or 0), sub['mcqMax'])
                        prac   = min(int(m.get('prac') or 0), 25) if sub['hasPrac'] else 0
                        theory = cq + mcq
                        tot    = theory + prac
                        lg, gp = _grade_letter(tot)
                        # Check component-level pass marks (applies to optional subjects too,
                        # but optional subject failure does NOT cause overall failure)
                        sub_passed = _subject_passed(
                            cq, mcq, prac,
                            bool(sub.get('hasPrac')),
                            sub.get('cqMax', 70),
                            sub.get('mcqMax', 30),
                        )
                        if not sub_passed:
                            lg = 'F'
                            gp = 0.0

                        if not is_optional:
                            if lg == 'F':
                                has_fail = True

                    if not absent:
                        if is_optional:
                            if gp > 2.0:
                                total_gpa += (gp - 2.0)
                        else:
                            total_gpa += gp
                            cnt       += 1
                            if lg == 'F':
                                fail_cnt += 1   # F grade OR component-level fail
                        total_mark += tot

                    row += ['Ab' if absent else cq,
                            'Ab' if absent else mcq,
                            ('Ab' if absent else prac) if sub['hasPrac'] else '']

                avg    = 0.0 if (fail_cnt > 0 or has_absent or has_fail) else (min(round(total_gpa / cnt, 2), 5.0) if cnt else 0.0)
                passed = fail_cnt == 0 and cnt > 0 and not has_absent and not has_fail
                row   += [total_mark or '', avg if cnt else '',
                          ('Pass' if passed else 'Fail') if cnt else 'Ab']
                writer.writerow(row)
            writer.writerow([])

    output.seek(0)
    return Response(
        '\ufeff' + output.getvalue(),
        mimetype='text/csv; charset=utf-8',
        headers={'Content-Disposition':
                 f'attachment; filename=Results_{group_filter or "All"}_{cls_filter or "AllClasses"}.csv'}
    )


# ─────────────────────────────────────────────
# ANALYTICS — Promotion, Archive, Roll Gen, Detain, TC
# ─────────────────────────────────────────────

def _compute_student_result(sid, marks_data, group, optional_subject='', cls=None, exam_type=None, student_obj=None):
    """Return (total_marks, gpa, passed) for a student given their marks dict.
    
    Uses optional_subject (e.g. '178/179') from the student record to determine
    which optional subject pair is active. Falls back to selectedOptional in marks
    for backwards compatibility.
    """
    all_exams = marks_data.get(sid, {})
    if not all_exams:
        return 0, 0.0, False

    if exam_type:
        if exam_type in all_exams:
            exam_key = exam_type
        else:
            return 0, 0.0, False
    else:
        exam_key = list(all_exams.keys())[-1]

    stu_marks = all_exams.get(exam_key, {})
    if not stu_marks:
        return 0, 0.0, False

    stu = student_obj
    if not cls or not optional_subject or (group == 'Humanities' and not stu):
        if not stu:
            stu = Student.query.filter_by(id=sid).first()
        if stu:
            if not cls:
                cls = stu.cls
            if not optional_subject:
                optional_subject = getattr(stu, 'optional_subjects', '') or ''
        if not cls:
            cls = 'Class-XI'

    # Resolve subjects
    if group == 'Humanities':
        if not stu:
            stu = Student.query.filter_by(id=sid).first()
        subs = _get_humanities_subject_list(stu, cls)
        if subs is None:
            subs = []
    else:
        subs = _resolve_optional_subjects(group, optional_subject)

    # Filter subjects based on student's class (Class-XI -> 1st Paper; Class-XII -> 2nd Paper)
    if cls == 'Class-XI':
        subs = [sub for sub in subs if not ('2nd' in sub['name'] or '2nd Paper' in sub['name'] or sub['name'].endswith(' 2nd'))]
    elif cls == 'Class-XII':
        subs = [sub for sub in subs if not ('1st' in sub['name'] or '1st Paper' in sub['name'] or sub['name'].endswith(' 1st'))]

    # Dynamically rename Sociology (116) and Islamic History & Culture (267) to append paper number
    import copy
    temp_subs = []
    for sub in subs:
        s = copy.deepcopy(sub)
        if s['code'] in ['116', '267']:
            suffix = ' 1st Paper' if cls == 'Class-XI' else ' 2nd Paper'
            s['name'] = s['name'].replace(' 1st Paper', '').replace(' 2nd Paper', '') + suffix
        temp_subs.append(s)
    subs = temp_subs

    # Backwards-compat: selectedOptional from marks entry (single code)
    selected_optional = stu_marks.get('selectedOptional', '')

    # Resolve optional codes
    opt_codes = [c.strip() for c in (optional_subject or '').split('/') if c.strip()]
    if not opt_codes and selected_optional:
        LEGACY_MAP = {
            'scienceBio': ['178', '179'],
            'scienceMath': ['265', '266'],
            'humLogic': ['121', '122'],
            'humHome': ['273', '274'],
            'busEcon': ['109', '110'],
            'busHome': ['273', '274'],
        }
        opt_codes = LEGACY_MAP.get(selected_optional, [])

    total_gpa = cnt = fail_cnt = total_mark = 0
    has_absent = False
    has_fail = False

    for sub in subs:
        if group == 'Humanities':
            is_optional = sub.get('optional', False)
        else:
            is_optional = sub.get('optional', False) and (sub['code'] in opt_codes)
        m = stu_marks.get(sub['code'], {})
        # Absent = no mark row, explicit absent flag, or both cq/mcq empty strings
        absent = (not m) or m.get('absent', False) or \
                 (str(m.get('cq', '')) == '' and str(m.get('mcq', '')) == '')

        if absent:
            if not is_optional:
                has_absent = True
            continue

        cq     = min(int(m.get('cq')  or 0), sub.get('cqMax', 70))
        mcq    = min(int(m.get('mcq') or 0), sub.get('mcqMax', 30))
        prac   = min(int(m.get('prac') or 0), 25) if sub.get('hasPrac') else 0
        theory = cq + mcq
        tot    = theory + prac
        lg, gp = _grade_letter(tot)
        # Check component-level pass marks for EVERY subject (including optional).
        # Optional subject component-level failure does NOT cause overall student failure.
        sub_passed = _subject_passed(
            cq, mcq, prac,
            bool(sub.get('hasPrac')),
            sub.get('cqMax', 70),
            sub.get('mcqMax', 30),
        )
        if not sub_passed:
            lg = 'F'
            gp = 0.0

        if not is_optional:
            if lg == 'F':
                has_fail = True

        if is_optional:
            # 4th subject rule: only GP above 2.0 contributes to GPA
            if gp > 2.0:
                total_gpa += (gp - 2.0)
            # Optional subject failure (including component-level) does NOT fail the student
        else:
            total_gpa += gp
            cnt       += 1
            if lg == 'F':
                fail_cnt += 1   # F grade OR component-level fail causes fail

        total_mark += tot

    avg = 0.0 if (fail_cnt > 0 or has_absent or has_fail) else (min(round(total_gpa / cnt, 2), 5.0) if cnt else 0.0)
    # passed: no failures AND appeared in at least 1 subject
    return total_mark, avg, (fail_cnt == 0 and cnt > 0 and not has_absent and not has_fail)


@app.route('/api/analyze-promotion', methods=['GET'])
@require_auth
def analyze_promotion():
    """Return Class-XI students eligible for promotion (passed in marks)."""
    students = Student.query.filter_by(cls='Class-XI').all()
    marks    = _get_marks_dict()
    eligible = []

    for stu in students:
        total, gpa, passed = _compute_student_result(stu.id, marks, stu.group, getattr(stu, "optional_subjects", "") or "", cls=stu.cls)
        data = stu.to_dict()
        data.update({
            'total_marks': total,
            'gpa':         gpa,
            'result':      'Pass' if passed else 'Fail',
            'eligible':    passed,
        })
        eligible.append(data)

    eligible.sort(key=lambda x: (-x['gpa'], -x['total_marks']))
    return jsonify({'ok': True, 'data': eligible,
                    'summary': {
                        'total':    len(eligible),
                        'eligible': sum(1 for e in eligible if e['eligible']),
                        'failed':   sum(1 for e in eligible if not e['eligible']),
                    }})


@app.route('/api/execute-promotion', methods=['POST'])
@require_auth
def execute_promotion():
    """Promote eligible Class-XI students to Class-XII."""
    body        = request.get_json(force=True, silent=True) or {}
    student_ids = body.get('studentIds', [])

    if not student_ids:
        return jsonify({'ok': False, 'message': 'No student IDs provided'}), 400

    students    = Student.query.all()
    marks       = _get_marks_dict()
    to_promote  = [s for s in students if s.id in student_ids and s.cls == 'Class-XI']

    if not to_promote:
        return jsonify({'ok': False, 'message': 'No eligible Class-XI students found'}), 400

    scored = []
    for stu in to_promote:
        total, gpa, _ = _compute_student_result(stu.id, marks, stu.group, getattr(stu, "optional_subjects", "") or "", cls=stu.cls)
        scored.append((stu, gpa, total))
    scored.sort(key=lambda x: (-x[1], -x[2]))

    # Build set of existing Class-XII rolls scoped by (roll, group, session) for collision detection
    existing_xii_rolls = set()
    for s in students:
        if s.cls == 'Class-XII':
            existing_xii_rolls.add((s.roll, s.group, s.session or s.year))

    promoted_count = 0
    roll_assignments = []

    for stu, gpa, total in scored:
        stu_session = (stu.session or stu.year or '').strip()
        # Try to keep the student's original roll number
        if (stu.roll, stu.group, stu_session) not in existing_xii_rolls:
            new_roll = stu.roll
        else:
            # Collision: generate a new sequential roll only as fallback
            try:
                next_num = int(stu.roll) + 1
            except (ValueError, TypeError):
                next_num = 1
            while (str(next_num), stu.group, stu_session) in existing_xii_rolls:
                next_num += 1
            new_roll = str(next_num)
        roll_assignments.append((stu.id, new_roll, gpa, total))
        existing_xii_rolls.add((new_roll, stu.group, stu_session))

    student_map = {s.id: s for s in students}
    for sid, new_roll, gpa, total in roll_assignments:
        stu = student_map.get(sid)
        if stu:
            old_roll  = stu.roll
            stu.cls   = 'Class-XII'
            stu.roll  = new_roll
            db.session.add(stu)
            db.session.add(PromotionLog(
                student_id=sid,
                name=stu.name,
                old_roll=old_roll,
                new_roll=new_roll,
                gpa=gpa,
                total_marks=total,
            ))
            promoted_count += 1

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error during promotion: {str(e)}'}), 500
    return jsonify({'ok': True, 'promoted': promoted_count,
                    'message': f'Successfully promoted {promoted_count} students to Class-XII.'})


@app.route('/api/archive-graduates', methods=['POST'])
@require_admin
def archive_graduates():
    """Move passing Class-XII students to the archive."""
    students = Student.query.filter_by(cls='Class-XII').all()
    marks    = _get_marks_dict()

    to_archive = []
    for stu in students:
        total, gpa, passed = _compute_student_result(stu.id, marks, stu.group, getattr(stu, "optional_subjects", "") or "", cls=stu.cls)
        if passed and total > 0:
            db.session.add(Archive(
                id=stu.id, name=stu.name, roll=stu.roll, reg=stu.reg,
                cls=stu.cls, group=stu.group, section=stu.section,
                father=stu.father, mother=stu.mother, dob=stu.dob,
                phone=stu.phone, religion=stu.religion, year=stu.year,
                session=stu.session, photo=stu.photo,
                total_marks=total, gpa=gpa,
            ))
            to_archive.append(stu)

    if not to_archive:
        return jsonify({'ok': True, 'archived': 0,
                        'message': 'No passing Class-XII graduates found to archive.'})

    for stu in to_archive:
        db.session.delete(stu)

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error during archiving: {str(e)}'}), 500
    return jsonify({'ok': True, 'archived': len(to_archive),
                    'message': f'{len(to_archive)} graduates archived successfully.'})


@app.route('/api/archive', methods=['GET'])
@require_auth
def get_archive():
    q     = (request.args.get('q') or '').lower()
    query = Archive.query

    if q:
        query = query.filter(
            (Archive.name.ilike(f'%{q}%')) |
            (Archive.roll.ilike(f'%{q}%'))
        )

    return jsonify({'ok': True, 'data': [a.to_dict() for a in query.all()]})


@app.route('/api/analyze-archive-candidates', methods=['GET'])
@require_auth
def analyze_archive_candidates():
    """Returns Class-XII students who have passed and can be moved to archive."""
    students   = Student.query.filter_by(cls='Class-XII').all()
    marks      = _get_marks_dict()
    candidates = []

    for stu in students:
        total, gpa, passed = _compute_student_result(stu.id, marks, stu.group, getattr(stu, "optional_subjects", "") or "", cls=stu.cls)
        if passed:
            data = stu.to_dict()
            data.update({'totalMarks': total, 'gpa': gpa, 'result': 'Pass'})
            candidates.append(data)

    return jsonify({'ok': True, 'data': candidates, 'count': len(candidates)})


@app.route('/api/generate-rolls', methods=['POST'])
@require_auth
def generate_rolls():
    """Sort Class-XII students by GPA and return proposed roll assignments."""
    body         = request.get_json(force=True, silent=True) or {}
    group_filter = body.get('group', '').strip()

    students = Student.query.filter_by(cls='Class-XII').all()
    if group_filter:
        students = [s for s in students if s.group == group_filter]

    marks  = _get_marks_dict()
    scored = []
    for stu in students:
        total, gpa, _ = _compute_student_result(stu.id, marks, stu.group, getattr(stu, "optional_subjects", "") or "", cls=stu.cls)
        data = stu.to_dict()
        data.update({'gpa': gpa, 'totalMarks': total})
        scored.append(data)

    scored.sort(key=lambda x: (-x['gpa'], -x['totalMarks']))

    assignments = [
        {
            'id':         stu['id'],
            'name':       stu['name'],
            'oldRoll':    stu['roll'],
            'newRoll':    str(i),
            'group':      stu.get('group', ''),
            'gpa':        stu['gpa'],
            'totalMarks': stu['totalMarks'],
        }
        for i, stu in enumerate(scored, 1)
    ]

    return jsonify({'ok': True, 'data': assignments, 'count': len(assignments)})


@app.route('/api/detain-list', methods=['GET'])
@require_auth
def detain_list():
    """Return Class-XI students who have failed."""
    students = Student.query.filter_by(cls='Class-XI').all()
    marks    = _get_marks_dict()
    detained = []

    for stu in students:
        total, gpa, passed = _compute_student_result(stu.id, marks, stu.group, getattr(stu, "optional_subjects", "") or "", cls=stu.cls)
        if not passed and total > 0:
            data = stu.to_dict()
            data.update({'total_marks': total, 'gpa': gpa, 'result': 'Fail'})
            detained.append(data)

    return jsonify({'ok': True, 'data': detained})


@app.route('/api/re-enroll/<sid>', methods=['POST'])
@require_auth
def re_enroll(sid):
    """Re-enroll a detained student — reset year/session."""
    body    = request.get_json(force=True, silent=True) or {}
    student = Student.query.filter_by(id=sid).first()

    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    new_year       = body.get('year', datetime.utcnow().strftime('%Y'))
    new_session    = (str(new_year).strip().replace('\u2013', '-').replace('\u2013', '-'))

    # Check for roll uniqueness in the target year before re-enrolling
    _existing = Student.query.filter_by(
        roll=student.roll,
        cls='Class-XI',
        group=student.group,
    ).filter(
        (Student.session == new_session) | (Student.year == new_session)
    ).filter(
        Student.id != sid
    ).first()
    if _existing:
        return jsonify({
            'ok': False,
            'message': f'Roll {student.roll} already exists in Class-XI / {student.group} for session {new_session}. Please change the roll number first.'
        }), 409

    student.year   = new_year
    student.session = new_session
    student.cls    = 'Class-XI'

    try:
        db.session.commit()
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'message': f'Database error: {str(e)}'}), 500
    return jsonify({'ok': True, 'message': f'Student re-enrolled for {new_year}.',
                    'data': student.to_dict()})


@app.route('/api/generate-certificate/<sid>', methods=['GET'])
@require_auth
def generate_certificate(sid):
    """Return student data formatted for TC/Certificate generation."""
    stu = Student.query.filter_by(id=sid).first()

    # Also check archive
    if not stu:
        stu = Archive.query.filter_by(id=sid).first()

    if not stu:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    marks           = _get_marks_dict()
    total, gpa, passed = _compute_student_result(sid, marks, getattr(stu, "group", "Science"), getattr(stu, "optional_subjects", "") or "", cls=getattr(stu, "cls", "Class-XII"))

    settings = {s.key: s.value for s in Setting.query.all()}

    cert_data = {
        'student': stu.to_dict(),
        'college': {
            'name':    settings.get('collegeName', 'Moinuddin Adarsha Mohila College'),
            'address': settings.get('address', 'Sylhet, Bangladesh'),
            'eiin':    settings.get('eiin', ''),
            'phone':   settings.get('phone', ''),
        },
        'result': {
            'total_marks': total,
            'gpa':         gpa,
            'passed':      passed,
            'issue_date':  datetime.utcnow().strftime('%d %B %Y'),
        }
    }
    return jsonify({'ok': True, 'data': cert_data})





# ─────────────────────────────────────────────
# Error handlers
# ─────────────────────────────────────────────
@app.errorhandler(404)
def not_found(e):
    return jsonify({'ok': False, 'message': str(e)}), 404

@app.errorhandler(405)
def method_not_allowed(e):
    return jsonify({'ok': False, 'message': 'Method not allowed'}), 405

@app.errorhandler(500)
def server_error(e):
    import traceback
    import logging
    logging.error(traceback.format_exc())
    return jsonify({'ok': False, 'message': 'An internal error occurred. Please contact support.'}), 500


# Run photo migrations: copy base64 from photo to photo_base64, save to file, and replace with URL
with app.app_context():
    try:
        _st_mig = Student.query.filter(Student.photo.like('data:%')).all()
        if _st_mig:
            print(f"[DB Migration] Migrating {len(_st_mig)} student photos to photo_base64...", flush=True)
            for _s in _st_mig:
                try:
                    _s.photo_base64 = _s.photo
                    _url = _save_photo_file(_s.id, _s.photo)
                    if _url:
                        _s.photo = _url
                    else:
                        _s.photo = ''
                except Exception as _me:
                    print(f"[DB Migration] Student {_s.id} error: {_me}", flush=True)
            db.session.commit()
            print("[DB Migration] Student photo migration done!", flush=True)
    except Exception as _e:
        print(f"[DB Migration] Student photo migration failed: {_e}", flush=True)
        try:
            db.session.rollback()
        except Exception:
            pass

    try:
        _ar_mig = Archive.query.filter(Archive.photo.like('data:%')).all()
        if _ar_mig:
            print(f"[DB Migration] Migrating {len(_ar_mig)} archived photos to photo_base64...", flush=True)
            for _a in _ar_mig:
                try:
                    _a.photo_base64 = _a.photo
                    _url = _save_photo_file(_a.id, _a.photo)
                    if _url:
                        _a.photo = _url
                    else:
                        _a.photo = ''
                except Exception as _me:
                    print(f"[DB Migration] Archive {_a.id} error: {_me}", flush=True)
            db.session.commit()
            print("[DB Migration] Archive photo migration done!", flush=True)
    except Exception as _e:
        print(f"[DB Migration] Archive photo migration failed: {_e}", flush=True)
        try:
            db.session.rollback()
        except Exception:
            pass



# ─────────────────────────────────────────────
# EXAM ATTENDANCE SHEET — Routine & Student APIs
# ─────────────────────────────────────────────

@app.route('/api/exam-routine', methods=['GET'])
@require_auth
def get_exam_routines():
    """Return saved exam routines filtered by cls, group, session."""
    cls_val   = (request.args.get('cls')   or '').strip()
    grp_val   = (request.args.get('group') or '').strip()
    sess_val  = (request.args.get('session') or '').strip()

    q = ExamRoutine.query
    if cls_val:  q = q.filter_by(cls=cls_val)
    if grp_val:  q = q.filter_by(group_name=grp_val)
    if sess_val: q = q.filter_by(session=sess_val)
    routines = q.order_by(ExamRoutine.uploaded_at.desc()).all()
    return jsonify({'ok': True, 'data': [r.to_dict() for r in routines]})


@app.route('/api/exam-routine', methods=['POST'])
@app.route('/api/exam-routine/upload', methods=['POST'])
@require_auth
def upload_exam_routine():
    """Save an uploaded exam routine to the database."""
    import json as _json
    data = request.get_json(force=True, silent=True) or {}
    cls_val   = (data.get('cls')       or '').strip()
    grp_val   = (data.get('group')     or '').strip()
    sess_val  = (data.get('session')   or '').strip()
    exam_name = (data.get('exam_name') or '').strip()
    entries   = data.get('entries', [])

    if not cls_val or not grp_val or not sess_val or not exam_name:
        return jsonify({'ok': False, 'message': 'cls, group, session and exam_name are required'}), 400
    if not isinstance(entries, list) or len(entries) == 0:
        return jsonify({'ok': False, 'message': 'entries must be a non-empty list'}), 400

    routine = ExamRoutine(
        cls=cls_val,
        group_name=grp_val,
        session=sess_val,
        exam_name=exam_name,
        entries=_json.dumps(entries),
    )
    db.session.add(routine)
    db.session.commit()
    return jsonify({'ok': True, 'message': 'Routine saved successfully', 'data': routine.to_dict()})


@app.route('/api/exam-routine/<int:routine_id>', methods=['DELETE'])
@require_auth
def delete_exam_routine(routine_id):
    """Delete a saved exam routine by id."""
    routine = ExamRoutine.query.get(routine_id)
    if not routine:
        return jsonify({'ok': False, 'message': 'Routine not found'}), 404
    db.session.delete(routine)
    db.session.commit()
    return jsonify({'ok': True, 'message': 'Routine deleted'})


@app.route('/api/exam-attendance/students', methods=['GET'])
@require_auth
def get_exam_attendance_students():
    """Return students sorted by roll for a specific class/group/session."""
    cls_val  = (request.args.get('cls')     or '').strip()
    grp_val  = (request.args.get('group')   or '').strip()
    sess_val = (request.args.get('session') or '').strip().replace('\u2013', '-').replace('\u2014', '-')

    if not cls_val or not grp_val or not sess_val:
        return jsonify({'ok': False, 'message': 'cls, group and session are required'}), 400

    students = Student.query.filter_by(cls=cls_val, group=grp_val).filter(
        (Student.session == sess_val) | (Student.year == sess_val)
    ).all()

    def _roll_key(s):
        try:
            return (0, int(s.roll))
        except (ValueError, TypeError):
            return (1, s.roll or '')

    students = sorted(students, key=_roll_key)

    result = []
    for s in students:
        result.append({
            'id':    s.id,
            'name':  s.name,
            'roll':  s.roll,
            'photo': s.photo or '',
        })
    return jsonify({'ok': True, 'data': result})



# ─────────────────────────────────────────────
# ReportLab PDF Generation Helpers
# ─────────────────────────────────────────────

def _try_import_reportlab():
    """Check if reportlab is available."""
    try:
        from reportlab.lib.pagesizes import A4
        return True
    except ImportError:
        return False

HAS_REPORTLAB = _try_import_reportlab()


def _rl_header_table(canvas_obj, doc, college_name, subtitle, logo_path=None):
    """Draw a standard college header on each PDF page."""
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    page_w, page_h = A4

    # Header background
    canvas_obj.saveState()
    canvas_obj.setFillColor(colors.HexColor('#0d2b45'))
    canvas_obj.rect(0, page_h - 28*mm, page_w, 28*mm, fill=1, stroke=0)
    canvas_obj.setFillColor(colors.white)
    canvas_obj.setFont('Helvetica-Bold', 11)
    canvas_obj.drawCentredString(page_w/2, page_h - 11*mm, college_name)
    canvas_obj.setFont('Helvetica', 8)
    canvas_obj.drawCentredString(page_w/2, page_h - 18*mm, subtitle)
    canvas_obj.setFont('Helvetica', 7)
    canvas_obj.drawCentredString(page_w/2, page_h - 24*mm, 'Shamimabad, Bagbari, Sylhet')
    canvas_obj.restoreState()


def _build_result_pdf(student_obj, subject_rows_data, exam_type, exam_year,
                      total_mark, max_mark, gpa, passed, merit_pos, merit_total,
                      optional_label, photo_data=None):
    """Build a ReportLab PDF for a student result card and return bytes."""
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph,
                                    Spacer, HRFlowable, Image as RLImage)
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm, cm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
    import io, base64
    from datetime import datetime

    buf = io.BytesIO()
    page_w, page_h = A4
    margin = 15*mm

    doc = SimpleDocTemplate(buf, pagesize=A4,
                            leftMargin=margin, rightMargin=margin,
                            topMargin=15*mm, bottomMargin=12*mm)

    styles = getSampleStyleSheet()
    navy   = colors.HexColor('#0d2b45')
    gold   = colors.HexColor('#a97c28')
    red    = colors.HexColor('#b91c1c')
    green  = colors.HexColor('#166534')
    grey   = colors.HexColor('#f0f0f0')
    dark   = colors.HexColor('#333333')

    h1 = ParagraphStyle('h1', parent=styles['Heading1'], fontSize=13, textColor=navy,
                         alignment=TA_CENTER, spaceAfter=2, fontName='Helvetica-Bold')
    h2 = ParagraphStyle('h2', parent=styles['Heading2'], fontSize=10, textColor=navy,
                         alignment=TA_CENTER, spaceAfter=2, fontName='Helvetica-Bold')
    sub_style = ParagraphStyle('sub', parent=styles['Normal'], fontSize=8,
                                textColor=colors.HexColor('#555555'), alignment=TA_CENTER)
    lbl_style = ParagraphStyle('lbl', parent=styles['Normal'], fontSize=8.5,
                                textColor=dark, fontName='Helvetica-Bold')
    val_style = ParagraphStyle('val', parent=styles['Normal'], fontSize=8.5, textColor=dark)
    footer_style = ParagraphStyle('footer', parent=styles['Normal'], fontSize=7,
                                   textColor=colors.grey, alignment=TA_CENTER)
    tbl_hdr = ParagraphStyle('tbl_hdr', parent=styles['Normal'], fontSize=7.5,
                               textColor=colors.white, fontName='Helvetica-Bold', alignment=TA_CENTER)

    story = []

    # ── College Header ──
    story.append(Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', h1))
    story.append(Paragraph('Shamimabad, Bagbari, Sylhet', sub_style))
    story.append(Spacer(1, 2*mm))
    story.append(HRFlowable(width='100%', thickness=2, color=navy))
    story.append(Spacer(1, 2*mm))
    story.append(Paragraph('ACADEMIC RESULT TRANSCRIPT', h2))
    story.append(HRFlowable(width='100%', thickness=1, color=gold))
    story.append(Spacer(1, 3*mm))

    # ── Student Info Table ──
    stu = student_obj
    grp_label = 'Business Studies' if (stu.get('group') or stu.group if hasattr(stu, 'group') else '') == 'Business' else (stu.get('group', '') if isinstance(stu, dict) else stu.group or '')
    if isinstance(stu, dict):
        name   = stu.get('name', '')
        father = stu.get('father', '') or 'N/A'
        mother = stu.get('mother', '') or 'N/A'
        cls    = stu.get('cls', '')
        roll   = stu.get('roll', '')
        reg    = stu.get('reg', '') or 'N/A'
        grp    = stu.get('group', '')
    else:
        name   = stu.name or ''
        father = stu.father or 'N/A'
        mother = stu.mother or 'N/A'
        cls    = stu.cls or ''
        roll   = stu.roll or ''
        reg    = getattr(stu, 'reg', '') or 'N/A'
        grp    = stu.group or ''
    grp_label = 'Business Studies' if grp == 'Business' else grp

    info_data = [
        [Paragraph('<b>Student Name</b>', lbl_style), Paragraph(f': {name}', val_style),
         Paragraph('<b>Class</b>', lbl_style),         Paragraph(f': {cls}', val_style)],
        [Paragraph("<b>Father's Name</b>", lbl_style), Paragraph(f': {father}', val_style),
         Paragraph('<b>Roll Number</b>', lbl_style),   Paragraph(f': {roll}', val_style)],
        [Paragraph("<b>Mother's Name</b>", lbl_style), Paragraph(f': {mother}', val_style),
         Paragraph('<b>Registration</b>', lbl_style),  Paragraph(f': {reg}', val_style)],
        [Paragraph('<b>Group</b>', lbl_style),         Paragraph(f': {grp_label}', val_style),
         Paragraph('<b>Examination</b>', lbl_style),   Paragraph(f': {exam_type} {exam_year}', val_style)],
    ]
    info_table = Table(info_data, colWidths=[35*mm, 55*mm, 35*mm, 55*mm])
    info_table.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#f8faff')),
        ('BOX',        (0,0), (-1,-1), 0.5, colors.HexColor('#cccccc')),
        ('GRID',       (0,0), (-1,-1), 0.3, colors.HexColor('#dddddd')),
        ('VALIGN',     (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('LEFTPADDING',   (0,0), (-1,-1), 4),
    ]))
    story.append(info_table)
    story.append(Spacer(1, 3*mm))

    # ── Exam Header Bar ──
    exam_hdr_data = [[Paragraph(f'<b>{exam_type} Examination — {exam_year}</b>',
                                 ParagraphStyle('eh', parent=styles['Normal'], fontSize=9,
                                                textColor=colors.white, fontName='Helvetica-Bold',
                                                alignment=TA_CENTER))]]
    exam_hdr_tbl = Table(exam_hdr_data, colWidths=[180*mm])
    exam_hdr_tbl.setStyle(TableStyle([
        ('BACKGROUND',    (0,0), (-1,-1), dark),
        ('TOPPADDING',    (0,0), (-1,-1), 4),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
    ]))
    story.append(exam_hdr_tbl)

    # ── Marks Table ──
    mk_hdr = ParagraphStyle('mkh', parent=styles['Normal'], fontSize=7.5,
                              textColor=colors.white, fontName='Helvetica-Bold', alignment=TA_CENTER)
    mk_cell = ParagraphStyle('mkc', parent=styles['Normal'], fontSize=8, alignment=TA_CENTER)
    mk_lft  = ParagraphStyle('mkl', parent=styles['Normal'], fontSize=8, alignment=TA_LEFT)

    tbl_data = [[
        Paragraph('<b>Subject</b>', mk_hdr),
        Paragraph('<b>Full</b>', mk_hdr),
        Paragraph('<b>CQ</b>', mk_hdr),
        Paragraph('<b>MCQ</b>', mk_hdr),
        Paragraph('<b>Prac.</b>', mk_hdr),
        Paragraph('<b>Total</b>', mk_hdr),
        Paragraph('<b>Highest</b>', mk_hdr),
        Paragraph('<b>GPA</b>', mk_hdr),
        Paragraph('<b>LG</b>', mk_hdr),
    ]]

    marks_tbl_style = [
        ('BACKGROUND',    (0,0), (-1,0), dark),
        ('TEXTCOLOR',     (0,0), (-1,0), colors.white),
        ('GRID',          (0,0), (-1,-1), 0.3, colors.HexColor('#bbbbbb')),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING',    (0,0), (-1,-1), 2),
        ('BOTTOMPADDING', (0,0), (-1,-1), 2),
        ('LEFTPADDING',   (0,0), (-1,-1), 3),
        ('RIGHTPADDING',  (0,0), (-1,-1), 3),
    ]

    row_idx = 1
    group_header_shown = False
    COMPULSORY_CODES = {'101', '102', '107', '108', '275'}
    for row in subject_rows_data:
        is_group = row.get('code', '') not in COMPULSORY_CODES
        if is_group and not group_header_shown:
            sep_data = [Paragraph('<b>Group Subjects</b>',
                                   ParagraphStyle('gs', parent=styles['Normal'], fontSize=7.5,
                                                  textColor=dark, fontName='Helvetica-Bold',
                                                  alignment=TA_CENTER))]
            tbl_data.append([sep_data[0], '', '', '', '', '', '', '', ''])
            marks_tbl_style.append(('BACKGROUND', (0,row_idx), (-1,row_idx), colors.HexColor('#e8e8e8')))
            marks_tbl_style.append(('SPAN', (0,row_idx), (-1,row_idx)))
            row_idx += 1
            group_header_shown = True

        absent = row.get('absent', False)
        lg = row.get('lg', '')
        sub_failed = not absent and (lg == 'F' or row.get('sub_passed') == False)
        is_opt = row.get('is_optional', False)
        opt_badge = ' (Opt)' if is_opt else ''
        prac_cell = str(row['prac']) if row.get('has_prac') and not absent else ('A' if absent and row.get('has_prac') else '—')

        name_cell = Paragraph(f"{row['name']}{opt_badge} <font size='6' color='#888888'>[{row['code']}]</font>",
                               ParagraphStyle('nc', parent=styles['Normal'], fontSize=8, alignment=TA_LEFT))
        tbl_data.append([
            name_cell,
            Paragraph('100', mk_cell),
            Paragraph('A' if absent else str(row.get('cq') or '0'), mk_cell),
            Paragraph('A' if absent else str(row.get('mcq') or '0'), mk_cell),
            Paragraph(prac_cell, mk_cell),
            Paragraph('0' if absent else str(row.get('total') or '0'), mk_cell),
            Paragraph('—' if (absent or not row.get('highest')) else str(row['highest']), mk_cell),
            Paragraph('0.00' if absent else f"{row.get('gpa', 0):.2f}", mk_cell),
            Paragraph(lg, mk_cell),
        ])
        if sub_failed and not is_opt:
            marks_tbl_style.append(('BACKGROUND', (0,row_idx), (-1,row_idx), colors.HexColor('#fff3f3')))
            marks_tbl_style.append(('TEXTCOLOR',  (8,row_idx), (8,row_idx),  red))
        elif row_idx % 2 == 0:
            marks_tbl_style.append(('BACKGROUND', (0,row_idx), (-1,row_idx), colors.HexColor('#f7f7f7')))
        row_idx += 1

    # Footer row
    avg_str = f"{gpa:.2f}" if isinstance(gpa, float) else str(gpa)
    tbl_data.append([
        Paragraph('<b>Total GPA &amp; Result</b>', mk_lft),
        '', '', '', '',
        Paragraph(f'<b>{total_mark}/{max_mark}</b>', mk_cell),
        '',
        Paragraph(f'<b>{avg_str}</b>', mk_cell),
        Paragraph(f"<b>{'PASS' if passed else 'FAIL'}</b>",
                   ParagraphStyle('res', parent=styles['Normal'], fontSize=8,
                                  textColor=green if passed else red,
                                  fontName='Helvetica-Bold', alignment=TA_CENTER)),
    ])
    marks_tbl_style += [
        ('BACKGROUND', (0,row_idx), (-1,row_idx), dark),
        ('TEXTCOLOR',  (0,row_idx), (-1,row_idx), colors.white),
        ('SPAN',       (0,row_idx), (4,row_idx)),
        ('LEFTPADDING',(0,row_idx), (0,row_idx), 5),
    ]

    marks_table = Table(tbl_data,
                        colWidths=[62*mm, 12*mm, 11*mm, 11*mm, 12*mm, 14*mm, 16*mm, 13*mm, 10*mm])
    marks_table.setStyle(TableStyle(marks_tbl_style))
    story.append(marks_table)
    story.append(Spacer(1, 4*mm))

    # ── Summary Box ──
    ord_suf = lambda n: str(n) + ('st' if n==1 else 'nd' if n==2 else 'rd' if n==3 else 'th')
    merit_str = (f"{ord_suf(merit_pos)} out of {merit_total}") if merit_pos else 'N/A'
    result_color = '#166534' if passed else '#b91c1c'

    sum_data = [
        ['Total Marks Obtained', f'{total_mark} out of {max_mark}'],
        ['Grade Point Average (GPA)', avg_str],
        ['Overall Result Status', 'PASSED' if passed else 'FAILED'],
        ['Optional Subject', optional_label or 'N/A'],
        ['Group Merit Position', merit_str],
    ]
    sum_table = Table(sum_data, colWidths=[80*mm, 60*mm])
    sum_style = [
        ('BOX',        (0,0), (-1,-1), 0.5, colors.HexColor('#bbbbbb')),
        ('GRID',       (0,0), (-1,-1), 0.3, colors.HexColor('#dddddd')),
        ('BACKGROUND', (0,0), (-1,-1), colors.HexColor('#f8f8f8')),
        ('FONTNAME',   (0,0), (0,-1),  'Helvetica-Bold'),
        ('FONTSIZE',   (0,0), (-1,-1), 8.5),
        ('TOPPADDING', (0,0), (-1,-1), 3),
        ('BOTTOMPADDING', (0,0), (-1,-1), 3),
        ('LEFTPADDING', (0,0), (-1,-1), 5),
    ]
    if passed:
        sum_style.append(('TEXTCOLOR', (1,2), (1,2), green))
    else:
        sum_style.append(('TEXTCOLOR', (1,2), (1,2), red))
    sum_table.setStyle(TableStyle(sum_style))
    story.append(sum_table)
    story.append(Spacer(1, 6*mm))

    # ── Signature Row ──
    sign_data = [['Class Teacher', 'Guardian', 'Principal']]
    sign_table = Table(sign_data, colWidths=[60*mm, 60*mm, 60*mm])
    sign_table.setStyle(TableStyle([
        ('LINEABOVE',  (0,0), (-1,0), 0.5, dark),
        ('ALIGN',      (0,0), (-1,-1), 'CENTER'),
        ('FONTSIZE',   (0,0), (-1,-1), 8),
        ('TOPPADDING', (0,0), (-1,-1), 2),
    ]))
    story.append(sign_table)
    story.append(Spacer(1, 4*mm))

    # ── Footer ──
    ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')
    story.append(HRFlowable(width='100%', thickness=0.5, color=colors.HexColor('#cccccc')))
    story.append(Spacer(1, 2*mm))
    story.append(Paragraph('Result Generated by AMS Portal — Moinuddin Adarsha Mohila College, Shamimabad, Bagbari, Sylhet.', footer_style))
    story.append(Paragraph(f'Date &amp; Time of Printing: {ts}', footer_style))

    doc.build(story)
    buf.seek(0)
    return buf.read()


# ── PDF Download Endpoint: Student Result (by sid + exam) ──────────────────
@app.route('/api/pdf/result-summary', methods=['GET'])
def pdf_result_summary():
    """
    Server-side PDF generation for student result cards using ReportLab.
    Query params: sid, exam (optional)
    Returns: application/pdf
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    # Reuse the same data-gathering logic as /api/public/result-summary
    sid       = (request.args.get('sid') or '').strip()
    exam_type = (request.args.get('exam') or '').strip()
    if not sid:
        return jsonify({'ok': False, 'message': 'Missing sid parameter'}), 400

    try:
        # Build the same JSON payload that the existing endpoint returns
        from flask import current_app as _app
        with _app.test_request_context(f'/api/public/result-summary?sid={sid}&exam={exam_type}'):
            pass  # just to satisfy imports

        # Call internal function directly
        student = Student.query.filter_by(id=sid).first()
        if not student:
            return jsonify({'ok': False, 'message': 'Student not found'}), 404

        marks_data   = _get_marks_dict(student.id)
        stu_marks_all = marks_data.get(student.id, {})

        if exam_type and exam_type in stu_marks_all:
            resolved_exam = exam_type
        elif stu_marks_all:
            resolved_exam = list(stu_marks_all.keys())[-1]
        else:
            return jsonify({'ok': False, 'message': 'No marks found'}), 404

        # We'll re-use the same inner function and parse its JSON response
        import json
        with app.test_request_context(f'/api/public/result-summary?sid={sid}&exam={resolved_exam}'):
            resp = _public_result_summary_inner()
        if hasattr(resp, 'get_json'):
            data = resp.get_json()
        else:
            data = json.loads(resp.data)

        if not data.get('ok'):
            return jsonify(data), 404

        pdf_bytes = _build_result_pdf(
            student_obj   = data['student'],
            subject_rows_data = data['subject_rows'],
            exam_type     = data['exam_type'],
            exam_year     = data.get('exam_year', ''),
            total_mark    = data['total_mark'],
            max_mark      = data['max_mark'],
            gpa           = data['gpa'],
            passed        = data['passed'],
            merit_pos     = data.get('merit_position'),
            merit_total   = data.get('merit_total'),
            optional_label = data.get('optional_label', 'N/A'),
        )

        stu_name = (data['student'].get('name') or 'Student').replace(' ', '_')
        filename = f"Result_{stu_name}_{resolved_exam}.pdf"
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )

    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


# ── PDF Download Endpoint: Admit Card (single student) ─────────────────────
@app.route('/api/pdf/admit-card', methods=['GET'])
def pdf_admit_card():
    """
    Server-side ReportLab PDF for a single admit card.
    Query params: sid, exam, session (exam year)
    Returns: application/pdf
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, HRFlowable)
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    import io
    from datetime import datetime

    sid     = (request.args.get('sid') or '').strip()
    exam    = (request.args.get('exam') or '').strip()
    session = (request.args.get('session') or '').strip()
    if not sid:
        return jsonify({'ok': False, 'message': 'Missing sid'}), 400

    student = Student.query.filter_by(id=sid).first()
    if not student:
        return jsonify({'ok': False, 'message': 'Student not found'}), 404

    try:
        buf = io.BytesIO()
        doc = SimpleDocTemplate(buf, pagesize=A4,
                                leftMargin=15*mm, rightMargin=15*mm,
                                topMargin=12*mm, bottomMargin=12*mm)
        styles  = getSampleStyleSheet()
        navy    = colors.HexColor('#0d2b45')
        gold    = colors.HexColor('#a97c28')
        dark    = colors.HexColor('#333333')

        h1 = ParagraphStyle('h1', parent=styles['Normal'], fontSize=14,
                              textColor=navy, fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=1)
        h2 = ParagraphStyle('h2', parent=styles['Normal'], fontSize=11,
                              textColor=navy, fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=2)
        sub_p = ParagraphStyle('sub', parent=styles['Normal'], fontSize=8,
                                textColor=colors.HexColor('#555555'), alignment=TA_CENTER)
        lbl   = ParagraphStyle('lbl', parent=styles['Normal'], fontSize=9, fontName='Helvetica-Bold')
        val   = ParagraphStyle('val', parent=styles['Normal'], fontSize=9)
        footer_p = ParagraphStyle('ftr', parent=styles['Normal'], fontSize=7,
                                   textColor=colors.grey, alignment=TA_CENTER)

        story = []
        story.append(Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', h1))
        story.append(Paragraph('Shamimabad, Bagbari, Sylhet', sub_p))
        story.append(Spacer(1, 2*mm))
        story.append(HRFlowable(width='100%', thickness=2, color=navy))
        story.append(Spacer(1, 2*mm))
        story.append(Paragraph('ADMIT CARD', h2))
        story.append(Paragraph(f'{exam}  |  Session: {session}', sub_p))
        story.append(HRFlowable(width='100%', thickness=1, color=gold))
        story.append(Spacer(1, 5*mm))

        grp = getattr(student, 'group', '') or ''
        grp_label = 'Business Studies' if grp == 'Business' else grp
        info = [
            ['Student Name', student.name or ''],
            ["Father's Name", student.father or 'N/A'],
            ["Mother's Name", student.mother or 'N/A'],
            ['Roll Number',   student.roll or ''],
            ['Registration',  getattr(student, 'reg', '') or 'N/A'],
            ['Class',         student.cls or ''],
            ['Group',         grp_label],
            ['Examination',   f'{exam}  |  Session: {session}'],
        ]
        tbl_data = [[Paragraph(f'<b>{r[0]}</b>', lbl), Paragraph(r[1], val)] for r in info]
        info_tbl = Table(tbl_data, colWidths=[55*mm, 115*mm])
        info_tbl.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor('#f8faff')),
            ('BOX',           (0,0), (-1,-1), 0.5, colors.HexColor('#aaaaaa')),
            ('GRID',          (0,0), (-1,-1), 0.3, colors.HexColor('#cccccc')),
            ('TOPPADDING',    (0,0), (-1,-1), 4),
            ('BOTTOMPADDING', (0,0), (-1,-1), 4),
            ('LEFTPADDING',   (0,0), (-1,-1), 6),
        ]))
        story.append(info_tbl)
        story.append(Spacer(1, 8*mm))

        # Signature section
        sign_data = [['Class Teacher / Invigilator', 'Principal']]
        sign_tbl = Table(sign_data, colWidths=[90*mm, 90*mm])
        sign_tbl.setStyle(TableStyle([
            ('LINEABOVE',   (0,0), (-1,0), 0.5, dark),
            ('ALIGN',       (0,0), (-1,-1), 'CENTER'),
            ('FONTSIZE',    (0,0), (-1,-1), 8),
            ('TOPPADDING',  (0,0), (-1,-1), 2),
        ]))
        story.append(sign_tbl)
        story.append(Spacer(1, 4*mm))
        story.append(HRFlowable(width='100%', thickness=0.5, color=colors.HexColor('#cccccc')))
        story.append(Spacer(1, 2*mm))
        ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')
        story.append(Paragraph(f'Generated: {ts} — Moinuddin Adarsha Mohila College AMS', footer_p))

        doc.build(story)
        buf.seek(0)
        pdf_bytes = buf.read()

        filename = f"AdmitCard_{(student.roll or 'student')}_{(student.name or 'student').replace(' ','_')}.pdf"
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


# ── PDF Download Endpoint: Tabulation / Analytics Sheet ────────────────────
@app.route('/api/pdf/tabulation-sheet', methods=['GET'])
def pdf_tabulation_sheet():
    """
    Server-side ReportLab PDF for the class tabulation/analytics sheet.
    Query params: cls, group, session, exam
    Returns: application/pdf
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, HRFlowable)
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    import io
    from datetime import datetime

    cls     = (request.args.get('cls') or '').strip()
    group   = (request.args.get('group') or '').strip()
    session = (request.args.get('session') or '').strip()
    exam    = (request.args.get('exam') or '').strip()

    if not cls or not group or not exam:
        return jsonify({'ok': False, 'message': 'Missing cls, group or exam parameters'}), 400

    try:
        # Get students
        query = Student.query.filter_by(cls=cls, group=group)
        if session:
            query = query.filter((Student.session == session) | (Student.year == session))
        students = query.all()
        if not students:
            return jsonify({'ok': False, 'message': 'No students found for selected filters'}), 404

        def _roll_key(s):
            try: return (0, int(s.roll))
            except: return (1, s.roll or '')
        students = sorted(students, key=_roll_key)

        # Collect marks summary
        all_ids  = [s.id for s in students]
        all_marks = _get_marks_dict(all_ids)

        rows = []
        for s in students:
            m_all = (all_marks.get(s.id) or {})
            m = m_all.get(exam)
            if not m:
                continue
            total, gpa, passed = _compute_student_result(
                s.id, all_marks, s.group or 'Science',
                getattr(s, 'optional_subjects', '') or '',
                cls=s.cls or 'Class-XI', exam_type=exam, student_obj=s
            )
            rows.append({
                'name': s.name or '',
                'roll': s.roll or '',
                'total': total,
                'gpa': round(gpa, 2),
                'result': 'Pass' if passed else 'Fail',
            })

        rows.sort(key=lambda x: (-x['gpa'], -x['total']))
        for i, r in enumerate(rows):
            r['rank'] = i + 1

        buf = io.BytesIO()
        page_size = landscape(A4)
        doc = SimpleDocTemplate(buf, pagesize=page_size,
                                leftMargin=15*mm, rightMargin=15*mm,
                                topMargin=12*mm, bottomMargin=12*mm)
        styles = getSampleStyleSheet()
        navy   = colors.HexColor('#0d2b45')
        gold   = colors.HexColor('#a97c28')
        green  = colors.HexColor('#166534')
        red    = colors.HexColor('#b91c1c')

        h1 = ParagraphStyle('h1', parent=styles['Normal'], fontSize=14, textColor=navy,
                              fontName='Helvetica-Bold', alignment=TA_CENTER, spaceAfter=2)
        sub_p = ParagraphStyle('sub', parent=styles['Normal'], fontSize=9,
                                textColor=colors.HexColor('#555555'), alignment=TA_CENTER)
        footer_p = ParagraphStyle('ftr', parent=styles['Normal'], fontSize=7,
                                   textColor=colors.grey, alignment=TA_CENTER)
        mk_hdr = ParagraphStyle('mkh', parent=styles['Normal'], fontSize=8,
                                 textColor=colors.white, fontName='Helvetica-Bold', alignment=TA_CENTER)
        mk_cell = ParagraphStyle('mkc', parent=styles['Normal'], fontSize=8.5, alignment=TA_CENTER)
        mk_lft  = ParagraphStyle('mkl', parent=styles['Normal'], fontSize=8.5, alignment=TA_LEFT)

        story = []
        grp_label = 'Business Studies' if group == 'Business' else group
        story.append(Paragraph('MOINUDDIN ADARSHA MOHILA COLLEGE', h1))
        story.append(Paragraph(f'Tabulation Sheet — {cls} | {grp_label} | {exam}  Session: {session}', sub_p))
        story.append(Spacer(1, 2*mm))
        story.append(HRFlowable(width='100%', thickness=2, color=navy))
        story.append(Spacer(1, 3*mm))

        tbl_data = [[
            Paragraph('<b>Rank</b>', mk_hdr),
            Paragraph('<b>Roll No.</b>', mk_hdr),
            Paragraph('<b>Student Name</b>', mk_hdr),
            Paragraph('<b>Total Marks</b>', mk_hdr),
            Paragraph('<b>GPA</b>', mk_hdr),
            Paragraph('<b>Result</b>', mk_hdr),
        ]]
        tbl_style = [
            ('BACKGROUND',    (0,0), (-1,0), colors.HexColor('#0d2b45')),
            ('TEXTCOLOR',     (0,0), (-1,0), colors.white),
            ('GRID',          (0,0), (-1,-1), 0.3, colors.HexColor('#cccccc')),
            ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
            ('TOPPADDING',    (0,0), (-1,-1), 3),
            ('BOTTOMPADDING', (0,0), (-1,-1), 3),
            ('LEFTPADDING',   (0,0), (-1,-1), 4),
        ]
        for i, r in enumerate(rows):
            passed = r['result'] == 'Pass'
            res_para = Paragraph(
                f"<font color='{'#166534' if passed else '#b91c1c'}'><b>{r['result']}</b></font>",
                mk_cell)
            tbl_data.append([
                Paragraph(str(r['rank']), mk_cell),
                Paragraph(str(r['roll']), mk_cell),
                Paragraph(r['name'], mk_lft),
                Paragraph(str(r['total']), mk_cell),
                Paragraph(f"{r['gpa']:.2f}", mk_cell),
                res_para,
            ])
            if i % 2 == 1:
                tbl_style.append(('BACKGROUND', (0,i+1), (-1,i+1), colors.HexColor('#f7f7f7')))

        col_w = page_size[0] - 30*mm
        tbl = Table(tbl_data, colWidths=[20*mm, 25*mm, col_w-100*mm, 30*mm, 25*mm, 25*mm])
        tbl.setStyle(TableStyle(tbl_style))
        story.append(tbl)
        story.append(Spacer(1, 4*mm))

        total_students = len(rows)
        passed_count   = sum(1 for r in rows if r['result'] == 'Pass')
        avg_gpa        = round(sum(r['gpa'] for r in rows)/total_students, 2) if rows else 0

        summary_data = [
            [f'Total Students: {total_students}', f'Passed: {passed_count}',
             f'Failed: {total_students - passed_count}', f'Average GPA: {avg_gpa:.2f}']
        ]
        sum_tbl = Table(summary_data, colWidths=[col_w/4]*4)
        sum_tbl.setStyle(TableStyle([
            ('BACKGROUND',    (0,0), (-1,-1), colors.HexColor('#f0f4f8')),
            ('BOX',           (0,0), (-1,-1), 0.5, colors.HexColor('#cccccc')),
            ('ALIGN',         (0,0), (-1,-1), 'CENTER'),
            ('FONTNAME',      (0,0), (-1,-1), 'Helvetica-Bold'),
            ('FONTSIZE',      (0,0), (-1,-1), 9),
            ('TOPPADDING',    (0,0), (-1,-1), 5),
            ('BOTTOMPADDING', (0,0), (-1,-1), 5),
        ]))
        story.append(sum_tbl)
        story.append(Spacer(1, 4*mm))
        story.append(HRFlowable(width='100%', thickness=0.5, color=colors.HexColor('#cccccc')))
        story.append(Spacer(1, 2*mm))
        ts = datetime.now().strftime('%d %b %Y, %I:%M:%S %p')
        story.append(Paragraph(f'Generated: {ts} — Moinuddin Adarsha Mohila College AMS', footer_p))

        doc.build(story)
        buf.seek(0)
        pdf_bytes = buf.read()

        filename = f"Tabulation_{cls}_{group}_{exam}.pdf".replace(' ', '_')
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


# ── PDF Download Endpoint: Result Summary (public, by sid) ──────────────────
@app.route('/api/pdf/result-summary-public', methods=['GET'])
def pdf_result_summary_public():
    """
    Public (no auth) server-side PDF for result_summery.html QR page.
    Same as /api/pdf/result-summary but accessible without login.
    """
    return pdf_result_summary()


@app.route('/api/pdf/result-cards-batch', methods=['GET'])
def pdf_result_cards_batch():
    """
    Server-side ReportLab PDF for batch result cards (Result-card.html).
    Query params: cls, group, session, exam
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    cls     = (request.args.get('cls') or '').strip()
    group   = (request.args.get('group') or '').strip()
    session = (request.args.get('session') or '').strip()
    exam    = (request.args.get('exam') or '').strip()

    if not cls or not group or not exam:
        return jsonify({'ok': False, 'message': 'Missing cls, group, or exam parameter'}), 400

    try:
        import json as _json
        from pdf_generator import build_batch_results_pdf

        query = Student.query.filter_by(cls=cls, group=group)
        if session:
            norm_s = session.replace('\u2013', '-').strip()
            query = query.filter((Student.session == norm_s) | (Student.year == norm_s))
        students = query.all()

        def _roll_key(s):
            try: return (0, int(s.roll))
            except (ValueError, TypeError): return (1, s.roll or '')
        students = sorted(students, key=_roll_key)

        if not students:
            return jsonify({'ok': False, 'message': 'No students found for selected filters'}), 404

        items = []
        for s in students:
            with app.test_request_context(f'/api/public/result-summary?sid={s.id}&exam={exam}'):
                resp = _public_result_summary_inner()
            data = resp.get_json() if hasattr(resp, 'get_json') else _json.loads(resp.data)
            if data.get('ok') and data.get('exam_type') == exam:
                items.append(data)

        if not items:
            return jsonify({'ok': False, 'message': 'No results recorded for this exam among selected students'}), 404

        pdf_bytes = build_batch_results_pdf(items)
        filename = f"Result_Cards_Batch_{group}_{cls}_{session}_{exam}.pdf".replace(' ', '_')
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


@app.route('/api/pdf/admit-cards-batch', methods=['GET'])
def pdf_admit_cards_batch():
    """
    Server-side ReportLab PDF for batch admit cards (Admit-card.html).
    Query params: cls, group, session, exam
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    cls     = (request.args.get('cls') or '').strip()
    group   = (request.args.get('group') or '').strip()
    session = (request.args.get('session') or '').strip()
    exam    = (request.args.get('exam') or '').strip()

    if not cls or not group:
        return jsonify({'ok': False, 'message': 'Missing cls or group parameter'}), 400

    try:
        from pdf_generator import build_batch_admit_cards_pdf

        query = Student.query.filter_by(cls=cls, group=group)
        if session:
            norm_s = session.replace('\u2013', '-').strip()
            query = query.filter((Student.session == norm_s) | (Student.year == norm_s))
        students = query.all()

        def _roll_key(s):
            try: return (0, int(s.roll))
            except (ValueError, TypeError): return (1, s.roll or '')
        students = sorted(students, key=_roll_key)

        if not students:
            return jsonify({'ok': False, 'message': 'No students found for selected filters'}), 404

        pdf_bytes = build_batch_admit_cards_pdf(students, exam or 'Examination', session or '')
        filename = f"AdmitCards_{cls.replace('-', '')}_{group}_{session or 'all'}.pdf".replace(' ', '_')
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


@app.route('/api/pdf/application-copy', methods=['GET'])
def pdf_application_copy():
    """
    Server-side ReportLab PDF for an Admission Application Copy.
    Query param: app (application_no)
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    app_no = (request.args.get('app') or '').strip()
    if not app_no:
        return jsonify({'ok': False, 'message': 'Missing app parameter'}), 400

    try:
        from pdf_generator import build_application_copy_pdf
        record = AdmissionApplication.query.filter_by(application_no=app_no).first()
        if not record:
            return jsonify({'ok': False, 'message': 'Application not found'}), 404

        pdf_bytes = build_application_copy_pdf(record)
        filename = f"Application_{app_no}.pdf".replace(' ', '_')
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{filename}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


@app.route('/api/pdf/export-printable', methods=['POST'])
def pdf_export_printable():
    """
    Generic ReportLab PDF generator for any page's printable area.
    Accepts JSON: { title, subtitle, orientation, filename, tables, notes, signatures }
    """
    if not HAS_REPORTLAB:
        return jsonify({'ok': False, 'message': 'ReportLab not installed on server'}), 500

    try:
        from pdf_generator import build_generic_printable_pdf
        payload = request.get_json(force=True, silent=True) or {}
        pdf_bytes = build_generic_printable_pdf(payload)
        raw_name = (payload.get('filename') or 'Report.pdf').strip()
        safe_name = ''.join(c for c in raw_name if c.isalnum() or c in ('_', '-', '.')) or 'Report.pdf'
        if not safe_name.lower().endswith('.pdf'):
            safe_name += '.pdf'
        return Response(
            pdf_bytes,
            mimetype='application/pdf',
            headers={
                'Content-Disposition': f'attachment; filename="{safe_name}"',
                'Content-Length': str(len(pdf_bytes)),
            }
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'ok': False, 'message': f'PDF generation failed: {str(e)}'}), 500


# ─────────────────────────────────────────────
# Run
# ─────────────────────────────────────────────
if __name__ == '__main__':
    with app.app_context():
        db.create_all()
        print("=" * 60)
        print("  HSC Academic Management System — Flask Backend")
        print("  Moinuddin Adarsha Mohila College, Sylhet")
        print("  PostgreSQL Database Edition")
        print("=" * 60)
        db_url = _db_url
        # Mask password in log output
        safe_url = db_url.split('@')[-1] if '@' in db_url else db_url
        print(f"  Database: ...@{safe_url}")
        print(f"  Photos dir: {PHOTOS_DIR}")
        print()
        print("  Open in browser: http://localhost:5000")
        print("  API Health:      http://localhost:5000/api/health")
        print("=" * 60)

    debug_mode = os.environ.get('FLASK_DEBUG', 'false').lower() == 'true'
    app.run(debug=debug_mode, host='0.0.0.0', port=5000)
