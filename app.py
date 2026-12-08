from flask import Flask, render_template, request, redirect, url_for, flash, send_file, abort
from pathlib import Path
from datetime import datetime
import sqlite3, csv, io, os, shutil, re, zipfile, tempfile, traceback, time
from werkzeug.utils import secure_filename
from openpyxl import Workbook, load_workbook
from werkzeug.security import generate_password_hash, check_password_hash
from flask import session
from functools import wraps
from contextlib import closing

ROOT = Path(__file__).resolve().parent
# On hosted platforms, set GN_DATA_DIR to a persistent mounted disk path.
# Locally, keep the original folders beside app.py for backward compatibility.
DATA_ROOT = Path(os.environ.get("GN_DATA_DIR", str(ROOT))).expanduser().resolve()
INSTANCE = DATA_ROOT / "instance"
BACKUPS = DATA_ROOT / "backups"
EXPORTS = DATA_ROOT / "exports"
UPLOADS = DATA_ROOT / "uploads"
for folder in (INSTANCE, BACKUPS, EXPORTS, UPLOADS):
    folder.mkdir(parents=True, exist_ok=True)
DB_PATH = INSTANCE / "gn_office.sqlite3"
app = Flask(__name__)

@app.template_filter("age_years")
def age_years(value):
    try:
        born = datetime.strptime(value, "%Y-%m-%d").date()
        today = datetime.now().date()
        if born > today:
            return "—"
        return today.year - born.year - ((today.month, today.day) < (born.month, born.day))
    except (TypeError, ValueError):
        return "—"
app.secret_key = os.environ.get("GN_SECRET_KEY", "CHANGE-THIS-LOCAL-SECRET-BEFORE-OFFICE-USE")
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("FLASK_ENV") == "production",
    MAX_CONTENT_LENGTH=20 * 1024 * 1024,
)
ALLOWED_UPLOAD_EXTENSIONS = {"pdf", "doc", "docx", "jpg", "jpeg", "png", "xlsx", "xls"}

def connect_db():
    # Wait briefly for any other connection to finish, and prefer WAL for
    # smoother concurrent reads. The edit route also writes its audit row on
    # the same connection/transaction to avoid self-locking.
    con = sqlite3.connect(DB_PATH, timeout=30)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    con.execute("PRAGMA busy_timeout = 30000")
    return con

def init_db():
    with connect_db() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS app_settings (
            key TEXT PRIMARY KEY, value TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS families (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            family_no TEXT NOT NULL UNIQUE,
            address TEXT NOT NULL,
            area TEXT DEFAULT '',
            head_person_id INTEGER,
            registered_on TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Active',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS persons (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            family_id INTEGER NOT NULL REFERENCES families(id) ON DELETE RESTRICT,
            full_name TEXT NOT NULL,
            name_english TEXT DEFAULT '',
            dob TEXT DEFAULT '',
            sex TEXT DEFAULT '',
            relationship TEXT DEFAULT '',
            civil_status TEXT DEFAULT '',
            occupation TEXT DEFAULT '',
            education TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            nic TEXT DEFAULT '',
            whatsapp TEXT DEFAULT '',
            residence_type TEXT DEFAULT 'ස්ථිර පදිංචි',
            residence_id INTEGER REFERENCES residences(id),
            status TEXT NOT NULL DEFAULT 'Resident',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE INDEX IF NOT EXISTS idx_persons_name ON persons(full_name);
        CREATE INDEX IF NOT EXISTS idx_persons_family ON persons(family_id);
        CREATE TABLE IF NOT EXISTS documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ref_no TEXT NOT NULL UNIQUE,
            doc_type TEXT NOT NULL,
            subject TEXT NOT NULL,
            person_id INTEGER REFERENCES persons(id) ON DELETE SET NULL,
            family_id INTEGER REFERENCES families(id) ON DELETE SET NULL,
            received_date TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Pending',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS audit_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            action TEXT NOT NULL,
            entity TEXT NOT NULL,
            entity_id INTEGER,
            details TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS residences (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            residence_no TEXT NOT NULL UNIQUE,
            residence_type TEXT NOT NULL,
            address TEXT NOT NULL,
            area TEXT DEFAULT '',
            owner_name TEXT DEFAULT '',
            owner_phone TEXT DEFAULT '',
            room_count INTEGER DEFAULT 0,
            status TEXT NOT NULL DEFAULT 'Active',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS residence_stays (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            residence_id INTEGER NOT NULL REFERENCES residences(id) ON DELETE RESTRICT,
            person_id INTEGER REFERENCES persons(id) ON DELETE SET NULL,
            person_name TEXT NOT NULL,
            phone TEXT DEFAULT '',
            arrival_date TEXT DEFAULT '',
            departure_date TEXT DEFAULT '',
            reason TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Living',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS institutions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            institution_type TEXT NOT NULL,
            name TEXT NOT NULL,
            address TEXT NOT NULL,
            contact_person TEXT DEFAULT '',
            phone TEXT DEFAULT '',
            email TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            status TEXT NOT NULL DEFAULT 'Active',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS tasks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            task_type TEXT DEFAULT 'සාමාන්‍ය රාජකාරිය',
            due_date TEXT DEFAULT '',
            priority TEXT NOT NULL DEFAULT 'මධ්‍යම',
            status TEXT NOT NULL DEFAULT 'කළ යුතුයි',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS welfare_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            person_id INTEGER REFERENCES persons(id) ON DELETE SET NULL,
            family_id INTEGER REFERENCES families(id) ON DELETE SET NULL,
            beneficiary_name TEXT NOT NULL,
            programme TEXT NOT NULL,
            application_date TEXT DEFAULT '',
            decision_status TEXT DEFAULT 'පොරොත්තුවෙන්',
            benefit_status TEXT DEFAULT 'ලබමින් සිටී',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS village_assets (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category TEXT NOT NULL,
            name TEXT NOT NULL,
            location TEXT DEFAULT '',
            reference_no TEXT DEFAULT '',
            extent TEXT DEFAULT '',
            usage TEXT DEFAULT '',
            condition_status TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE TABLE IF NOT EXISTS development_needs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            location TEXT DEFAULT '',
            description TEXT DEFAULT '',
            priority TEXT DEFAULT 'මධ්‍යම',
            estimated_cost TEXT DEFAULT '',
            status TEXT DEFAULT 'යෝජිත',
            proposed_date TEXT DEFAULT '',
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        """)
        # v10 additive module storage: existing v8/v9 tables and IDs remain untouched.
        con.execute("""CREATE TABLE IF NOT EXISTS office_records (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            module TEXT NOT NULL,
            reference_no TEXT DEFAULT '',
            title TEXT NOT NULL,
            person_id INTEGER REFERENCES persons(id) ON DELETE SET NULL,
            family_id INTEGER REFERENCES families(id) ON DELETE SET NULL,
            event_date TEXT DEFAULT '',
            status TEXT DEFAULT '',
            contact_name TEXT DEFAULT '',
            contact_phone TEXT DEFAULT '',
            details TEXT DEFAULT '',
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )""")
        con.execute("CREATE INDEX IF NOT EXISTS idx_office_records_module ON office_records(module,event_date)")
        con.execute("""CREATE TABLE IF NOT EXISTS app_users (
            id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL, display_name TEXT DEFAULT '',
            nic TEXT DEFAULT '', designation TEXT DEFAULT '', office TEXT DEFAULT '',
            phone TEXT DEFAULT '', email TEXT DEFAULT '',
            role TEXT NOT NULL DEFAULT 'Administrator', active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        )""")
        user_cols = {r['name'] for r in con.execute("PRAGMA table_info(app_users)").fetchall()}
        for col in ('nic', 'designation', 'office', 'phone', 'email'):
            if col not in user_cols:
                con.execute(f"ALTER TABLE app_users ADD COLUMN {col} TEXT DEFAULT ''")
        con.execute("""CREATE TABLE IF NOT EXISTS role_permissions (
            role TEXT NOT NULL, permission TEXT NOT NULL, allowed INTEGER NOT NULL DEFAULT 0,
            PRIMARY KEY(role,permission)
        )""")
        # Safe migrations for databases created by earlier versions.
        family_cols = {r['name'] for r in con.execute("PRAGMA table_info(families)").fetchall()}
        if 'status' not in family_cols:
            con.execute("ALTER TABLE families ADD COLUMN status TEXT NOT NULL DEFAULT 'Active'")
        if 'notes' not in family_cols:
            con.execute("ALTER TABLE families ADD COLUMN notes TEXT DEFAULT ''")
        if 'head_person_id' not in family_cols:
            con.execute("ALTER TABLE families ADD COLUMN head_person_id INTEGER")
        person_cols = {r['name'] for r in con.execute("PRAGMA table_info(persons)").fetchall()}
        if 'nic' not in person_cols:
            con.execute("ALTER TABLE persons ADD COLUMN nic TEXT DEFAULT ''")
        if 'whatsapp' not in person_cols:
            con.execute("ALTER TABLE persons ADD COLUMN whatsapp TEXT DEFAULT ''")
        if 'residence_type' not in person_cols:
            con.execute("ALTER TABLE persons ADD COLUMN residence_type TEXT DEFAULT 'ස්ථිර පදිංචි'")
        if 'residence_id' not in person_cols:
            con.execute("ALTER TABLE persons ADD COLUMN residence_id INTEGER REFERENCES residences(id)")
        for col, ddl in [('language', "TEXT DEFAULT ''"), ('religion', "TEXT DEFAULT ''"), ('employment_status', "TEXT DEFAULT ''"), ('employment_type', "TEXT DEFAULT ''"), ('foreign_country', "TEXT DEFAULT ''"), ('income_range', "TEXT DEFAULT ''")]:
            if col not in person_cols:
                con.execute(f"ALTER TABLE persons ADD COLUMN {col} {ddl}")
        # Child and disability information stays on the existing person record.
        sensitive_person_cols = [
            ('child_school_status', "TEXT DEFAULT ''"), ('child_school_name', "TEXT DEFAULT ''"),
            ('child_grade', "TEXT DEFAULT ''"), ('child_special_education', "TEXT DEFAULT ''"),
            ('child_guardian', "TEXT DEFAULT ''"), ('child_welfare_needs', "TEXT DEFAULT ''"),
            ('disability_status', "TEXT NOT NULL DEFAULT 'නැත'"), ('disability_type', "TEXT DEFAULT ''"),
            ('disability_id_card', "TEXT DEFAULT ''"), ('disability_allowance', "TEXT DEFAULT ''"),
            ('disability_support_needs', "TEXT DEFAULT ''"), ('disability_equipment', "TEXT DEFAULT ''"),
            ('disability_caregiver', "TEXT DEFAULT ''")
        ]
        for col, ddl in sensitive_person_cols:
            if col not in person_cols:
                con.execute(f"ALTER TABLE persons ADD COLUMN {col} {ddl}")
        con.execute("CREATE INDEX IF NOT EXISTS idx_persons_nic ON persons(nic)")
        con.execute("CREATE INDEX IF NOT EXISTS idx_persons_phone ON persons(phone)")
        doc_cols = {r['name'] for r in con.execute("PRAGMA table_info(documents)").fetchall()}
        for col, ddl in [('direction', "TEXT NOT NULL DEFAULT 'ලැබුණු ලිපිය'"), ('sender_receiver', "TEXT DEFAULT ''"), ('sent_date', "TEXT DEFAULT ''"), ('due_date', "TEXT DEFAULT ''"), ('file_name', "TEXT DEFAULT ''"), ('stored_name', "TEXT DEFAULT ''")]:
            if col not in doc_cols:
                con.execute(f"ALTER TABLE documents ADD COLUMN {col} {ddl}")
        con.execute("INSERT OR IGNORE INTO app_settings(key,value) VALUES('office_name','ග්‍රාම නිලධාරී කාර්යාලය')")
        con.execute("INSERT OR IGNORE INTO app_settings(key,value) VALUES('division_name','')")
        con.execute("INSERT OR IGNORE INTO app_settings(key,value) VALUES('division_code','')")

def audit(action, entity, entity_id=None, details="", con=None):
    sql = "INSERT INTO audit_log(action,entity,entity_id,details) VALUES(?,?,?,?)"
    values = (action, entity, entity_id, details[:250])
    if con is not None:
        # Reuse the caller's connection so the audit entry commits atomically
        # with the main change rather than opening a second writer.
        con.execute(sql, values)
    else:
        with connect_db() as audit_con:
            audit_con.execute(sql, values)

def sensitive_access_active():
    # Re-authentication expires after 15 minutes, even while the main session remains logged in.
    stamp = session.get("sensitive_access_at", 0)
    return bool(session.get("sensitive_access") and time.time() - stamp < 900)

def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("logged_in") or not session.get("user_id"):
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper

def get_setting(key, default=""):
    with connect_db() as con:
        row = con.execute("SELECT value FROM app_settings WHERE key=?", (key,)).fetchone()
        return row["value"] if row else default

@app.context_processor
def inject_settings():
    return {"office_name": get_setting("office_name", "ග්‍රාම නිලධාරී කාර්යාලය"),
            "division_name": get_setting("division_name", "")}

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        with connect_db() as con:
            user = con.execute("SELECT * FROM app_users WHERE username=? AND active=1", (username,)).fetchone()
            user_count = con.execute("SELECT COUNT(*) FROM app_users").fetchone()[0]
            legacy_row = con.execute("SELECT value FROM app_settings WHERE key='login_password_hash'").fetchone()
        valid = bool(user and check_password_hash(user["password_hash"], password))
        # One-time compatibility path for installations that used the old shared password.
        if not valid and not user_count and username and password:
            stored_hash = legacy_row["value"] if legacy_row else ""
            expected = os.environ.get("GN_LOGIN_PASSWORD", "")
            legacy_valid = check_password_hash(stored_hash, password) if stored_hash else password == (expected or "setup123")
            if legacy_valid:
                with connect_db() as con:
                    con.execute("INSERT INTO app_users(username,password_hash,display_name,role) VALUES(?,?,?,?)",
                                (username, generate_password_hash(password), username, "Administrator"))
                    user = con.execute("SELECT * FROM app_users WHERE username=?", (username,)).fetchone()
                    audit("LEGACY_LOGIN_MIGRATION", "user", user["id"], "Legacy shared login converted to individual Administrator account", con)
                valid = True
        if valid:
            session.clear()
            session["logged_in"] = True
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session["display_name"] = user["display_name"] or user["username"]
            session["role"] = "Administrator"
            with connect_db() as con:
                audit("LOGIN", "user", user["id"], user["username"], con)
            return redirect(url_for("dashboard"))
        flash("පරිශීලක නාමය හෝ මුරපදය වැරදියි / ගිණුම අක්‍රියයි.", "error")
    return render_template("login.html")

@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        display_name = request.form.get("display_name", "").strip()
        nic = re.sub(r"\s+", "", request.form.get("nic", "")).upper()
        designation = request.form.get("designation", "").strip()
        office = request.form.get("office", "").strip()
        phone = request.form.get("phone", "").strip()
        email = request.form.get("email", "").strip()
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        confirm = request.form.get("confirm_password", "")
        if not all((display_name, nic, designation, office, phone, username, password, confirm)):
            flash("අත්‍යවශ්‍ය සියලු විස්තර පුරවන්න.", "error")
        elif len(username) < 4 or not re.fullmatch(r"[A-Za-z0-9_.-]+", username):
            flash("Username අකුරු 4ක්වත් සහ English අකුරු/ඉලක්කම් පමණක් භාවිතා කරන්න.", "error")
        elif len(password) < 10:
            flash("මුරපදය අවම වශයෙන් අක්ෂර 10ක් විය යුතුයි.", "error")
        elif password != confirm:
            flash("මුරපද දෙක සමාන නැත.", "error")
        else:
            try:
                with connect_db() as con:
                    cur = con.execute("INSERT INTO app_users(username,password_hash,display_name,nic,designation,office,phone,email,role) VALUES(?,?,?,?,?,?,?,?,?)",
                                      (username, generate_password_hash(password), display_name, nic, designation, office, phone, email, "Administrator"))
                    user_id = cur.lastrowid
                    audit("USER_REGISTER", "user", user_id, f"New Administrator account: {username}", con)
                flash("ලියාපදිංචිය සාර්ථකයි. දැන් ඔබගේ ගිණුමෙන් Login වන්න.", "success")
                return redirect(url_for("login"))
            except sqlite3.IntegrityError:
                flash("මෙම Username එක දැනටමත් භාවිතා වෙනවා. වෙනත් එකක් තෝරන්න.", "error")
    return render_template("register.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/")
@login_required
def dashboard():
    with connect_db() as con:
        families = con.execute("SELECT COUNT(*) n FROM families WHERE status='Active'").fetchone()["n"]
        inactive_families = con.execute("SELECT COUNT(*) n FROM families WHERE status='Inactive'").fetchone()["n"]
        people = con.execute("SELECT COUNT(*) n FROM persons WHERE status='Resident'").fetchone()["n"]
        docs = con.execute("SELECT COUNT(*) n FROM documents WHERE status='Pending'").fetchone()["n"]
        residences_count = con.execute("SELECT COUNT(*) n FROM residences WHERE status='Active'").fetchone()["n"]
        institutions_count = con.execute("SELECT COUNT(*) n FROM institutions WHERE status='Active'").fetchone()["n"]
        tasks_count = con.execute("SELECT COUNT(*) n FROM tasks WHERE status!='සම්පූර්ණයි'").fetchone()["n"]
        recent = con.execute("""SELECT p.full_name, f.family_no, p.id FROM persons p
                                JOIN families f ON p.family_id=f.id ORDER BY p.id DESC LIMIT 5""").fetchall()
        children_count = con.execute("SELECT COUNT(*) FROM persons WHERE status='Resident' AND dob<>'' AND date(dob)<=date('now') AND date(dob)>date('now','-18 years')").fetchone()[0]
        disability_count = con.execute("SELECT COUNT(*) FROM persons WHERE status='Resident' AND disability_status='ඔව්'").fetchone()[0]
        welfare_count = con.execute("SELECT COUNT(*) FROM welfare_records").fetchone()[0]
        certificates_count = con.execute("SELECT COUNT(*) FROM office_records WHERE module='certificates'").fetchone()[0]
        inspections_count = con.execute("SELECT COUNT(*) FROM office_records WHERE module='inspections'").fetchone()[0]
        disaster_count = con.execute("SELECT COUNT(*) FROM office_records WHERE module='disasters'").fetchone()[0]
    return render_template("dashboard.html", families=families, inactive_families=inactive_families, people=people, docs=docs, residences_count=residences_count, institutions_count=institutions_count, tasks_count=tasks_count, recent=recent, children_count=children_count, disability_count=disability_count, welfare_count=welfare_count, certificates_count=certificates_count, inspections_count=inspections_count, disaster_count=disaster_count)

@app.route("/families")
@login_required
def families():
    q = request.args.get("q", "").strip()
    status_filter = request.args.get("status", "All")
    if status_filter not in ("All", "Active", "Inactive"):
        status_filter = "All"
    with connect_db() as con:
        rows = con.execute("""SELECT f.*, (SELECT COUNT(*) FROM persons p WHERE p.family_id=f.id AND p.status='Resident') AS member_count
                              FROM families f
                              WHERE (?='' OR f.family_no LIKE ? OR f.address LIKE ? OR f.area LIKE ?)
                                AND (?='All' OR f.status=?)
                              ORDER BY CASE WHEN f.status='Active' THEN 0 ELSE 1 END, f.family_no LIMIT 500""",
                           (q, f"%{q}%", f"%{q}%", f"%{q}%", status_filter, status_filter)).fetchall()
        status_counts = {r['status']: r['n'] for r in con.execute("SELECT status, COUNT(*) n FROM families GROUP BY status").fetchall()}
    return render_template("families.html", families=rows, q=q, status_filter=status_filter, status_counts=status_counts)

@app.post("/families/<int:family_id>/toggle-status")
@login_required
def family_toggle_status(family_id):
    with connect_db() as con:
        family = con.execute("SELECT id, family_no, status FROM families WHERE id=?", (family_id,)).fetchone()
        if not family:
            abort(404)
        new_status = "Inactive" if family["status"] == "Active" else "Active"
        con.execute("UPDATE families SET status=?, updated_at=CURRENT_TIMESTAMP WHERE id=?", (new_status, family_id))
    audit("UPDATE", "family_status", family_id, f"{family['family_no']}: {family['status']} -> {new_status}")
    flash("පවුල සක්‍රීය කළා." if new_status == "Active" else "පවුල අක්‍රීය කළා. දත්ත මකා නැත.", "success")
    return redirect(request.referrer or url_for("families"))

@app.route("/families/new", methods=["GET", "POST"])
@login_required
def family_new():
    if request.method == "POST":
        family_no = request.form.get("family_no", "").strip()
        address = request.form.get("address", "").strip()
        if not family_no or not address:
            flash("පවුල් අංකය සහ ලිපිනය අනිවාර්යයි.", "error")
            return render_template("family_form.html", family=None)
        try:
            with connect_db() as con:
                cur = con.execute("""INSERT INTO families(family_no,address,area,registered_on,status,notes)
                    VALUES(?,?,?,?,?,?)""", (family_no, address, request.form.get("area","").strip(),
                    request.form.get("registered_on") or datetime.now().date().isoformat(),
                    request.form.get("status","Active"), request.form.get("notes","").strip()))
                fid = cur.lastrowid
            audit("CREATE", "family", fid, family_no)
            flash("පවුල සාර්ථකව ලියාපදිංචි කළා.", "success")
            return redirect(url_for("family_detail", family_id=fid))
        except sqlite3.IntegrityError:
            flash("මෙම පවුල් අංකය දැනටමත් භාවිතා වේ.", "error")
    return render_template("family_form.html", family=None)

@app.route("/families/<int:family_id>")
@login_required
def family_detail(family_id):
    with connect_db() as con:
        family = con.execute("SELECT * FROM families WHERE id=?", (family_id,)).fetchone()
        if not family: abort(404)
        persons = con.execute("SELECT * FROM persons WHERE family_id=? ORDER BY id", (family_id,)).fetchall()
    return render_template("family_detail.html", family=family, persons=persons)

@app.route("/families/<int:family_id>/edit", methods=["GET", "POST"])
@login_required
def family_edit(family_id):
    with connect_db() as con:
        family = con.execute("SELECT * FROM families WHERE id=?", (family_id,)).fetchone()
    if not family: abort(404)
    if request.method == "POST":
        family_no = request.form.get("family_no","").strip()
        address = request.form.get("address","").strip()
        if not family_no or not address:
            flash("පවුල් අංකය සහ ලිපිනය අනිවාර්යයි.", "error")
        else:
            try:
                with connect_db() as con:
                    con.execute("""UPDATE families SET family_no=?,address=?,area=?,registered_on=?,status=?,notes=?,updated_at=CURRENT_TIMESTAMP WHERE id=?""",
                    (family_no,address,request.form.get("area","").strip(),request.form.get("registered_on") or family["registered_on"],
                     request.form.get("status","Active"),request.form.get("notes","").strip(),family_id))
                audit("UPDATE","family",family_id,family_no)
                flash("පවුල් විස්තර යාවත්කාලීන කළා.", "success")
                return redirect(url_for("family_detail", family_id=family_id))
            except sqlite3.IntegrityError:
                flash("මෙම පවුල් අංකය වෙනත් පවුලකට භාවිතා වේ.", "error")
    return render_template("family_form.html", family=family)

@app.route("/sensitive-access", methods=["GET", "POST"])
@login_required
def sensitive_access():
    if request.method == "POST":
        password = request.form.get("password", "")
        with connect_db() as con:
            user = con.execute("SELECT password_hash FROM app_users WHERE id=? AND active=1", (session.get("user_id"),)).fetchone()
        valid = bool(user and check_password_hash(user["password_hash"], password))
        if valid:
            session["sensitive_access"] = True
            session["sensitive_access_at"] = time.time()
            audit("UNLOCK", "sensitive_records", None, "අමතර මුරපද තහවුරු කිරීම")
            flash("රහස්‍ය තොරතුරු බැලීම සඳහා අමතර අවසරය ලබා දුන්නා.", "success")
            next_url = request.form.get("next", "")
            if not next_url.startswith("/") or next_url.startswith("//"):
                next_url = url_for("reports")
            return redirect(next_url)
        flash("මුරපදය වැරදියි.", "error")
    return render_template("sensitive_access.html", next=request.args.get("next", url_for("reports")))

@app.route("/sensitive-access/lock")
@login_required
def sensitive_lock():
    session.pop("sensitive_access", None)
    session.pop("sensitive_access_at", None)
    flash("රහස්‍ය තොරතුරු ප්‍රවේශය වසා දැමුවා.", "success")
    return redirect(url_for("reports"))

@app.route("/families/<int:family_id>/persons/new", methods=["GET","POST"])
@login_required
def person_new(family_id):
    with connect_db() as con:
        family = con.execute("SELECT * FROM families WHERE id=?", (family_id,)).fetchone()
    if not family: abort(404)
    if request.method == "POST":
        name = request.form.get("full_name", "").strip()
        nic = re.sub(r"\s+", "", request.form.get("nic", "")).upper()
        if not name:
            flash("සම්පූර්ණ නම අනිවාර්යයි.", "error")
        else:
            try:
                with connect_db() as con:
                    if nic and con.execute("SELECT 1 FROM persons WHERE UPPER(nic)=?", (nic,)).fetchone():
                        flash("මෙම NIC අංකය දැනටමත් ලියාපදිංචි කර ඇත. පවතින වාර්තාව පරීක්ෂා කරන්න.", "error")
                        return render_template("person_form.html", family=family, person=None, sensitive_access=sensitive_access_active())
                    cur = con.execute("""INSERT INTO persons(family_id,full_name,name_english,dob,sex,relationship,civil_status,occupation,education,phone,nic,whatsapp,status,residence_type,language,religion,employment_status,employment_type,foreign_country,income_range,
                        child_school_status,child_school_name,child_grade,child_special_education,child_guardian,child_welfare_needs,disability_status,disability_type,disability_id_card,disability_allowance,disability_support_needs,disability_equipment,disability_caregiver)
                        VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                        (family_id,name,request.form.get("name_english", "").strip(),request.form.get("dob", ""),
                         request.form.get("sex", ""),request.form.get("relationship", "").strip(),request.form.get("civil_status", ""),
                         request.form.get("occupation", "").strip(),request.form.get("education", "").strip(),
                         request.form.get("phone", "").strip(),nic,request.form.get("whatsapp", "").strip(),
                         request.form.get("status", "Resident"),request.form.get("residence_type", "ස්ථිර පදිංචි"),request.form.get("language", ""),request.form.get("religion", ""),request.form.get("employment_status", ""),request.form.get("employment_type", ""),request.form.get("foreign_country", ""),request.form.get("income_range", ""),
                         request.form.get("child_school_status", "") if sensitive_access_active() else "", request.form.get("child_school_name", "") if sensitive_access_active() else "", request.form.get("child_grade", "") if sensitive_access_active() else "", request.form.get("child_special_education", "") if sensitive_access_active() else "", request.form.get("child_guardian", "") if sensitive_access_active() else "", request.form.get("child_welfare_needs", "") if sensitive_access_active() else "", request.form.get("disability_status", "නැත") if sensitive_access_active() else "නැත", request.form.get("disability_type", "") if sensitive_access_active() else "", request.form.get("disability_id_card", "") if sensitive_access_active() else "", request.form.get("disability_allowance", "") if sensitive_access_active() else "", request.form.get("disability_support_needs", "") if sensitive_access_active() else "", request.form.get("disability_equipment", "") if sensitive_access_active() else "", request.form.get("disability_caregiver", "") if sensitive_access_active() else ""))
                    pid=cur.lastrowid
                    if request.form.get("is_head") == "yes":
                        con.execute("UPDATE families SET head_person_id=?, updated_at=CURRENT_TIMESTAMP WHERE id=?", (pid, family_id))
                audit("CREATE", "person", pid, f"family_id={family_id}")
                flash("පුද්ගලයා ලියාපදිංචි කළා.", "success")
                return redirect(url_for("family_detail", family_id=family_id))
            except sqlite3.IntegrityError:
                flash("දත්ත සුරැකීමේදී ගැටලුවක් ඇතිවුණා. NIC අංකය හෝ අනෙකුත් දත්ත පරීක්ෂා කරන්න.", "error")
    return render_template("person_form.html", family=family, person=None, sensitive_access=sensitive_access_active())

@app.route("/persons/<int:person_id>/edit", methods=["GET", "POST"])
@login_required
def person_edit(person_id):
    with connect_db() as con:
        person = con.execute("SELECT * FROM persons WHERE id=?", (person_id,)).fetchone()
    if not person: abort(404)
    with connect_db() as con:
        family = con.execute("SELECT * FROM families WHERE id=?", (person["family_id"],)).fetchone()
    if request.method == "POST":
        name = request.form.get("full_name", "").strip()
        nic = re.sub(r"\s+", "", request.form.get("nic", "")).upper()
        if not name:
            flash("සම්පූර්ණ නම අනිවාර්යයි.", "error")
        else:
            with connect_db() as con:
                duplicate = con.execute("SELECT id FROM persons WHERE UPPER(nic)=? AND nic<>'' AND id<>?", (nic, person_id)).fetchone() if nic else None
                if duplicate:
                    flash("මෙම NIC අංකය වෙනත් පුද්ගලයෙකුට දැනටමත් භාවිතා වේ.", "error")
                else:
                    con.execute("""UPDATE persons SET full_name=?,name_english=?,dob=?,sex=?,relationship=?,civil_status=?,occupation=?,education=?,phone=?,nic=?,whatsapp=?,status=?,residence_type=?,language=?,religion=?,employment_status=?,employment_type=?,foreign_country=?,income_range=?,
                        child_school_status=CASE WHEN ? THEN ? ELSE child_school_status END, child_school_name=CASE WHEN ? THEN ? ELSE child_school_name END, child_grade=CASE WHEN ? THEN ? ELSE child_grade END, child_special_education=CASE WHEN ? THEN ? ELSE child_special_education END, child_guardian=CASE WHEN ? THEN ? ELSE child_guardian END, child_welfare_needs=CASE WHEN ? THEN ? ELSE child_welfare_needs END,
                        disability_status=CASE WHEN ? THEN ? ELSE disability_status END, disability_type=CASE WHEN ? THEN ? ELSE disability_type END, disability_id_card=CASE WHEN ? THEN ? ELSE disability_id_card END, disability_allowance=CASE WHEN ? THEN ? ELSE disability_allowance END, disability_support_needs=CASE WHEN ? THEN ? ELSE disability_support_needs END, disability_equipment=CASE WHEN ? THEN ? ELSE disability_equipment END, disability_caregiver=CASE WHEN ? THEN ? ELSE disability_caregiver END,
                        updated_at=CURRENT_TIMESTAMP WHERE id=?""",
                        (name,request.form.get("name_english", "").strip(),request.form.get("dob", ""),request.form.get("sex", ""),
                         request.form.get("relationship", "").strip(),request.form.get("civil_status", ""),request.form.get("occupation", "").strip(),
                         request.form.get("education", "").strip(),request.form.get("phone", "").strip(),nic,request.form.get("whatsapp", "").strip(),
                         request.form.get("status", "Resident"),request.form.get("residence_type", "ස්ථිර පදිංචි"),request.form.get("language", ""),request.form.get("religion", ""),request.form.get("employment_status", ""),request.form.get("employment_type", ""),request.form.get("foreign_country", ""),request.form.get("income_range", ""),
                         *sum(([int(sensitive_access_active()), request.form.get(k, "නැත" if k=="disability_status" else "")] for k in ["child_school_status","child_school_name","child_grade","child_special_education","child_guardian","child_welfare_needs","disability_status","disability_type","disability_id_card","disability_allowance","disability_support_needs","disability_equipment","disability_caregiver"]), []), person_id))
                    if request.form.get("is_head") == "yes":
                        con.execute("UPDATE families SET head_person_id=?,updated_at=CURRENT_TIMESTAMP WHERE id=?", (person_id, person["family_id"]))
                    elif family["head_person_id"] == person_id:
                        con.execute("UPDATE families SET head_person_id=NULL,updated_at=CURRENT_TIMESTAMP WHERE id=?", (person["family_id"],))
                    audit("UPDATE", "person", person_id, f"family_id={person['family_id']}", con=con)
                    flash("පුද්ගල විස්තර යාවත්කාලීන කළා.", "success")
                    return redirect(url_for("family_detail", family_id=person["family_id"]))
        with connect_db() as con:
            person = con.execute("SELECT * FROM persons WHERE id=?", (person_id,)).fetchone()
    return render_template("person_form.html", family=family, person=person, sensitive_access=sensitive_access_active())

@app.route("/persons")
@login_required
def persons():
    q = request.args.get("q","").strip()
    with connect_db() as con:
        rows = con.execute("""SELECT p.*, f.family_no FROM persons p JOIN families f ON p.family_id=f.id
            WHERE (?='' OR p.full_name LIKE ? OR p.name_english LIKE ? OR f.family_no LIKE ? OR f.address LIKE ? OR p.nic LIKE ? OR p.phone LIKE ? OR p.whatsapp LIKE ?)
            ORDER BY p.full_name LIMIT 500""",(q,f"%{q}%",f"%{q}%",f"%{q}%",f"%{q}%",f"%{q}%",f"%{q}%",f"%{q}%")).fetchall()
    return render_template("persons.html", persons=rows, q=q, sensitive_access=sensitive_access_active())

@app.route("/documents", methods=["GET", "POST"])
@login_required
def documents():
    if request.method == "POST":
        ref_no = request.form.get("ref_no", "").strip()
        direction = request.form.get("direction", "ලැබුණු ලිපිය").strip()
        subject = request.form.get("subject", "").strip()
        if not ref_no or not subject:
            flash("ලිපි අංකය සහ විෂය අනිවාර්යයි.", "error")
        else:
            file = request.files.get("attachment")
            original_name = ""
            stored_name = ""
            if file and file.filename:
                original_name = secure_filename(file.filename)
                ext = original_name.rsplit(".", 1)[-1].lower() if "." in original_name else ""
                if ext not in ALLOWED_UPLOAD_EXTENSIONS:
                    flash("අවසර ඇති ගොනු වර්ග: PDF, DOC/DOCX, JPG/PNG, XLS/XLSX.", "error")
                    return redirect(url_for("documents"))
                stamp = datetime.now().strftime("%Y%m%d%H%M%S%f")
                stored_name = f"{stamp}_{original_name}"
                file.save(UPLOADS / stored_name)
            try:
                with connect_db() as con:
                    con.execute("""INSERT INTO documents(ref_no,doc_type,subject,received_date,status,notes,direction,sender_receiver,sent_date,due_date,file_name,stored_name)
                        VALUES(?,?,?,?,?,?,?,?,?,?,?,?)""", (
                        ref_no, direction, subject,
                        request.form.get("received_date", "") if direction == "ලැබුණු ලිපිය" else request.form.get("sent_date", ""),
                        request.form.get("status", "Pending"), request.form.get("notes", "").strip(), direction,
                        request.form.get("sender_receiver", "").strip(), request.form.get("sent_date", ""),
                        request.form.get("due_date", ""), original_name, stored_name))
                audit("CREATE", "document", None, ref_no)
                flash("ලිපිය සුරැකුවා.", "success")
                return redirect(url_for("documents"))
            except sqlite3.IntegrityError:
                if stored_name:
                    (UPLOADS / stored_name).unlink(missing_ok=True)
                flash("මෙම ලිපි අංකය දැනටමත් භාවිතා වේ.", "error")
    q = request.args.get("q", "").strip()
    direction_filter = request.args.get("direction", "")
    with connect_db() as con:
        rows = con.execute("""SELECT * FROM documents WHERE (?='' OR ref_no LIKE ? OR subject LIKE ? OR sender_receiver LIKE ?) AND (?='' OR direction=?) ORDER BY id DESC LIMIT 500""",
            (q, f"%{q}%", f"%{q}%", f"%{q}%", direction_filter, direction_filter)).fetchall()
    return render_template("documents.html", documents=rows, q=q, direction_filter=direction_filter)

@app.route("/documents/file/<int:document_id>")
@login_required
def document_file(document_id):
    with connect_db() as con:
        row = con.execute("SELECT stored_name,file_name FROM documents WHERE id=?", (document_id,)).fetchone()
    if not row or not row["stored_name"]:
        abort(404)
    path = UPLOADS / row["stored_name"]
    if not path.is_file() or path.resolve().parent != UPLOADS.resolve():
        abort(404)
    return send_file(path, as_attachment=False, download_name=row["file_name"] or path.name)

@app.route("/residences", methods=["GET", "POST"])
@login_required
def residences():
    types = ["ස්ථිර පවුල් නිවස", "කුලී නිවස", "බෝඩිං නිවස", "කාමර කුලියට", "නේවාසිකාගාරය", "ආයතනික නවාතැන්", "තාවකාලික නවාතැන්", "නෑදෑ නිවසක රැඳී සිටීම", "ආගමික/වෙනත් නේවාසික ස්ථානය", "වෙනත්"]
    if request.method == "POST":
        residence_no = request.form.get("residence_no", "").strip()
        residence_type = request.form.get("residence_type", "").strip()
        address = request.form.get("address", "").strip()
        if not residence_no or not residence_type or not address:
            flash("නවාතැන් අංකය, වර්ගය සහ ලිපිනය අනිවාර්යයි.", "error")
        else:
            try:
                with connect_db() as con:
                    con.execute("INSERT INTO residences(residence_no,residence_type,address,area,owner_name,owner_phone,room_count,status,notes) VALUES(?,?,?,?,?,?,?,?,?)",
                        (residence_no, residence_type, address, request.form.get("area", "").strip(), request.form.get("owner_name", "").strip(), request.form.get("owner_phone", "").strip(), int(request.form.get("room_count") or 0), request.form.get("status", "Active"), request.form.get("notes", "").strip()))
                audit("CREATE", "residence", None, residence_no)
                flash("නවාතැන් වාර්තාව සුරැකුවා.", "success")
                return redirect(url_for("residences"))
            except (sqlite3.IntegrityError, ValueError):
                flash("නවාතැන් අංකය දැනටමත් භාවිතා වේ හෝ කාමර ගණන වැරදියි.", "error")
    q = request.args.get("q", "").strip()
    with connect_db() as con:
        rows = con.execute("""SELECT r.*, (SELECT COUNT(*) FROM residence_stays s WHERE s.residence_id=r.id AND s.status='Living') occupants FROM residences r WHERE (?='' OR r.residence_no LIKE ? OR r.address LIKE ? OR r.owner_name LIKE ? OR r.residence_type LIKE ?) ORDER BY r.id DESC LIMIT 500""", (q, f"%{q}%", f"%{q}%", f"%{q}%", f"%{q}%")).fetchall()
    return render_template("residences.html", residences=rows, types=types, q=q)

@app.route("/residences/<int:residence_id>/stays", methods=["GET", "POST"])
@login_required
def residence_stays(residence_id):
    with connect_db() as con:
        residence = con.execute("SELECT * FROM residences WHERE id=?", (residence_id,)).fetchone()
    if not residence: abort(404)
    with connect_db() as con:
        known_persons = con.execute("SELECT id,full_name,phone,family_id FROM persons WHERE status='Resident' ORDER BY full_name LIMIT 2000").fetchall()
    if request.method == "POST":
        person_id = request.form.get("person_id", "").strip()
        name = request.form.get("person_name", "").strip()
        phone = request.form.get("phone", "").strip()
        if person_id:
            with connect_db() as con:
                known = con.execute("SELECT full_name,phone FROM persons WHERE id=?", (person_id,)).fetchone()
            if known:
                name = known["full_name"]
                phone = phone or known["phone"]
            else:
                person_id = ""
        if not name:
            flash("පවතින පුද්ගලයෙකු තෝරන්න හෝ පදිංචිකරුගේ නම ඇතුළත් කරන්න.", "error")
        else:
            with connect_db() as con:
                con.execute("INSERT INTO residence_stays(residence_id,person_id,person_name,phone,arrival_date,departure_date,reason,status,notes) VALUES(?,?,?,?,?,?,?,?,?)",
                    (residence_id, int(person_id) if person_id else None, name, phone, request.form.get("arrival_date", ""), request.form.get("departure_date", ""), request.form.get("reason", "").strip(), request.form.get("status", "Living"), request.form.get("notes", "").strip()))
            audit("CREATE", "residence_stay", residence_id, name)
            flash("පදිංචිකරුගේ වාර්තාව සුරැකුවා.", "success")
            return redirect(url_for("residence_stays", residence_id=residence_id))
    with connect_db() as con:
        stays = con.execute("SELECT * FROM residence_stays WHERE residence_id=? ORDER BY id DESC", (residence_id,)).fetchall()
    return render_template("residence_stays.html", residence=residence, stays=stays, known_persons=known_persons)

@app.route("/institutions", methods=["GET", "POST"])
@login_required
def institutions():
    types = ["පාසල", "පෙර පාසල", "දහම් පාසල", "වෘත්තීය/අධ්‍යාපන ආයතනය", "බෞද්ධ විහාරස්ථානය", "හින්දු කෝවිල", "ක්‍රිස්තියානි/කතෝලික පල්ලිය", "මුස්ලිම් පල්ලිය", "රාජ්‍ය ආයතනය", "සෞඛ්‍ය ආයතනය", "පුද්ගලික ආයතනය", "පුද්ගලික ව්‍යාපාරය/කඩය", "බැංකු/මූල්‍ය ආයතනය", "රාජ්‍ය නොවන සංවිධානය", "සමාජ/යෞවන සංවිධානය", "ප්‍රජා ශාලාව/පුස්තකාලය", "ක්‍රීඩාංගණය", "පොලිස්/හදිසි සේවා", "පොදු පහසුකම", "වෙනත්"]
    if request.method == "POST":
        name = request.form.get("name", "").strip(); address = request.form.get("address", "").strip(); kind = request.form.get("institution_type", "").strip()
        if not name or not address or not kind:
            flash("නම, වර්ගය සහ ලිපිනය අනිවාර්යයි.", "error")
        else:
            with connect_db() as con:
                con.execute("INSERT INTO institutions(institution_type,name,address,contact_person,phone,email,notes,status) VALUES(?,?,?,?,?,?,?,?)", (kind,name,address,request.form.get("contact_person", "").strip(),request.form.get("phone", "").strip(),request.form.get("email", "").strip(),request.form.get("notes", "").strip(),request.form.get("status", "Active")))
            audit("CREATE", "institution", None, name)
            flash("ප්‍රදේශීය ස්ථානය/ආයතනය සුරැකුවා.", "success")
            return redirect(url_for("institutions"))
    q = request.args.get("q", "").strip()
    with connect_db() as con:
        rows = con.execute("SELECT * FROM institutions WHERE (?='' OR name LIKE ? OR address LIKE ? OR institution_type LIKE ?) ORDER BY institution_type,name LIMIT 500", (q,f"%{q}%",f"%{q}%",f"%{q}%")).fetchall()
    return render_template("institutions.html", institutions=rows, types=types, q=q)

@app.route("/tasks", methods=["GET", "POST"])
@login_required
def tasks():
    if request.method == "POST":
        title = request.form.get("title", "").strip()
        if not title:
            flash("කාර්යයේ නම අනිවාර්යයි.", "error")
        else:
            with connect_db() as con:
                con.execute("INSERT INTO tasks(title,task_type,due_date,priority,status,notes) VALUES(?,?,?,?,?,?)", (title,request.form.get("task_type", "සාමාන්‍ය රාජකාරිය"),request.form.get("due_date", ""),request.form.get("priority", "මධ්‍යම"),request.form.get("status", "කළ යුතුයි"),request.form.get("notes", "").strip()))
            audit("CREATE", "task", None, title)
            flash("රාජකාරිය සුරැකුවා.", "success")
            return redirect(url_for("tasks"))
    with connect_db() as con:
        rows = con.execute("SELECT * FROM tasks ORDER BY CASE WHEN status='සම්පූර්ණයි' THEN 1 ELSE 0 END, CASE WHEN due_date='' THEN 1 ELSE 0 END, due_date LIMIT 500").fetchall()
    return render_template("tasks.html", tasks=rows)

@app.route("/tasks/<int:task_id>/complete", methods=["POST"])
@login_required
def task_complete(task_id):
    with connect_db() as con:
        con.execute("UPDATE tasks SET status='සම්පූර්ණයි' WHERE id=?", (task_id,))
    audit("UPDATE", "task", task_id, "completed")
    flash("කාර්යය සම්පූර්ණ ලෙස සලකුණු කළා.", "success")
    return redirect(url_for("tasks"))


# Delete actions are POST-only, require browser confirmation, and preserve linked records.
@app.post("/families/<int:family_id>/delete")
@login_required
def family_delete(family_id):
    with connect_db() as con:
        family = con.execute("SELECT family_no FROM families WHERE id=?", (family_id,)).fetchone()
        if not family: abort(404)
        members = con.execute("SELECT COUNT(*) FROM persons WHERE family_id=?", (family_id,)).fetchone()[0]
        linked_docs = con.execute("SELECT COUNT(*) FROM documents WHERE family_id=?", (family_id,)).fetchone()[0]
        if members or linked_docs:
            flash(f"මෙම පවුල මකා දැමිය නොහැක. සාමාජිකයන් {members}ක් / සම්බන්ධ ලිපි {linked_docs}ක් ඇත. අවශ්‍ය නම් පවුල අක්‍රීය කරන්න.", "error")
            return redirect(url_for("family_detail", family_id=family_id))
        con.execute("DELETE FROM families WHERE id=?", (family_id,))
    audit("DELETE", "family", family_id, family["family_no"])
    flash("පවුල් වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("families"))

@app.post("/persons/<int:person_id>/delete")
@login_required
def person_delete(person_id):
    with connect_db() as con:
        person = con.execute("SELECT id, family_id, full_name FROM persons WHERE id=?", (person_id,)).fetchone()
        if not person: abort(404)
        con.execute("UPDATE families SET head_person_id=NULL, updated_at=CURRENT_TIMESTAMP WHERE head_person_id=?", (person_id,))
        con.execute("DELETE FROM persons WHERE id=?", (person_id,))
    audit("DELETE", "person", person_id, person["full_name"])
    flash("පුද්ගල වාර්තාව මකා දැමුවා. සම්බන්ධ ලිපි/පදිංචි ඉතිහාසයේ සම්බන්ධතාවය හිස් විය හැකියි.", "success")
    return redirect(url_for("family_detail", family_id=person["family_id"]))

@app.post("/documents/<int:document_id>/delete")
@login_required
def document_delete(document_id):
    with connect_db() as con:
        row = con.execute("SELECT ref_no, stored_name FROM documents WHERE id=?", (document_id,)).fetchone()
        if not row: abort(404)
        con.execute("DELETE FROM documents WHERE id=?", (document_id,))
    if row["stored_name"]:
        path = (UPLOADS / row["stored_name"]).resolve()
        if path.parent == UPLOADS.resolve():
            try: path.unlink(missing_ok=True)
            except OSError: pass
    audit("DELETE", "document", document_id, row["ref_no"])
    flash("ලිපි වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("documents"))

@app.post("/residences/<int:residence_id>/delete")
@login_required
def residence_delete(residence_id):
    with connect_db() as con:
        row = con.execute("SELECT residence_no FROM residences WHERE id=?", (residence_id,)).fetchone()
        if not row: abort(404)
        stays = con.execute("SELECT COUNT(*) FROM residence_stays WHERE residence_id=?", (residence_id,)).fetchone()[0]
        linked = con.execute("SELECT COUNT(*) FROM persons WHERE residence_id=?", (residence_id,)).fetchone()[0]
        if stays or linked:
            flash(f"මෙම නවාතැන මකා දැමිය නොහැක. පදිංචි ඉතිහාස වාර්තා {stays}ක් / සම්බන්ධ පුද්ගලයන් {linked}ක් ඇත. තත්ත්වය Inactive කරන්න.", "error")
            return redirect(url_for("residences"))
        con.execute("DELETE FROM residences WHERE id=?", (residence_id,))
    audit("DELETE", "residence", residence_id, row["residence_no"])
    flash("නවාතැන් වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("residences"))

@app.post("/residence-stays/<int:stay_id>/delete")
@login_required
def residence_stay_delete(stay_id):
    with connect_db() as con:
        row = con.execute("SELECT residence_id, person_name FROM residence_stays WHERE id=?", (stay_id,)).fetchone()
        if not row: abort(404)
        con.execute("DELETE FROM residence_stays WHERE id=?", (stay_id,))
    audit("DELETE", "residence_stay", stay_id, row["person_name"])
    flash("පදිංචි ඉතිහාස වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("residence_stays", residence_id=row["residence_id"]))

@app.post("/institutions/<int:institution_id>/delete")
@login_required
def institution_delete(institution_id):
    with connect_db() as con:
        row = con.execute("SELECT name FROM institutions WHERE id=?", (institution_id,)).fetchone()
        if not row: abort(404)
        con.execute("DELETE FROM institutions WHERE id=?", (institution_id,))
    audit("DELETE", "institution", institution_id, row["name"])
    flash("ආයතන වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("institutions"))

@app.post("/tasks/<int:task_id>/delete")
@login_required
def task_delete(task_id):
    with connect_db() as con:
        row = con.execute("SELECT title FROM tasks WHERE id=?", (task_id,)).fetchone()
        if not row: abort(404)
        con.execute("DELETE FROM tasks WHERE id=?", (task_id,))
    audit("DELETE", "task", task_id, row["title"])
    flash("රාජකාරි වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("tasks"))

@app.route("/village-data", methods=["GET", "POST"])
@login_required
def village_data():
    tab = request.args.get("tab", "welfare")
    if request.method == "POST":
        action = request.form.get("action")
        try:
            with connect_db() as con:
                if action == "welfare":
                    pid = request.form.get("person_id") or None
                    person = con.execute("SELECT id, family_id, full_name FROM persons WHERE id=?", (pid,)).fetchone() if pid else None
                    con.execute("INSERT INTO welfare_records(person_id,family_id,beneficiary_name,programme,application_date,decision_status,benefit_status,notes) VALUES(?,?,?,?,?,?,?,?)",
                        (pid, person['family_id'] if person else None, (person['full_name'] if person else request.form.get('beneficiary_name','').strip()), request.form.get('programme','').strip(), request.form.get('application_date',''), request.form.get('decision_status','පොරොත්තුවෙන්'), request.form.get('benefit_status','ලබමින් සිටී'), request.form.get('notes','').strip()))
                    audit("CREATE", "welfare", details=request.form.get("programme", ""), con=con)
                    flash("සුබසාධන වාර්තාව සුරැකුවා.", "success")
                    tab = "welfare"
                elif action == "asset":
                    con.execute("INSERT INTO village_assets(category,name,location,reference_no,extent,usage,condition_status,notes) VALUES(?,?,?,?,?,?,?,?)",
                        (request.form.get('category',''),request.form.get('name','').strip(),request.form.get('location','').strip(),request.form.get('reference_no','').strip(),request.form.get('extent','').strip(),request.form.get('usage','').strip(),request.form.get('condition_status','').strip(),request.form.get('notes','').strip()))
                    audit("CREATE", "village_asset", details=request.form.get("name", ""), con=con)
                    flash("ඉඩම් / පහසුකම් වාර්තාව සුරැකුවා.", "success")
                    tab = "assets"
                elif action == "development":
                    con.execute("INSERT INTO development_needs(title,location,description,priority,estimated_cost,status,proposed_date,notes) VALUES(?,?,?,?,?,?,?,?)",
                        (request.form.get('title','').strip(),request.form.get('location','').strip(),request.form.get('description','').strip(),request.form.get('priority','මධ්‍යම'),request.form.get('estimated_cost','').strip(),request.form.get('status','යෝජිත'),request.form.get('proposed_date',''),request.form.get('notes','').strip()))
                    audit("CREATE", "development_need", details=request.form.get("title", ""), con=con)
                    flash("සංවර්ධන අවශ්‍යතාව සුරැකුවා.", "success")
                    tab = "development"
        except Exception as exc:
            app.logger.exception("Village data save failed")
            flash("දත්ත සුරැකීමට නොහැකි වුණා. ඇතුළත් කළ තොරතුරු පරීක්ෂා කරන්න.", "error")
        return redirect(url_for("village_data", tab=tab))
    with connect_db() as con:
        people = con.execute("SELECT id,full_name,family_id FROM persons WHERE status='Resident' ORDER BY full_name").fetchall()
        welfare = con.execute("SELECT * FROM welfare_records ORDER BY id DESC").fetchall()
        assets = con.execute("SELECT * FROM village_assets ORDER BY id DESC").fetchall()
        needs = con.execute("SELECT * FROM development_needs ORDER BY id DESC").fetchall()
    return render_template("village_data.html", tab=tab, people=people, welfare=welfare, assets=assets, needs=needs)

@app.route("/village-data/delete/<kind>/<int:item_id>", methods=["POST"])
@login_required
def village_data_delete(kind, item_id):
    tables = {"welfare": "welfare_records", "asset": "village_assets", "development": "development_needs"}
    if kind not in tables: abort(404)
    with connect_db() as con:
        row = con.execute(f"SELECT id FROM {tables[kind]} WHERE id=?", (item_id,)).fetchone()
        if not row: abort(404)
        con.execute(f"DELETE FROM {tables[kind]} WHERE id=?", (item_id,))
        audit("DELETE", kind, item_id, con=con)
    flash("වාර්තාව මකා දැමුවා.", "success")
    return redirect(url_for("village_data", tab={"welfare":"welfare","asset":"assets","development":"development"}[kind]))

MODULES = {
    "certificates": ("ලේඛන හා සහතික", "සහතික නිකුත් කිරීම, අයදුම්පත් හා යොමු අංක"),
    "welfare": ("සුබසාධන කළමනාකරණය", "ප්‍රතිලාභ, අයදුම්පත් හා ආධාර සටහන්"),
    "inspections": ("ක්ෂේත්‍ර පරීක්ෂණ", "ක්ෂේත්‍ර නිරීක්ෂණ, පසු විපරම් හා නිර්දේශ"),
    "disasters": ("ආපදා කළමනාකරණය", "බලපෑමට ලක්වූ පවුල්, නිවාස හා සහනාධාර"),
}

@app.route("/office/<module>", methods=["GET", "POST"])
@login_required
def office_module(module):
    if module not in MODULES:
        abort(404)
    if module in ("welfare", "disasters") and not sensitive_access_active():
        return redirect(url_for("sensitive_access", next=url_for("office_module", module=module)))
    if request.method == "POST":
        title = request.form.get("title", "").strip()
        if not title:
            flash("මාතෘකාව අනිවාර්යයි.", "error")
        else:
            with connect_db() as con:
                con.execute("""INSERT INTO office_records(module,reference_no,title,person_id,family_id,event_date,status,contact_name,contact_phone,details)
                    VALUES(?,?,?,?,?,?,?,?,?,?)""", (module, request.form.get("reference_no", "").strip(), title,
                    request.form.get("person_id") or None, request.form.get("family_id") or None,
                    request.form.get("event_date", ""), request.form.get("status", ""),
                    request.form.get("contact_name", ""), request.form.get("contact_phone", ""), request.form.get("details", "")))
                new_id = con.execute("SELECT last_insert_rowid()").fetchone()[0]
                audit("create", "office_records:"+module, new_id, title, con)
            flash("සටහන සාර්ථකව සුරැකිණි.", "success")
            return redirect(url_for("office_module", module=module))
    q = request.args.get("q", "").strip()
    with connect_db() as con:
        rows = con.execute("""SELECT r.*,p.full_name,f.family_no FROM office_records r
            LEFT JOIN persons p ON p.id=r.person_id LEFT JOIN families f ON f.id=r.family_id
            WHERE r.module=? AND (?='' OR r.title LIKE ? OR r.reference_no LIKE ? OR r.details LIKE ? OR r.status LIKE ?)
            ORDER BY r.event_date DESC,r.id DESC""", (module,q,f"%{q}%",f"%{q}%",f"%{q}%",f"%{q}%")).fetchall()
        persons = con.execute("SELECT id,full_name FROM persons WHERE status='Resident' ORDER BY full_name").fetchall()
        families_list = con.execute("SELECT id,family_no FROM families WHERE status='Active' ORDER BY family_no").fetchall()
    return render_template("office_module.html", module=module, heading=MODULES[module][0], subtitle=MODULES[module][1], rows=rows, persons=persons, families=families_list, q=q)

@app.post("/office/<module>/<int:record_id>/delete")
@login_required
def office_module_delete(module, record_id):
    if module not in MODULES: abort(404)
    if module in ("welfare", "disasters") and not sensitive_access_active():
        return redirect(url_for("sensitive_access", next=url_for("office_module", module=module)))
    with connect_db() as con:
        con.execute("DELETE FROM office_records WHERE id=? AND module=?", (record_id,module))
        audit("delete", "office_records:"+module, record_id, "", con)
    flash("වාර්තාව ඉවත් කරන ලදී.", "success")
    return redirect(url_for("office_module", module=module))

@app.route("/export/office-records/<module>.xlsx")
@login_required
def export_office_records(module):
    if module not in MODULES: abort(404)
    if module in ("welfare", "disasters") and not sensitive_access_active():
        return redirect(url_for("sensitive_access", next=url_for("export_office_records", module=module)))
    with connect_db() as con:
        rows = con.execute("SELECT reference_no,title,event_date,status,contact_name,contact_phone,details FROM office_records WHERE module=? ORDER BY event_date DESC", (module,)).fetchall()
    wb=Workbook(); ws=wb.active; ws.title="Report"
    ws.append(["යොමු අංකය","මාතෘකාව","දිනය","තත්ත්වය","සම්බන්ධතා නම","දුරකථන","විස්තර"])
    for row in rows: ws.append(list(row))
    bio=io.BytesIO(); wb.save(bio); bio.seek(0)
    audit("export", "office_records:"+module, None, "xlsx")
    return send_file(bio, as_attachment=True, download_name=f"GN_v10_{module}.xlsx", mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/reports")
@login_required
def reports():
    with connect_db() as con:
        by_sex=con.execute("""SELECT CASE WHEN sex='' THEN 'සඳහන් නැත' ELSE sex END label, COUNT(*) n
                            FROM persons WHERE status='Resident' GROUP BY sex ORDER BY label""").fetchall()
        by_age=con.execute("""SELECT CASE WHEN dob='' THEN 'උපන් දිනය සඳහන් නැත'
            WHEN CAST((julianday('now')-julianday(dob))/365.2425 AS INTEGER)<18 THEN 'අවුරුදු 18ට අඩු'
            WHEN CAST((julianday('now')-julianday(dob))/365.2425 AS INTEGER)<60 THEN 'අවුරුදු 18-59'
            ELSE 'අවුරුදු 60 හෝ වැඩි' END label, COUNT(*) n
            FROM persons WHERE status='Resident' GROUP BY label ORDER BY label""").fetchall()
        by_residence=con.execute("SELECT residence_type label,COUNT(*) n FROM residences WHERE status='Active' GROUP BY residence_type ORDER BY n DESC").fetchall()
        by_institution=con.execute("SELECT institution_type label,COUNT(*) n FROM institutions WHERE status='Active' GROUP BY institution_type ORDER BY n DESC").fetchall()
        by_language=con.execute("SELECT COALESCE(NULLIF(language,''),'සඳහන් නැත') label,COUNT(*) n FROM persons WHERE status='Resident' GROUP BY language ORDER BY n DESC").fetchall()
        by_religion=con.execute("SELECT COALESCE(NULLIF(religion,''),'සඳහන් නැත') label,COUNT(*) n FROM persons WHERE status='Resident' GROUP BY religion ORDER BY n DESC").fetchall()
        by_employment=con.execute("SELECT COALESCE(NULLIF(employment_status,''),'සඳහන් නැත') label,COUNT(*) n FROM persons WHERE status='Resident' GROUP BY employment_status ORDER BY n DESC").fetchall()
        by_welfare=con.execute("SELECT programme label, COUNT(*) n FROM welfare_records GROUP BY programme ORDER BY n DESC, programme").fetchall()
        welfare_count=con.execute("SELECT COUNT(*) FROM welfare_records").fetchone()[0]
        asset_count=con.execute("SELECT COUNT(*) FROM village_assets").fetchone()[0]
        development_count=con.execute("SELECT COUNT(*) FROM development_needs").fetchone()[0]
        family_count=con.execute("SELECT COUNT(*) FROM families WHERE status='Active'").fetchone()[0]
        people_count=con.execute("SELECT COUNT(*) FROM persons WHERE status='Resident'").fetchone()[0]
        house_count=con.execute("SELECT COUNT(*) FROM residences").fetchone()[0]
        vacant_count=con.execute("SELECT COUNT(*) FROM residences WHERE status LIKE '%හිස්%' OR status='Vacant'").fetchone()[0]
    return render_template("reports.html", by_sex=by_sex, by_age=by_age, by_residence=by_residence, by_institution=by_institution, by_language=by_language, by_religion=by_religion, by_employment=by_employment, by_welfare=by_welfare, welfare_count=welfare_count, asset_count=asset_count, development_count=development_count, family_count=family_count, people_count=people_count, house_count=house_count, vacant_count=vacant_count, export_tables=EXPORT_TABLES)

@app.route("/reports/children-disability")
@login_required
def children_disability_report():
    # Compatibility page: keep the original combined summary and link to the two detailed reports.
    if not sensitive_access_active():
        return redirect(url_for("sensitive_access", next=url_for("children_disability_report")))
    with connect_db() as con:
        child_where = "status='Resident' AND dob<>'' AND date(dob)<=date('now') AND date(dob)>date('now','-18 years')"
        children = con.execute(f"SELECT COUNT(*) FROM persons WHERE {child_where}").fetchone()[0]
        school = con.execute(f"SELECT COALESCE(NULLIF(child_school_status,''),'සඳහන් නැත') label, COUNT(*) n FROM persons WHERE {child_where} GROUP BY label ORDER BY n DESC").fetchall()
        disability_count = con.execute("SELECT COUNT(*) FROM persons WHERE status='Resident' AND disability_status='ඔව්'").fetchone()[0]
        disability_types = con.execute("SELECT COALESCE(NULLIF(disability_type,''),'වර්ගය සඳහන් නැත') label, COUNT(*) n FROM persons WHERE status='Resident' AND disability_status='ඔව්' GROUP BY label ORDER BY n DESC").fetchall()
        allowance_count = con.execute("SELECT COUNT(*) FROM persons WHERE status='Resident' AND disability_status='ඔව්' AND disability_allowance='ඔව්'").fetchone()[0]
        support_count = con.execute("SELECT COUNT(*) FROM persons WHERE status='Resident' AND disability_status='ඔව්' AND TRIM(COALESCE(disability_support_needs,'')||COALESCE(disability_equipment,''))<>''").fetchone()[0]
        not_school = con.execute(f"SELECT COUNT(*) FROM persons WHERE {child_where} AND child_school_status='පාසල් නොයයි'").fetchone()[0]
    return render_template("children_disability_report.html", children=children, school=school, disability_count=disability_count, disability_types=disability_types, allowance_count=allowance_count, support_count=support_count, not_school=not_school)

def send_sensitive_pdf(title, headers, rows, filename):
    """Create a printable A4 landscape PDF for restricted child/disability reports."""
    import html as _html
    import shutil, subprocess, tempfile
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    office = str(get_setting("office_name") or "GN Office")
    esc = lambda value: _html.escape("" if value is None else str(value))
    browser_candidates = [os.environ.get("GN_PDF_BROWSER", ""),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"]
    browser = next((x for x in browser_candidates if x and Path(x).is_file()), None)
    browser = browser or shutil.which("msedge") or shutil.which("chrome") or shutil.which("chromium")
    if browser:
        with tempfile.TemporaryDirectory(prefix="gn_sensitive_pdf_") as td:
            html_path, pdf_path = Path(td)/"report.html", Path(td)/"report.pdf"
            head = "".join(f"<th>{esc(x)}</th>" for x in headers)
            body = "".join("<tr>" + "".join(f"<td>{esc(v)}</td>" for v in row) + "</tr>" for row in rows)
            html_path.write_text(f"""<!doctype html><html lang="si"><meta charset="utf-8"><style>
@page{{size:A4 landscape;margin:12mm}}body{{font-family:'Nirmala UI','Iskoola Pota',Arial,sans-serif;color:#172033}}
h2{{font-size:16pt;margin:0 0 5mm}}.meta{{font-size:9pt;margin-bottom:4mm}}
table{{border-collapse:collapse;width:100%;table-layout:fixed}}th,td{{border:.5pt solid #9aa5b1;padding:4px;font-size:7pt;overflow-wrap:anywhere;vertical-align:top}}
th{{background:#e8eef5}}thead{{display:table-header-group}}tr{{page-break-inside:avoid}}</style>
<h2>{esc(office)} - {esc(title)}</h2><div class="meta">දිනය: {datetime.now():%Y-%m-%d %H:%M} · මුළු වාර්තා: {len(rows)}</div>
<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></html>""", encoding="utf-8")
            try:
                subprocess.run([browser,"--headless","--disable-gpu","--no-first-run",f"--print-to-pdf={pdf_path}",html_path.resolve().as_uri()],
                    check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=90)
                if pdf_path.is_file() and pdf_path.stat().st_size > 500:
                    stream=io.BytesIO(pdf_path.read_bytes()); stream.seek(0)
                    audit("export", "sensitive_report:"+filename, None, "pdf")
                    return send_file(stream, as_attachment=True, download_name=f"{filename}_{stamp}.pdf", mimetype="application/pdf")
            except (subprocess.SubprocessError, OSError):
                pass
    # ReportLab fallback: usable PDF; complex Sinhala shaping depends on installed fonts.
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except ImportError:
        flash("PDF සෑදීමට Microsoft Edge/Chrome හෝ ReportLab අවශ්‍යයි.", "error")
        return redirect(url_for("reports"))
    font_candidates = [Path(os.environ["GN_SINHALA_FONT"])] if os.environ.get("GN_SINHALA_FONT") else []
    font_candidates += [Path("C:/Windows/Fonts/Nirmala.ttf"),Path("C:/Windows/Fonts/NirmalaUI.ttf"),Path("C:/Windows/Fonts/iskpota.ttf"),Path("C:/Windows/Fonts/Iskoola Pota.ttf")]
    font_name="Helvetica"
    fp=next((x for x in font_candidates if x.is_file()),None)
    if fp:
        try: pdfmetrics.registerFont(TTFont("GNSensitiveUnicode",str(fp))); font_name="GNSensitiveUnicode"
        except Exception: pass
    stream=io.BytesIO(); doc=SimpleDocTemplate(stream,pagesize=landscape(A4),rightMargin=24,leftMargin=24,topMargin=28,bottomMargin=28)
    styles=getSampleStyleSheet(); title_style=ParagraphStyle("GNSensitiveTitle",parent=styles["Title"],fontName=font_name,fontSize=13,leading=16)
    cell=ParagraphStyle("GNSensitiveCell",parent=styles["BodyText"],fontName=font_name,fontSize=6.5,leading=8,wordWrap="CJK")
    story=[Paragraph(esc(office)+" - "+esc(title),title_style),Paragraph(f"දිනය: {datetime.now():%Y-%m-%d %H:%M} · මුළු වාර්තා: {len(rows)}",cell),Spacer(1,8)]
    data=[[Paragraph(esc(x),cell) for x in headers]]+[[Paragraph(esc(v),cell) for v in row] for row in rows]
    table=Table(data,colWidths=[doc.width/max(1,len(headers))]*len(headers),repeatRows=1)
    table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#e8eef5")),("GRID",(0,0),(-1,-1),.35,colors.grey),("VALIGN",(0,0),(-1,-1),"TOP"),("LEFTPADDING",(0,0),(-1,-1),3),("RIGHTPADDING",(0,0),(-1,-1),3)]))
    story.append(table); doc.build(story); stream.seek(0)
    audit("export", "sensitive_report:"+filename, None, "pdf")
    return send_file(stream,as_attachment=True,download_name=f"{filename}_{stamp}.pdf",mimetype="application/pdf")


@app.route("/reports/children")
@login_required
def children_report():
    if not sensitive_access_active():
        return redirect(url_for("sensitive_access", next=url_for("children_report")))
    with connect_db() as con:
        rows = con.execute("""SELECT p.id,p.full_name,p.nic,p.dob,p.phone,p.child_school_status,p.child_school_name,p.child_grade,p.child_guardian
            FROM persons p WHERE p.status='Resident' AND p.dob<>'' AND date(p.dob)<=date('now')
            AND date(p.dob)>date('now','-18 years') ORDER BY p.dob DESC,p.full_name""").fetchall()
    if request.args.get("format") == "pdf":
        pdf_rows = [(r["full_name"], r["nic"] or "—", r["dob"], age_years(r["dob"]), r["child_school_status"] or "සඳහන් නැත", r["child_school_name"] or "—", r["child_grade"] or "—", r["child_guardian"] or "—") for r in rows]
        return send_sensitive_pdf("අවුරුදු 18ට අඩු ළමුන්ගේ වාර්තාව", ["නම","NIC","උපන් දිනය","වයස","පාසල් තත්ත්වය","පාසල","ශ්‍රේණිය","දෙමාපිය / භාරකරු"], pdf_rows, "children_report")
    return render_template("children_report.html", children=rows)

@app.route("/reports/disability")
@login_required
def disability_report():
    if not sensitive_access_active():
        return redirect(url_for("sensitive_access", next=url_for("disability_report")))
    with connect_db() as con:
        rows = con.execute("""SELECT p.id,p.full_name,p.nic,p.dob,p.phone,p.disability_type,p.disability_id_card,
            p.disability_allowance,p.disability_support_needs,p.disability_equipment,p.disability_caregiver
            FROM persons p WHERE p.status='Resident' AND p.disability_status='ඔව්'
            ORDER BY p.full_name""").fetchall()
    if request.args.get("format") == "pdf":
        pdf_rows = [(r["full_name"],r["nic"] or "—",age_years(r["dob"]) if r["dob"] else "—",r["phone"] or "—",r["disability_type"] or "සඳහන් නැත",r["disability_id_card"] or "—",r["disability_allowance"] or "සඳහන් නැත", " / ".join(x for x in [r["disability_support_needs"],r["disability_equipment"]] if x) or "—",r["disability_caregiver"] or "—") for r in rows]
        return send_sensitive_pdf("ආබාධිත පුද්ගලයන්ගේ වාර්තාව", ["නම","NIC","වයස","දුරකථනය","ආබාධ වර්ගය","හැඳුනුම්පත","දීමනා","අවශ්‍ය උපකාර / උපකරණ","රැකබලාගන්නා"], pdf_rows, "disability_report")
    return render_template("disability_report.html", people=rows)

@app.route("/export/families.csv")
@login_required
def export_families():
    with connect_db() as con:
        rows=con.execute("""SELECT f.family_no,f.address,f.area,f.registered_on,f.status,
          (SELECT COUNT(*) FROM persons p WHERE p.family_id=f.id AND p.status='Resident') member_count
          FROM families f ORDER BY f.family_no""").fetchall()
    output=io.StringIO(newline="")
    writer=csv.writer(output)
    writer.writerow(["පවුල් අංකය","ලිපිනය","ප්‍රදේශය","ලියාපදිංචි දිනය","තත්ත්වය","සාමාජිකයන් ගණන"])
    for r in rows:
        writer.writerow([r["family_no"],r["address"],r["area"],r["registered_on"],r["status"],r["member_count"]])
    data=io.BytesIO(("\ufeff"+output.getvalue()).encode("utf-8"))
    return send_file(data, mimetype="text/csv; charset=utf-8", as_attachment=True, download_name="families.csv")

@app.route("/export/persons.csv")
@login_required
def export_persons():
    with connect_db() as con:
        rows=con.execute("""SELECT f.family_no,p.full_name,p.name_english,p.nic,p.dob,p.sex,p.relationship,p.civil_status,p.occupation,p.education,p.phone,p.whatsapp,p.status,p.disability_status
            FROM persons p JOIN families f ON p.family_id=f.id ORDER BY f.family_no,p.full_name""").fetchall()
    output=io.StringIO(newline="")
    writer=csv.writer(output)
    writer.writerow(["පවුල් අංකය","සම්පූර්ණ නම","English name","NIC","උපන් දිනය","වයස","ආබාධිත තත්ත්වය","ලිංගය","පවුලේ සම්බන්ධතාව","විවාහක තත්ත්වය","රැකියාව","අධ්‍යාපනය","දුරකථනය","WhatsApp","තත්ත්වය"])
    for r in rows:
        writer.writerow([r[0],r[1],r[2],r[3],r[4],age_years(r[4]),r[13] if sensitive_access_active() else "රහස්‍ය",*r[5:13]])
    data=io.BytesIO(("\ufeff"+output.getvalue()).encode("utf-8"))
    return send_file(data, mimetype="text/csv; charset=utf-8", as_attachment=True, download_name="persons.csv")

@app.route("/export/office.xlsx")
@login_required
def export_office_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = "පවුල්"
    with connect_db() as con:
        families_rows = con.execute("SELECT family_no,address,area,registered_on,status FROM families ORDER BY family_no").fetchall()
        persons_rows = con.execute("SELECT f.family_no,p.full_name,p.nic,p.dob,p.disability_status,p.sex,p.relationship,p.residence_type,p.occupation,p.phone,p.whatsapp,p.status FROM persons p JOIN families f ON p.family_id=f.id ORDER BY f.family_no,p.full_name").fetchall()
        residence_rows = con.execute("SELECT residence_no,residence_type,address,area,owner_name,owner_phone,room_count,status FROM residences ORDER BY residence_no").fetchall()
        institution_rows = con.execute("SELECT institution_type,name,address,contact_person,phone,status FROM institutions ORDER BY institution_type,name").fetchall()
        task_rows = con.execute("SELECT title,task_type,due_date,priority,status,notes FROM tasks ORDER BY due_date").fetchall()
    def fill(sheet, headers, rows):
        sheet.append(headers)
        for row in rows: sheet.append(list(row))
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for col in sheet.columns:
            letter = col[0].column_letter
            width = min(max(max((len(str(cell.value or "")) for cell in col), default=10) + 2, 12), 40)
            sheet.column_dimensions[letter].width = width
    fill(ws, ["පවුල් අංකය","ලිපිනය","ප්‍රදේශය","ලියාපදිංචි දිනය","තත්ත්වය"], families_rows)
    person_export_rows = []
    for r in persons_rows:
        person_export_rows.append([r[0],r[1],r[2],r[3],age_years(r[3]),r[4] if sensitive_access_active() else "රහස්‍ය",*r[5:]])
    fill(wb.create_sheet("පුද්ගලයන්"), ["පවුල් අංකය","නම","NIC","උපන් දිනය","වයස","ආබාධිත තත්ත්වය","ලිංගය","සම්බන්ධතාව","පදිංචි වර්ගය","රැකියාව","දුරකථනය","WhatsApp","තත්ත්වය"], person_export_rows)
    fill(wb.create_sheet("නවාතැන්"), ["නවාතැන් අංකය","වර්ගය","ලිපිනය","ප්‍රදේශය","හිමිකරු","දුරකථනය","කාමර ගණන","තත්ත්වය"], residence_rows)
    fill(wb.create_sheet("ආයතන"), ["වර්ගය","නම","ලිපිනය","සම්බන්ධතා පුද්ගලයා","දුරකථනය","තත්ත්වය"], institution_rows)
    fill(wb.create_sheet("රාජකාරි"), ["කාර්යය","වර්ගය","අවසන් දිනය","ප්‍රමුඛතාව","තත්ත්වය","සටහන්"], task_rows)
    output = io.BytesIO(); wb.save(output); output.seek(0)
    return send_file(output, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name="GN_Office_Reports.xlsx")

# Generic, read-only exports for every registered module/table.
EXPORT_TABLES = {
    "families": "පවුල් ලේඛනය", "persons": "පුද්ගල ලේඛනය",
    "documents": "ලිපි ලේඛනය", "residences": "නිවාස හා නවාතැන්",
    "residence_stays": "පදිංචි ඉතිහාසය", "institutions": "ආයතන",
    "tasks": "රාජකාරි", "welfare_records": "සුබසාධන වාර්තා",
    "village_assets": "ඉඩම් හා පොදු පහසුකම්",
    "development_needs": "සංවර්ධන අවශ්‍යතා", "audit_log": "ක්‍රියාකාරකම් ඉතිහාසය"
}

def export_rows(table):
    if table not in EXPORT_TABLES:
        abort(404)
    with connect_db() as con:
        cols = [r["name"] for r in con.execute(f"PRAGMA table_info({table})").fetchall()]
        sensitive_cols = {"child_school_status", "child_school_name", "child_grade", "child_special_education", "child_guardian", "child_welfare_needs", "disability_status", "disability_type", "disability_id_card", "disability_allowance", "disability_support_needs", "disability_equipment", "disability_caregiver"}
        if table == "persons":
            cols = [c for c in cols if c not in sensitive_cols or (c == "disability_status" and sensitive_access_active())]
        rows = con.execute(f"SELECT * FROM {table} ORDER BY id").fetchall() if "id" in cols else con.execute(f"SELECT * FROM {table}").fetchall()
        values = []
        for row in rows:
            record = [row[c] for c in cols]
            if table == "persons":
                # Add a calculated age column to the standard person-register export.
                dob_index = cols.index("dob") if "dob" in cols else None
                age = age_years(row["dob"]) if dob_index is not None else "—"
                record.insert(dob_index + 1, age)
            values.append(tuple(record))
        if table == "persons":
            cols.insert(cols.index("dob") + 1, "age_years")
        return cols, values

@app.route("/export/table/<table_name>/<fmt>")
@login_required
def export_table(table_name, fmt):
    if table_name not in EXPORT_TABLES or fmt not in ("xlsx", "pdf"):
        abort(404)
    columns, rows = export_rows(table_name)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    if fmt == "xlsx":
        wb = Workbook()
        ws = wb.active
        ws.title = "වාර්තාව"
        ws.append([EXPORT_TABLES[table_name]] + [""] * max(0, len(columns)-1))
        ws.append(columns)
        for row in rows:
            ws.append([("" if v is None else str(v)) for v in row])
        ws.freeze_panes = "A3"
        ws.auto_filter.ref = ws.dimensions
        for col_cells in ws.columns:
            letter = col_cells[0].column_letter
            width = min(40, max(12, max((len(str(c.value or "")) for c in col_cells), default=10) + 2))
            ws.column_dimensions[letter].width = width
        stream = io.BytesIO()
        wb.save(stream); stream.seek(0)
        return send_file(stream, as_attachment=True, download_name=f"{table_name}_{stamp}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    # Sinhala-capable PDF: use installed Chromium (Microsoft Edge/Chrome) so
    # complex Sinhala glyph shaping is handled by the browser's HarfBuzz engine.
    # ReportLab's TTFont embeds Unicode glyphs but does NOT shape Sinhala conjuncts.
    import html as _html
    import subprocess
    import tempfile
    import shutil

    browser_candidates = [
        os.environ.get("GN_PDF_BROWSER", ""),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    browser = next((p for p in browser_candidates if p and Path(p).is_file()), None)
    if not browser:
        # Search PATH for browser executable as well.
        browser = shutil.which("msedge") or shutil.which("chrome")

    if browser:
        with tempfile.TemporaryDirectory(prefix="gn_pdf_") as td:
            html_path = Path(td) / "report.html"
            pdf_path = Path(td) / "report.pdf"
            esc = lambda value: _html.escape("" if value is None else str(value))
            header = "".join(f"<th>{esc(c)}</th>" for c in columns)
            body_rows = []
            for row in rows:
                body_rows.append("<tr>" + "".join(f"<td>{esc(v)}</td>" for v in row) + "</tr>")
            page_html = f"""<!doctype html><html lang="si"><head><meta charset="utf-8">
            <style>
            @page {{ size: A4 landscape; margin: 12mm; }}
            body {{ font-family: 'Nirmala UI','Iskoola Pota','Arial',sans-serif; color:#172033; }}
            h2 {{ font-size:16pt; margin:0 0 5mm; }}
            .date {{ font-size:9pt; margin-bottom:4mm; }}
            table {{ border-collapse:collapse; width:100%; table-layout:fixed; }}
            th,td {{ border:0.5pt solid #9aa5b1; padding:4px; font-size:7pt;
                      overflow-wrap:anywhere; vertical-align:top; }}
            th {{ background:#e8eef5; font-weight:bold; }}
            thead {{ display:table-header-group; }}
            tr {{ page-break-inside:avoid; }}
            </style></head><body>
            <h2>{esc(get_setting('office_name'))} - {esc(EXPORT_TABLES[table_name])}</h2>
            <div class="date">දිනය: {esc(datetime.now().strftime('%Y-%m-%d %H:%M'))}</div>
            <table><thead><tr>{header}</tr></thead><tbody>{''.join(body_rows)}</tbody></table>
            </body></html>"""
            html_path.write_text(page_html, encoding="utf-8")
            cmd = [browser, "--headless", "--disable-gpu", "--no-first-run",
                   "--no-default-browser-check", f"--print-to-pdf={pdf_path}",
                   html_path.resolve().as_uri()]
            try:
                subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL,
                               stderr=subprocess.DEVNULL, timeout=90)
                if pdf_path.is_file() and pdf_path.stat().st_size > 500:
                    # Copy the generated PDF into memory before TemporaryDirectory
                    # cleanup; otherwise Windows may lock report.pdf while cleanup
                    # tries to delete it (WinError 32).
                    pdf_stream = io.BytesIO(pdf_path.read_bytes())
                    pdf_stream.seek(0)
                    return send_file(pdf_stream, as_attachment=True,
                        download_name=f"{table_name}_{stamp}.pdf", mimetype="application/pdf")
            except (subprocess.SubprocessError, OSError):
                pass

    # Fallback if Chromium/Edge is unavailable (Unicode font only; Sinhala
    # shaping may be imperfect). Keep PDF export usable and notify the user.
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
    except ImportError:
        flash("PDF සඳහා Microsoft Edge/Chrome හෝ ReportLab අවශ්‍යයි.", "error")
        return redirect(url_for("reports"))
    font_candidates = [Path(os.environ.get("GN_SINHALA_FONT", ""))] if os.environ.get("GN_SINHALA_FONT") else []
    font_candidates += [Path("C:/Windows/Fonts/Nirmala.ttf"), Path("C:/Windows/Fonts/NirmalaUI.ttf"),
                        Path("C:/Windows/Fonts/iskpota.ttf"), Path("C:/Windows/Fonts/Iskoola Pota.ttf")]
    font_path = next((p for p in font_candidates if p.is_file()), None)
    font_name = "Helvetica"
    if font_path:
        try:
            pdfmetrics.registerFont(TTFont("GNUnicode", str(font_path)))
            font_name = "GNUnicode"
        except Exception:
            pass
    flash("PDF එක Browser shaping සමඟ සකස් කළ නොහැකි විය. Fallback PDF එකේ සිංහල අකුරු සම්බන්ධ වීම අසම්පූර්ණ විය හැක.", "warning")
    stream = io.BytesIO()
    doc = SimpleDocTemplate(stream, pagesize=landscape(A4), rightMargin=24, leftMargin=24, topMargin=30, bottomMargin=30)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("GNTitle", parent=styles["Title"], fontName=font_name, fontSize=14, leading=18)
    cell_style = ParagraphStyle("GNCell", parent=styles["BodyText"], fontName=font_name, fontSize=7, leading=9, wordWrap="CJK")
    story = [Paragraph(f"{_html.escape(str(get_setting('office_name')))} - {_html.escape(str(EXPORT_TABLES[table_name]))}", title_style),
             Paragraph(f"දිනය: {datetime.now().strftime('%Y-%m-%d %H:%M')}", cell_style), Spacer(1, 10)]
    data = [[Paragraph(_html.escape(str(c)), cell_style) for c in columns]]
    data += [[Paragraph(_html.escape("" if v is None else str(v)), cell_style) for v in row] for row in rows]
    widths = [doc.width / max(1, len(columns))] * len(columns)
    tbl = Table(data, colWidths=widths, repeatRows=1)
    tbl.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#e8eef5")),
        ("GRID",(0,0),(-1,-1),0.35,colors.grey),("VALIGN",(0,0),(-1,-1),"TOP"),
        ("LEFTPADDING",(0,0),(-1,-1),4),("RIGHTPADDING",(0,0),(-1,-1),4)]))
    story.append(tbl); doc.build(story); stream.seek(0)
    return send_file(stream, as_attachment=True, download_name=f"{table_name}_{stamp}.pdf", mimetype="application/pdf")

def build_full_excel_workbook():
    """Create a round-trip workbook: one sheet per application table, exact column names."""
    wb = Workbook()
    wb.remove(wb.active)
    with connect_db() as con:
        tables = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name").fetchall()]
        for table in tables:
            safe_title = table[:31]
            ws = wb.create_sheet(title=safe_title)
            cols = [r['name'] for r in con.execute(f"PRAGMA table_info(\"{table}\")").fetchall()]
            ws.append(["GN_OFFICE_TABLE", table])
            ws.append(cols)
            for row in con.execute(f"SELECT * FROM \"{table}\"").fetchall():
                ws.append([row[c] for c in cols])
            ws.freeze_panes = "A3"
            if ws.max_column and ws.max_row >= 2:
                ws.auto_filter.ref = f"A2:{ws.cell(row=2,column=ws.max_column).column_letter}{ws.max_row}"
            for cells in ws.columns:
                letter = cells[0].column_letter
                ws.column_dimensions[letter].width = min(40, max(12, max((len(str(c.value or "")) for c in cells), default=10)+2))
    stream=io.BytesIO(); wb.save(stream); stream.seek(0)
    return stream

@app.route("/export/all.xlsx")
@login_required
def export_all_excel():
    stream = build_full_excel_workbook()
    return send_file(stream, as_attachment=True, download_name=f"GN_Office_All_Registers_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/backup", methods=["GET", "POST"])
@login_required
def backup():
    message = None
    if request.method == "POST" and request.form.get("action", "backup") == "restore":
        uploaded = request.files.get("restore_file")
        if not uploaded or not uploaded.filename or not uploaded.filename.lower().endswith(".zip"):
            message = "Restore සඳහා පද්ධතියෙන් සාදන ලද .zip backup ගොනුවක් තෝරන්න."
        else:
            temp_zip = BACKUPS / f"restore_upload_{datetime.now().strftime('%Y%m%d%H%M%S%f')}.zip"
            temp_db = BACKUPS / f"restore_db_{datetime.now().strftime('%Y%m%d%H%M%S%f')}.sqlite3"
            try:
                uploaded.save(temp_zip)
                with zipfile.ZipFile(temp_zip, "r") as archive:
                    names = archive.namelist()
                    db_member = "instance/gn_office.sqlite3"
                    if db_member not in names:
                        raise ValueError("ZIP ගොනුවේ database එක හමු නොවීය.")
                    archive.extract(db_member, BACKUPS / "restore_temp")
                    extracted = BACKUPS / "restore_temp" / db_member
                    shutil.copy2(extracted, temp_db)
                    with closing(sqlite3.connect(temp_db, timeout=30)) as verify:
                        if verify.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                            raise ValueError("Database integrity check අසාර්ථකයි.")
                    # Keep a pre-restore database backup before replacing anything.
                    pre_db = BACKUPS / f"before_restore_{datetime.now().strftime('%Y%m%d_%H%M%S')}.sqlite3"
                    with closing(sqlite3.connect(DB_PATH, timeout=30)) as src, closing(sqlite3.connect(pre_db, timeout=30)) as dst:
                        src.backup(dst)
                    # Validate archive paths; restore only flat upload filenames.
                    upload_members = []
                    for name in names:
                        if name.startswith("uploads/") and not name.endswith("/"):
                            leaf = Path(name).name
                            if leaf and leaf not in (".", "..") and "/" not in leaf and "\\" not in leaf:
                                upload_members.append((name, leaf))
                    shutil.copy2(temp_db, DB_PATH)
                    for old in UPLOADS.iterdir():
                        if old.is_file(): old.unlink()
                    for member, leaf in upload_members:
                        target = UPLOADS / leaf
                        with archive.open(member) as src, target.open("wb") as dst:
                            shutil.copyfileobj(src, dst)
                message = "Backup Restore සාර්ථකයි. පෙර database පිටපතක් backups ෆෝල්ඩරයේ තබා ඇත."
                audit("RESTORE", "database", None, uploaded.filename)
            except Exception as exc:
                message = f"Restore අසාර්ථකයි: {exc}"
            finally:
                temp_zip.unlink(missing_ok=True)
                temp_db.unlink(missing_ok=True)
                shutil.rmtree(BACKUPS / "restore_temp", ignore_errors=True)
    elif request.method == "POST" and request.form.get("action") == "restore_excel":
        uploaded = request.files.get("excel_file")
        temp_xlsx = BACKUPS / f"restore_excel_{datetime.now().strftime('%Y%m%d%H%M%S%f')}.xlsx"
        pre_db = BACKUPS / f"before_excel_restore_{datetime.now().strftime('%Y%m%d_%H%M%S')}.sqlite3"
        try:
            if not uploaded or not uploaded.filename.lower().endswith((".xlsx", ".xlsm")):
                raise ValueError(".xlsx Excel Backup ගොනුවක් තෝරන්න.")
            uploaded.save(temp_xlsx)
            wb = load_workbook(temp_xlsx, read_only=True, data_only=True)
            with connect_db() as con:
                expected = [r[0] for r in con.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name").fetchall()]
                incoming = {}
                for table in expected:
                    if table not in wb.sheetnames:
                        raise ValueError(f"Excel ගොනුවේ '{table}' sheet එක නැත. සම්පූර්ණ GN Office Excel Backup එකක් භාවිතා කරන්න.")
                    ws = wb[table]
                    marker = list(next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ()))
                    if len(marker) < 2 or marker[0] != "GN_OFFICE_TABLE" or marker[1] != table:
                        raise ValueError(f"'{table}' sheet එකේ Backup format එක නිවැරදි නැත.")
                    cols = [v for v in next(ws.iter_rows(min_row=2, max_row=2, values_only=True), ()) if v is not None]
                    actual = [r['name'] for r in con.execute(f"PRAGMA table_info(\"{table}\")").fetchall()]
                    if cols != actual:
                        raise ValueError(f"'{table}' sheet එකේ columns වෙනස් කර ඇත. මුල් Excel Backup එක භාවිතා කරන්න.")
                    rows=[]
                    for vals in ws.iter_rows(min_row=3, values_only=True):
                        vals=list(vals[:len(cols)])
                        if not any(v is not None for v in vals): continue
                        rows.append(vals)
                    incoming[table]=(cols, rows)
                # Keep a consistent pre-restore database copy before changing any data.
                with closing(sqlite3.connect(DB_PATH, timeout=30)) as srccon, closing(sqlite3.connect(pre_db, timeout=30)) as dstcon:
                    srccon.backup(dstcon)
                con.execute("PRAGMA foreign_keys=OFF")
                con.execute("BEGIN IMMEDIATE")
                try:
                    for table in reversed(expected): con.execute(f"DELETE FROM \"{table}\"")
                    # Insert in parent-first order; defer FK checks until all tables are loaded.
                    for table in expected:
                        cols, rows = incoming[table]
                        if rows:
                            placeholders=','.join(['?']*len(cols))
                            colsql=','.join('"'+c.replace('"','""')+'"' for c in cols)
                            con.executemany(f"INSERT INTO \"{table}\" ({colsql}) VALUES ({placeholders})", rows)
                    fk_errors=con.execute("PRAGMA foreign_key_check").fetchall()
                    if fk_errors: raise ValueError(f"Foreign key පරීක්ෂාව අසාර්ථකයි: {len(fk_errors)} ගැටලු.")
                    con.commit()
                except Exception:
                    con.rollback(); raise
                finally:
                    con.execute("PRAGMA foreign_keys=ON")
            wb.close()
            message=f"Excel Restore සාර්ථකයි. Restore කිරීමට පෙර Database Backup එක: {pre_db.name}"
            audit("RESTORE_EXCEL", "database", None, uploaded.filename)
        except Exception as exc:
            message=f"Excel Restore අසාර්ථකයි: {exc}"
        finally:
            try: wb.close()
            except Exception: pass
            temp_xlsx.unlink(missing_ok=True)
    elif request.method == "POST":
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = BACKUPS / f"gn_backup_{stamp}.sqlite3"
        archive_path = BACKUPS / f"gn_full_backup_{stamp}.zip"
        try:
            with closing(sqlite3.connect(DB_PATH, timeout=30)) as src, closing(sqlite3.connect(dest, timeout=30)) as dst:
                src.backup(dst)
            with closing(sqlite3.connect(dest, timeout=30)) as verify:
                result = verify.execute("PRAGMA integrity_check").fetchone()[0]
            if result != "ok":
                dest.unlink(missing_ok=True)
                raise RuntimeError("Database integrity check failed")
            excel_stream = build_full_excel_workbook()
            excel_path = BACKUPS / f"GN_Office_All_Registers_{stamp}.xlsx"
            excel_path.write_bytes(excel_stream.getvalue())
            with zipfile.ZipFile(archive_path, "w", zipfile.ZIP_DEFLATED) as archive:
                archive.write(dest, "instance/gn_office.sqlite3")
                archive.write(excel_path, "excel/GN_Office_All_Registers.xlsx")
                for file in UPLOADS.iterdir():
                    if file.is_file(): archive.write(file, f"uploads/{file.name}")
            message = f"Backup සාර්ථකයි: {archive_path.name} (Database + Excel + Upload කළ ගොනු)"
            audit("BACKUP", "database", None, archive_path.name)
        except Exception as exc:
            message = f"Backup අසාර්ථකයි: {exc}"
    backups = sorted([p for p in BACKUPS.iterdir() if p.is_file() and p.suffix in (".sqlite3", ".zip")], key=lambda p: p.stat().st_mtime, reverse=True)
    return render_template("backup.html", backups=backups, message=message)

@app.route("/backup/download/<path:filename>")
@login_required
def backup_download(filename):
    safe = secure_filename(filename)
    path = BACKUPS / safe
    if not path.is_file() or path.resolve().parent != BACKUPS.resolve(): abort(404)
    return send_file(path, as_attachment=True, download_name=path.name)

@app.route("/change-password", methods=["GET", "POST"])
@login_required
def change_password():
    if request.method == "POST":
        current = request.form.get("current_password", "")
        new = request.form.get("new_password", "")
        confirm = request.form.get("confirm_password", "")
        with connect_db() as con:
            user = con.execute("SELECT password_hash FROM app_users WHERE id=? AND active=1", (session.get("user_id"),)).fetchone()
        valid_current = bool(user and check_password_hash(user["password_hash"], current))
        if not valid_current:
            flash("දැනට භාවිත කරන මුරපදය නිවැරදි නැත.", "error")
        elif len(new) < 10:
            flash("අලුත් මුරපදය අවම වශයෙන් අක්ෂර 10ක් විය යුතුයි.", "error")
        elif new != confirm:
            flash("අලුත් මුරපද දෙක සමාන නැත.", "error")
        elif new == current:
            flash("පැරණි මුරපදයම නැවත භාවිත කළ නොහැක.", "error")
        else:
            with connect_db() as con:
                con.execute("UPDATE app_users SET password_hash=? WHERE id=?",
                            (generate_password_hash(new), session.get("user_id")))
                audit("PASSWORD_CHANGE", "user", session.get("user_id"), "User changed own password", con)
            session.clear()
            flash("මුරපදය සාර්ථකව වෙනස් කළා. අලුත් මුරපදයෙන් නැවත ඇතුළු වන්න.", "success")
            return redirect(url_for("login"))
    return render_template("change_password.html")

@app.route("/settings", methods=["GET","POST"])
@login_required
def settings():
    if request.method=="POST":
        with connect_db() as con:
            for key in ("office_name","division_name","division_code"):
                con.execute("INSERT INTO app_settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                            (key,request.form.get(key,"").strip()))
        flash("සැකසුම් සුරැකුවා.", "success")
        return redirect(url_for("settings"))
    return render_template("settings.html", office=get_setting("office_name"), division=get_setting("division_name"), code=get_setting("division_code"))

@app.errorhandler(404)
def not_found(_):
    return render_template("error.html", message="ඉල්ලූ පිටුව හමු නොවීය."), 404

@app.errorhandler(500)
def server_error(error):
    # Keep technical details in a local log, while showing a safe message in the UI.
    try:
        with open(ROOT / "gn_error.log", "a", encoding="utf-8") as log:
            log.write("\n\n--- " + datetime.now().isoformat(timespec="seconds") + " ---\n")
            log.write("Database: " + str(DB_PATH) + "\n")
            log.write("URL: " + str(request.path) + "\n")
            log.write("Error: " + repr(error) + "\n")
            log.write(traceback.format_exc())
    except Exception:
        pass
    app.logger.exception("Unhandled error at %s; database=%s", request.path, DB_PATH)
    return render_template("error.html", message="දෝෂයක් ඇති විය. gn_error.log ගොනුවේ දෝෂ විස්තර සුරැකී ඇත."), 500

init_db()
print(f"GN Office database: {DB_PATH}")
with connect_db() as _con:
    print("persons columns:", ", ".join(r["name"] for r in _con.execute("PRAGMA table_info(persons)").fetchall()))
if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
