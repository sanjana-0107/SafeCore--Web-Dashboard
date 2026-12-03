from flask import Flask, render_template, request, jsonify, send_file, session, redirect, url_for
import json, os, sqlite3, io, csv, re
from datetime import datetime, timedelta
from functools import wraps
from urllib.parse import urlparse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from werkzeug.security import generate_password_hash, check_password_hash

BASE = os.path.dirname(os.path.abspath(__file__))
SEED = os.path.join(BASE, "seed_data.json")


def get_database_url():
    """Return normalized PostgreSQL connection URL if configured via DATABASE_URL."""
    url = os.environ.get("DATABASE_URL")
    if not url:
        return None
    url = url.strip()
    if not url:
        return None
    if url.startswith("postgres://"):
        url = "postgresql://" + url[len("postgres://"):]
    is_remote = not any(h in url for h in ("@localhost", "@127.0.0.1", "@::1"))
    if is_remote and "sslmode=" not in url:
        sep = "&" if "?" in url else "?"
        url += sep + "sslmode=require"
    return url


def is_postgres():
    return bool(get_database_url())


def get_db_path():
    env_db = os.environ.get("DATABASE_PATH")
    if env_db:
        db_dir = os.path.dirname(env_db)
        if db_dir:
            try:
                os.makedirs(db_dir, exist_ok=True)
            except (PermissionError, OSError):
                pass
        return env_db

    if os.environ.get("RENDER"):
        prod_db = "/var/data/safety_performance.db"
        db_dir = os.path.dirname(prod_db)
        if db_dir:
            try:
                os.makedirs(db_dir, exist_ok=True)
            except (PermissionError, OSError):
                pass
        return prod_db

    local_db = os.path.join(BASE, "safety_performance.db")
    db_dir = os.path.dirname(local_db)
    if db_dir:
        try:
            os.makedirs(db_dir, exist_ok=True)
        except (PermissionError, OSError):
            pass
    return local_db


DB = get_db_path()


class DBClient:
    def __init__(self):
        self.pg_url = get_database_url()
        self.is_pg = bool(self.pg_url)
        self.conn = None
        self.cur = None

    def __enter__(self):
        if self.is_pg:
            try:
                import psycopg2
                from psycopg2.extras import DictCursor
            except ImportError as e:
                raise RuntimeError("psycopg2 is required when DATABASE_URL is configured: " + str(e))
            self.conn = psycopg2.connect(self.pg_url, connect_timeout=10)
            self.cur = self.conn.cursor(cursor_factory=DictCursor)
        else:
            db_path = get_db_path()
            self.conn = sqlite3.connect(db_path)
            self.conn.row_factory = sqlite3.Row
            self.cur = self.conn.cursor()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        if self.conn:
            try:
                if exc_type is None:
                    self.conn.commit()
                else:
                    self.conn.rollback()
            finally:
                if self.cur:
                    self.cur.close()
                self.conn.close()

    def execute(self, query, params=None):
        if self.is_pg:
            query = query.replace("?", "%s")
        if params is None:
            self.cur.execute(query)
        else:
            self.cur.execute(query, params)
        return self

    def fetchone(self):
        return self.cur.fetchone()

    def fetchall(self):
        return self.cur.fetchall()

    @property
    def rowcount(self):
        return self.cur.rowcount


def connect():
    return DBClient()


def metrics():
    with open(SEED, encoding="utf-8") as f:
        return json.load(f)["metrics"]


def _migrate_users_table(c):
    """Safely add full_name and email columns to existing SQLite/PostgreSQL users tables."""
    if c.is_pg:
        c.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS full_name TEXT")
        c.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS email TEXT")
    else:
        cols = {row[1] for row in c.execute("PRAGMA table_info(users)").fetchall()}
        if "full_name" not in cols:
            c.execute("ALTER TABLE users ADD COLUMN full_name TEXT")
        if "email" not in cols:
            c.execute("ALTER TABLE users ADD COLUMN email TEXT")


def init_db():
    with open(SEED, encoding="utf-8") as f:
        seed = json.load(f)
    with connect() as c:
        if c.is_pg:
            c.execute("""
                CREATE TABLE IF NOT EXISTS monthly_records (
                    id SERIAL PRIMARY KEY,
                    month TEXT UNIQUE NOT NULL,
                    payload TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
            """)
            c.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id SERIAL PRIMARY KEY,
                    full_name TEXT,
                    email TEXT UNIQUE,
                    username TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL DEFAULT 'user',
                    created_at TEXT NOT NULL
                )
            """)
        else:
            c.execute("""
                CREATE TABLE IF NOT EXISTS monthly_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    month TEXT UNIQUE NOT NULL,
                    payload TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
            """)
            c.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    full_name TEXT,
                    email TEXT UNIQUE,
                    username TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL DEFAULT 'user',
                    created_at TEXT NOT NULL
                )
            """)
        _migrate_users_table(c)

        if c.execute("SELECT COUNT(*) FROM monthly_records").fetchone()[0] == 0:
            for rec in seed["records"]:
                c.execute(
                    "INSERT INTO monthly_records(month, payload, updated_at) VALUES (?, ?, ?)",
                    (rec["month"], json.dumps(rec), datetime.now().isoformat(timespec="seconds"))
                )
    ensure_env_admin()


def has_users():
    with connect() as c:
        return c.execute("SELECT COUNT(*) FROM users").fetchone()[0] > 0


def register_user(full_name, email, username, password, role="user"):
    full_name = (full_name or "").strip()
    email = (email or "").strip().lower()
    username = (username or "").strip()

    if len(full_name) < 2 or len(full_name) > 100:
        raise ValueError("Full name must be between 2 and 100 characters.")
    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email):
        raise ValueError("Please enter a valid email address.")
    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,50}", username):
        raise ValueError("Username must be 3-50 characters and contain only letters, numbers, '.', '_' or '-'.")
    if not password or len(password) < 8:
        raise ValueError("Password must be at least 8 characters long.")

    pw_hash = generate_password_hash(password)
    now = datetime.now().isoformat(timespec="seconds")

    with connect() as c:
        dup_user = c.execute(
            "SELECT id FROM users WHERE LOWER(username)=LOWER(?)",
            (username,)
        ).fetchone()
        if dup_user:
            raise ValueError("An account with this username already exists.")

        dup_email = c.execute(
            "SELECT id FROM users WHERE email IS NOT NULL AND email != '' AND LOWER(email)=LOWER(?)",
            (email,)
        ).fetchone()
        if dup_email:
            raise ValueError("An account with this email address is already registered.")

        c.execute(
            "INSERT INTO users(full_name, email, username, password_hash, role, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (full_name, email, username, pw_hash, role, now)
        )


def create_or_update_user(username, password, role="admin", overwrite=False, full_name=None, email=None):
    username = (username or "").strip()
    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,50}", username):
        raise ValueError("Username must be 3-50 characters and contain only letters, numbers, '.', '_' or '-'.")
    if not password or len(password) < 8:
        raise ValueError("Password must be at least 8 characters long.")
    pw_hash = generate_password_hash(password)
    now = datetime.now().isoformat(timespec="seconds")
    clean_email = (email or "").strip().lower() or None
    clean_name = (full_name or username).strip()

    with connect() as c:
        existing = c.execute("SELECT id FROM users WHERE LOWER(username)=LOWER(?)", (username,)).fetchone()
        if existing:
            if not overwrite:
                raise ValueError(f"User '{username}' already exists.")
            c.execute(
                "UPDATE users SET username=?, password_hash=?, role=?, full_name=COALESCE(full_name, ?), email=COALESCE(email, ?) WHERE id=?",
                (username, pw_hash, role, clean_name, clean_email, existing[0])
            )
            return
        c.execute(
            "INSERT INTO users(full_name, email, username, password_hash, role, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (clean_name, clean_email, username, pw_hash, role, now)
        )


def ensure_env_admin():
    """Optionally provision initial admin from environment variables."""
    env_pass = os.environ.get("SAFECORE_ADMIN_PASSWORD")
    if not env_pass:
        return
    env_user = (os.environ.get("SAFECORE_ADMIN_USER") or "admin").strip()
    env_email = (os.environ.get("SAFECORE_ADMIN_EMAIL") or "").strip() or None
    reset_flag = os.environ.get("SAFECORE_ADMIN_RESET", "").lower() in ("1", "true", "yes")
    if not has_users() or reset_flag:
        create_or_update_user(env_user, env_pass, role="admin", overwrite=reset_flag, full_name="SafeCore Administrator", email=env_email)


TEMPLATES_DIR = os.path.join(BASE, "templates")

app = Flask(
    __name__,
    template_folder=TEMPLATES_DIR,
    static_folder=os.path.join(BASE, "static")
)
app.secret_key = os.environ.get("SAFETY_DASHBOARD_SECRET_KEY") or os.environ.get("SAFECORE_SECRET_KEY") or "change-this-local-dashboard-secret"
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=7)

import jinja2

template_search_paths = [
    TEMPLATES_DIR,
    BASE,
    os.path.join(os.getcwd(), "templates"),
    os.getcwd(),
    os.path.join(BASE, "..", "templates"),
    os.path.join(BASE, "safety_performance_web", "templates"),
    os.path.join(BASE, "safety_performance_web"),
    os.path.join(os.getcwd(), "safety_performance_web", "templates"),
    os.path.join(os.getcwd(), "safety_performance_web"),
]
unique_template_paths = []
seen_template_paths = set()
for p in template_search_paths:
    norm = os.path.normpath(os.path.abspath(p))
    if norm not in seen_template_paths and os.path.isdir(norm):
        seen_template_paths.add(norm)
        unique_template_paths.append(norm)

if unique_template_paths:
    app.jinja_loader = jinja2.ChoiceLoader([jinja2.FileSystemLoader(p) for p in unique_template_paths])

# Initialize DB on import for WSGI deployments
init_db()


def is_safe_next_url(target):
    if not target:
        return False
    parsed = urlparse(target)
    return parsed.scheme == "" and parsed.netloc == "" and target.startswith("/") and not target.startswith("//")


def get_current_user():
    uid = session.get("user_id")
    if not uid:
        return None
    with connect() as c:
        row = c.execute("SELECT id, username, full_name, email, role FROM users WHERE id=?", (uid,)).fetchone()
    if not row:
        session.clear()
        return None
    return {
        "id": row["id"],
        "username": row["username"],
        "full_name": row["full_name"] or row["username"],
        "email": row["email"] or "",
        "role": row["role"],
    }


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        user = get_current_user()
        if not user:
            if request.path.startswith("/api/") or request.is_json:
                return jsonify(ok=False, error="Authentication required"), 401
            return redirect(url_for("login", next=request.path))
        return fn(*args, **kwargs)
    return wrapper


@app.route("/login", methods=["GET", "POST"])
def login():
    if get_current_user():
        return redirect(url_for("index"))

    next_url = request.args.get("next") or request.form.get("next") or ""
    info_msg = None
    if request.args.get("logged_out") == "1":
        info_msg = "You have been logged out successfully."
    elif request.args.get("registered") == "1":
        info_msg = "Account created successfully. Please sign in to continue."

    if request.method == "POST":
        if request.is_json:
            d = request.get_json(silent=True) or {}
            identifier = (d.get("identifier") or d.get("username") or d.get("email") or "").strip()
            password = d.get("password") or ""
            remember = bool(d.get("remember"))
        else:
            identifier = (request.form.get("identifier") or request.form.get("username") or "").strip()
            password = request.form.get("password") or ""
            remember = request.form.get("remember") in ("on", "true", "1", "yes")

        if not identifier or not password:
            err = "Please enter your username/email and password."
            if request.is_json:
                return jsonify(ok=False, error=err), 400
            return render_template("login.html", error=err, identifier=identifier, remember=remember, next_url=next_url), 400

        with connect() as c:
            row = c.execute(
                """SELECT id, username, full_name, email, password_hash, role
                   FROM users
                   WHERE LOWER(username)=LOWER(?)
                      OR (email IS NOT NULL AND email != '' AND LOWER(email)=LOWER(?))""",
                (identifier, identifier)
            ).fetchone()

        if not row or not check_password_hash(row["password_hash"], password):
            err = "Invalid username/email or password. Please try again."
            if request.is_json:
                return jsonify(ok=False, error=err), 401
            return render_template("login.html", error=err, identifier=identifier, remember=remember, next_url=next_url), 401

        session.clear()
        session["user_id"] = row["id"]
        session["username"] = row["username"]
        session["full_name"] = row["full_name"] or row["username"]
        session["role"] = row["role"]
        session.permanent = remember

        target = next_url if is_safe_next_url(next_url) else url_for("index")
        if request.is_json:
            return jsonify(ok=True, redirect=target, username=row["username"])
        return redirect(target)

    return render_template("login.html", info=info_msg, next_url=next_url)


@app.route("/register", methods=["GET", "POST"])
def register():
    if get_current_user():
        return redirect(url_for("index"))

    if request.method == "POST":
        if request.is_json:
            d = request.get_json(silent=True) or {}
            full_name = (d.get("full_name") or "").strip()
            email = (d.get("email") or "").strip()
            username = (d.get("username") or "").strip()
            password = d.get("password") or ""
            confirm_password = d.get("confirm_password") or ""
        else:
            full_name = (request.form.get("full_name") or "").strip()
            email = (request.form.get("email") or "").strip()
            username = (request.form.get("username") or "").strip()
            password = request.form.get("password") or ""
            confirm_password = request.form.get("confirm_password") or ""

        form_ctx = {"full_name": full_name, "email": email, "username": username}

        if not full_name or not email or not username or not password or not confirm_password:
            err = "All fields are required."
            if request.is_json:
                return jsonify(ok=False, error=err), 400
            return render_template("register.html", error=err, **form_ctx), 400

        if password != confirm_password:
            err = "Passwords do not match."
            if request.is_json:
                return jsonify(ok=False, error=err), 400
            return render_template("register.html", error=err, **form_ctx), 400

        try:
            register_user(full_name, email, username, password, role="user")
        except ValueError as e:
            err = str(e)
            if request.is_json:
                return jsonify(ok=False, error=err), 400
            return render_template("register.html", error=err, **form_ctx), 400

        if request.is_json:
            return jsonify(ok=True, redirect=url_for("login", registered="1"))
        return redirect(url_for("login", registered="1"))

    return render_template("register.html")


@app.route("/logout", methods=["GET", "POST"])
def logout():
    session.clear()
    return redirect(url_for("login", logged_out="1"))


@app.route("/")
@login_required
def index():
    user = get_current_user()
    return render_template("index.html", metrics=metrics(), current_user=user["username"], current_user_name=user["full_name"])


@app.route("/api/data")
@login_required
def data():
    with connect() as c:
        rows = c.execute("SELECT id, month, payload, updated_at FROM monthly_records ORDER BY id").fetchall()
    return jsonify({
        "metrics": metrics(),
        "records": [{"id": r["id"], "updated_at": r["updated_at"], **json.loads(r["payload"])} for r in rows]
    })


@app.route("/api/records/<path:month>", methods=["DELETE"])
@login_required
def delete_record(month):
    m = (month or "").strip()
    if not m:
        return jsonify(ok=False, error="Month or record ID is required"), 400
    with connect() as c:
        if m.isdigit():
            cur = c.execute("DELETE FROM monthly_records WHERE id=? OR month=?", (int(m), m))
        else:
            cur = c.execute("DELETE FROM monthly_records WHERE month=?", (m,))
        if cur.rowcount == 0:
            return jsonify(ok=False, error=f"Record for '{m}' not found"), 404
    return jsonify(ok=True, message=f"Record for {m} deleted successfully.")


@app.route("/api/records", methods=["POST", "DELETE"])
@login_required
def save():
    if request.method == "DELETE":
        d = request.get_json(silent=True) or {}
        month = (d.get("month") or request.args.get("month") or "").strip()
        if not month:
            return jsonify(ok=False, error="Month is required for deletion"), 400
        return delete_record(month)

    d = request.get_json(force=True)
    month = (d.get("month") or "").strip()
    if not month:
        return jsonify(error="Month is required"), 400
    rec = {"month": month}
    for m in metrics():
        k = m["name"]
        try:
            rec[k] = float(d.get(k, 0) or 0)
        except (ValueError, TypeError):
            return jsonify(error="Invalid numeric value: " + k), 400
    with connect() as c:
        c.execute(
            """INSERT INTO monthly_records(month, payload, updated_at)
               VALUES (?, ?, ?)
               ON CONFLICT(month) DO UPDATE SET payload=excluded.payload, updated_at=excluded.updated_at""",
            (month, json.dumps(rec), datetime.now().isoformat(timespec="seconds"))
        )
    return jsonify(ok=True, message=month + " saved successfully.")


@app.route("/export.csv")
@login_required
def csv_export():
    ms = metrics()
    with connect() as c:
        rows = c.execute("SELECT payload FROM monthly_records ORDER BY id").fetchall()
    out = io.StringIO()
    w = csv.DictWriter(out, fieldnames=["month"] + [m["name"] for m in ms])
    w.writeheader()
    for r in rows:
        w.writerow(json.loads(r["payload"]))
    return app.response_class(
        out.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=safety_performance_export.csv"}
    )


@app.route("/export.xlsx")
@login_required
def xlsx_export():
    ms = metrics()
    with connect() as c:
        rows = c.execute("SELECT payload FROM monthly_records ORDER BY id").fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "Monthly Data"
    ws.append(["Month"] + [m["name"] for m in ms])
    for r in rows:
        p = json.loads(r["payload"])
        ws.append([p["month"]] + [p.get(m["name"], 0) for m in ms])
    for x in ws[1]:
        x.font = Font(bold=True, color="FFFFFF")
        x.fill = PatternFill("solid", fgColor="14243A")
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return send_file(bio, as_attachment=True, download_name="safety_performance_export.xlsx")

init_db()

if __name__ == "__main__":
   
    port = int(os.environ.get("PORT", 5055))
    host = "0.0.0.0" if (os.environ.get("RENDER") or os.environ.get("PORT")) else "127.0.0.1"
    app.run(host=host, port=port, debug=False)
