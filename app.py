from flask import Flask, render_template, request, jsonify, send_file, session, redirect, url_for
import json, os, sqlite3, io, csv, re
from datetime import datetime, timedelta
from functools import wraps
from urllib.parse import urlparse
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "safety-performance-dashboard-dev-key")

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


def get_current_user():
    user_id = session.get("user_id")
    if not user_id:
        return None
    with connect() as c:
        
        row = c.execute(
            "SELECT id, username, full_name, email FROM users WHERE id=?",
            (user_id,)
        ).fetchone()
    if not row:
        session.pop("user_id", None)
        return None
    return dict(row) if isinstance(row, sqlite3.Row) else {
        "id": row["id"],
        "username": row["username"],
        "full_name": row["full_name"],
        "email": row["email"]
    }


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if get_current_user() is None:
            return redirect(url_for("login", next=request.full_path if request.full_path != "/" else None))
        return view(*args, **kwargs)
    return wrapped





def init_db():
    with open(SEED, encoding="utf-8") as f:
        seed = json.load(f)

    with connect() as c:
        if c.is_pg:
            c.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id SERIAL PRIMARY KEY,
                    username TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    full_name TEXT,
                    email TEXT
                )
            """)
            c.execute("""
                CREATE TABLE IF NOT EXISTS monthly_records (
                    id SERIAL PRIMARY KEY,
                    month TEXT UNIQUE NOT NULL,
                    payload TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
            """)
        else:
            c.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT UNIQUE NOT NULL,
                    password_hash TEXT NOT NULL,
                    full_name TEXT,
                    email TEXT
                )
            """)
            c.execute("""
                CREATE TABLE IF NOT EXISTS monthly_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    month TEXT UNIQUE NOT NULL,
                    payload TEXT NOT NULL,
                    updated_at TEXT NOT NULL
                )
            """)

        _migrate_users_table(c)

        for rec in seed["records"]:
            c.execute("""
                INSERT INTO monthly_records
                (month, payload, updated_at)
                VALUES (?, ?, ?)
                ON CONFLICT(month) DO NOTHING
            """, (
                rec["month"],
                json.dumps(rec),
                datetime.now().isoformat(timespec="seconds")
            ))



@app.route("/")
@login_required
def index():
    user = get_current_user()
    return render_template(
        "index.html",
        metrics=metrics(),
        current_user=user["username"],
        current_user_name=user["full_name"]
    )


@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        full_name = request.form.get("full_name", "").strip()
        email = request.form.get("email", "").strip()
        password = request.form.get("password", "")

        if not username or not password:
            return render_template("register.html", error="Username and password are required.")

        if len(password) < 8:
            return render_template("register.html", error="Password must be at least 8 characters.")

        try:
            password_hash = generate_password_hash(password)
            with connect() as c:
                c.execute("""
                    INSERT INTO users (username, password_hash, full_name, email)
                    VALUES (?, ?, ?, ?)
                """, (username, password_hash, full_name, email))

            return redirect(url_for("login"))

        except Exception:
            return render_template("register.html", error="Username may already exist. Please try another.")

    return render_template("register.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        with connect() as c:
            user = c.execute("""
                SELECT id, username, password_hash
                FROM users
                WHERE username = ?
            """, (username,)).fetchone()

        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            return redirect(request.args.get("next") or url_for("index"))

        return render_template("login.html", error="Invalid username or password.")

    return render_template("login.html")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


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
