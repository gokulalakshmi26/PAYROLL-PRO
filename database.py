# database.py — Central PostgreSQL connection module
# All modules import helpers from here. No SQLite anywhere.

import os
from dotenv import load_dotenv

load_dotenv(
    dotenv_path=os.path.join(os.path.dirname(__file__), ".env"),
    override=True
)
import psycopg2
import psycopg2.extras
from psycopg2.pool import ThreadedConnectionPool
from flask import g

DB_CONFIG = {
    "host": os.getenv("DB_HOST", "127.0.0.1"),
    "port": os.getenv("DB_PORT", "5432"),
    "database": os.getenv("DB_NAME", "payrollpro"),
    "user": os.getenv("DB_USER", "payroll_app"),
    "password": os.getenv("DB_PASSWORD", "PayrollApp@123"),
}

_pool: ThreadedConnectionPool = None


def init_connection_pool():
    global _pool
    _pool = ThreadedConnectionPool(minconn=2, maxconn=10, **DB_CONFIG)
    print("[DB] PostgreSQL connection pool created")


def get_db():
    if "db" not in g:
        conn = _pool.getconn()
        conn.autocommit = False
        g.db = conn
    return g.db


def close_db(_error=None):
    conn = g.pop("db", None)
    if conn is not None:
        _pool.putconn(conn)


def get_bg_db():
    """Standalone connection for background threads (not Flask g)."""
    conn = psycopg2.connect(**DB_CONFIG)
    conn.autocommit = False
    return conn


def db_fetchone(query: str, params=None):
    db  = get_db()
    cur = db.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    cur.execute(query, params or ())
    row = cur.fetchone()
    cur.close()
    return dict(row) if row else None


def db_fetchall(query: str, params=None):
    db  = get_db()
    cur = db.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    cur.execute(query, params or ())
    rows = cur.fetchall()
    cur.close()
    return [dict(r) for r in rows]


def db_execute(query: str, params=None, returning: bool = False):
    db  = get_db()
    cur = db.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    cur.execute(query, params or ())
    result = None
    if returning:
        row    = cur.fetchone()
        result = dict(row) if row else None
    db.commit()
    cur.close()
    return result


# ── Audit trail (Usage History) ─────────────────────────────────────────────
# Central, event-driven writer for the `audit_log` table (schema created in
# Modules/module_1_auth.py's init_db(); read back by
# Modules/module_10_aduittail.py's /api/usage-history for the Profile
# Floating Page -> Usage History view).
#
# IMPORTANT: call this only AFTER an action has actually happened -- a
# successful upload, a completed calculation, a failed validation -- never
# on mere UI interaction such as selecting a file or opening a form. Every
# call site decides success vs failure for itself via `status`.
#
# This function must never break the feature it is observing: any failure
# to write the audit row (DB hiccup, missing table on first boot, etc.) is
# swallowed and only printed, not raised.
def log_audit_event(action, module=None, file_name=None, status="Success",
                     description="", username=None, role=None, user_id=None,
                     ip_address=None):
    try:
        from flask import g, request, has_request_context

        in_request = has_request_context()

        if username is None or role is None or user_id is None:
            current = None
            if in_request:
                current = getattr(g, "current_user", None)
            if current is not None:
                username = username or getattr(current, "username", None)
                role     = role     or getattr(current, "role", None)
                if user_id is None:
                    user_id = getattr(current, "id", None)

        if ip_address is None and in_request:
            ip_address = request.headers.get("X-Forwarded-For", request.remote_addr)

        session_info = None
        if in_request:
            session_info = (request.headers.get("User-Agent", "") or "")[:255]

        username = username or "System"

        query = (
            "INSERT INTO audit_log"
            " (user_id, username, role, action, module, file_name,"
            "  status, description, ip_address, session_info)"
            " VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)"
        )
        params = (
            user_id, username, role, action, module, file_name,
            status, description, ip_address, session_info,
        )

        if in_request:
            # Inside a Flask request -- reuse the per-request pooled connection.
            db  = get_db()
            cur = db.cursor()
            cur.execute(query, params)
            db.commit()
            cur.close()
        else:
            # Background thread (e.g. the payroll job worker) -- Flask `g`
            # is not available there, so open a standalone connection.
            conn = get_bg_db()
            try:
                cur = conn.cursor()
                cur.execute(query, params)
                conn.commit()
                cur.close()
            finally:
                conn.close()
    except Exception as exc:
        print(f"[AUDIT] Failed to record event '{action}': {exc}")


if __name__ == "__main__":
    try:
        conn = psycopg2.connect(**DB_CONFIG)
        print("SUCCESS: Connected to PostgreSQL")
        conn.close()
    except Exception as e:
        print("ERROR:", e)