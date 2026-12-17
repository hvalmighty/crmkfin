"""Simple CRM: prospects & clients, Excel import/export, funnel reports,
weekly e-mail reminders, secure login with an admin who controls users/settings.

Run (dev):   python app.py
Run (prod):  gunicorn -c gunicorn.conf.py app:app
"""
import html as htmllib
import io
import json
import logging
import os
import re
import secrets
import smtplib
import sqlite3
import sys
import threading
import time
from datetime import date, datetime, timedelta, timezone
from email.message import EmailMessage
from functools import wraps
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit
from zoneinfo import ZoneInfo

from flask import (Flask, abort, flash, g, has_request_context, jsonify, redirect, render_template, request,
                   send_file, session, url_for)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
import chat
from werkzeug.security import check_password_hash, generate_password_hash

log = logging.getLogger("crm")
logging.basicConfig(level=logging.INFO)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ON_VERCEL = bool(os.environ.get("VERCEL"))


def clean_db_url(url):
    """Drop connection-string options libpq does not understand (e.g. Supabase's `supa`)."""
    p = urlsplit(url)
    q = [(k, v) for k, v in parse_qsl(p.query, keep_blank_values=True) if k != "supa"]
    return urlunsplit(p._replace(query=urlencode(q)))


# DATABASE_URL (or POSTGRES_URL, set by Vercel's Neon/Supabase integrations) -> PostgreSQL.
# Without it the app uses a local SQLite file (fine for a PC or a single server).
DATABASE_URL = clean_db_url(os.environ.get("DATABASE_URL") or os.environ.get("POSTGRES_URL") or "")
USE_PG = bool(DATABASE_URL)
if USE_PG:
    import psycopg
if ON_VERCEL and not USE_PG:
    raise RuntimeError("DATABASE_URL is not set. Vercel needs a hosted Postgres database "
                       "(add Neon from the Vercel Marketplace) - see README.")
DATA_DIR = os.environ.get("CRM_DATA_DIR") or os.path.join(BASE_DIR, "instance")
DB_PATH = os.path.join(DATA_DIR, "crm.db")
MAX_IMPORT_ROWS = int(os.environ.get("CRM_IMPORT_MAX_ROWS", "5000"))
LIKE_OP = "ILIKE" if USE_PG else "LIKE"
TZ = ZoneInfo(os.environ.get("CRM_TIMEZONE", "Asia/Kolkata"))

STAGES = ["Lead", "Qualified", "Proposal", "Negotiation", "Lost"]
OPEN_STAGES = STAGES[:-1]
DEFAULT_PROB = {"Lead": 10, "Qualified": 25, "Proposal": 50, "Negotiation": 75, "Lost": 0}
STAGE_SYNONYMS = {
    "new": "Lead", "cold": "Lead", "qualification": "Qualified", "qualify": "Qualified",
    "proposal sent": "Proposal", "quote": "Qualified" if False else "Proposal",
    "quotation": "Proposal", "negotiating": "Negotiation", "closed lost": "Lost",
    "dropped": "Lost",
}
DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
PAGE_SIZE = 25
MAX_LOCK_ATTEMPTS = 5
LOCK_MINUTES = 15

SETTING_DEFAULTS = {
    "company_name": "QUEST FT",
    "currency": "₹",
    "fy_start_month": "1",           # 1 = calendar-year quarters, 4 = April-March FY
    "reminder_enabled": "1",
    "reminder_emails": "",
    "reminder_day": "0",             # Monday
    "reminder_hour": "9",
    "reminder_last_attempt": "",
    "reminder_last_sent": "",
    "reminder_status": "",
    "commission_split_sales": "50",      # % of the commission pool: sales / management / presales (sum = 100)
    "commission_split_presales": "30",
    "commission_split_mgmt": "20",
    "commission_default_pct": "5",       # pre-filled commission % on a new billing line
}

DEFAULT_PRODUCTS = ["mPower Wealth", "mPower Asset Management", "Pension admin", "RTA"]
OFFERING_TYPES = ["Product", "Service"]


def schema_statements():
    pk = "SERIAL PRIMARY KEY" if USE_PG else "INTEGER PRIMARY KEY AUTOINCREMENT"
    real = "DOUBLE PRECISION" if USE_PG else "REAL"
    uname = "TEXT NOT NULL" if USE_PG else "TEXT NOT NULL UNIQUE COLLATE NOCASE"
    stmts = [
        f"""CREATE TABLE IF NOT EXISTS users (
            id {pk},
            username {uname},
            email TEXT,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'user' CHECK (role IN ('admin','user')),
            active INTEGER NOT NULL DEFAULT 1,
            must_change INTEGER NOT NULL DEFAULT 1,
            pw_version INTEGER NOT NULL DEFAULT 0,
            failed_attempts INTEGER NOT NULL DEFAULT 0,
            locked_until TEXT,
            created_at TEXT NOT NULL,
            last_login TEXT)""",
        f"""CREATE TABLE IF NOT EXISTS records (
            id {pk},
            type TEXT NOT NULL CHECK (type IN ('prospect','client')),
            company TEXT NOT NULL,
            contact_name TEXT, email TEXT, phone TEXT, owner TEXT, source TEXT,
            presales_lead TEXT, region TEXT, product TEXT, offering_type TEXT,
            stage TEXT, probability INTEGER, expected_close TEXT,
            value {real}, value_usd {real},
            closed_date TEXT, closed_quarter TEXT,
            notes TEXT,
            created_at TEXT NOT NULL, updated_at TEXT NOT NULL,
            created_by INTEGER, updated_by INTEGER)""",
        "CREATE INDEX IF NOT EXISTS idx_records_type ON records(type)",
        "CREATE INDEX IF NOT EXISTS idx_records_company_lc ON records(lower(company))",
        "CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)",
        f"""CREATE TABLE IF NOT EXISTS products (
            id {pk},
            name {uname},
            active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL)""",
        f"""CREATE TABLE IF NOT EXISTS targets (
            id {pk},
            rep TEXT NOT NULL,
            fy INTEGER NOT NULL,
            quarter INTEGER NOT NULL,
            value_inr {real}, value_usd {real},
            updated_at TEXT NOT NULL)""",
        "CREATE UNIQUE INDEX IF NOT EXISTS idx_targets_key ON targets (lower(rep), fy, quarter)",
        f"""CREATE TABLE IF NOT EXISTS billings (
            id {pk},
            record_id INTEGER NOT NULL,
            invoice_ref TEXT,
            currency TEXT NOT NULL DEFAULT 'INR',
            billed_amount {real} NOT NULL,
            billed_date TEXT,
            collected_amount {real} NOT NULL DEFAULT 0,
            collected_date TEXT,
            commission_pct {real} NOT NULL DEFAULT 0,
            notes TEXT,
            created_at TEXT NOT NULL, updated_at TEXT NOT NULL)""",
        "CREATE INDEX IF NOT EXISTS idx_billings_record ON billings (record_id)",
        f"""CREATE TABLE IF NOT EXISTS billing_presales (
            id {pk},
            billing_id INTEGER NOT NULL,
            person TEXT NOT NULL,
            share_pct {real} NOT NULL)""",
        "CREATE INDEX IF NOT EXISTS idx_bps_billing ON billing_presales (billing_id)",
        f"""CREATE TABLE IF NOT EXISTS audit_log (
            id {pk},
            ts TEXT NOT NULL, username TEXT, action TEXT NOT NULL, detail TEXT)""",
    ]
    if USE_PG:
        stmts.append("CREATE UNIQUE INDEX IF NOT EXISTS idx_users_username_lc ON users (lower(username))")
        stmts.append("CREATE UNIQUE INDEX IF NOT EXISTS idx_products_name_lc ON products (lower(name))")
    return stmts

# --------------------------------------------------------------------------- helpers
def utcnow():
    return datetime.now(timezone.utc).replace(tzinfo=None, microsecond=0)


def iso(dt):
    return dt.isoformat(sep=" ")


def load_secret_key():
    key = os.environ.get("CRM_SECRET_KEY")
    if key:
        return key
    if ON_VERCEL:
        raise RuntimeError("CRM_SECRET_KEY environment variable must be set on Vercel "
                           "(any long random string).")
    os.makedirs(DATA_DIR, exist_ok=True)
    path = os.path.join(DATA_DIR, "secret.key")
    if not os.path.exists(path):
        try:
            fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            with os.fdopen(fd, "w") as f:
                f.write(secrets.token_hex(32))
        except FileExistsError:
            pass
    with open(path) as f:
        return f.read().strip()


class Row:
    """Row that supports row["col"], row[0], row.keys() and dict(row) - like sqlite3.Row."""
    __slots__ = ("_cols", "_vals")

    def __init__(self, cols, vals):
        self._cols, self._vals = cols, tuple(vals)

    def __getitem__(self, k):
        if isinstance(k, str):
            try:
                return self._vals[self._cols.index(k)]
            except ValueError:
                raise KeyError(k) from None
        return self._vals[k]

    def keys(self):
        return list(self._cols)

    def __iter__(self):
        return iter(self._vals)

    def __len__(self):
        return len(self._vals)


def _pg_row_factory(cursor):
    cols = [c.name for c in (cursor.description or [])]
    return lambda values: Row(cols, values)


class DB:
    """Thin wrapper so the rest of the code can use `?` placeholders on SQLite and PostgreSQL."""

    def __init__(self, conn, pooled=False):
        self.conn = conn
        self.pooled = pooled

    @staticmethod
    def _pg(sql):
        return sql.replace("%", "%%").replace("?", "%s")

    def execute(self, sql, params=()):
        if has_request_context():
            g.nq = getattr(g, "nq", 0) + 1
        if USE_PG:
            sql = self._pg(sql)
        return self.conn.execute(sql, params)

    def executemany(self, sql, rows):
        if USE_PG:
            with self.conn.cursor() as cur:
                cur.executemany(self._pg(sql), rows)
        else:
            self.conn.executemany(sql, rows)

    def commit(self):
        self.conn.commit()

    def rollback(self):
        self.conn.rollback()

    def close(self):
        if not self.pooled:
            self.conn.close()
            return
        if self.conn.autocommit:  # read-only request: no transaction was opened, nothing to end (saves 2 round trips)
            return
        try:                      # keep the connection for the next request, but end this request's transaction
            self.conn.rollback()
        except Exception:
            _tls.conn = None
            try:
                self.conn.close()
            except Exception:
                pass


_tls = threading.local()      # one reusable PostgreSQL connection per thread (web requests only)
IDLE_PING_SECONDS = 20


def _new_pg():
    """Open a PostgreSQL connection. Retries: a sleeping serverless DB (e.g. Neon free tier) can refuse the
    very first connection while it wakes up - that used to show up as a page that only loaded after a refresh."""
    last = None
    for delay in (0, 1.0, 2.5):
        if delay:
            time.sleep(delay)
        try:
            # prepare_threshold=None: works behind pgbouncer / Neon's pooled connection string.
            # keepalives + tcp_user_timeout: a socket that died while the serverless function was frozen fails in seconds
            # instead of hanging for minutes.
            return psycopg.connect(DATABASE_URL, row_factory=_pg_row_factory, prepare_threshold=None, connect_timeout=8,
                                   keepalives=1, keepalives_idle=10, keepalives_interval=3, keepalives_count=3, tcp_user_timeout=10000)
        except psycopg.OperationalError as e:
            last = e
    raise last


def connect(reuse=False, autocommit=False):
    """reuse=True (web requests): keep the PostgreSQL connection open between requests handled by the same
    warm instance, which saves the TCP + TLS + login round-trips on every page."""
    if USE_PG:
        if not reuse:
            return DB(_new_pg())
        c = getattr(_tls, "conn", None)
        if c is not None and not c.closed:
            if time.time() - getattr(_tls, "used", 0) > IDLE_PING_SECONDS:
                # A serverless function is frozen between requests, so the database (or a NAT in between) has usually dropped
                # the socket silently. Querying such a socket can hang for a very long time; opening a fresh one costs ~20 ms.
                try:
                    c.close()
                except Exception:
                    pass
                c = None
        else:
            c = None
        if c is None:
            c = _tls.conn = _new_pg()
        _tls.used = time.time()
        if c.autocommit != autocommit:
            try:
                c.autocommit = autocommit
            except Exception:         # a transaction was left open: end it, then switch
                c.rollback(); c.autocommit = autocommit
        return DB(c, pooled=True)
    os.makedirs(DATA_DIR, exist_ok=True)
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys=ON")
    conn.execute("PRAGMA journal_mode=WAL")
    return DB(conn)


def get_settings(conn):
    cfg = dict(SETTING_DEFAULTS)
    for r in conn.execute("SELECT key, value FROM settings"):
        if not r["key"].startswith("_"):
            cfg[r["key"]] = r["value"]
    return cfg


_cfg_cache = {"t": 0.0, "v": None}
CFG_TTL = 15      # seconds a warm instance re-uses the settings (saves one database round-trip per page)


def cached_settings(conn):
    if _cfg_cache["v"] is None or time.time() - _cfg_cache["t"] > CFG_TTL:
        _cfg_cache.update(v=get_settings(conn), t=time.time())
    return dict(_cfg_cache["v"])


def set_setting(conn, key, value):
    _cfg_cache["v"] = None
    conn.execute("INSERT INTO settings(key,value) VALUES(?,?) "
                 "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))


def audit(conn, username, action, detail=""):
    conn.execute("INSERT INTO audit_log(ts,username,action,detail) VALUES(?,?,?,?)",
                 (iso(utcnow()), username, action, detail[:500]))


def password_problem(pw, username=""):
    if len(pw) < 10:
        return "Password must be at least 10 characters."
    if not re.search(r"[A-Za-z]", pw) or not re.search(r"\d", pw):
        return "Password must contain at least one letter and one number."
    if username and pw.lower() == username.lower():
        return "Password must not be the same as the username."
    return None


NEW_RECORD_COLUMNS = {"presales_lead": "TEXT", "region": "TEXT", "product": "TEXT", "offering_type": "TEXT",
                      "value_usd": "DOUBLE PRECISION" if USE_PG else "REAL"}


def migrate(conn):
    """Add columns introduced after the first release to databases created earlier."""
    if USE_PG:
        have = {r[0] for r in conn.execute(
            "SELECT column_name FROM information_schema.columns "
            "WHERE table_name='records' AND table_schema=current_schema()")}
    else:
        have = {r["name"] for r in conn.execute("PRAGMA table_info(records)")}
    for col, typ in NEW_RECORD_COLUMNS.items():
        if col not in have:
            conn.execute(f"ALTER TABLE records ADD COLUMN {col} {typ}")


# Bump this whenever the schema / migrations / seed data change, so existing databases get upgraded once.
SCHEMA_VERSION = "2026-11-24.2"


def schema_is_current():
    """One cheap query on a cold start instead of ~20 setup statements."""
    conn = connect()
    try:
        r = conn.execute("SELECT value FROM settings WHERE key='_schema'").fetchone()
        return bool(r) and r["value"] == SCHEMA_VERSION
    except Exception:
        return False                    # table doesn't exist yet -> first run
    finally:
        try:
            conn.rollback()
        except Exception:
            pass
        conn.close()


def init_db():
    if schema_is_current():
        return
    conn = connect()
    if USE_PG:   # serialise concurrent cold starts
        conn.execute("SELECT pg_advisory_xact_lock(7242026)")
    for stmt in schema_statements():
        conn.execute(stmt)
    migrate(conn)
    for k, v in SETTING_DEFAULTS.items():
        conn.execute("INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO NOTHING", (k, v))
    if not conn.execute("SELECT 1 FROM products").fetchone():   # first run: seed the product master
        for nm in DEFAULT_PRODUCTS:
            conn.execute("INSERT INTO products(name,active,created_at) VALUES(?,1,?) ON CONFLICT DO NOTHING",
                         (nm, iso(utcnow())))
    # app was renamed from the original default name
    conn.execute("UPDATE settings SET value=? WHERE key='company_name' AND value='My CRM'", ("QUEST FT",))
    if not conn.execute("SELECT 1 FROM users").fetchone():
        username = os.environ.get("CRM_ADMIN_USER", "admin")
        pw = os.environ.get("CRM_ADMIN_PASSWORD")
        generated = pw is None
        if generated:
            pw = secrets.token_urlsafe(12)
        conn.execute(
            "INSERT INTO users(username,password_hash,role,must_change,created_at) VALUES(?,?,?,?,?)",
            (username, generate_password_hash(pw), "admin", 1, iso(utcnow())))
        audit(conn, "system", "admin_created", username)
        banner = "=" * 62
        print(f"\n{banner}\n  First run: admin account created\n  username: {username}\n"
              f"  password: {pw if generated else '(from CRM_ADMIN_PASSWORD)'}\n"
              f"  You must change the password at first login.\n{banner}\n",
              file=sys.stderr, flush=True)
    set_setting(conn, "_schema", SCHEMA_VERSION)
    conn.commit()
    conn.close()


# --------------------------------------------------------------------------- dates / quarters
DATE_FORMATS = ["%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%d-%b-%Y", "%d %b %Y",
                "%d %B %Y", "%d/%m/%y", "%d-%m-%y", "%b %d, %Y"]


def parse_date(v):
    if v in (None, ""):
        return None
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    if not s:
        return None
    s = s.split(" 00:00:00")[0]
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"unrecognised date '{s}' (use DD-MM-YYYY)")


def quarter_label(d, fy_start=1):
    if fy_start == 1:
        return f"{d.year}-Q{(d.month - 1) // 3 + 1}"
    q = ((d.month - fy_start) % 12) // 3 + 1
    fy_end = d.year + (1 if d.month >= fy_start else 0)
    return f"FY{fy_end - 1}-{str(fy_end)[-2:]} Q{q}"


def normalise_quarter_text(text, fy_start):
    """Tidy hand-typed quarters like 'Q3 2026' -> '2026-Q3' (calendar mode only)."""
    text = (text or "").strip()
    if not text or fy_start != 1:
        return text[:30] or None
    m = re.fullmatch(r"(?i)q([1-4])\W*(\d{4})", text) or None
    if m:
        return f"{m.group(2)}-Q{m.group(1)}"
    m = re.fullmatch(r"(?i)(\d{4})\W*q([1-4])", text)
    if m:
        return f"{m.group(1)}-Q{m.group(2)}"
    return text[:30]


# --------------------------------------------------------------------------- record parsing
def clean_text(v, maxlen=500):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s[:maxlen] if s else None


def parse_stage(v):
    s = clean_text(v)
    if not s:
        return "Lead"
    low = s.lower()
    for st in STAGES:
        if st.lower() == low:
            return st
    if low in STAGE_SYNONYMS:
        return STAGE_SYNONYMS[low]
    raise ValueError(f"unknown stage '{s}' (use {', '.join(STAGES)})")


def parse_prob(v):
    if v in (None, ""):
        return None
    if isinstance(v, str):
        s = v.strip().rstrip("%").strip()
        if not s:
            return None
        n = float(s)
        pct = n
    else:
        n = float(v)
        pct = n * 100 if 0 < n <= 1 else n   # Excel % cells arrive as 0.6
    if not 0 <= pct <= 100:
        raise ValueError("probability must be between 0 and 100")
    return int(round(pct))


def parse_money(v):
    if v in (None, ""):
        return None
    if isinstance(v, str):
        raw = v.strip()
        if raw.lower() in ("", "-", "--", "—", "n/a", "na", "nil", "tbd", "none"):
            return None   # common ways of writing "no amount"
        s = re.sub(r"[^\d.\-]", "", raw)
        if not re.search(r"\d", s):
            raise ValueError("not a number")   # e.g. "abc" - don't silently drop it
        v = s
    n = float(v)
    if n < 0:
        raise ValueError("value cannot be negative")
    return round(n, 2)


EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def normalize(raw, kind, fy_start=1):
    """Validate/clean one record. Returns (data, errors)."""
    errors = []
    d = {"type": kind}
    d["company"] = clean_text(raw.get("company"), 200)
    if not d["company"]:
        errors.append("Company is required")
    d["contact_name"] = clean_text(raw.get("contact_name"), 120)
    d["owner"] = clean_text(raw.get("owner"), 80)
    d["presales_lead"] = clean_text(raw.get("presales_lead"), 80)
    d["region"] = clean_text(raw.get("region"), 80)
    d["source"] = clean_text(raw.get("source"), 80)
    d["product"] = clean_text(raw.get("product"), 120)
    ot = clean_text(raw.get("offering_type"), 40)
    if ot:
        ot_norm = {"product": "Product", "products": "Product", "service": "Service", "services": "Service"}.get(ot.lower())
        if not ot_norm:
            errors.append(f"Product / Service must be 'Product' or 'Service' (got '{ot}')")
        ot = ot_norm
    d["offering_type"] = ot
    d["notes"] = clean_text(raw.get("notes"), 2000)
    email = clean_text(raw.get("email"), 200)
    if email and not EMAIL_RE.match(email):
        errors.append(f"invalid email '{email}'")
        email = None
    d["email"] = email.lower() if email else None
    phone = clean_text(raw.get("phone"), 30)
    if phone and len(re.findall(r"\d", phone)) < 5:
        errors.append(f"invalid phone '{phone}'")
        phone = None
    d["phone"] = phone

    def safe(fn, field, label):
        try:
            return fn(raw.get(field))
        except (ValueError, TypeError) as e:
            msg = str(e)
            errors.append(f"{label}: {msg}" if not msg.startswith("could not") else f"{label}: not a number")
            return None

    d["value"] = safe(parse_money, "value", "Value (INR)")
    d["value_usd"] = safe(parse_money, "value_usd", "Value (USD)")
    if kind == "prospect":
        d["stage"] = safe(parse_stage, "stage", "Stage") or "Lead"
        prob = safe(parse_prob, "probability", "Probability")
        d["probability"] = prob if prob is not None else DEFAULT_PROB[d["stage"]]
        d["expected_close"] = safe(parse_date, "expected_close", "Expected close date")
        d["closed_date"] = d["closed_quarter"] = None
    else:
        d["stage"] = d["probability"] = d["expected_close"] = None
        cd = safe(parse_date, "closed_date", "Closed date")
        d["closed_date"] = cd
        if cd:
            d["closed_quarter"] = quarter_label(cd, fy_start)
        else:
            d["closed_quarter"] = normalise_quarter_text(clean_text(raw.get("closed_quarter"), 30), fy_start)
            if not d["closed_quarter"] and "Closed date" not in " ".join(errors):
                errors.append("Closed date or closed quarter is required for a client")
    for k in ("expected_close", "closed_date"):
        if d.get(k):
            d[k] = d[k].isoformat()
    return d, errors


COLS = ["type", "company", "contact_name", "email", "phone", "owner", "presales_lead", "region",
        "product", "offering_type", "source", "stage",
        "probability", "expected_close", "value", "value_usd", "closed_date", "closed_quarter", "notes"]


INSERT_SQL = (f"INSERT INTO records ({','.join(COLS)},created_at,updated_at,created_by,updated_by) "
              f"VALUES ({','.join('?' * len(COLS))},?,?,?,?)")
UPDATE_SQL = f"UPDATE records SET {','.join(c + '=?' for c in COLS)}, updated_at=?, updated_by=? WHERE id=?"


def insert_record(conn, d, uid):
    now = iso(utcnow())
    cur = conn.execute(INSERT_SQL + " RETURNING id", [d.get(c) for c in COLS] + [now, now, uid, uid])
    return cur.fetchone()[0]


def update_record(conn, rid, d, uid):
    conn.execute(UPDATE_SQL, [d.get(c) for c in COLS] + [iso(utcnow()), uid, rid])


# --------------------------------------------------------------------------- product master
def product_map(conn):
    """lower-case name -> canonical name, for every product in the master (active or not)."""
    return {r["name"].lower(): r["name"] for r in conn.execute("SELECT name FROM products")}


def active_products(conn):
    return [r["name"] for r in conn.execute("SELECT name FROM products WHERE active=1 ORDER BY lower(name)")]


def add_product(conn, name):
    conn.execute("INSERT INTO products(name,active,created_at) VALUES(?,1,?) ON CONFLICT DO NOTHING",
                 (name, iso(utcnow())))


# --------------------------------------------------------------------------- Excel import/export
HEADER_ALIASES = {
    "company": ["company", "company name", "customer", "customer name", "client", "client name",
                "organization", "organisation", "account", "account name", "name"],
    "contact_name": ["contact", "contact name", "contact person", "person"],
    "email": ["email", "email id", "e-mail", "email address", "mail id"],
    "phone": ["phone", "mobile", "phone number", "mobile number", "contact number"],
    "owner": ["owner", "sales owner", "account owner", "sales rep", "assigned to", "salesperson"],
    "source": ["source", "lead source"],
    "notes": ["notes", "remarks", "comments", "note"],
    "value": ["value", "deal value", "expected value", "amount", "deal size", "revenue",
              "order value", "deal amount",
              "value (inr)", "deal value (inr)", "expected value (inr)", "amount (inr)", "value inr",
              "deal value inr", "expected value inr", "amount inr", "inr", "inr value", "amount in inr",
              "value in inr", "expected value in inr", "deal value in inr", "₹"],
    "value_usd": ["value (usd)", "deal value (usd)", "expected value (usd)", "amount (usd)", "value usd",
                  "deal value usd", "expected value usd", "amount usd", "usd", "usd value", "amount in usd",
                  "value in usd", "expected value in usd", "deal value in usd", "$"],
    "type": ["type", "record type", "category"],
    "presales_lead": ["presales lead", "pre-sales lead", "pre sales lead", "presales", "pre-sales",
                      "presales owner", "presales engineer", "presales consultant", "presales resource",
                      "presales spoc", "pre-sales spoc", "presales name"],
    "product": ["product", "product name", "products", "product interested", "product / solution",
                "product/solution", "solution", "product or service name", "service name", "offering"],
    "offering_type": ["product / service", "product/service", "product or service", "product / service type",
                      "offering type", "product type", "service type", "product service", "prod / service",
                      "product-service"],
    "region": ["region", "country", "region/country", "region / country", "region or country",
               "country/region", "country / region", "geo", "geography", "territory", "location"],
}
PROSPECT_ALIASES = {
    "stage": ["stage", "pipeline stage", "status"],
    "probability": ["probability", "probability (%)", "probability %", "prob", "prob %",
                    "win probability", "chance"],
    "expected_close": ["expected close date", "expected closure date", "likely closure date",
                       "likely close date", "expected close", "closure date", "close date",
                       "expected date", "target close date"],
}
CLIENT_ALIASES = {
    "closed_date": ["closed date", "closure date", "close date", "date closed", "won date",
                    "date of closure", "closing date", "converted date"],
    "closed_quarter": ["closed quarter", "closure quarter", "quarter", "quarter of closure",
                       "closing quarter"],
}


def norm_header(h):
    return re.sub(r"\s+", " ", re.sub(r"[*:]", " ", str(h or ""))).strip().lower()


def map_headers(header, kind):
    aliases = dict(HEADER_ALIASES)
    if kind == "prospect":
        aliases.update(PROSPECT_ALIASES)
    elif kind == "client":
        aliases.update(CLIENT_ALIASES)
    else:  # mixed sheet: unambiguous aliases only
        aliases["stage"] = ["stage", "pipeline stage"]
        aliases["probability"] = PROSPECT_ALIASES["probability"]
        aliases["expected_close"] = ["expected close date", "expected closure date",
                                     "likely closure date", "likely close date", "expected close"]
        aliases["closed_date"] = ["closed date", "date closed", "won date", "date of closure",
                                  "closing date", "converted date"]
        aliases["closed_quarter"] = CLIENT_ALIASES["closed_quarter"]
    lookup = {}
    for field, names in aliases.items():
        for n in names:
            lookup.setdefault(n, field)
    colmap, seen = {}, set()
    for i, h in enumerate(header):
        field = lookup.get(norm_header(h))
        if field and field not in seen:
            colmap[i] = field
            seen.add(field)
    return colmap


def row_kind(v):
    s = (clean_text(v) or "").lower()
    if s in ("prospect", "prospects", "lead", "leads"):
        return "prospect"
    if s in ("client", "clients", "customer", "customers", "converted", "won"):
        return "client"
    return None


def import_workbook(conn, fileobj, fy_start, update_existing, dry_run, uid):
    wb = load_workbook(fileobj, read_only=True, data_only=True)
    res = {"created": 0, "updated": 0, "skipped": 0, "errors": [], "sheets": []}
    # One lookup up front + batched writes at the end: keeps imports fast on a remote database.
    known = {}
    for r in conn.execute("SELECT id, type, company, email FROM records"):
        known[(r["type"], (r["company"] or "").lower(), (r["email"] or "").lower())] = r["id"]
    inserts, updates, total_rows, limit_hit = [], [], 0, False
    pmap = product_map(conn)
    res["new_products"] = []
    now = iso(utcnow())
    for ws in wb.worksheets:
        name, low = ws.title, ws.title.lower()
        if low in ("instructions", "readme", "help", "notes"):
            continue
        kind = ("client" if ("client" in low or "customer" in low)
                else "prospect" if any(k in low for k in ("prospect", "lead", "pipeline")) else None)
        colmap, header_seen, stats = None, False, {"sheet": name, "rows": 0, "ok": 0}
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if row is None or all(c in (None, "") for c in row):
                continue
            if not header_seen:
                header_seen = True
                colmap = map_headers(row, kind)
                fields = set(colmap.values())
                if "company" not in fields:
                    res["errors"].append((name, idx, "No 'Company' column found - sheet skipped"))
                    break
                if kind is None and "type" not in fields:
                    res["errors"].append((name, idx, "Sheet name should contain 'Prospects' or "
                                                     "'Clients', or add a 'Type' column - sheet skipped"))
                    break
                continue
            if total_rows >= MAX_IMPORT_ROWS:
                res["errors"].append((name, idx, f"Row limit ({MAX_IMPORT_ROWS:,} per upload) reached - "
                                                 "remaining rows ignored; upload them in a second file"))
                limit_hit = True
                break
            stats["rows"] += 1
            total_rows += 1
            raw = {colmap[i]: row[i] for i in colmap if i < len(row)}
            k = kind or row_kind(raw.get("type"))
            if not k:
                res["errors"].append((name, idx, "Type must be Prospect or Client"))
                continue
            d, errs = normalize(raw, k, fy_start)
            if errs:
                res["errors"].append((name, idx, "; ".join(errs)))
                continue
            key = (k, d["company"].lower(), (d["email"] or "").lower())
            if key in known and (known[key] is None or not update_existing):
                pass
            elif d["product"]:      # use the master's spelling; unknown products are added to the master
                canon = pmap.get(d["product"].lower())
                if canon is None:
                    pmap[d["product"].lower()] = canon = d["product"]
                    res["new_products"].append(canon)
                d["product"] = canon
            if key in known:
                rid = known[key]
                if rid is None:
                    res["errors"].append((name, idx, "Duplicate of an earlier row in this file - skipped"))
                    continue
                if not update_existing:
                    res["skipped"] += 1
                    continue
                updates.append([d.get(c) for c in COLS] + [now, uid, rid])
                res["updated"] += 1
            else:
                inserts.append([d.get(c) for c in COLS] + [now, now, uid, uid])
                known[key] = None
                res["created"] += 1
            stats["ok"] += 1
        res["sheets"].append(stats)
        if limit_hit:
            break
    wb.close()
    if not dry_run:
        for nm in res["new_products"]:
            add_product(conn, nm)
        if inserts:
            conn.executemany(INSERT_SQL, inserts)
        if updates:
            conn.executemany(UPDATE_SQL, updates)
    return res


def xl_safe(v):
    """Neutralise spreadsheet formula injection on export."""
    if isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + v
    return v


HEAD_FILL = PatternFill("solid", fgColor="1F3A5F")
HEAD_FONT = Font(bold=True, color="FFFFFF")


def style_header(ws, widths):
    for c in ws[1]:
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = "B2"


PROSPECT_HEADERS = ["Company*", "Contact Name", "Email", "Phone", "Owner", "Presales Lead",
                    "Region / Country", "Product", "Product / Service", "Source", "Stage",
                    "Probability (%)", "Expected Close Date", "Expected Value (INR)", "Expected Value (USD)", "Notes"]
CLIENT_HEADERS = ["Company*", "Contact Name", "Email", "Phone", "Owner", "Presales Lead",
                  "Region / Country", "Product", "Product / Service", "Source",
                  "Closed Date", "Closed Quarter", "Deal Value (INR)", "Deal Value (USD)", "Notes"]


def build_template(products=()):
    wb = Workbook()
    info = wb.active
    info.title = "Instructions"
    lines = [
        "CRM import template",
        "",
        "Fill the 'Prospects' sheet for open opportunities and the 'Clients' sheet for converted customers.",
        "Keep the header row. Columns marked * are required. Delete nothing but the data rows you do not need.",
        "Amounts: put the rupee amount in the (INR) column and the dollar amount in the (USD) column. Either can be left blank; nothing is converted.",
        "Product: use one of the names in the Product master (admins manage it). A new name in the file is added to the master automatically.",
        "Product / Service: Product or Service.",
        "Region / Country and Presales Lead are free text - spell them the same way every time (India, UAE, USA...) so reports group correctly.",
        "",
        f"Prospects - Stage must be one of: {', '.join(STAGES)} (blank = Lead).",
        "Prospects - Probability is 0-100 (60 or 60% both work). Blank = default for the stage.",
        "Prospects - Expected Close Date: DD-MM-YYYY (e.g. 31-12-2026).",
        "Clients - give a Closed Date (the quarter is worked out automatically) OR a Closed Quarter like 2026-Q3.",
        "Existing records are matched on Company + Email and updated; others are added.",
        "Rows with problems are reported back and skipped; good rows are still imported.",
    ]
    for i, t in enumerate(lines, start=1):
        info.cell(row=i, column=1, value=t)
    info["A1"].font = Font(bold=True, size=14)
    info.column_dimensions["A"].width = 110
    ws = wb.create_sheet("Prospects")
    ws.append(PROSPECT_HEADERS)
    style_header(ws, [28, 22, 28, 16, 16, 18, 18, 24, 16, 16, 14, 14, 20, 20, 20, 40])
    dv = DataValidation(type="list", formula1='"' + ",".join(STAGES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("K2:K2000")
    for r in range(2, 2001):
        ws.cell(row=r, column=13).number_format = "DD-MM-YYYY"
    ws2 = wb.create_sheet("Clients")
    ws2.append(CLIENT_HEADERS)
    style_header(ws2, [28, 22, 28, 16, 16, 18, 18, 24, 16, 16, 16, 16, 18, 18, 40])
    for r in range(2, 2001):
        ws2.cell(row=r, column=11).number_format = "DD-MM-YYYY"
    plist = ",".join(products)
    for sheet in (ws, ws2):
        dvt = DataValidation(type="list", formula1='"Product,Service"', allow_blank=True)
        sheet.add_data_validation(dvt)
        dvt.add("I2:I2000")
        if products and len(plist) < 250:     # Excel limits inline lists to 255 characters
            dvp = DataValidation(type="list", formula1='"' + plist.replace('"', "") + '"', allow_blank=True,
                                 showErrorMessage=False)    # warn-free: new products may be typed
            sheet.add_data_validation(dvp)
            dvp.add("H2:H2000")
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


def build_export(conn):
    wb = Workbook()
    ws = wb.active
    ws.title = "Prospects"
    ws.append(PROSPECT_HEADERS)
    for r in conn.execute("SELECT * FROM records WHERE type='prospect' ORDER BY lower(company)"):
        ws.append([xl_safe(x) for x in (
            r["company"], r["contact_name"], r["email"], r["phone"], r["owner"], r["presales_lead"],
            r["region"], r["product"], r["offering_type"], r["source"], r["stage"], r["probability"],
            r["expected_close"], r["value"], r["value_usd"], r["notes"])])
    style_header(ws, [28, 22, 28, 16, 16, 18, 18, 24, 16, 16, 14, 14, 20, 20, 20, 40])
    ws2 = wb.create_sheet("Clients")
    ws2.append(CLIENT_HEADERS)
    for r in conn.execute("SELECT * FROM records WHERE type='client' ORDER BY lower(company)"):
        ws2.append([xl_safe(x) for x in (
            r["company"], r["contact_name"], r["email"], r["phone"], r["owner"], r["presales_lead"],
            r["region"], r["product"], r["offering_type"], r["source"], r["closed_date"], r["closed_quarter"],
            r["value"], r["value_usd"], r["notes"])])
    style_header(ws2, [28, 22, 28, 16, 16, 18, 18, 24, 16, 16, 16, 16, 18, 18, 40])
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# --------------------------------------------------------------------------- reporting
def funnel(conn):
    rows = {r["stage"]: r for r in conn.execute(
        "SELECT stage, COUNT(*) c, COALESCE(SUM(value),0) v, "
        "COALESCE(SUM(value*probability/100.0),0) w, COALESCE(SUM(value_usd),0) vu, "
        "COALESCE(SUM(value_usd*probability/100.0),0) wu FROM records "
        "WHERE type='prospect' GROUP BY stage")}
    out = []
    for st in OPEN_STAGES:
        r = rows.get(st)
        out.append({"stage": st, "count": r["c"] if r else 0,
                    "value": r["v"] if r else 0, "weighted": r["w"] if r else 0,
                    "value_usd": r["vu"] if r else 0, "weighted_usd": r["wu"] if r else 0})
    lost = rows.get("Lost")
    return out, (lost["c"] if lost else 0)


def dashboard_data(conn, cfg):
    """Funnel + overdue / upcoming lists (client and won-quarter totals come from analytics_data)."""
    stages, lost = funnel(conn)
    today = datetime.now(TZ).date()
    open_n = sum(s["count"] for s in stages)
    # one query for both lists: everything not yet closed with a date up to 30 days ahead
    rows = conn.execute(
        "SELECT * FROM records WHERE type='prospect' AND stage!='Lost' AND expected_close <= ? "
        "ORDER BY expected_close", ((today + timedelta(days=30)).isoformat(),)).fetchall()
    overdue = [r for r in rows if r["expected_close"] < today.isoformat()]
    upcoming = [r for r in rows if r["expected_close"] >= today.isoformat()]
    return {
        "stages": stages, "lost": lost, "open_n": open_n,
        "pipeline": sum(s["value"] for s in stages), "weighted": sum(s["weighted"] for s in stages),
        "pipeline_usd": sum(s["value_usd"] for s in stages), "weighted_usd": sum(s["weighted_usd"] for s in stages),
        "overdue": overdue, "upcoming": upcoming, "max_count": max([s["count"] for s in stages] + [1]),
    }


BREAKDOWN_FIELDS = ("region", "presales_lead", "product", "offering_type", "owner", "source")


def breakdown_rows(conn):
    """Load once, then pass to breakdown() as many times as needed (one query instead of one per grouping)."""
    return conn.execute("SELECT type, stage, value, value_usd, probability, " + ", ".join(BREAKDOWN_FIELDS)
                        + " FROM records").fetchall()


def breakdown(conn, field, rows=None):
    """Pipeline + client summary grouped by a free-text field, ignoring upper/lower-case differences."""
    assert field in BREAKDOWN_FIELDS
    groups = {}
    for r in (rows if rows is not None else breakdown_rows(conn)):
        label = (r[field] or "").strip()
        grp = groups.setdefault(label.lower(), {
            "names": {}, "open_n": 0, "open_value": 0.0, "weighted": 0.0, "open_value_usd": 0.0,
            "weighted_usd": 0.0, "clients": 0, "won_value": 0.0, "won_value_usd": 0.0, "lost": 0})
        if label:
            grp["names"][label] = grp["names"].get(label, 0) + 1
        inr, usd, prob = r["value"] or 0, r["value_usd"] or 0, (r["probability"] or 0) / 100
        if r["type"] == "client":
            grp["clients"] += 1
            grp["won_value"] += inr
            grp["won_value_usd"] += usd
        elif r["stage"] == "Lost":
            grp["lost"] += 1
        else:
            grp["open_n"] += 1
            grp["open_value"] += inr
            grp["open_value_usd"] += usd
            grp["weighted"] += inr * prob
            grp["weighted_usd"] += usd * prob
    out = []
    for key, grp in groups.items():
        decided = grp["clients"] + grp["lost"]
        out.append({"name": max(grp["names"], key=grp["names"].get) if grp["names"] else "(not set)",
                    "open_n": grp["open_n"], "open_value": grp["open_value"], "weighted": grp["weighted"],
                    "open_value_usd": grp["open_value_usd"], "weighted_usd": grp["weighted_usd"],
                    "clients": grp["clients"], "won_value": grp["won_value"],
                    "won_value_usd": grp["won_value_usd"], "lost": grp["lost"],
                    "win_rate": round(100 * grp["clients"] / decided) if decided else None,
                    "unset": key == ""})
    out.sort(key=lambda x: (x["unset"], -(x["open_value"] + x["won_value"]), x["name"].lower()))
    return out


def _num(v):
    return float(v or 0)


def group_series(items, field, top=8):
    """Open-pipeline totals grouped by a free-text field (case-insensitive) as chart arrays."""
    groups = {}
    for r in items:
        label = (r[field] or "").strip()
        gp = groups.setdefault(label.lower(), {"names": {}, "n": 0, "inr": 0.0, "usd": 0.0, "w_inr": 0.0, "w_usd": 0.0})
        if label:
            gp["names"][label] = gp["names"].get(label, 0) + 1
        p = (r["probability"] or 0) / 100
        gp["n"] += 1
        gp["inr"] += _num(r["value"])
        gp["usd"] += _num(r["value_usd"])
        gp["w_inr"] += _num(r["value"]) * p
        gp["w_usd"] += _num(r["value_usd"]) * p
    rows = [dict(gp, label=(max(gp["names"], key=gp["names"].get) if gp["names"] else "(not set)"), unset=(k == ""))
            for k, gp in groups.items()]
    ti, tu = sum(x["inr"] for x in rows) or 1, sum(x["usd"] for x in rows) or 1
    rows.sort(key=lambda x: (x["unset"], -(x["inr"] / ti + x["usd"] / tu), x["label"].lower()))
    if len(rows) > top:
        rest = rows[top - 1:]
        other = {"label": "Other", "n": 0, "inr": 0.0, "usd": 0.0, "w_inr": 0.0, "w_usd": 0.0, "unset": False}
        for x in rest:
            for k in ("n", "inr", "usd", "w_inr", "w_usd"):
                other[k] += x[k]
        rows = rows[:top - 1] + [other]
    return {"labels": [x["label"] for x in rows], "n": [x["n"] for x in rows],
            "inr": [round(x["inr"]) for x in rows], "usd": [round(x["usd"]) for x in rows],
            "w_inr": [round(x["w_inr"]) for x in rows], "w_usd": [round(x["w_usd"]) for x in rows]}


DQ_FIELDS = [("expected_close", "Likely closure date", True, False), ("owner", "Sales owner", True, True),
             ("presales_lead", "Presales lead", True, True), ("region", "Region / Country", True, True),
             ("product", "Product", True, True), ("offering_type", "Product / Service", True, True),
             ("value", "Amount (INR)", True, True), ("value_usd", "Amount (USD)", True, True),
             ("source", "Lead source", True, True), ("closed_date", "Closed date", False, True)]
MISSING_FIELDS = tuple(f[0] for f in DQ_FIELDS)


def analytics_data(conn, cfg):
    fy = int(cfg["fy_start_month"])
    today = datetime.now(TZ).date()
    now = utcnow()
    rows = conn.execute(
        "SELECT id, type, company, stage, probability, expected_close, value, value_usd, closed_date, closed_quarter, "
        "owner, source, region, presales_lead, product, offering_type, created_at, updated_at FROM records").fetchall()
    prospects = [r for r in rows if r["type"] == "prospect"]
    opens = [r for r in prospects if r["stage"] != "Lost"]
    lost = [r for r in prospects if r["stage"] == "Lost"]
    clients = [r for r in rows if r["type"] == "client"]

    def p(r): return (r["probability"] or 0) / 100
    def inr(r): return _num(r["value"])
    def usd(r): return _num(r["value_usd"])

    def age_days(r):
        try:
            return max((now - datetime.fromisoformat(r["updated_at"])).days, 0)
        except (TypeError, ValueError):
            return 0

    sums = lambda items: {"inr": sum(inr(r) for r in items), "usd": sum(usd(r) for r in items),
                          "w_inr": sum(inr(r) * p(r) for r in items), "w_usd": sum(usd(r) * p(r) for r in items), "n": len(items)}
    pipe = sums(opens)
    today_s = today.isoformat()
    overdue = [r for r in opens if r["expected_close"] and r["expected_close"] < today_s]
    stale = sorted([r for r in opens if age_days(r) >= 30], key=age_days, reverse=True)
    nodate = [r for r in opens if not r["expected_close"]]
    soon = [r for r in opens if r["expected_close"] and today_s <= r["expected_close"] <= (today + timedelta(days=30)).isoformat()]
    cur_q = quarter_label(today, fy)
    won_q = [c for c in clients if c["closed_quarter"] == cur_q]
    decided = len(clients) + len(lost)
    win_rate = round(100 * len(clients) / decided) if decided else None
    n_inr, n_usd = sum(1 for r in opens if r["value"]), sum(1 for r in opens if r["value_usd"])

    # ---- chart data
    stages = {"labels": OPEN_STAGES, "count": [], "inr": [], "usd": [], "w_inr": [], "w_usd": []}
    for st in OPEN_STAGES:
        s = sums([r for r in opens if r["stage"] == st])
        stages["count"].append(s["n"])
        for k in ("inr", "usd", "w_inr", "w_usd"):
            stages[k].append(round(s[k]))

    months = []
    y, m = today.year, today.month
    for i in range(6):
        months.append(date(y + (m - 1 + i) // 12, (m - 1 + i) % 12 + 1, 1))
    labels = ["Overdue"] + [d.strftime("%b %Y") for d in months] + ["Later", "No date"]
    fc = {k: [0.0] * len(labels) for k in ("inr", "usd", "w_inr", "w_usd", "count")}
    for r in opens:
        if not r["expected_close"]:
            i = len(labels) - 1
        else:
            d = date.fromisoformat(r["expected_close"])
            diff = (d.year - today.year) * 12 + d.month - today.month
            i = 0 if d < today else (1 + diff if diff <= 5 else len(labels) - 2)
        fc["count"][i] += 1
        fc["inr"][i] += inr(r)
        fc["usd"][i] += usd(r)
        fc["w_inr"][i] += inr(r) * p(r)
        fc["w_usd"][i] += usd(r) * p(r)
    forecast = {"labels": labels, **{k: [round(v) for v in vs] for k, vs in fc.items()}}

    wq = {}
    for c in clients:
        if c["closed_quarter"]:
            g = wq.setdefault(c["closed_quarter"], {"count": 0, "inr": 0.0, "usd": 0.0})
            g["count"] += 1
            g["inr"] += inr(c)
            g["usd"] += usd(c)
    qs = sorted(wq)[-8:]
    won = {"labels": qs, "count": [wq[q]["count"] for q in qs], "inr": [round(wq[q]["inr"]) for q in qs],
           "usd": [round(wq[q]["usd"]) for q in qs]}

    bands = [("0–25%", 0, 25), ("26–50%", 26, 50), ("51–75%", 51, 75), ("76–100%", 76, 100)]
    prob = {"labels": [b[0] for b in bands], "count": [], "inr": [], "usd": []}
    for _, lo, hi in bands:
        items = [r for r in opens if lo <= (r["probability"] or 0) <= hi]
        prob["count"].append(len(items))
        prob["inr"].append(round(sum(inr(r) for r in items)))
        prob["usd"].append(round(sum(usd(r) for r in items)))

    def band_counts(vals, edges, names):
        out = [0] * len(names)
        for v in vals:
            out[next((i for i, e in enumerate(edges) if v < e), len(edges))] += 1
        return {"labels": names, "count": out}
    size = {"inr": band_counts([inr(r) for r in opens if r["value"]], [1e5, 5e5, 1e6, 5e6],
                               ["< ₹1 L", "₹1–5 L", "₹5–10 L", "₹10–50 L", "₹50 L +"]),
            "usd": band_counts([usd(r) for r in opens if r["value_usd"]], [1e3, 5e3, 1e4, 5e4],
                               ["< $1K", "$1–5K", "$5–10K", "$10–50K", "$50K +"])}

    ml = []
    for i in range(5, -1, -1):
        mm = today.month - i
        ml.append(date(today.year + (mm - 1) // 12, (mm - 1) % 12 + 1, 1))
    key = lambda r: (r["created_at"] or "")[:7]
    added = {"labels": [d.strftime("%b %y") for d in ml],
             "prospects": [sum(1 for r in prospects if key(r) == d.strftime("%Y-%m")) for d in ml],
             "clients": [sum(1 for r in clients if key(r) == d.strftime("%Y-%m")) for d in ml]}

    br = [x for x in breakdown(conn, "region", rows) if x["clients"] + x["lost"] > 0][:8]
    winrate = {"labels": [x["name"] for x in br], "rate": [x["win_rate"] or 0 for x in br],
               "won": [x["clients"] for x in br], "lost": [x["lost"] for x in br]}

    region_s, source_s = group_series(opens, "region"), group_series(opens, "source")
    by_product = breakdown(conn, "product", rows)
    pw = [x for x in by_product if x["clients"] + x["lost"] > 0 and not x["unset"]][:8]
    prodwin = {"labels": [x["name"] for x in pw], "rate": [x["win_rate"] or 0 for x in pw],
               "won": [x["clients"] for x in pw], "lost": [x["lost"] for x in pw]}
    product_s = group_series(opens, "product")
    charts = {"product": product_s, "offering": group_series(opens, "offering_type"),
              "prodwon": group_series(clients, "product"), "prodwin": prodwin,"stages": stages, "forecast": forecast, "won": won, "prob": prob, "size": size, "added": added,
              "winrate": winrate, "region": region_s, "source": source_s,
              "presales": group_series(opens, "presales_lead"), "owner": group_series(opens, "owner")}

    # ---- lists
    def row(r, extra=None):
        d = {k: r[k] for k in ("id", "company", "stage", "probability", "expected_close", "value", "value_usd",
                               "region", "presales_lead", "owner", "product", "offering_type")}
        d.update(extra or {})
        return d
    top_inr = [row(r) for r in sorted([r for r in opens if r["value"]], key=inr, reverse=True)[:8]]
    top_usd = [row(r) for r in sorted([r for r in opens if r["value_usd"]], key=usd, reverse=True)[:8]]
    stale_rows = [row(r, {"days": age_days(r)}) for r in stale[:8]]

    dq = []
    for field, label, for_p, for_c in DQ_FIELDS:
        dq.append({"key": field, "label": label,
                   "p": sum(1 for r in opens if r[field] is None) if for_p else None,
                   "c": sum(1 for r in clients if r[field] is None) if for_c else None})

    # ---- plain-language highlights
    hi = []
    pct = lambda a, b: round(100 * a / b) if b else 0
    if pipe["n"]:
        use = "inr" if pipe["inr"] else "usd"
        hi.append(("info", f"Weighted forecast is {pct(pipe['w_' + use], pipe[use])}% of the open pipeline "
                           f"({fmt_amt(pipe['w_inr'], pipe['w_usd'])} of {fmt_amt(pipe['inr'], pipe['usd'])})."))
        vals = sorted((inr(r) if pipe["inr"] else usd(r) for r in opens), reverse=True)
        if len(vals) >= 4 and sum(vals):
            share = pct(sum(vals[:3]), sum(vals))
            hi.append(("warn" if share >= 50 else "info",
                       f"The top 3 deals make up {share}% of the open pipeline"
                       + (" – a few slipping would hurt the forecast." if share >= 50 else ".")))
        pv = product_s["inr"] if pipe["inr"] else product_s["usd"]
        prod = [(l, v) for l, v in zip(product_s["labels"], pv) if l not in ("(not set)", "Other")]
        if prod and sum(pv):
            l, v = max(prod, key=lambda x: x[1])
            hi.append(("info", f"{l} leads the open pipeline by product – {pct(v, sum(pv))}% of the total."))
        rv = region_s["inr"] if pipe["inr"] else region_s["usd"]
        reg = [(l, v) for l, v in zip(region_s["labels"], rv) if l not in ("(not set)", "Other")]
        if reg and sum(rv):
            l, v = max(reg, key=lambda x: x[1])
            hi.append(("info", f"{l} is the largest region – {pct(v, sum(rv))}% of the open pipeline."))
    if soon:
        s = sums(soon)
        hi.append(("good", f"{len(soon)} prospect(s) are due to close in the next 30 days – weighted {fmt_amt(s['w_inr'], s['w_usd'])}."))
    if overdue:
        s = sums(overdue)
        hi.append(("bad", f"{len(overdue)} open prospect(s) worth {fmt_amt(s['inr'], s['usd'])} are past their expected closure date."))
    if stale:
        hi.append(("warn", f"{len(stale)} open prospect(s) haven't been updated in 30+ days."))
    if nodate:
        hi.append(("warn", f"{len(nodate)} open prospect(s) have no expected closure date, so they are missing from the forecast."))
    if win_rate is not None:
        hi.append(("good" if win_rate >= 50 else "info", f"Win rate is {win_rate}% ({len(clients)} won vs {len(lost)} lost)."))

    return {
        "pipe": pipe, "open_n": len(opens), "n_inr": n_inr, "n_usd": n_usd,
        "avg_inr": pipe["inr"] / n_inr if n_inr else 0, "avg_usd": pipe["usd"] / n_usd if n_usd else 0,
        "won_q": sums(won_q), "cur_q": cur_q, "clients": sums(clients), "lost_n": len(lost), "win_rate": win_rate,
        "overdue_n": len(overdue), "stale_n": len(stale), "nodate_n": len(nodate),
        "by_product": by_product, "by_offering": breakdown(conn, "offering_type", rows),
        "charts": charts, "top_inr": top_inr, "top_usd": top_usd, "stale": stale_rows, "dq": dq, "highlights": hi,
    }


def distinct_values(field):
    """Existing values, used to suggest consistent spellings in the entry form."""
    assert field in ("region", "presales_lead", "owner", "source", "product")
    return [r[0] for r in g.db.execute(
        f"SELECT DISTINCT {field} FROM records WHERE {field} IS NOT NULL AND {field}<>'' ORDER BY 1")]


def product_choices(current=None):
    """Active products for dropdowns, plus the record's current value if it was since deactivated."""
    names = active_products(g.db)
    if current and current.lower() not in {n.lower() for n in names}:
        names.append(current)
    return names


def report_data(conn, cfg):
    fy = int(cfg["fy_start_month"])
    rows = breakdown_rows(conn)
    won = conn.execute(
        "SELECT COALESCE(closed_quarter,'(no quarter)') q, COUNT(*) c, COALESCE(SUM(value),0) v, "
        "COALESCE(SUM(value_usd),0) vu "
        "FROM records WHERE type='client' GROUP BY 1 ORDER BY 1 DESC").fetchall()
    forecast = {}
    for r in conn.execute("SELECT expected_close, value, value_usd, probability FROM records "
                          "WHERE type='prospect' AND stage!='Lost'"):
        if r["expected_close"]:
            q = quarter_label(date.fromisoformat(r["expected_close"]), fy)
        else:
            q = "(no date)"
        f = forecast.setdefault(q, {"q": q, "c": 0, "v": 0.0, "w": 0.0, "vu": 0.0, "wu": 0.0})
        f["c"] += 1
        f["v"] += r["value"] or 0
        f["w"] += (r["value"] or 0) * (r["probability"] or 0) / 100
        f["vu"] += r["value_usd"] or 0
        f["wu"] += (r["value_usd"] or 0) * (r["probability"] or 0) / 100
    by_owner = conn.execute(
        "SELECT COALESCE(owner,'(unassigned)') o, COUNT(*) c, COALESCE(SUM(value),0) v, "
        "COALESCE(SUM(value*probability/100.0),0) w, COALESCE(SUM(value_usd),0) vu, "
        "COALESCE(SUM(value_usd*probability/100.0),0) wu FROM records "
        "WHERE type='prospect' AND stage!='Lost' GROUP BY 1 ORDER BY 3 DESC").fetchall()
    by_source = conn.execute(
        "SELECT COALESCE(source,'(unknown)') s, "
        "SUM(CASE WHEN type='prospect' AND stage!='Lost' THEN 1 ELSE 0 END) p, "
        "SUM(CASE WHEN type='client' THEN 1 ELSE 0 END) c FROM records GROUP BY 1").fetchall()
    by_source = sorted(by_source, key=lambda r: (-(r["p"] + r["c"]), r["s"]))
    return {"won": won, "forecast": sorted(forecast.values(), key=lambda x: x["q"]),
            "by_owner": by_owner, "by_source": by_source,
            "by_region": breakdown(conn, "region", rows), "by_presales": breakdown(conn, "presales_lead", rows),
            "by_product": breakdown(conn, "product", rows), "by_offering": breakdown(conn, "offering_type", rows)}


# --------------------------------------------------------------------------- e-mail reminders
def smtp_configured():
    return bool(os.environ.get("SMTP_HOST") and os.environ.get("SMTP_FROM"))


def parse_emails(text):
    out = []
    for part in re.split(r"[,;\s]+", text or ""):
        if part and part not in out:
            out.append(part)
    return out


def send_email(recipients, subject, text, html_body):
    msg = EmailMessage()
    msg["Subject"], msg["From"], msg["To"] = subject, os.environ["SMTP_FROM"], ", ".join(recipients)
    msg.set_content(text)
    msg.add_alternative(html_body, subtype="html")
    host, port = os.environ["SMTP_HOST"], int(os.environ.get("SMTP_PORT", "587"))
    if os.environ.get("SMTP_SSL") == "1":
        server = smtplib.SMTP_SSL(host, port, timeout=30)
    else:
        server = smtplib.SMTP(host, port, timeout=30)
        if os.environ.get("SMTP_STARTTLS", "1") != "0":
            server.starttls()
    try:
        if os.environ.get("SMTP_USER"):
            server.login(os.environ["SMTP_USER"], os.environ.get("SMTP_PASSWORD", ""))
        server.send_message(msg)
    finally:
        try:
            server.quit()
        except Exception:
            pass


def fmt_date(s):
    try:
        return date.fromisoformat(s).strftime("%d %b %Y")
    except (TypeError, ValueError):
        return "-"


def indian_group(n):
    """12345678 -> '1,23,45,678' (lakh / crore grouping)."""
    s = str(abs(int(n)))
    if len(s) > 3:
        head, tail, parts = s[:-3], s[-3:], []
        while len(head) > 2:
            parts.insert(0, head[-2:])
            head = head[:-2]
        if head:
            parts.insert(0, head)
        s = ",".join(parts + [tail])
    return ("-" if n < 0 else "") + s


def fmt_money(v, cur="₹"):
    n = int(round(v or 0))
    return f"₹{indian_group(n)}" if cur == "₹" else f"{cur}{n:,}"


def _trim(x):
    return f"{x:.2f}".rstrip("0").rstrip(".")


def fmt_compact(v, cur="₹"):
    """Short form for KPI tiles: ₹1.25 Cr, ₹45.3 L, $1.2M, $12.5K."""
    v = float(v or 0)
    if cur == "₹":
        if v >= 1e7:
            return f"₹{_trim(v / 1e7)} Cr"
        if v >= 1e5:
            return f"₹{_trim(v / 1e5)} L"
        return fmt_money(v, "₹")
    if v >= 1e9:
        return f"${_trim(v / 1e9)}B"
    if v >= 1e6:
        return f"${_trim(v / 1e6)}M"
    if v >= 1e4:
        return f"${_trim(v / 1e3)}K"
    return fmt_money(v, "$")


def fmt_amt(inr, usd):
    parts = []
    if inr:
        parts.append(fmt_money(inr, "₹"))
    if usd:
        parts.append(fmt_money(usd, "$"))
    return " / ".join(parts) or "-"


def build_reminder(conn, cfg):
    today = datetime.now(TZ).date()
    cur = "₹"
    rows = conn.execute(
        "SELECT * FROM records WHERE type='prospect' AND stage!='Lost' "
        "ORDER BY CASE WHEN expected_close IS NULL THEN 1 ELSE 0 END, expected_close, lower(company)"
    ).fetchall()
    stages, _ = funnel(conn)
    e = htmllib.escape
    subject = f"Weekly prospect reminder - {len(rows)} open prospect(s) - {today.strftime('%d %b %Y')}"
    t = [f"{cfg['company_name']} - weekly prospect reminder ({today.strftime('%d %b %Y')})", "",
         "FUNNEL"]
    for s in stages:
        t.append(f"  {s['stage']:<12} {s['count']:>3}   {fmt_money(s['value'], cur)} / {fmt_money(s['value_usd'], '$')}   "
                 f"(weighted {fmt_money(s['weighted'], cur)} / {fmt_money(s['weighted_usd'], '$')})")
    t += ["", f"OPEN PROSPECTS ({len(rows)})"]
    h = [f"<h2 style='margin:0 0 8px'>{e(cfg['company_name'])} - weekly prospect reminder</h2>",
         f"<p style='color:#555'>{today.strftime('%A, %d %B %Y')}</p>",
         "<table cellpadding='6' cellspacing='0' style='border-collapse:collapse;font:14px Arial'>"
         "<tr style='background:#1f3a5f;color:#fff'><th align='left'>Stage</th><th>Count</th>"
         "<th align='right'>Value (INR)</th><th align='right'>Weighted (INR)</th>"
         "<th align='right'>Value (USD)</th><th align='right'>Weighted (USD)</th></tr>"]
    for s in stages:
        h.append(f"<tr style='border-bottom:1px solid #ddd'><td>{s['stage']}</td><td align='center'>{s['count']}</td>"
                 f"<td align='right'>{fmt_money(s['value'], cur)}</td><td align='right'>{fmt_money(s['weighted'], cur)}</td>"
                 f"<td align='right'>{fmt_money(s['value_usd'], '$')}</td><td align='right'>{fmt_money(s['weighted_usd'], '$')}</td></tr>")
    h.append("</table><h3 style='margin:20px 0 6px'>Open prospects</h3>"
             "<table cellpadding='6' cellspacing='0' style='border-collapse:collapse;font:13px Arial;width:100%'>"
             "<tr style='background:#1f3a5f;color:#fff'><th align='left'>Company</th><th align='left'>Contact</th>"
             "<th align='left'>Stage</th><th>Prob.</th><th align='left'>Expected close</th>"
             "<th align='right'>Value (INR / USD)</th><th align='left'>Owner</th><th align='left'>Presales</th>"
             "<th align='left'>Region</th><th align='left'>Product</th></tr>")
    for r in rows:
        flag = ""
        if r["expected_close"] and r["expected_close"] < today.isoformat():
            flag = " [OVERDUE]"
        elif not r["expected_close"]:
            flag = " [no date]"
        t.append(f"  - {r['company']} | {r['contact_name'] or '-'} | {r['stage']} | {r['probability']}% | "
                 f"{fmt_date(r['expected_close'])}{flag} | {fmt_amt(r['value'], r['value_usd'])} | {r['owner'] or '-'} | "
                 f"presales: {r['presales_lead'] or '-'} | {r['region'] or '-'} | "
                 f"{r['product'] or '-'}{' (' + r['offering_type'] + ')' if r['offering_type'] else ''}")
        color = "#b42318" if "OVERDUE" in flag else "#333"
        h.append(f"<tr style='border-bottom:1px solid #eee;color:{color}'><td>{e(r['company'])}</td>"
                 f"<td>{e(r['contact_name'] or '-')}</td><td>{e(r['stage'])}</td><td align='center'>{r['probability']}%</td>"
                 f"<td>{fmt_date(r['expected_close'])}{e(flag)}</td><td align='right'>{fmt_amt(r['value'], r['value_usd'])}</td>"
                 f"<td>{e(r['owner'] or '-')}</td><td>{e(r['presales_lead'] or '-')}</td>"
                 f"<td>{e(r['region'] or '-')}</td>"
                 f"<td>{e(r['product'] or '-')}{e(' (' + r['offering_type'] + ')') if r['offering_type'] else ''}</td></tr>")
    if not rows:
        t.append("  No open prospects.")
        h.append("<tr><td colspan='10'>No open prospects.</td></tr>")
    h.append("</table><p style='color:#888;font-size:12px'>Sent automatically by your CRM.</p>")
    return subject, "\n".join(t), "".join(h)


def send_reminder_now(conn):
    cfg = get_settings(conn)
    recipients = parse_emails(cfg["reminder_emails"])
    if not recipients:
        raise RuntimeError("No reminder e-mail address is set.")
    if not smtp_configured():
        raise RuntimeError("SMTP is not configured on the server (see README).")
    subject, text, html_body = build_reminder(conn, cfg)
    send_email(recipients, subject, text, html_body)
    return len(recipients)


def maybe_send_weekly(conn, ignore_hour=False):
    cfg = get_settings(conn)
    if cfg["reminder_enabled"] != "1" or not parse_emails(cfg["reminder_emails"]):
        return
    now = datetime.now(TZ)
    if now.weekday() != int(cfg["reminder_day"]):
        return
    if not ignore_hour and now.hour < int(cfg["reminder_hour"]):
        return
    today = now.date().isoformat()
    if cfg["reminder_last_attempt"] == today:
        return
    set_setting(conn, "reminder_last_attempt", today)
    conn.commit()
    stamp = now.strftime("%d %b %Y %H:%M")
    try:
        n = send_reminder_now(conn)
        set_setting(conn, "reminder_last_sent", today)
        set_setting(conn, "reminder_status", f"Sent {stamp} to {n} recipient(s)")
        audit(conn, "system", "reminder_sent", f"{n} recipient(s)")
    except Exception as exc:  # network / auth problems must not kill the scheduler
        log.exception("weekly reminder failed")
        set_setting(conn, "reminder_status", f"FAILED {stamp}: {str(exc)[:200]}")
        audit(conn, "system", "reminder_failed", str(exc)[:200])
    conn.commit()


def scheduler_loop():
    while True:
        try:
            conn = connect()
            try:
                maybe_send_weekly(conn)
            finally:
                conn.close()
        except Exception:
            log.exception("scheduler error")
        time.sleep(60)


_scheduler_lock = threading.Lock()
_scheduler_started = False


def start_scheduler():
    global _scheduler_started
    if ON_VERCEL or os.environ.get("CRM_DISABLE_SCHEDULER") == "1":
        return   # serverless: Vercel Cron calls /api/cron/reminders instead
    with _scheduler_lock:
        if _scheduler_started:
            return
        _scheduler_started = True
        threading.Thread(target=scheduler_loop, daemon=True, name="reminders").start()
        log.info("Weekly reminder scheduler started")


# --------------------------------------------------------------------------- Flask app
app = Flask(__name__, static_folder="public", static_url_path="")
app.config.update(
    SECRET_KEY=load_secret_key(),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("CRM_SECURE_COOKIES") == "1" or ON_VERCEL,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=int(os.environ.get("CRM_SESSION_HOURS", "8"))),
    MAX_CONTENT_LENGTH=4 * 1024 * 1024,   # Vercel rejects bodies over 4.5 MB
)
_inited = False


def apply_admin_reset():
    """Locked out? Set CRM_ADMIN_RESET_PASSWORD (and optionally CRM_ADMIN_USER) in the environment and redeploy: the admin's
    password is set to that value ONCE (it is remembered by a fingerprint, so later restarts do not overwrite a password the admin
    has since changed), the account is unlocked and a password change is forced at the next sign-in. Remove the variable afterwards."""
    pw = os.environ.get("CRM_ADMIN_RESET_PASSWORD")
    if not pw:
        return
    username = os.environ.get("CRM_ADMIN_USER", "admin")
    import hashlib
    fp = hashlib.sha256(f"{username.lower()}\0{pw}".encode()).hexdigest()
    conn = connect()
    try:
        r = conn.execute("SELECT value FROM settings WHERE key='_admin_reset'").fetchone()
        if r and r["value"] == fp:
            return
        problem = password_problem(pw, username)
        if problem:
            log.warning("CRM_ADMIN_RESET_PASSWORD ignored: %s", problem)
            return
        cur = conn.execute("UPDATE users SET password_hash=?, must_change=1, active=1, failed_attempts=0, locked_until=NULL, "
                           "pw_version=pw_version+1 WHERE lower(username)=lower(?)", (generate_password_hash(pw), username))
        if cur.rowcount:
            set_setting(conn, "_admin_reset", fp)
            audit(conn, username, "admin_password_reset", "via CRM_ADMIN_RESET_PASSWORD")
            log.warning("Password for '%s' was reset from CRM_ADMIN_RESET_PASSWORD - remove the variable now.", username)
        else:
            log.warning("CRM_ADMIN_RESET_PASSWORD: no user named '%s'", username)
        conn.commit()
    finally:
        conn.close()


def ensure_init():
    """Create tables / first admin once per process (lazily on Vercel, at startup elsewhere)."""
    global _inited
    if not _inited:
        init_db()
        apply_admin_reset()
        _inited = True


if not ON_VERCEL:
    ensure_init()


def csrf_token():
    if "_csrf" not in session:
        session["_csrf"] = secrets.token_urlsafe(32)
    return session["_csrf"]


app.jinja_env.globals.update(zip=zip, csrf_token=csrf_token, STAGES=STAGES, OPEN_STAGES=OPEN_STAGES,
                             DAYS=DAYS, DEFAULT_PROB=DEFAULT_PROB, ON_VERCEL=ON_VERCEL,
                             ASSET_V=(os.environ.get("VERCEL_GIT_COMMIT_SHA") or "3")[:8],
                             distinct=lambda f: distinct_values(f),
                             product_choices=lambda cur=None: product_choices(cur),
                             OFFERING_TYPES=OFFERING_TYPES, chat_ready=lambda: chat.config() is not None)


@app.template_filter("fdate")
def _fdate(s):
    return fmt_date(s)


@app.template_filter("money")
def _money(v):
    return fmt_money(v, "₹")


@app.template_filter("usd")
def _usd(v):
    return fmt_money(v, "$")


@app.template_filter("inr_c")
def _inr_c(v):
    return fmt_compact(v, "₹")


@app.template_filter("usd_c")
def _usd_c(v):
    return fmt_compact(v, "$")


@app.before_request
def before():
    if request.endpoint == "static":
        return
    if request.method == "POST":
        sent = request.form.get("_csrf", "")
        if not sent or not secrets.compare_digest(sent, session.get("_csrf", "")):
            abort(400)
    g.t0 = time.perf_counter(); g.nq = 0
    ensure_init()
    g.t_init = time.perf_counter()
    # Plain page views run in autocommit mode on PostgreSQL: no BEGIN / ROLLBACK round trips to a remote database.
    g.db = connect(reuse=True, autocommit=request.method in ("GET", "HEAD"))
    g.t_conn = time.perf_counter()
    g.cfg = cached_settings(g.db)
    g.user = None
    uid = session.get("uid")
    if uid:
        u = g.db.execute("SELECT * FROM users WHERE id=? AND active=1", (uid,)).fetchone()
        if u and session.get("pwv") == u["pw_version"]:
            g.user = u
        else:
            session.clear()


@app.teardown_request
def close_db(_exc):
    db = g.pop("db", None)
    if db is not None:
        db.close()


@app.after_request
def secure_headers(resp):
    resp.headers["X-Content-Type-Options"] = "nosniff"
    resp.headers["X-Frame-Options"] = "DENY"
    resp.headers["Referrer-Policy"] = "same-origin"
    resp.headers["Content-Security-Policy"] = (
        "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; "
        "frame-ancestors 'none'; form-action 'self'; base-uri 'self'")
    if request.endpoint != "static":
        resp.headers["Cache-Control"] = "no-store"
        t0 = getattr(g, "t0", None)
        if t0 is not None:        # visible in the browser's Network tab -> Timing; shows server time and DB round trips
            now = time.perf_counter(); ti, tc = getattr(g, "t_init", t0), getattr(g, "t_conn", t0)
            total = (now - t0) * 1000
            resp.headers["Server-Timing"] = (f'init;dur={(ti - t0) * 1000:.0f}, conn;dur={(tc - ti) * 1000:.0f}, '
                                             f'app;dur={total:.0f}, db;desc="{getattr(g, "nq", 0)} queries"')
            if total > 2500:          # shows up in the Vercel function logs: where the time went
                log.warning("slow request %s %s: %.0f ms (init %.0f, connect %.0f, %d queries)", request.method, request.full_path,
                            total, (ti - t0) * 1000, (tc - ti) * 1000, getattr(g, "nq", 0))
    if app.config["SESSION_COOKIE_SECURE"]:
        resp.headers["Strict-Transport-Security"] = "max-age=31536000; includeSubDomains"
    return resp


def safe_next(target):
    if target and target.startswith("/") and not target.startswith("//") and "\\" not in target:
        return target.rstrip("?")
    return None


def login_required(f):
    @wraps(f)
    def wrapper(*a, **k):
        if not g.user:
            nxt = request.full_path if request.method == "GET" else None
            return redirect(url_for("login", next=nxt))
        if g.user["must_change"] and request.endpoint not in ("change_password", "logout"):
            return redirect(url_for("change_password"))
        return f(*a, **k)
    return wrapper


def admin_required(f):
    @wraps(f)
    @login_required
    def wrapper(*a, **k):
        if g.user["role"] != "admin":
            abort(403)
        return f(*a, **k)
    return wrapper


for code, msg in {400: "Bad request or expired form - please go back and retry.",
                  403: "You do not have permission to do that.",
                  404: "Page not found.", 413: "File too large (limit 4 MB).",
                  500: "Something went wrong."}.items():
    app.register_error_handler(code, lambda e, code=code, msg=msg: (
        render_template("error.html", code=code, msg=msg), code))


# ---- auth
@app.route("/login", methods=["GET", "POST"])
def login():
    if g.user:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        pw = request.form.get("password", "")
        user = g.db.execute("SELECT * FROM users WHERE lower(username)=lower(?)", (username,)).fetchone()
        now = utcnow()
        locked = bool(user and user["locked_until"] and datetime.fromisoformat(user["locked_until"]) > now)
        ok = bool(user) and check_password_hash(user["password_hash"] if user else
                                                generate_password_hash("x"), pw)
        if user and ok and user["active"] and not locked:
            g.db.execute("UPDATE users SET failed_attempts=0, locked_until=NULL, last_login=? WHERE id=?",
                         (iso(now), user["id"]))
            audit(g.db, user["username"], "login")
            g.db.commit()
            session.clear()
            session.permanent = True
            session["uid"], session["pwv"] = user["id"], user["pw_version"]
            return redirect(safe_next(request.args.get("next")) or url_for("dashboard"))
        if locked:
            flash(f"Account temporarily locked after repeated failures. Try again in {LOCK_MINUTES} minutes "
                  "or ask your admin to unlock it.", "error")
        else:
            if user:
                attempts = user["failed_attempts"] + 1
                until = iso(now + timedelta(minutes=LOCK_MINUTES)) if attempts >= MAX_LOCK_ATTEMPTS else None
                g.db.execute("UPDATE users SET failed_attempts=?, locked_until=? WHERE id=?",
                             (0 if until else attempts, until, user["id"]))
                audit(g.db, user["username"], "login_failed")
                g.db.commit()
            flash("Invalid username or password.", "error")
    return render_template("login.html")


@app.route("/logout", methods=["POST"])
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/account/password", methods=["GET", "POST"])
@login_required
def change_password():
    if request.method == "POST":
        cur, new, new2 = (request.form.get(k, "") for k in ("current", "new", "new2"))
        problem = None
        if not check_password_hash(g.user["password_hash"], cur):
            problem = "Current password is incorrect."
        elif new != new2:
            problem = "New passwords do not match."
        elif new == cur:
            problem = "New password must be different from the current one."
        else:
            problem = password_problem(new, g.user["username"])
        if problem:
            flash(problem, "error")
        else:
            ver = g.user["pw_version"] + 1
            g.db.execute("UPDATE users SET password_hash=?, must_change=0, pw_version=? WHERE id=?",
                         (generate_password_hash(new), ver, g.user["id"]))
            audit(g.db, g.user["username"], "password_changed")
            g.db.commit()
            session["pwv"] = ver
            flash("Password updated.", "ok")
            return redirect(url_for("dashboard"))
    return render_template("change_password.html")


# ---- dashboard & reports
@app.route("/")
@login_required
def dashboard():
    return render_template("dashboard.html", d=dashboard_data(g.db, g.cfg), a=analytics_data(g.db, g.cfg))


@app.route("/analytics")
@login_required
def analytics():
    a, tv = analytics_data(g.db, g.cfg), target_view()
    a["charts"]["targets"] = tv["chart"]
    return render_template("analytics.html", a=a, tv=tv)


@app.route("/reports")
@login_required
def reports():
    return render_template("reports.html", d=dashboard_data(g.db, g.cfg), r=report_data(g.db, g.cfg), tv=target_view())


# ---- records
def form_values(rec=None):
    if rec is None:
        return {}
    return {k: rec[k] for k in rec.keys()}


@app.route("/records")
@login_required
def records():
    kind = "client" if request.args.get("type") == "client" else "prospect"
    q = request.args.get("q", "").strip()
    stage = request.args.get("stage", "")
    page = max(request.args.get("page", 1, type=int), 1)
    where, args = ["type=?"], [kind]
    if q:
        where.append("(" + " OR ".join(f"{c} {LIKE_OP} ?" for c in (
            "company", "contact_name", "email", "owner", "presales_lead", "region", "product")) + ")")
        args += [f"%{q}%"] * 7
    if kind == "prospect" and stage in STAGES:
        where.append("stage=?")
        args.append(stage)
    elif kind == "prospect" and stage == "open":
        where.append("stage!='Lost'")
    due = request.args.get("due", "") if kind == "prospect" else ""
    if due in ("overdue", "30"):
        td = datetime.now(TZ).date()
        where.append("stage!='Lost'")
        if due == "overdue":
            where.append("expected_close < ?"); args.append(td.isoformat())
        else:
            where.append("expected_close >= ? AND expected_close <= ?"); args += [td.isoformat(), (td + timedelta(days=30)).isoformat()]
    else:
        due = ""
    missing = request.args.get("missing", "")
    if missing in MISSING_FIELDS:
        where.append(f"{missing} IS NULL")
    else:
        missing = ""
    w = " AND ".join(where)
    total = g.db.execute(f"SELECT COUNT(*) FROM records WHERE {w}", args).fetchone()[0]
    order = ("CASE WHEN expected_close IS NULL THEN 1 ELSE 0 END, expected_close, lower(company)"
             if kind == "prospect" else "closed_date DESC NULLS LAST, lower(company)")
    pages = max((total + PAGE_SIZE - 1) // PAGE_SIZE, 1)
    page = min(page, pages)           # e.g. the last row of the last page was just deleted
    rows = g.db.execute(f"SELECT * FROM records WHERE {w} ORDER BY {order} LIMIT ? OFFSET ?",
                        args + [PAGE_SIZE, (page - 1) * PAGE_SIZE]).fetchall()
    return render_template("records.html", kind=kind, rows=rows, q=q, stage=stage, page=page,
                           pages=pages, total=total, today=datetime.now(TZ).date().isoformat(), missing=missing, due=due,
                           missing_label=dict((f[0], f[1]) for f in DQ_FIELDS).get(missing, ""))


def save_from_form(rid=None):
    kind = "client" if request.form.get("type") == "client" else "prospect"
    raw = {k: request.form.get(k) for k in
           ("company", "contact_name", "email", "phone", "owner", "presales_lead", "region", "product",
            "offering_type", "source",
            "stage", "probability",
            "expected_close", "value", "value_usd", "closed_date", "closed_quarter", "notes")}
    d, errors = normalize(raw, kind, int(g.cfg["fy_start_month"]))
    if d.get("product"):
        pm = product_map(g.db)
        canon = pm.get(d["product"].lower())
        keep = None
        if rid:
            old = g.db.execute("SELECT product FROM records WHERE id=?", (rid,)).fetchone()
            keep = (old["product"] or "").lower() if old else None
        active = {n.lower() for n in active_products(g.db)}
        if canon is None or (canon.lower() not in active and canon.lower() != keep):
            errors.append("Product: pick one from the list (an admin can add products under Product master)")
        else:
            d["product"] = canon
    if errors:
        for e in errors:
            flash(e, "error")
        return None, raw | {"type": kind}
    if rid:
        update_record(g.db, rid, d, g.user["id"])
        audit(g.db, g.user["username"], "record_updated", f"#{rid} {d['company']}")
    else:
        rid = insert_record(g.db, d, g.user["id"])
        audit(g.db, g.user["username"], "record_created", f"#{rid} {d['company']}")
    g.db.commit()
    return d, rid


def list_next():
    """Where to go back to after editing: the list page (with its filters and page number) the user came from.
    Only paths inside /records are accepted, so this cannot be used as an open redirect."""
    n = request.values.get("next", "")
    if n.startswith("/records") and not n.startswith("//") and "\\" not in n and not any(ch in n for ch in "\r\n"):
        return n
    return ""


@app.route("/records/new", methods=["GET", "POST"])
@login_required
def record_new():
    kind = "client" if request.values.get("type") == "client" else "prospect"
    if request.method == "POST":
        d, res = save_from_form()
        if d:
            flash(f"{d['company']} saved.", "ok")
            return redirect(url_for("records", type=d["type"]))
        return render_template("record_form.html", rec=res, kind=res["type"], is_new=True, next_url=list_next())
    return render_template("record_form.html", rec={"type": kind, "stage": "Lead", "probability": 10},
                           kind=kind, is_new=True, next_url=list_next())


@app.route("/records/<int:rid>/edit", methods=["GET", "POST"])
@login_required
def record_edit(rid):
    rec = g.db.execute("SELECT * FROM records WHERE id=?", (rid,)).fetchone()
    if not rec:
        abort(404)
    if request.method == "POST":
        d, res = save_from_form(rid)
        if d:
            flash(f"{d['company']} updated.", "ok")
            # stay on the same list page; if a prospect was converted it moves to the Clients list instead
            return redirect((list_next() if d["type"] == rec["type"] else "") or url_for("records", type=d["type"]))
        return render_template("record_form.html", rec=res | {"id": rid}, kind=res["type"], is_new=False,
                               next_url=list_next())
    data = form_values(rec)
    kind = rec["type"]
    if request.args.get("convert") == "1" and kind == "prospect":
        kind = data["type"] = "client"
        data["closed_date"] = datetime.now(TZ).date().isoformat()
    return render_template("record_form.html", rec=data, kind=kind, is_new=False, next_url=list_next(),
                           converting=request.args.get("convert") == "1")


@app.route("/records/<int:rid>/delete", methods=["POST"])
@admin_required
def record_delete(rid):
    rec = g.db.execute("SELECT type, company FROM records WHERE id=?", (rid,)).fetchone()
    if not rec:
        abort(404)
    g.db.execute("DELETE FROM billing_presales WHERE billing_id IN (SELECT id FROM billings WHERE record_id=?)", (rid,))
    g.db.execute("DELETE FROM billings WHERE record_id=?", (rid,))
    g.db.execute("DELETE FROM records WHERE id=?", (rid,))
    audit(g.db, g.user["username"], "record_deleted", f"#{rid} {rec['company']}")
    g.db.commit()
    flash(f"{rec['company']} deleted.", "ok")
    return redirect(list_next() or url_for("records", type=rec["type"]))


# ---- import / export
@app.route("/data", methods=["GET", "POST"])
@login_required
def data_page():
    result = None
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename:
            flash("Choose an Excel (.xlsx) file first.", "error")
        elif not f.filename.lower().endswith(".xlsx"):
            flash("Only .xlsx files are supported. In Excel use File > Save As > Excel Workbook.", "error")
        else:
            dry = request.form.get("dry_run") == "1"
            try:
                result = import_workbook(g.db, f.stream, int(g.cfg["fy_start_month"]),
                                         request.form.get("update_existing") == "1", dry, g.user["id"])
            except Exception as exc:
                g.db.rollback()
                log.warning("import failed: %s", exc)
                flash("Could not read that file - is it a valid .xlsx workbook?", "error")
            else:
                if dry:
                    g.db.rollback()
                else:
                    audit(g.db, g.user["username"], "import",
                          f"{f.filename[:80]}: +{result['created']} ~{result['updated']} !{len(result['errors'])}")
                    g.db.commit()
                result["dry"] = dry
    return render_template("data.html", result=result)


@app.route("/template.xlsx")
@login_required
def download_template():
    return send_file(build_template(active_products(g.db)), as_attachment=True, download_name="crm_import_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/export.xlsx")
@login_required
def download_export():
    audit(g.db, g.user["username"], "export")
    g.db.commit()
    name = f"crm_export_{datetime.now(TZ).strftime('%Y%m%d')}.xlsx"
    return send_file(build_export(g.db), as_attachment=True, download_name=name,
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---- admin: users
USERNAME_RE = re.compile(r"^[A-Za-z0-9_.@-]{3,40}$")


def active_admin_count(db, exclude=None):
    q = "SELECT COUNT(*) FROM users WHERE role='admin' AND active=1"
    a = []
    if exclude:
        q += " AND id!=?"
        a.append(exclude)
    return db.execute(q, a).fetchone()[0]


@app.route("/admin/users")
@admin_required
def users():
    rows = g.db.execute("SELECT * FROM users ORDER BY role, username").fetchall()
    return render_template("users.html", rows=rows, now=iso(utcnow()))


@app.route("/admin/users/new", methods=["GET", "POST"])
@admin_required
def user_new():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip()
        role = "admin" if request.form.get("role") == "admin" else "user"
        pw = request.form.get("password", "")
        err = None
        if not USERNAME_RE.match(username):
            err = "Username must be 3-40 characters: letters, numbers and . _ @ -"
        elif g.db.execute("SELECT 1 FROM users WHERE lower(username)=lower(?)", (username,)).fetchone():
            err = "That username already exists."
        elif email and not EMAIL_RE.match(email):
            err = "Invalid e-mail address."
        else:
            err = password_problem(pw, username)
        if err:
            flash(err, "error")
        else:
            g.db.execute("INSERT INTO users(username,email,password_hash,role,must_change,created_at) "
                         "VALUES(?,?,?,?,1,?)",
                         (username, email or None, generate_password_hash(pw), role, iso(utcnow())))
            audit(g.db, g.user["username"], "user_created", f"{username} ({role})")
            g.db.commit()
            flash(f"User {username} created. They must change the password at first login.", "ok")
            return redirect(url_for("users"))
    return render_template("user_form.html", u=None, suggestion=secrets.token_urlsafe(9) + "7a")


@app.route("/admin/users/<int:uid>", methods=["GET", "POST"])
@admin_required
def user_edit(uid):
    u = g.db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not u:
        abort(404)
    if request.method == "POST":
        email = request.form.get("email", "").strip()
        role = "admin" if request.form.get("role") == "admin" else "user"
        active = 1 if request.form.get("active") == "1" else 0
        pw = request.form.get("password", "")
        err = None
        if email and not EMAIL_RE.match(email):
            err = "Invalid e-mail address."
        elif (role != "admin" or not active) and u["role"] == "admin" and u["active"] \
                and active_admin_count(g.db, exclude=uid) == 0:
            err = "There must be at least one active admin."
        elif uid == g.user["id"] and not active:
            err = "You cannot deactivate your own account."
        elif pw:
            err = password_problem(pw, u["username"])
        if err:
            flash(err, "error")
        else:
            g.db.execute("UPDATE users SET email=?, role=?, active=? WHERE id=?",
                         (email or None, role, active, uid))
            if request.form.get("unlock") == "1":
                g.db.execute("UPDATE users SET failed_attempts=0, locked_until=NULL WHERE id=?", (uid,))
            if pw:
                g.db.execute("UPDATE users SET password_hash=?, must_change=1, pw_version=pw_version+1 "
                             "WHERE id=?", (generate_password_hash(pw), uid))
                audit(g.db, g.user["username"], "password_reset", u["username"])
            audit(g.db, g.user["username"], "user_updated", f"{u['username']} role={role} active={active}")
            g.db.commit()
            if uid == g.user["id"] and pw:
                session["pwv"] = g.db.execute("SELECT pw_version FROM users WHERE id=?", (uid,)).fetchone()[0]
            flash("User updated.", "ok")
            return redirect(url_for("users"))
    return render_template("user_form.html", u=u, suggestion=secrets.token_urlsafe(9) + "7a")


# ---- admin: settings & audit
@app.route("/admin/settings", methods=["GET", "POST"])
@admin_required
def settings():
    if request.method == "POST":
        action = request.form.get("action")
        if action == "test":
            try:
                n = send_reminder_now(g.db)
                flash(f"Reminder sent to {n} recipient(s).", "ok")
                audit(g.db, g.user["username"], "reminder_test", f"{n} recipient(s)")
            except Exception as exc:
                flash(f"Could not send: {str(exc)[:200]}", "error")
            g.db.commit()
            return redirect(url_for("settings"))
        emails = parse_emails(request.form.get("reminder_emails"))
        bad = [x for x in emails if not EMAIL_RE.match(x)]
        company = (request.form.get("company_name") or "QUEST FT").strip()[:60]
        currency = (request.form.get("currency") or "₹").strip()[:4]
        try:
            fy = int(request.form.get("fy_start_month", 1))
            day, hour = int(request.form.get("reminder_day", 0)), int(request.form.get("reminder_hour", 9))
            assert 1 <= fy <= 12 and 0 <= day <= 6 and 0 <= hour <= 23
        except (ValueError, AssertionError):
            flash("Invalid number in settings.", "error")
            return redirect(url_for("settings"))
        if bad:
            flash(f"Invalid e-mail address: {', '.join(bad)}", "error")
        else:
            old_fy = int(g.cfg["fy_start_month"])
            for k, v in {"company_name": company, "currency": currency, "fy_start_month": fy,
                         "reminder_emails": ", ".join(emails), "reminder_day": day, "reminder_hour": hour,
                         "reminder_enabled": "1" if request.form.get("reminder_enabled") == "1" else "0"}.items():
                set_setting(g.db, k, v)
            if fy != old_fy:   # re-label quarters of dated clients
                for r in g.db.execute("SELECT id, closed_date FROM records "
                                      "WHERE type='client' AND closed_date IS NOT NULL").fetchall():
                    g.db.execute("UPDATE records SET closed_quarter=? WHERE id=?",
                                 (quarter_label(date.fromisoformat(r["closed_date"]), fy), r["id"]))
            audit(g.db, g.user["username"], "settings_updated")
            g.db.commit()
            flash("Settings saved.", "ok")
            return redirect(url_for("settings"))
    return render_template("settings.html", smtp=smtp_configured(), tz=str(TZ))


@app.route("/admin/audit")
@admin_required
def audit_view():
    rows = g.db.execute("SELECT * FROM audit_log ORDER BY id DESC LIMIT 200").fetchall()
    return render_template("audit.html", rows=rows)


# ---- admin: delete data
# ---- assistant (chat)
def chat_ctx():
    cfg = g.cfg
    return {"conn": g.db, "today": datetime.now(TZ).date(),
            "analytics": lambda: analytics_data(g.db, cfg), "funnel": lambda: funnel(g.db),
            "breakdown": lambda f: breakdown(g.db, f), "products": lambda: active_products(g.db),
            "targets": lambda fy, q: target_data(g.db, cfg, int(fy) if fy else current_fy(cfg), int(q or 0))}


@app.route("/assistant")
@login_required
def assistant():
    return redirect(url_for("dashboard"))      # IRIS now lives in the floating button on every page


@app.route("/api/chat", methods=["POST"])
@login_required
def api_chat():
    if chat.config() is None:
        return {"error": "The assistant is not set up yet. Ask the admin to add the LLM_API_KEY setting."}, 503
    try:
        history = chat.clean_history(json.loads(request.form.get("messages", "[]")))
    except ValueError:
        history = []
    if not history or history[-1]["role"] != "user":
        return {"error": "Type a question first."}, 400
    per_user, per_day = chat.limits()
    now = utcnow()
    n_user = g.db.execute("SELECT COUNT(*) FROM audit_log WHERE action='chat' AND username=? AND ts>?",
                          (g.user["username"], iso(now - timedelta(hours=1)))).fetchone()[0]
    n_day = g.db.execute("SELECT COUNT(*) FROM audit_log WHERE action='chat' AND ts>?",
                         (iso(now - timedelta(days=1)),)).fetchone()[0]
    if n_user >= per_user:
        return {"error": f"You've reached the limit of {per_user} questions per hour. Please try again later."}, 429
    if n_day >= per_day:
        return {"error": "The assistant's daily limit has been reached (it runs on a free plan). Try again tomorrow."}, 429
    audit(g.db, g.user["username"], "chat", "")       # counts usage only; questions are not stored
    g.db.commit()
    try:
        return {"reply": chat.answer(history, chat_ctx())}
    except chat.ChatError as e:
        return {"error": str(e)}, 502


# ---- sales targets (target vs achievement per sales rep)
def fy_of(d, fy_start):
    """(financial-year start year, quarter 1-4) that a date falls in."""
    return (d.year if d.month >= fy_start else d.year - 1), ((d.month - fy_start) % 12) // 3 + 1


def fy_name(y, fy_start):
    return str(y) if fy_start == 1 else f"FY{y}-{str(y + 1)[-2:]}"


def quarter_labels(y, fy_start):
    out = []
    for q in range(4):
        m = fy_start + 3 * q
        out.append(quarter_label(date(y + (m - 1) // 12, (m - 1) % 12 + 1, 1), fy_start))
    return out


def current_fy(cfg):
    return fy_of(datetime.now(TZ).date(), int(cfg["fy_start_month"]))[0]


def fy_options(conn, cfg):
    cur = current_fy(cfg)
    ys = {cur - 1, cur, cur + 1} | {r["fy"] for r in conn.execute("SELECT DISTINCT fy FROM targets")}
    return [{"y": y, "name": fy_name(y, int(cfg["fy_start_month"]))} for y in sorted(ys)]


def pct_of(a, t):
    return round(100 * a / t) if t else None


def target_data(conn, cfg, fy, quarter=0):
    """Target vs achieved per sales rep (owner) for one financial year and either one quarter or the whole year.
    Achieved = value of clients closed in the period; pipeline = probability-weighted open prospects expected
    to close in the period. INR and USD are never mixed."""
    fy_start = int(cfg["fy_start_month"])
    labels = quarter_labels(fy, fy_start)
    quarter = quarter if quarter in (1, 2, 3, 4) else 0
    reps = {}

    def slot(name):
        k = (name or "").strip().lower()
        if k not in reps:
            reps[k] = {"name": (name or "").strip() or "(unassigned)", "has_target": False,
                       "q": {i: dict(t_inr=0.0, t_usd=0.0, a_inr=0.0, a_usd=0.0, a_n=0, w_inr=0.0, w_usd=0.0) for i in range(1, 5)}}
        return reps[k]

    for r in conn.execute("SELECT rep, quarter, value_inr, value_usd FROM targets WHERE fy=?", (fy,)):
        x = slot(r["rep"]); x["name"] = r["rep"]; x["has_target"] = True
        x["q"][r["quarter"]]["t_inr"] = r["value_inr"] or 0.0
        x["q"][r["quarter"]]["t_usd"] = r["value_usd"] or 0.0
    for r in conn.execute("SELECT owner, value, value_usd, closed_date, closed_quarter FROM records WHERE type='client'"):
        if r["closed_date"]:
            y, q = fy_of(date.fromisoformat(r["closed_date"]), fy_start)
            if y != fy:
                continue
        elif r["closed_quarter"] in labels:
            q = labels.index(r["closed_quarter"]) + 1
        else:
            continue
        b = slot(r["owner"])["q"][q]
        b["a_inr"] += r["value"] or 0; b["a_usd"] += r["value_usd"] or 0; b["a_n"] += 1
    for r in conn.execute("SELECT owner, value, value_usd, probability, expected_close FROM records "
                          "WHERE type='prospect' AND stage!='Lost' AND expected_close IS NOT NULL"):
        y, q = fy_of(date.fromisoformat(r["expected_close"]), fy_start)
        if y == fy:
            b = slot(r["owner"])["q"][q]
            b["w_inr"] += (r["value"] or 0) * (r["probability"] or 0) / 100
            b["w_usd"] += (r["value_usd"] or 0) * (r["probability"] or 0) / 100

    qs = [quarter] if quarter else [1, 2, 3, 4]
    rows = []
    for x in reps.values():
        agg = {k: sum(x["q"][i][k] for i in qs) for k in x["q"][1]}
        row = {"name": x["name"], "has_target": x["has_target"], **agg,
               "pct_inr": pct_of(agg["a_inr"], agg["t_inr"]), "pct_usd": pct_of(agg["a_usd"], agg["t_usd"]),
               "gap_inr": max(agg["t_inr"] - agg["a_inr"], 0), "gap_usd": max(agg["t_usd"] - agg["a_usd"], 0),
               "proj_inr": pct_of(agg["a_inr"] + agg["w_inr"], agg["t_inr"]),
               "proj_usd": pct_of(agg["a_usd"] + agg["w_usd"], agg["t_usd"]),
               "quarters": [{**x["q"][i], "pct_inr": pct_of(x["q"][i]["a_inr"], x["q"][i]["t_inr"]),
                             "pct_usd": pct_of(x["q"][i]["a_usd"], x["q"][i]["t_usd"])} for i in range(1, 5)]}
        if any(agg[k] for k in ("t_inr", "t_usd", "a_inr", "a_usd", "w_inr", "w_usd")) or x["has_target"]:
            rows.append(row)
    rows.sort(key=lambda r: (r["name"] == "(unassigned)", -(r["t_inr"] + r["t_usd"]), -(r["a_inr"] + r["a_usd"]), r["name"].lower()))
    tot = {k: sum(r[k] for r in rows) for k in ("t_inr", "t_usd", "a_inr", "a_usd", "a_n", "w_inr", "w_usd", "gap_inr", "gap_usd")}
    tot.update(pct_inr=pct_of(tot["a_inr"], tot["t_inr"]), pct_usd=pct_of(tot["a_usd"], tot["t_usd"]),
               proj_inr=pct_of(tot["a_inr"] + tot["w_inr"], tot["t_inr"]), proj_usd=pct_of(tot["a_usd"] + tot["w_usd"], tot["t_usd"]),
               quarters=[{k: sum(r["quarters"][i][k] for r in rows) for k in ("t_inr", "t_usd", "a_inr", "a_usd")} for i in range(4)])
    for qd in tot["quarters"]:
        qd["pct_inr"], qd["pct_usd"] = pct_of(qd["a_inr"], qd["t_inr"]), pct_of(qd["a_usd"], qd["t_usd"])
    shown = rows[:15]
    chart = {"labels": [r["name"] for r in shown]}
    for k in ("t_inr", "a_inr", "w_inr", "t_usd", "a_usd", "w_usd"):
        chart[k] = [round(r[k], 2) for r in shown]
    return {"fy": fy, "fy_name": fy_name(fy, fy_start), "quarter": quarter, "q_labels": labels,
            "period": f"Q{quarter}" if quarter else "Full year", "rows": rows, "total": tot,
            "any_target": any(r["t_inr"] or r["t_usd"] for r in rows), "chart": chart, "years": fy_options(conn, cfg)}


def target_view():
    """Reads ?tfy=&tq= from the URL (used by Analytics and Reports)."""
    fy = request.args.get("tfy", type=int) or current_fy(g.cfg)
    q = request.args.get("tq", 0, type=int)
    return target_data(g.db, g.cfg, fy, q)


def upsert_targets(conn, items, now):
    """items: iterable of (rep, fy, quarter, inr, usd); a pair of None values removes that target."""
    existing = {}
    for r in conn.execute("SELECT id, lower(rep) k, fy, quarter FROM targets"):
        existing[(r["k"], r["fy"], r["quarter"])] = r["id"]
    n = 0
    for rep_name, fy, q, inr, usd in items:
        key = (rep_name.lower(), fy, q)
        if inr is None and usd is None:
            if key in existing:
                conn.execute("DELETE FROM targets WHERE id=?", (existing.pop(key),))
                n += 1
        elif key in existing:
            conn.execute("UPDATE targets SET rep=?, value_inr=?, value_usd=?, updated_at=? WHERE id=?",
                         (rep_name, inr, usd, now, existing[key]))
            n += 1
        else:
            conn.execute("INSERT INTO targets(rep,fy,quarter,value_inr,value_usd,updated_at) VALUES(?,?,?,?,?,?)",
                         (rep_name, fy, q, inr, usd, now))
            n += 1
    return n


def target_grid(fy):
    """Rows for the target master: every rep that has a target this year or appears as an owner on a record."""
    rows = {}
    for r in g.db.execute("SELECT rep, quarter, value_inr, value_usd FROM targets WHERE fy=?", (fy,)):
        x = rows.setdefault(r["rep"].lower(), {"name": r["rep"], "q": {}})
        x["name"] = r["rep"]; x["q"][r["quarter"]] = (r["value_inr"], r["value_usd"])
    for r in g.db.execute("SELECT MIN(owner) o, lower(owner) k FROM records WHERE owner IS NOT NULL AND owner<>'' GROUP BY lower(owner)"):
        rows.setdefault(r["k"], {"name": r["o"], "q": {}})
    return sorted(rows.values(), key=lambda x: x["name"].lower())


@app.route("/admin/targets", methods=["GET", "POST"])
@admin_required
def targets_admin():
    fy_start = int(g.cfg["fy_start_month"])
    fy = request.values.get("fy", type=int) or current_fy(g.cfg)
    if request.method == "POST":
        if request.form.get("copy_prev"):
            prev = g.db.execute("SELECT rep, quarter, value_inr, value_usd FROM targets WHERE fy=?", (fy - 1,)).fetchall()
            have = {(r["rep"].lower(), r["quarter"]) for r in g.db.execute("SELECT rep, quarter FROM targets WHERE fy=?", (fy,))}
            n = upsert_targets(g.db, [(r["rep"], fy, r["quarter"], r["value_inr"], r["value_usd"]) for r in prev
                                      if (r["rep"].lower(), r["quarter"]) not in have], iso(utcnow()))
            audit(g.db, g.user["username"], "targets_copied", f"{fy - 1} -> {fy}: {n} cell(s)")
            g.db.commit()
            flash(f"Copied {n} target(s) from {fy_name(fy - 1, fy_start)} into empty cells.", "ok")
            return redirect(url_for("targets_admin", fy=fy))
        items, errors, seen = [], [], set()
        for i, name in enumerate(request.form.getlist("rep")):
            name = clean_text(name, 80) or ""
            vals = []
            for q in range(1, 5):
                try:
                    vals.append((q, parse_money(request.form.get(f"t{i}_{q}_inr")), parse_money(request.form.get(f"t{i}_{q}_usd"))))
                except ValueError as e:
                    errors.append(f"{name or 'New row'} Q{q}: {e}")
            if not name:
                if any(v[1] is not None or v[2] is not None for v in vals):
                    errors.append("A row has targets but no sales rep name.")
                continue
            if name.lower() in seen:
                errors.append(f"'{name}' appears twice.")
                continue
            seen.add(name.lower())
            items += [(name, fy, q, a, b) for q, a, b in vals]
        if errors:
            for e in errors[:6]:
                flash(e, "error")
        else:
            n = upsert_targets(g.db, items, iso(utcnow()))
            audit(g.db, g.user["username"], "targets_saved", f"{fy_name(fy, fy_start)}: {n} change(s)")
            g.db.commit()
            flash(f"Targets for {fy_name(fy, fy_start)} saved.", "ok")
            return redirect(url_for("targets_admin", fy=fy))
    return render_template("targets.html", fy=fy, fy_label=fy_name(fy, fy_start), rows=target_grid(fy), years=fy_options(g.db, g.cfg),
                           qlabels=quarter_labels(fy, fy_start), fy_start=fy_start, fy_name=lambda y: fy_name(y, fy_start))


TARGET_HEADERS = ["Sales Rep*", "Financial Year*", "Quarter (Q1-Q4 or Year)*", "Target (INR)", "Target (USD)"]


@app.route("/admin/targets/template.xlsx")
@admin_required
def targets_template():
    wb = Workbook(); ws = wb.active; ws.title = "Targets"
    ws.append(TARGET_HEADERS)
    fy = current_fy(g.cfg)
    ws.append(["Example Rep", fy, "Q1", 2500000, 30000])
    ws.append(["Example Rep", fy, "Year", 10000000, 120000])
    style_header(ws, [26, 18, 26, 16, 16])
    ws2 = wb.create_sheet("Read me")
    for line in ("One row per sales rep and quarter. Quarter = Q1, Q2, Q3 or Q4 (of the financial year), or 'Year' to spread a yearly target evenly over the four quarters.",
                 "Financial Year = the year it starts in, e.g. 2026 (for an April-March year, 2026 means FY2026-27). Calendar-year companies just use the year.",
                 "Re-uploading overwrites the same rep + year + quarter. Leave both target cells empty to remove a target. INR and USD are separate."):
        ws2.append([line])
    ws2.column_dimensions["A"].width = 140
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name="targets_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/admin/targets/import", methods=["POST"])
@admin_required
def targets_import():
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith(".xlsx"):
        flash("Choose an Excel (.xlsx) file.", "error")
        return redirect(url_for("targets_admin"))
    errors, items = [], []
    try:
        wb = load_workbook(f.stream, read_only=True, data_only=True)
        ws = wb["Targets"] if "Targets" in wb.sheetnames else wb.worksheets[0]
        for n, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if n > 2001:
                errors.append("Only the first 2,000 rows are read."); break
            row = list(row) + [None] * 5
            if all(v in (None, "") for v in row[:5]):
                continue
            name, fyv, qv, inr_v, usd_v = row[:5]
            name = clean_text(str(name) if name is not None else "", 80)
            m = re.search(r"(\d{4})", str(fyv or ""))
            try:
                if not name: raise ValueError("sales rep is missing")
                if not m: raise ValueError("financial year is missing (e.g. 2026)")
                inr, usd = parse_money(inr_v), parse_money(usd_v)
            except ValueError as e:
                errors.append(f"Row {n}: {e}"); continue
            qs = str(qv or "").strip().lower().replace("q", "")
            fy = int(m.group(1))
            if qs in ("1", "2", "3", "4"):
                items.append((name, fy, int(qs), inr, usd))
            elif qs in ("", "year", "fy", "annual", "full year", "yearly"):
                for q in range(1, 5):
                    items.append((name, fy, q, None if inr is None else round(inr / 4, 2), None if usd is None else round(usd / 4, 2)))
            else:
                errors.append(f"Row {n}: quarter must be Q1-Q4 or Year (got '{qv}')")
    except Exception as exc:
        g.db.rollback(); log.warning("targets import failed: %s", exc)
        flash("Could not read that file - is it a valid .xlsx workbook?", "error")
        return redirect(url_for("targets_admin"))
    n = upsert_targets(g.db, items, iso(utcnow()))
    audit(g.db, g.user["username"], "targets_import", f"{f.filename[:60]}: {n} change(s), {len(errors)} problem(s)")
    g.db.commit()
    flash(f"Imported targets: {n} saved." + (f" {len(errors)} row(s) skipped: " + "; ".join(errors[:4]) if errors else ""), "error" if errors else "ok")
    fy = items[0][1] if items else None
    return redirect(url_for("targets_admin", fy=fy) if fy else url_for("targets_admin"))





# ---- notifications (bell)
@app.route("/api/notifications")
@login_required
def api_notifications():
    today = datetime.now(TZ).date()
    rows = g.db.execute(
        "SELECT id, company, owner, stage, expected_close FROM records WHERE type='prospect' AND stage!='Lost' "
        "AND expected_close <= ? ORDER BY expected_close, lower(company)", ((today + timedelta(days=30)).isoformat(),)).fetchall()
    over, soon = [], []
    for r in rows:
        try:
            days = (date.fromisoformat(str(r["expected_close"])[:10]) - today).days
        except ValueError:
            continue
        item = {"label": r["company"], "url": url_for("record_edit", rid=r["id"]), "days": days,
                "sub": f"{r['stage']}" + (f" \u00b7 {r['owner']}" if r["owner"] else "") + f" \u00b7 {fmt_date(r['expected_close'])}"}
        (over if days < 0 else soon).append(item)
    over.sort(key=lambda i: i["days"])         # most overdue first
    return jsonify(overdue_n=len(over), upcoming_n=len(soon), overdue=over[:8], upcoming=soon[:8],
                   overdue_url=url_for("records", type="prospect", due="overdue"),
                   upcoming_url=url_for("records", type="prospect", due="30"))


# ---- commission (billed vs collected -> commission pool -> sales / presales / management split)
def commission_split(cfg):
    """(sales, presales, management) percentages, always summing to 100."""
    try:
        v = [float(cfg["commission_split_sales"]), float(cfg["commission_split_presales"]), float(cfg["commission_split_mgmt"])]
        if all(x >= 0 for x in v) and abs(sum(v) - 100) < 0.01:
            return tuple(v)
    except (TypeError, ValueError):
        pass
    return (50.0, 30.0, 20.0)


def commission_calc(billed, collected, pct, split):
    """Commission is earned on the COLLECTED amount; the part still to be collected is shown as pending.
    The management share takes the rounding remainder so the three shares always add up to the pool."""
    due = round((collected or 0) * (pct or 0) / 100, 2)
    sales = round(due * split[0] / 100, 2)
    pre = round(due * split[1] / 100, 2)
    return {"due": due, "sales": sales, "presales": pre, "mgmt": round(due - sales - pre, 2),
            "pending": round(max((billed or 0) - (collected or 0), 0) * (pct or 0) / 100, 2),
            "outstanding": round(max((billed or 0) - (collected or 0), 0), 2)}



MAX_PRESALES_PEOPLE = 6


def allocate(amount, shares):
    """Split an amount over [(name, pct)]; rounding to paise, the last person absorbs the remainder so the parts add up exactly."""
    out, used = [], 0.0
    for i, (name, pct) in enumerate(shares):
        part = round(amount - used, 2) if i == len(shares) - 1 else round(amount * pct / 100, 2)
        out.append((name, part)); used += part
    return out


def parse_presales_split(names, pcts):
    """Form rows -> ([(name, pct)], errors). Empty rows are ignored; if any person is given the shares must add up to 100."""
    rows, errs, seen = [], [], set()
    for nm, pc in zip(names, pcts):
        nm = clean_text(nm or "", 80); pc = str(pc or "").strip()
        if not nm and not pc:
            continue
        if not nm:
            errs.append("Presales split: a percentage has no person name."); continue
        if nm.lower() in seen:
            errs.append(f"Presales split: {nm} appears twice."); continue
        seen.add(nm.lower())
        try:
            v = parse_money(pc) if pc else (100.0 if len(names) and sum(1 for x in names if (x or "").strip()) == 1 else None)
        except ValueError:
            v = None
        if v is None or v <= 0 or v > 100:
            errs.append(f"Presales split: enter a percentage between 0 and 100 for {nm}."); continue
        rows.append((nm, v))
    if len(rows) > MAX_PRESALES_PEOPLE:
        errs.append(f"Presales split: at most {MAX_PRESALES_PEOPLE} people per billing line.")
    if rows and not errs and abs(sum(p for _, p in rows) - 100) > 0.01:
        errs.append(f"Presales split: the shares add up to {sum(p for _, p in rows):g}%, they must add up to 100%.")
    return rows, errs


def parse_split_text(text):
    """'Priya 60%, Rahul 40%' / 'Priya:60; Rahul:40' / 'Priya' -> ([names], [pcts]) for parse_presales_split."""
    toks = [t.strip() for t in re.split(r"[;,\n]", str(text or "")) if t.strip()]
    names, pcts = [], []
    for t in toks:
        m = re.match(r"^(.*?)[\s:=\-]*([\d.]+)\s*%?$", t)
        if m and m.group(1).strip():
            names.append(m.group(1).strip()); pcts.append(m.group(2))
        else:
            names.append(t); pcts.append("")
    return names, pcts


def split_text(shares):
    return ", ".join(f"{n} {p:g}%" for n, p in shares)


def load_presales(conn, bid=None):
    """{billing_id: [(name, pct)]} for one line or all lines."""
    q = "SELECT billing_id, person, share_pct FROM billing_presales" + (" WHERE billing_id=?" if bid else "") + " ORDER BY id"
    out = {}
    for r in conn.execute(q, (bid,) if bid else ()).fetchall():
        out.setdefault(r["billing_id"], []).append((r["person"], r["share_pct"]))
    return out


def save_presales(conn, bid, shares):
    conn.execute("DELETE FROM billing_presales WHERE billing_id=?", (bid,))
    for nm, pc in shares:
        conn.execute("INSERT INTO billing_presales(billing_id, person, share_pct) VALUES(?,?,?)", (bid, nm, pc))



def fq_label(iso_date, fy_start):
    """'Q2-FY27' for a date: quarter within the financial year + the year the financial year ENDS in (Apr 2026 - Mar 2027 = FY27)."""
    if not iso_date:
        return ""
    try:
        d = date.fromisoformat(str(iso_date)[:10])
    except ValueError:
        return ""
    y, q = fy_of(d, fy_start)
    return f"Q{q}-FY{str(y + (1 if fy_start != 1 else 0))[-2:]}"


def fq_key(iso_date, fy_start):
    d = date.fromisoformat(str(iso_date)[:10]); return fy_of(d, fy_start)


def money2(v, cur):
    v = float(v or 0)
    whole, frac = f"{abs(v):.2f}".split(".")
    g_ = indian_group(int(whole)) if cur == "INR" else f"{int(whole):,}"
    return ("-" if v < 0 else "") + ("₹" if cur == "INR" else "$") + g_ + ("" if frac == "00" else "." + frac)


def period_range(cfg, fy, quarter):
    """(start, end) ISO dates of a financial year / quarter, or (None, None) for all time."""
    if not fy:
        return None, None
    fs = int(cfg["fy_start_month"])
    q = quarter if quarter in (1, 2, 3, 4) else 0
    m0 = fs + (3 * (q - 1) if q else 0)
    m1 = m0 + (3 if q else 12)
    a = date(fy + (m0 - 1) // 12, (m0 - 1) % 12 + 1, 1)
    b = date(fy + (m1 - 1) // 12, (m1 - 1) % 12 + 1, 1)
    return a.isoformat(), (b - timedelta(days=1)).isoformat()


def commission_data(conn, cfg, fy, quarter, by):
    split = commission_split(cfg)
    col = "b.collected_date" if by == "collected" else "b.billed_date"
    lo, hi = period_range(cfg, fy, quarter)
    where, args = [], []
    if lo:
        where.append(f"{col} >= ? AND {col} <= ?"); args += [lo, hi]
    rows = conn.execute(
        "SELECT b.*, r.company, r.owner, r.presales_lead FROM billings b JOIN records r ON r.id = b.record_id "
        + ("WHERE " + " AND ".join(where) if where else "") + " ORDER BY COALESCE(b.collected_date, b.billed_date) DESC, b.id DESC", args).fetchall()
    lines = []
    all_ps = load_presales(conn)
    fs_ = int(cfg["fy_start_month"]); qtr = {}
    tot = {c: dict(billed=0.0, collected=0.0, outstanding=0.0, due=0.0, pending=0.0, sales=0.0, presales=0.0, mgmt=0.0) for c in ("INR", "USD")}
    people = {}
    for r in rows:
        c = commission_calc(r["billed_amount"], r["collected_amount"], r["commission_pct"], split)
        cur = r["currency"] if r["currency"] in tot else "INR"
        d = dict(r); d.update(c); d["cur"] = cur
        explicit = all_ps.get(r["id"])
        shares = explicit or [((r["presales_lead"] or "").strip() or "(not assigned)", 100.0)]
        d["cq"] = fq_label(r["collected_date"], fs_); d["bq"] = fq_label(r["billed_date"], fs_)
        d["ps_shares"] = allocate(c["presales"], shares); d["ps_explicit"] = bool(explicit); d["ps_split"] = explicit or []
        lines.append(d)
        if r["collected_date"] and (r["collected_amount"] or 0) > 0:      # quarter-wise view: by the quarter the money was collected
            qk = (fq_key(r["collected_date"], fs_), d["cq"], cur)
            qq = qtr.setdefault(qk, {"label": d["cq"], "cur": cur, "key": qk[0], "collected": 0.0, "due": 0.0, "sales": 0.0, "presales": 0.0, "mgmt": 0.0, "n": 0})
            qq["collected"] += r["collected_amount"]; qq["n"] += 1
            for k in ("due", "sales", "presales", "mgmt"):
                qq[k] += c[k]
        t = tot[cur]
        t["billed"] += r["billed_amount"] or 0; t["collected"] += r["collected_amount"] or 0
        for k in ("outstanding", "due", "pending", "sales", "presales", "mgmt"):
            t[k] += c[k]
        credits = [("Sales", r["owner"], c["sales"], 100.0)] + [("Presales", nm, amt, pct) for (nm, amt), (_, pct) in zip(d["ps_shares"], shares)]
        for role, name, amt, pct in credits:
            key = (role, (name or "").strip().lower(), cur)
            p = people.setdefault(key, {"role": role, "name": (name or "").strip() or "(not assigned)", "cur": cur, "collected": 0.0, "share": 0.0, "n": 0})
            p["collected"] += (r["collected_amount"] or 0) * pct / 100; p["share"] += amt; p["n"] += 1
    ppl = sorted(people.values(), key=lambda p: (p["role"] != "Sales", p["cur"], -p["share"]))
    quarters = sorted(qtr.values(), key=lambda x: (x["key"], x["cur"]))
    return {"lines": lines, "tot": tot, "people": ppl, "quarters": quarters, "split": split, "lo": lo, "hi": hi}


def parse_billing_form(form):
    """-> (clean dict, errors)"""
    errs, d = [], {}
    try:
        d["record_id"] = int(form.get("record_id", ""))
    except ValueError:
        d["record_id"] = None; errs.append("Choose the client.")
    d["currency"] = "USD" if form.get("currency") == "USD" else "INR"
    d["invoice_ref"] = (form.get("invoice_ref") or "").strip()[:60] or None
    d["notes"] = (form.get("notes") or "").strip()[:500] or None
    try:
        d["billed_amount"] = parse_money(form.get("billed_amount"))
        if not d["billed_amount"]:
            errs.append("Billed amount is required and must be above zero.")
    except ValueError as e:
        d["billed_amount"] = None; errs.append(f"Billed amount: {e}")
    try:
        d["collected_amount"] = parse_money(form.get("collected_amount")) or 0.0
    except ValueError as e:
        d["collected_amount"] = 0.0; errs.append(f"Collected amount: {e}")
    for k, label in (("billed_date", "Billed date"), ("collected_date", "Collected date")):
        try:
            v = parse_date(form.get(k)); d[k] = v.isoformat() if v else None
        except ValueError as e:
            d[k] = None; errs.append(f"{label}: {e}")
    try:
        pct = parse_money(form.get("commission_pct"))
        d["commission_pct"] = pct if pct is not None else 0.0
        if d["commission_pct"] > 100:
            errs.append("Commission % must be between 0 and 100.")
    except ValueError as e:
        d["commission_pct"] = 0.0; errs.append(f"Commission %: {e}")
    if not d["billed_date"]:
        errs.append("Billed date is required.")
    if d["billed_amount"] and d["collected_amount"] > d["billed_amount"] + 0.005:
        errs.append("Collected amount cannot be more than the billed amount.")
    if d["collected_amount"] and not d["collected_date"]:
        errs.append("Enter the collected date for the amount collected.")
    if d["collected_date"] and not d["collected_amount"]:
        errs.append("Enter the collected amount for that collected date (or clear the date).")
    if d["billed_date"] and d["collected_date"] and d["collected_date"] < d["billed_date"]:
        errs.append("Collected date cannot be before the billed date.")
    return d, errs


def commission_filter():
    fy = request.args.get("fy", type=int)
    if fy is None:
        fy = 0                                   # default: all time
    q = request.args.get("q", 0, type=int)
    by = "billed" if request.args.get("by") == "billed" else "collected"
    return fy, (q if q in (1, 2, 3, 4) else 0), by


@app.route("/commission")
@admin_required
def commission():
    fy, q, by = commission_filter()
    d = commission_data(g.db, g.cfg, fy, q, by)
    fs = int(g.cfg["fy_start_month"])
    years = sorted({current_fy(g.cfg) - 1, current_fy(g.cfg), current_fy(g.cfg) + 1} |
                   {fy_of(date.fromisoformat(r[0]), fs)[0] for r in g.db.execute(
                       "SELECT billed_date FROM billings WHERE billed_date IS NOT NULL").fetchall() if r[0]} | ({fy} if fy else set()))
    return render_template("commission.html", d=d, fy=fy, q=q, by=by, years=[{"y": y, "name": fy_name(y, fs)} for y in years],
                           q_labels=quarter_labels(fy or current_fy(g.cfg), fs), money2=money2,
                           default_pct=g.cfg["commission_default_pct"])


@app.route("/commission/settings", methods=["POST"])
@admin_required
def commission_settings():
    try:
        v = [parse_money(request.form.get(k)) or 0.0 for k in ("split_sales", "split_presales", "split_mgmt")]
        dp = parse_money(request.form.get("default_pct")) or 0.0
    except ValueError as e:
        flash(f"Commission settings not saved: {e}", "error"); return redirect(url_for("commission"))
    if abs(sum(v) - 100) > 0.01:
        flash(f"Commission settings not saved: the three shares add up to {sum(v):g}%, they must add up to 100%.", "error")
    elif dp > 100:
        flash("Commission settings not saved: default commission % cannot be above 100.", "error")
    else:
        for k, x in zip(("commission_split_sales", "commission_split_presales", "commission_split_mgmt"), v):
            set_setting(g.db, k, _trim(x))
        set_setting(g.db, "commission_default_pct", _trim(dp))
        audit(g.db, g.user["username"], "commission_settings", f"sales {v[0]:g} / presales {v[1]:g} / management {v[2]:g}; default {dp:g}%")
        g.db.commit()
        flash("Commission split saved. It applies to all billing lines, past and future.", "ok")
    return redirect(url_for("commission"))


def billing_form_ctx(row, errors=None, ps=None):
    clients = g.db.execute("SELECT id, company, owner, presales_lead FROM records WHERE type='client' ORDER BY lower(company)").fetchall()
    people = [r[0] for r in g.db.execute("SELECT DISTINCT presales_lead FROM records WHERE presales_lead IS NOT NULL AND presales_lead != '' "
                                         "ORDER BY presales_lead").fetchall()]
    rows = [{"name": n, "pct": p if isinstance(p, str) else f"{p:g}"} for n, p in (ps or [])]
    rows += [{"name": "", "pct": ""}] * max(MAX_PRESALES_PEOPLE - len(rows), 0)
    return dict(b=row, clients=clients, errors=errors or [], split=commission_split(g.cfg), ps_rows=rows, ps_people=people)


def ps_from_form():
    return [(n, p) for n, p in zip(request.form.getlist("ps_name"), request.form.getlist("ps_pct")) if (n or "").strip() or (p or "").strip()]


@app.route("/commission/new", methods=["GET", "POST"])
@admin_required
def billing_new():
    if request.method == "POST":
        d, errs = parse_billing_form(request.form)
        ps, pe = parse_presales_split(request.form.getlist("ps_name"), request.form.getlist("ps_pct")); errs += pe
        if d["record_id"] and not g.db.execute("SELECT 1 FROM records WHERE id=? AND type='client'", (d["record_id"],)).fetchone():
            errs.append("Commission is entered against a converted client.")
        if not errs:
            now = iso(utcnow())
            bid_new = g.db.execute("INSERT INTO billings(record_id,invoice_ref,currency,billed_amount,billed_date,collected_amount,collected_date,"
                         "commission_pct,notes,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?) RETURNING id",
                         (d["record_id"], d["invoice_ref"], d["currency"], d["billed_amount"], d["billed_date"], d["collected_amount"],
                          d["collected_date"], d["commission_pct"], d["notes"], now, now)).fetchone()[0]
            save_presales(g.db, bid_new, ps)
            audit(g.db, g.user["username"], "billing_added", f"client #{d['record_id']} {d['currency']} billed {d['billed_amount']:g} collected {d['collected_amount']:g}")
            g.db.commit()
            flash("Billing saved.", "ok")
            return redirect(url_for("commission"))
        return render_template("billing_form.html", is_new=True, **billing_form_ctx(request.form, errs, ps_from_form()))
    pre = {"record_id": request.args.get("record", ""), "commission_pct": g.cfg["commission_default_pct"], "currency": "INR"}
    lead = g.db.execute("SELECT presales_lead FROM records WHERE id=? AND type='client'", (pre["record_id"],)).fetchone() if str(pre["record_id"]).isdigit() else None
    return render_template("billing_form.html", is_new=True, **billing_form_ctx(pre, None, [(lead[0], 100.0)] if lead and lead[0] else None))


@app.route("/commission/<int:bid>/edit", methods=["GET", "POST"])
@admin_required
def billing_edit(bid):
    row = g.db.execute("SELECT * FROM billings WHERE id=?", (bid,)).fetchone()
    if not row:
        abort(404)
    if request.method == "POST":
        d, errs = parse_billing_form(request.form)
        ps, pe = parse_presales_split(request.form.getlist("ps_name"), request.form.getlist("ps_pct")); errs += pe
        if not errs:
            g.db.execute("UPDATE billings SET record_id=?, invoice_ref=?, currency=?, billed_amount=?, billed_date=?, collected_amount=?, "
                         "collected_date=?, commission_pct=?, notes=?, updated_at=? WHERE id=?",
                         (d["record_id"], d["invoice_ref"], d["currency"], d["billed_amount"], d["billed_date"], d["collected_amount"],
                          d["collected_date"], d["commission_pct"], d["notes"], iso(utcnow()), bid))
            save_presales(g.db, bid, ps)
            audit(g.db, g.user["username"], "billing_updated", f"#{bid} client #{d['record_id']} collected {d['collected_amount']:g}")
            g.db.commit()
            flash("Billing updated.", "ok")
            return redirect(url_for("commission"))
        return render_template("billing_form.html", is_new=False, bid=bid, **billing_form_ctx(request.form, errs, ps_from_form()))
    return render_template("billing_form.html", is_new=False, bid=bid, **billing_form_ctx(dict(row), None, load_presales(g.db, bid).get(bid)))


@app.route("/commission/<int:bid>/delete", methods=["POST"])
@admin_required
def billing_delete(bid):
    if g.db.execute("SELECT 1 FROM billings WHERE id=?", (bid,)).fetchone():
        g.db.execute("DELETE FROM billing_presales WHERE billing_id=?", (bid,))
        g.db.execute("DELETE FROM billings WHERE id=?", (bid,))
        audit(g.db, g.user["username"], "billing_deleted", f"#{bid}")
        g.db.commit()
        flash("Billing line deleted.", "ok")
    return redirect(url_for("commission"))


@app.route("/commission/export.xlsx")
@admin_required
def commission_export():
    fy, q, by = commission_filter()
    d = commission_data(g.db, g.cfg, fy, q, by)
    sp = d["split"]
    wb = Workbook(); ws = wb.active; ws.title = "Commission"
    ws.append(BILLING_HEADERS + ["Outstanding", f"Sales {sp[0]:g}%", f"Presales {sp[1]:g}%", f"Management {sp[2]:g}%",
                                 "Commission due (on collected)", "Commission pending (on outstanding)", "Sales owner", "Presales lead", "Billed quarter", "Collected quarter"])
    for l in d["lines"]:
        ws.append([l["company"], l["invoice_ref"], l["cur"], l["billed_amount"], l["billed_date"], l["collected_amount"], l["collected_date"],
                   l["commission_pct"], l["notes"], split_text(l["ps_split"]), l["outstanding"], l["sales"], l["presales"], l["mgmt"], l["due"], l["pending"],
                   l["owner"], l["presales_lead"], l["bq"], l["cq"]])
    style_header(ws, [28, 14, 9, 16, 13, 16, 14, 12, 24, 26, 14, 14, 14, 16, 18, 20, 20, 20, 14, 16])
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name="commission.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ---- commission bulk import / template
BILLING_HEADERS = ["Client*", "Invoice", "Currency", "Billed Amount*", "Billed Date*", "Collected Amount", "Collected Date", "Commission %", "Notes", "Presales Split"]
BILLING_ALIASES = {
    "client": "client", "clientname": "client", "company": "client", "customer": "client",
    "invoice": "invoice", "invoiceno": "invoice", "invoicenumber": "invoice", "invoiceref": "invoice", "reference": "invoice", "ref": "invoice",
    "currency": "currency", "ccy": "currency",
    "billedamount": "billed", "billed": "billed", "billedamt": "billed", "invoiceamount": "billed", "billamount": "billed",
    "billeddate": "billed_date", "invoicedate": "billed_date", "billdate": "billed_date",
    "collectedamount": "collected", "collected": "collected", "received": "collected", "receivedamount": "collected", "amountcollected": "collected",
    "collecteddate": "collected_date", "receiveddate": "collected_date", "collectiondate": "collected_date",
    "commission": "pct", "commissionpct": "pct", "commissionpercent": "pct", "commissionrate": "pct", "rate": "pct", "pct": "pct",
    "notes": "notes", "note": "notes", "remarks": "notes",
    "presalessplit": "ps", "presales": "ps", "presalesshare": "ps", "presalessharing": "ps", "split": "ps",
}


def import_billings(conn, stream, default_pct, dry):
    wb = load_workbook(stream, read_only=True, data_only=True)
    ws = wb["Commission"] if "Commission" in wb.sheetnames else wb.worksheets[0]
    res = {"created": 0, "updated": 0, "errors": [], "rows": 0, "dry": dry}
    clients = {}
    for r in conn.execute("SELECT id, company FROM records WHERE type='client'"):
        clients.setdefault((r["company"] or "").strip().lower(), []).append(r["id"])
    existing = {}
    for r in conn.execute("SELECT id, record_id, invoice_ref, currency, billed_amount, billed_date FROM billings"):
        if r["invoice_ref"]:
            existing[(r["record_id"], "inv", r["invoice_ref"].strip().lower())] = r["id"]
        existing[(r["record_id"], "amt", r["currency"], r["billed_date"], round(r["billed_amount"] or 0, 2))] = r["id"]
    colmap, seen_rows = None, 0
    now = iso(utcnow())
    for n, cells in enumerate(ws.iter_rows(), start=1):
        row = [getattr(c, "value", None) for c in cells]
        if colmap is None:
            if all(v in (None, "") for v in row):
                continue
            colmap = {}
            for i, h in enumerate(row):
                k = BILLING_ALIASES.get(re.sub(r"[^a-z]", "", str(h or "").lower().replace("%", "pct")))
                if k and k not in colmap:
                    colmap[k] = i
            missing = [x for x in ("client", "billed", "billed_date") if x not in colmap]
            if missing:
                res["errors"].append((n, "Header row is missing: " + ", ".join({"client": "Client", "billed": "Billed Amount", "billed_date": "Billed Date"}[m] for m in missing)))
                return res
            continue
        if all(v in (None, "") for v in row):
            continue
        seen_rows += 1
        if seen_rows > 5000:
            res["errors"].append((n, "Only the first 5,000 rows are read - split the file.")); break
        get = lambda k: (row[colmap[k]] if k in colmap and colmap[k] < len(row) else None)
        name = str(get("client") or "").strip()
        ids = clients.get(name.lower(), [])
        if not name:
            res["errors"].append((n, "Client is missing")); continue
        if not ids:
            res["errors"].append((n, f"'{name}' is not a client - add or convert it first, and check the spelling")); continue
        if len(ids) > 1:
            res["errors"].append((n, f"More than one client is called '{name}' - rename one so it is unique")); continue
        cur_raw = str(get("currency") or "").strip().lower()
        if cur_raw in ("", "inr", "rs", "rs.", "\u20b9", "rupee", "rupees"):
            cur = "INR"
        elif cur_raw in ("usd", "$", "us$", "dollar", "dollars"):
            cur = "USD"
        else:
            res["errors"].append((n, f"Currency must be INR or USD (got '{get('currency')}')")); continue
        pct = get("pct")
        if isinstance(pct, (int, float)) and "pct" in colmap and colmap["pct"] < len(cells) \
                and "%" in str(getattr(cells[colmap["pct"]], "number_format", "")):
            pct = round(pct * 100, 4)                  # a cell formatted as a percentage holds 0.05 for 5%
        form = {"record_id": str(ids[0]), "invoice_ref": get("invoice"), "currency": cur, "billed_amount": get("billed"),
                "billed_date": get("billed_date"), "collected_amount": get("collected"), "collected_date": get("collected_date"),
                "commission_pct": default_pct if pct in (None, "") else pct, "notes": get("notes")}
        form = {k: (v if isinstance(v, (datetime, date)) or v is None else str(v) if k != "commission_pct" else v) for k, v in form.items()}
        d, errs = parse_billing_form(form)
        ps_txt = get("ps"); ps = None
        if str(ps_txt or "").strip():
            ps, pe = parse_presales_split(*parse_split_text(ps_txt)); errs += pe
        if errs:
            res["errors"].append((n, "; ".join(errs))); continue
        res["rows"] += 1
        key = (d["record_id"], "inv", d["invoice_ref"].lower()) if d["invoice_ref"] else None
        akey = (d["record_id"], "amt", d["currency"], d["billed_date"], round(d["billed_amount"], 2))
        bid = existing.get(key) if key else None
        bid = bid or existing.get(akey)
        vals = (d["invoice_ref"], d["currency"], d["billed_amount"], d["billed_date"], d["collected_amount"], d["collected_date"], d["commission_pct"], d["notes"])
        if bid:
            conn.execute("UPDATE billings SET invoice_ref=?, currency=?, billed_amount=?, billed_date=?, collected_amount=?, collected_date=?, "
                         "commission_pct=?, notes=?, updated_at=? WHERE id=?", vals + (now, bid))
            res["updated"] += 1
        else:
            cur_ = conn.execute("INSERT INTO billings(invoice_ref,currency,billed_amount,billed_date,collected_amount,collected_date,commission_pct,notes,"
                                "record_id,created_at,updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?) RETURNING id", vals + (d["record_id"], now, now))
            bid = cur_.fetchone()[0]
            res["created"] += 1
        if ps:
            save_presales(conn, bid, ps)         # a blank Presales Split cell leaves an existing split untouched
        if key:
            existing[key] = bid
        existing[akey] = bid
    return res


@app.route("/commission/template.xlsx")
@admin_required
def billing_template():
    wb = Workbook(); ws = wb.active; ws.title = "Commission"
    ws.append(BILLING_HEADERS)
    ex = g.db.execute("SELECT company FROM records WHERE type='client' ORDER BY lower(company) LIMIT 2").fetchall()
    c1 = ex[0]["company"] if ex else "Example Client Ltd"
    ws.append([c1, "INV-1001", "INR", 1000000, "01-05-2026", 400000, "10-06-2026", g.cfg["commission_default_pct"], "first instalment", "Priya 60%, Rahul 40%"])
    ws.append([c1, "INV-1002", "INR", 500000, "01-07-2026", None, None, g.cfg["commission_default_pct"], "not collected yet", ""])
    ws.append([ex[1]["company"] if len(ex) > 1 else "Another Client", "", "USD", 12000, "15-07-2026", 12000, "30-07-2026", g.cfg["commission_default_pct"], "", ""])
    style_header(ws, [30, 14, 10, 16, 14, 17, 15, 14, 28, 30])
    w2 = wb.create_sheet("Clients")
    w2.append(["Client names you can use (exactly as written)", "Sales owner", "Presales lead"])
    for r in g.db.execute("SELECT company, owner, presales_lead FROM records WHERE type='client' ORDER BY lower(company)"):
        w2.append([r["company"], r["owner"], r["presales_lead"]])
    w2.column_dimensions["A"].width = 46; w2.column_dimensions["B"].width = 22; w2.column_dimensions["C"].width = 22
    w3 = wb.create_sheet("Read me")
    for line in ("One row per invoice / collection. Fill only the first sheet; columns marked * are required.",
                 "Client must match a client already in the system (see the Clients sheet). Currency: INR (default) or USD.",
                 "Dates as DD-MM-YYYY. Collected Amount and Collected Date go together; leave both empty if nothing is collected yet.",
                 "Commission % is the rate applied to the COLLECTED amount; leave it empty to use the default (" + str(g.cfg["commission_default_pct"]) + "%).",
                 "Re-uploading updates existing lines (matched on Client + Invoice, or Client + billed date + amount when there is no invoice), so you can upload collections as they come in.",
                 "Presales Split (optional): share the presales commission between several people, e.g. 'Priya 60%, Rahul 40%'. Must add up to 100. Empty = the client's presales lead gets all of it.",
                 "Use 'Dry run' on the upload screen to check the file without saving."):
        w3.append([line])
    w3.column_dimensions["A"].width = 150
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name="commission_template.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/commission/import", methods=["POST"])
@admin_required
def billing_import():
    f = request.files.get("file")
    if not f or not f.filename.lower().endswith(".xlsx"):
        flash("Choose an Excel (.xlsx) file.", "error")
        return redirect(url_for("data_page"))
    dry = request.form.get("dry_run") == "1"
    try:
        res = import_billings(g.db, f.stream, g.cfg["commission_default_pct"], dry)
    except Exception as exc:
        g.db.rollback(); log.warning("billing import failed: %s", exc)
        flash("Could not read that file - is it a valid .xlsx workbook?", "error")
        return redirect(url_for("data_page"))
    if dry:
        g.db.rollback()
    else:
        audit(g.db, g.user["username"], "billing_import", f"{f.filename[:60]}: {res['created']} added, {res['updated']} updated, {len(res['errors'])} problem(s)")
        g.db.commit()
    return render_template("commission_import.html", r=res)


# ---- query builder (simple in-app BI over prospects and clients)
Q_FIELDS = [
    ("type", "Type", "choice"), ("company", "Company", "text"), ("contact_name", "Contact", "text"), ("email", "E-mail", "text"),
    ("phone", "Phone", "text"), ("owner", "Sales owner", "choice"), ("presales_lead", "Presales lead", "choice"),
    ("region", "Region / Country", "choice"), ("product", "Product", "choice"), ("offering_type", "Product / Service", "choice"),
    ("source", "Lead source", "choice"), ("stage", "Stage", "choice"), ("probability", "Probability %", "num"),
    ("expected_close", "Expected close", "date"), ("value", "Value (INR)", "num"), ("value_usd", "Value (USD)", "num"),
    ("closed_date", "Closed date", "date"), ("closed_quarter", "Closed quarter", "text"), ("notes", "Notes", "text"),
    ("created_at", "Created on", "date"), ("updated_at", "Last updated", "date")]
Q_KIND = {k: kind for k, _, kind in Q_FIELDS}
Q_LABEL = {k: label for k, label, _ in Q_FIELDS}
Q_OPS = {
    "text": [("contains", "contains"), ("not_contains", "does not contain"), ("eq", "is"), ("neq", "is not"), ("starts", "starts with"),
             ("empty", "is empty"), ("notempty", "is not empty")],
    "choice": [("eq", "is"), ("neq", "is not"), ("contains", "contains"), ("empty", "is empty"), ("notempty", "is not empty")],
    "num": [("eq", "="), ("neq", "\u2260"), ("gt", ">"), ("gte", "\u2265"), ("lt", "<"), ("lte", "\u2264"), ("between", "between"),
            ("empty", "is empty"), ("notempty", "is not empty")],
    "date": [("eq", "on"), ("before", "before"), ("after", "after"), ("lte", "on or before"), ("gte", "on or after"), ("between", "between"),
             ("next_days", "in the next N days"), ("last_days", "in the last N days"), ("empty", "is empty"), ("notempty", "is not empty")]}
Q_OP_LABEL = {k: dict(v) for k, v in Q_OPS.items()}
Q_GROUPS = [("type", "Type"), ("owner", "Sales owner"), ("presales_lead", "Presales lead"), ("region", "Region / Country"), ("product", "Product"),
            ("offering_type", "Product / Service"), ("source", "Lead source"), ("stage", "Stage"),
            ("closed_fq", "Closed quarter (FY)"), ("expected_fq", "Expected close quarter (FY)"),
            ("closed_month", "Closed month"), ("expected_month", "Expected close month")]
Q_GROUP_LABEL = dict(Q_GROUPS)
Q_DEFAULT_COLS = ["company", "type", "stage", "owner", "presales_lead", "region", "product", "probability", "expected_close", "value", "value_usd", "closed_date"]
Q_MAX_ROWS = 50000
Q_SHOW_ROWS = 500


def query_parse(args):
    """Request args -> a validated query state. Nothing from the request ever reaches SQL except whitelisted column names."""
    st = {"type": args.get("type") if args.get("type") in ("prospect", "client") else "", "mode": "any" if args.get("mode") == "any" else "all",
          "filters": [], "errors": [], "group1": "", "group2": "", "gsort": args.get("gsort") if args.get("gsort") in ("records", "value") else "label",
          "sort": args.get("sort") if args.get("sort") in Q_LABEL else "company", "dir": "desc" if args.get("dir") == "desc" else "asc"}
    for k in ("group1", "group2"):
        if args.get(k) in Q_GROUP_LABEL:
            st[k] = args.get(k)
    if st["group2"] == st["group1"]:
        st["group2"] = ""
    if st["group2"] and not st["group1"]:
        st["group1"], st["group2"] = st["group2"], ""
    st["cols"] = [c for c in args.getlist("c") if c in Q_LABEL] or list(Q_DEFAULT_COLS)
    fs, os_, as_, bs = args.getlist("f"), args.getlist("o"), args.getlist("a"), args.getlist("b")
    for i, f in enumerate(fs):
        if not f:
            continue
        if f not in Q_KIND:
            st["errors"].append(f"Unknown field '{f}'."); continue
        kind, op = Q_KIND[f], (os_[i] if i < len(os_) else "")
        if op not in Q_OP_LABEL[kind]:
            st["errors"].append(f"{Q_LABEL[f]}: choose a condition."); continue
        a = (as_[i] if i < len(as_) else "").strip()
        b = (bs[i] if i < len(bs) else "").strip()
        flt = {"f": f, "o": op, "a": a, "b": b, "v1": None, "v2": None}
        if op not in ("empty", "notempty"):
            try:
                if op in ("next_days", "last_days"):
                    flt["v1"] = int(a); assert 0 <= flt["v1"] <= 36500
                elif kind == "date":
                    d1 = parse_date(a)
                    if not d1: raise ValueError
                    flt["v1"] = d1.isoformat()
                    if op == "between":
                        d2 = parse_date(b)
                        if not d2: raise ValueError
                        flt["v2"] = d2.isoformat()
                elif kind == "num":
                    flt["v1"] = parse_money(a)
                    if flt["v1"] is None: raise ValueError
                    if op == "between":
                        flt["v2"] = parse_money(b)
                        if flt["v2"] is None: raise ValueError
                else:
                    if not a: raise ValueError
                    flt["v1"] = a[:100]
            except (ValueError, AssertionError, TypeError):
                st["errors"].append(f"{Q_LABEL[f]}: enter a valid value for '{Q_OP_LABEL[kind][op]}'."); continue
        st["filters"].append(flt)
    return st


def query_where(st):
    parts, args = [], []
    today = datetime.now(TZ).date()
    for fl in st["filters"]:
        f, op, kind = fl["f"], fl["o"], Q_KIND[fl["f"]]
        col = f"substr({f},1,10)" if f in ("created_at", "updated_at") else f
        v1, v2 = fl["v1"], fl["v2"]
        if op == "empty":
            parts.append(f"{col} IS NULL" if kind == "num" else f"({col} IS NULL OR TRIM({col})='')")
        elif op == "notempty":
            parts.append(f"{col} IS NOT NULL" if kind == "num" else f"({col} IS NOT NULL AND TRIM({col})<>'')")
        elif kind in ("text", "choice"):
            if op == "eq":
                parts.append(f"lower({col})=lower(?)"); args.append(v1)
            elif op == "neq":
                parts.append(f"({col} IS NULL OR lower({col})<>lower(?))"); args.append(v1)
            elif op == "contains":
                parts.append(f"{col} {LIKE_OP} ? ESCAPE '\\'"); args.append(f"%{like_escape(v1)}%")
            elif op == "not_contains":
                parts.append(f"({col} IS NULL OR NOT ({col} {LIKE_OP} ? ESCAPE '\\'))"); args.append(f"%{like_escape(v1)}%")
            elif op == "starts":
                parts.append(f"{col} {LIKE_OP} ? ESCAPE '\\'"); args.append(f"{like_escape(v1)}%")
        elif kind == "num":
            sym = {"eq": "=", "neq": "<>", "gt": ">", "gte": ">=", "lt": "<", "lte": "<="}.get(op)
            if sym:
                parts.append(f"{col} {sym} ?"); args.append(v1)
            else:
                lo, hi = sorted((v1, v2)); parts.append(f"({col} >= ? AND {col} <= ?)"); args += [lo, hi]
        else:   # date
            if op == "next_days":
                parts.append(f"({col} >= ? AND {col} <= ?)"); args += [today.isoformat(), (today + timedelta(days=v1)).isoformat()]
            elif op == "last_days":
                parts.append(f"({col} >= ? AND {col} <= ?)"); args += [(today - timedelta(days=v1)).isoformat(), today.isoformat()]
            elif op == "between":
                lo, hi = sorted((v1, v2)); parts.append(f"({col} >= ? AND {col} <= ?)"); args += [lo, hi]
            else:
                sym = {"eq": "=", "before": "<", "after": ">", "lte": "<=", "gte": ">="}[op]
                parts.append(f"{col} {sym} ?"); args.append(v1)
    where = []
    if st["type"]:
        where.append("type=?"); args.insert(0, st["type"])
    if parts:
        where.append("(" + (" OR " if st["mode"] == "any" else " AND ").join(parts) + ")")
    return (" WHERE " + " AND ".join(where)) if where else "", args


def query_describe(st):
    out = []
    for fl in st["filters"]:
        kind = Q_KIND[fl["f"]]; lab = Q_OP_LABEL[kind][fl["o"]]
        v = "" if fl["o"] in ("empty", "notempty") else (f" {fl['a']} and {fl['b']}" if fl["o"] == "between" else f" {fl['a']}")
        out.append(f"{Q_LABEL[fl['f']]} {lab}{v}".strip())
    head = {"prospect": "Prospects", "client": "Clients", "": "Prospects and clients"}[st["type"]]
    return head + (f", where {'any' if st['mode'] == 'any' else 'all'} of: " + "; ".join(out) if out else "")


def _qgroup_value(r, key, fs):
    if key == "closed_fq":
        return fq_label(r["closed_date"], fs) if r["closed_date"] else ""
    if key == "expected_fq":
        return fq_label(r["expected_close"], fs) if r["expected_close"] else ""
    if key == "closed_month":
        return (r["closed_date"] or "")[:7]
    if key == "expected_month":
        return (r["expected_close"] or "")[:7]
    return (r[key] or "").strip()



def query_run(conn, cfg, st):
    """-> dict(headers, kinds, rows, total, shown, grouped). Row values are raw; kinds tell how to display / export each column."""
    fs = int(cfg["fy_start_month"])
    where, args = query_where(st)
    n = conn.execute("SELECT COUNT(*) FROM records" + where, args).fetchone()[0]
    res = {"matched": n, "grouped": bool(st["group1"]), "truncated": False, "totals": None}
    if n > Q_MAX_ROWS:
        st["errors"].append(f"{n:,} records match - narrow the filter below {Q_MAX_ROWS:,}.")
        res.update(headers=[], kinds=[], rows=[]); return res
    if st["group1"]:
        keys = [k for k in (st["group1"], st["group2"]) if k]
        groups = {}
        for r in conn.execute("SELECT * FROM records" + where, args).fetchall():
            gk = tuple(_qgroup_value(r, k, fs) for k in keys)
            gl = tuple(x.lower() for x in gk)
            g_ = groups.setdefault(gl, {"label": gk, "n": 0, "inr": 0.0, "usd": 0.0, "winr": 0.0, "wusd": 0.0, "psum": 0, "pn": 0})
            g_["n"] += 1
            vi, vu = r["value"] or 0, r["value_usd"] or 0
            pr = (r["probability"] or 0) if r["type"] == "prospect" and r["stage"] != "Lost" else None
            w = (pr / 100.0) if pr is not None else (1.0 if r["type"] == "client" else 0.0)
            g_["inr"] += vi; g_["usd"] += vu; g_["winr"] += vi * w; g_["wusd"] += vu * w
            if pr is not None:
                g_["psum"] += pr; g_["pn"] += 1
        rows = list(groups.values())
        if st["gsort"] == "records":
            rows.sort(key=lambda g_: (-g_["n"], g_["label"]))
        elif st["gsort"] == "value":
            rows.sort(key=lambda g_: (-g_["inr"], -g_["usd"], g_["label"]))
        else:
            rows.sort(key=lambda g_: tuple((x == "", x.lower()) for x in g_["label"]))
        res["headers"] = [Q_GROUP_LABEL[k] for k in keys] + ["Records", "Value (INR)", "Value (USD)", "Weighted (INR)", "Weighted (USD)", "Avg probability %"]
        res["kinds"] = ["text"] * len(keys) + ["int", "inr", "usd", "inr", "usd", "num1"]
        res["rows"] = [[x or "(blank)" for x in g_["label"]] + [g_["n"], g_["inr"], g_["usd"], g_["winr"], g_["wusd"],
                                                              (g_["psum"] / g_["pn"]) if g_["pn"] else None] for g_ in rows]
        tp = sum(g_["psum"] for g_ in rows); tn = sum(g_["pn"] for g_ in rows)
        res["totals"] = ["Total"] + [""] * (len(keys) - 1) + [sum(g_["n"] for g_ in rows), sum(g_["inr"] for g_ in rows), sum(g_["usd"] for g_ in rows),
                                                             sum(g_["winr"] for g_ in rows), sum(g_["wusd"] for g_ in rows), (tp / tn) if tn else None]
        return res
    cols = st["cols"]
    sc = st["sort"]
    expr = f"lower({sc})" if Q_KIND[sc] in ("text", "choice") else sc
    order = f"CASE WHEN {sc} IS NULL THEN 1 ELSE 0 END, {expr} {'DESC' if st['dir'] == 'desc' else 'ASC'}, id"
    rows = conn.execute("SELECT " + ",".join(cols) + " FROM records" + where + " ORDER BY " + order, args).fetchall()
    kmap = {"probability": "pct", "value": "inr", "value_usd": "usd", "expected_close": "date", "closed_date": "date", "created_at": "date", "updated_at": "date"}
    res["headers"] = [Q_LABEL[c] for c in cols]
    res["kinds"] = [kmap.get(c, "text") for c in cols]
    res["rows"] = [[(r[c][:10] if c in ("created_at", "updated_at") and r[c] else r[c]) for c in cols] for r in rows]
    return res


def qfmt(v, kind):
    if v is None or v == "":
        return ""
    if kind == "date":
        return fmt_date(v)
    if kind == "inr":
        return fmt_money(v, "\u20b9")
    if kind == "usd":
        return fmt_money(v, "$")
    if kind == "pct":
        return f"{v}%"
    if kind == "num1":
        return f"{v:.1f}"
    if kind == "int":
        return f"{int(v):,}"
    return str(v)


def query_choices():
    ch = {"type": ["prospect", "client"], "stage": list(STAGES)}
    for f in ("owner", "presales_lead", "region", "product", "offering_type", "source"):
        ch[f] = [r[0] for r in g.db.execute(f"SELECT DISTINCT {f} FROM records WHERE {f} IS NOT NULL AND {f}<>'' ORDER BY 1").fetchall()]
    return ch


def query_presets():
    today = datetime.now(TZ).date()
    fy = current_fy(g.cfg); lo, _ = period_range(g.cfg, fy, 0)
    def link(**kw):
        return url_for("query_page", run=1, **kw)
    return [
        ("Open prospects by sales owner", link(type="prospect", f=["stage"], o=["neq"], a=["Lost"], group1="owner", gsort="value")),
        ("Pipeline by region and product", link(type="prospect", f=["stage"], o=["neq"], a=["Lost"], group1="region", group2="product")),
        ("Overdue prospects", link(type="prospect", f=["stage", "expected_close"], o=["neq", "before"], a=["Lost", today.isoformat()], sort="expected_close")),
        ("Closing in next 30 days", link(type="prospect", f=["stage", "expected_close"], o=["neq", "next_days"], a=["Lost", "30"], sort="expected_close")),
        ("Clients won this financial year, by product", link(type="client", f=["closed_date"], o=["gte"], a=[lo], group1="product", gsort="value")),
        ("Prospects missing an owner", link(type="prospect", f=["owner"], o=["empty"], a=[""]))]


@app.route("/query")
@login_required
def query_page():
    st = query_parse(request.args)
    res = None
    if request.args.get("run"):
        if not st["errors"]:
            res = query_run(g.db, g.cfg, st)
        if res is not None:
            res["shown"] = res["rows"][:Q_SHOW_ROWS]
            res["more"] = max(len(res["rows"]) - Q_SHOW_ROWS, 0)
    meta = {"fields": [{"k": k, "l": l, "t": t} for k, l, t in Q_FIELDS], "ops": Q_OPS}
    return render_template("query.html", st=st, res=res, qfmt=qfmt, meta=meta, choices=query_choices(), presets=query_presets(),
                           fields=Q_FIELDS, groups=Q_GROUPS, kinds=Q_KIND, desc=query_describe(st))


@app.route("/query/export.xlsx")
@login_required
def query_export():
    st = query_parse(request.args)
    if st["errors"]:
        flash(" ".join(st["errors"]), "error")
        return redirect(url_for("query_page", **request.args))
    res = query_run(g.db, g.cfg, st)
    if st["errors"]:
        flash(" ".join(st["errors"]), "error")
        return redirect(url_for("query_page", **request.args))
    wb = Workbook(); ws = wb.active; ws.title = "Query"
    ws.append(res["headers"])
    for row in res["rows"]:
        out = []
        for v, k in zip(row, res["kinds"]):
            if k == "date" and v:
                d = parse_date(v); out.append(d if d else v)
            else:
                out.append(v)
        ws.append(out)
    if res["totals"]:
        ws.append(res["totals"])
        for c in ws[ws.max_row]:
            c.font = Font(bold=True)
    for ci, k in enumerate(res["kinds"], start=1):
        for r in range(2, ws.max_row + 1):
            c = ws.cell(row=r, column=ci)
            if k == "date":
                c.number_format = "DD-MMM-YYYY"
            elif k in ("inr", "usd"):
                c.number_format = "#,##0.00"
    style_header(ws, [26] * len(res["headers"]))
    w2 = wb.create_sheet("Criteria")
    w2.append(["Query"]); w2.append([query_describe(st)])
    if st["group1"]:
        w2.append(["Grouped by: " + ", ".join(Q_GROUP_LABEL[k] for k in (st["group1"], st["group2"]) if k)])
    w2.append([f"{len(res['rows'])} row(s) · run by {g.user['username']} on {datetime.now(TZ).strftime('%d-%b-%Y %H:%M')}"])
    w2.column_dimensions["A"].width = 120
    audit(g.db, g.user["username"], "query_export", f"{len(res['rows'])} row(s): {query_describe(st)[:200]}")
    g.db.commit()
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return send_file(bio, as_attachment=True, download_name="query_result.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---- global search
SEARCH_COLS = ("company", "contact_name", "email", "owner", "presales_lead", "region", "product", "phone")


def like_escape(q):
    return q.replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")


def search_records(db, q, limit):
    pat = f"%{like_escape(q)}%"
    cond = " OR ".join(f"{c} {LIKE_OP} ? ESCAPE '\\'" for c in SEARCH_COLS)
    return db.execute(f"SELECT id, type, company, contact_name, owner, stage, product, closed_date FROM records WHERE {cond} "
                      f"ORDER BY CASE WHEN lower(company) LIKE ? THEN 0 ELSE 1 END, lower(company) LIMIT ?",
                      [pat] * len(SEARCH_COLS) + [like_escape(q.lower()) + "%", limit]).fetchall()


@app.route("/api/search")
@login_required
def api_search():
    q = request.args.get("q", "").strip()[:60]
    if len(q) < 2:
        return jsonify(items=[])
    pat = f"%{like_escape(q)}%"
    items = []
    for r in search_records(g.db, q, 7):
        sub = ("Client" if r["type"] == "client" else f"Prospect \u00b7 {r['stage']}") + (f" \u00b7 {r['owner']}" if r["owner"] else "")
        if r["contact_name"]:
            sub += f" \u00b7 {r['contact_name']}"
        items.append({"kind": "record", "label": r["company"], "sub": sub, "url": url_for("record_edit", rid=r["id"])})
    for r in g.db.execute(f"SELECT owner, COUNT(*) AS n FROM records WHERE owner {LIKE_OP} ? ESCAPE '\\' GROUP BY owner "
                          "ORDER BY n DESC LIMIT 3", (pat,)).fetchall():
        items.append({"kind": "rep", "label": r["owner"], "sub": f"Sales rep \u00b7 {r['n']} record(s)", "url": url_for("search_page", q=r["owner"])})
    for r in g.db.execute(f"SELECT name FROM products WHERE name {LIKE_OP} ? ESCAPE '\\' ORDER BY lower(name) LIMIT 2", (pat,)).fetchall():
        items.append({"kind": "product", "label": r["name"], "sub": "Product", "url": url_for("search_page", q=r["name"])})
    return jsonify(items=items)


@app.route("/search")
@login_required
def search_page():
    q = request.args.get("q", "").strip()[:60]
    rows = search_records(g.db, q, 200) if q else []
    return render_template("search.html", q=q, rows=rows)

# ---- admin: speed check
def db_location(url):
    """(host, cloud region guess, pooled?) from a Postgres URL, without exposing credentials."""
    from urllib.parse import urlparse
    host = urlparse(url).hostname or ""
    m = re.search(r"\b((?:us|eu|ap|sa|ca|me|af)-[a-z]+-\d)\b", host)
    return host, (m.group(1) if m else None), ("-pooler" in host or "pooler" in host)


# Vercel region -> the AWS region it sits in (used to compare with the database region)
VERCEL_TO_AWS = {"iad1": "us-east-1", "cle1": "us-east-2", "sfo1": "us-west-1", "pdx1": "us-west-2", "bom1": "ap-south-1",
                 "sin1": "ap-southeast-1", "syd1": "ap-southeast-2", "hnd1": "ap-northeast-1", "icn1": "ap-northeast-2",
                 "fra1": "eu-central-1", "dub1": "eu-west-1", "lhr1": "eu-west-2", "cdg1": "eu-west-3", "arn1": "eu-north-1",
                 "gru1": "sa-east-1", "yul1": "ca-central-1"}


@app.route("/admin/speed")
@admin_required
def speed_check():
    info = {"backend": "PostgreSQL" if USE_PG else "SQLite", "on_vercel": ON_VERCEL,
            "vercel_region": os.environ.get("VERCEL_REGION") or "", "verdicts": []}
    pings, connect_ms = [], None
    if USE_PG:
        host, region, pooled = db_location(DATABASE_URL)
        info.update(host=host, db_region=region, pooled=pooled)
        t = time.perf_counter(); tmp = _new_pg(); connect_ms = (time.perf_counter() - t) * 1000
        try:
            tmp.autocommit = True
            for _ in range(6):
                t = time.perf_counter(); tmp.execute("SELECT 1").fetchone(); pings.append((time.perf_counter() - t) * 1000)
        finally:
            tmp.close()
        pings = pings[1:]
    else:
        for _ in range(5):
            t = time.perf_counter(); g.db.execute("SELECT 1").fetchone(); pings.append((time.perf_counter() - t) * 1000)
    rtt = sum(pings) / len(pings)
    info.update(rtt=rtt, connect_ms=connect_ms, queries_per_page=5)
    est = rtt * 5
    info["est_page_ms"] = est
    v = info["verdicts"]
    if not USE_PG:
        v.append(("ok", "SQLite on local disk: no network latency."))
    elif rtt < 15:
        v.append(("ok", f"Database round trip is {rtt:.0f} ms - the database is close to the app. Slowness is not from the database distance."))
    else:
        v.append(("bad" if rtt > 60 else "warn", f"Each database call takes ~{rtt:.0f} ms. A page makes 3-12 calls, so expect roughly {est/1000:.1f}-{rtt*12/1000:.1f} s per page from distance alone."))
    if USE_PG and connect_ms and connect_ms > 400:
        v.append(("bad" if connect_ms > 1500 else "warn", f"Opening a new connection took {connect_ms:.0f} ms (paid on each cold start). "
                  + ("A value above ~1.5 s usually means the free database was asleep and woke up." if connect_ms > 1500 else "Distance and TLS setup add up here.")))
    if USE_PG and ON_VERCEL:
        aws = VERCEL_TO_AWS.get(info["vercel_region"])
        if info.get("db_region") and aws and aws != info["db_region"]:
            v.append(("bad", f"App runs in {info['vercel_region']} ({aws}) but the database is in {info['db_region']}. "
                             "Pin the app next to the database: set \"regions\" in vercel.json (see the README, Speed on Vercel) and redeploy."))
        elif not info.get("db_region"):
            v.append(("warn", "Could not tell the database region from its address. Compare it with the app region shown here."))
        if not info.get("pooled"):
            v.append(("warn", "The database address is not the pooled one (no '-pooler' in the host). Use Neon's pooled connection string for serverless."))
    return render_template("speed.html", i=info, pings=pings)

# ---- admin: product master
def product_rows():
    use = {}
    for r in g.db.execute("SELECT lower(product) p, type, COUNT(*) n FROM records "
                          "WHERE product IS NOT NULL AND product<>'' GROUP BY 1, 2"):
        use.setdefault(r["p"], {"prospect": 0, "client": 0})[r["type"]] = r["n"]
    rows = []
    for r in g.db.execute("SELECT * FROM products ORDER BY active DESC, lower(name)"):
        u = use.get(r["name"].lower(), {"prospect": 0, "client": 0})
        rows.append({"id": r["id"], "name": r["name"], "active": r["active"],
                     "prospects": u["prospect"], "clients": u["client"]})
    return rows


@app.route("/admin/products", methods=["GET", "POST"])
@admin_required
def products():
    if request.method == "POST":
        name = clean_text(request.form.get("name"), 120)
        if not name:
            flash("Enter a product name.", "error")
        elif name.lower() in product_map(g.db):
            flash(f"'{name}' is already in the list.", "error")
        else:
            add_product(g.db, name)
            audit(g.db, g.user["username"], "product_added", name)
            g.db.commit()
            flash(f"'{name}' added – it now appears in the product dropdown.", "ok")
            return redirect(url_for("products"))
    return render_template("products.html", rows=product_rows())


def _product_or_404(pid):
    row = g.db.execute("SELECT * FROM products WHERE id=?", (pid,)).fetchone()
    if not row:
        abort(404)
    return row


@app.route("/admin/products/<int:pid>/rename", methods=["POST"])
@admin_required
def product_rename(pid):
    row = _product_or_404(pid)
    new = clean_text(request.form.get("name"), 120)
    clash = product_map(g.db).get((new or "").lower())
    if not new:
        flash("Enter a product name.", "error")
    elif clash and clash != row["name"] and new.lower() != row["name"].lower():
        flash(f"'{new}' already exists.", "error")
    elif new != row["name"]:
        g.db.execute("UPDATE products SET name=? WHERE id=?", (new, pid))
        n = g.db.execute("UPDATE records SET product=? WHERE lower(product)=lower(?)",
                         (new, row["name"])).rowcount
        audit(g.db, g.user["username"], "product_renamed", f"{row['name']} -> {new} ({n} record(s))")
        g.db.commit()
        flash(f"Renamed to '{new}' ({n} record(s) updated).", "ok")
    return redirect(url_for("products"))


@app.route("/admin/products/<int:pid>/toggle", methods=["POST"])
@admin_required
def product_toggle(pid):
    row = _product_or_404(pid)
    g.db.execute("UPDATE products SET active=? WHERE id=?", (0 if row["active"] else 1, pid))
    audit(g.db, g.user["username"], "product_disabled" if row["active"] else "product_enabled", row["name"])
    g.db.commit()
    flash(f"'{row['name']}' {'hidden from' if row['active'] else 'back in'} the dropdown.", "ok")
    return redirect(url_for("products"))


@app.route("/admin/products/<int:pid>/delete", methods=["POST"])
@admin_required
def product_delete(pid):
    row = _product_or_404(pid)
    used = g.db.execute("SELECT COUNT(*) FROM records WHERE lower(product)=lower(?)", (row["name"],)).fetchone()[0]
    if used:
        flash(f"'{row['name']}' is used by {used} record(s) – hide it instead of deleting.", "error")
    else:
        g.db.execute("DELETE FROM products WHERE id=?", (pid,))
        audit(g.db, g.user["username"], "product_deleted", row["name"])
        g.db.commit()
        flash(f"'{row['name']}' deleted.", "ok")
    return redirect(url_for("products"))


DELETE_SCOPES = {"prospects": ("prospect",), "clients": ("client",), "all": ("prospect", "client")}


@app.route("/admin/delete-data", methods=["GET", "POST"])
@admin_required
def danger_zone():
    def counts():
        rows = {r["type"]: r["n"] for r in g.db.execute("SELECT type, COUNT(*) n FROM records GROUP BY type")}
        return {"prospects": rows.get("prospect", 0), "clients": rows.get("client", 0)}

    if request.method == "POST":
        scope = request.form.get("scope", "")
        if scope not in DELETE_SCOPES:
            abort(400)
        if request.form.get("confirm", "").strip() != "DELETE":
            flash("Nothing deleted - type the word DELETE (capital letters) in the confirmation box.", "error")
        elif not check_password_hash(g.user["password_hash"], request.form.get("password", "")):
            audit(g.db, g.user["username"], "delete_data_denied", f"scope={scope}: wrong password")
            g.db.commit()
            flash("Nothing deleted - your admin password was incorrect.", "error")
        else:
            kinds = DELETE_SCOPES[scope]
            n = sum(counts()["prospects" if k == "prospect" else "clients"] for k in kinds)
            g.db.execute(f"DELETE FROM billing_presales WHERE billing_id IN (SELECT id FROM billings WHERE record_id IN "
                         f"(SELECT id FROM records WHERE type IN ({','.join('?' * len(kinds))})))", kinds)
            g.db.execute(f"DELETE FROM billings WHERE record_id IN (SELECT id FROM records WHERE type IN ({','.join('?' * len(kinds))}))", kinds)
            g.db.execute(f"DELETE FROM records WHERE type IN ({','.join('?' * len(kinds))})", kinds)
            audit(g.db, g.user["username"], "delete_data", f"scope={scope}: {n} record(s) deleted")
            g.db.commit()
            flash(f"Deleted {n} record(s) ({scope}).", "ok")
            return redirect(url_for("danger_zone"))
    return render_template("danger.html", n=counts())


# ---- Vercel Cron (runs daily; sends only on the admin's chosen weekday)
@app.route("/api/cron/reminders")
def cron_reminders():
    secret = os.environ.get("CRON_SECRET", "")
    sent = request.headers.get("Authorization", "")
    if not secret or not secrets.compare_digest(sent.encode(), f"Bearer {secret}".encode()):
        return "Unauthorized", 401
    maybe_send_weekly(g.db, ignore_hour=True)   # cron timing is only hour-accurate on some plans
    return {"ok": True, "status": get_settings(g.db)["reminder_status"]}


# ---- CLI helpers
@app.cli.command("send-reminders")
def cli_send_reminders():
    """Send the weekly prospect reminder immediately (for cron use)."""
    conn = connect()
    n = send_reminder_now(conn)
    print(f"Sent to {n} recipient(s)")


@app.cli.command("reset-password")
def cli_reset_password():
    """Reset a user's password: flask --app app reset-password USERNAME"""
    import click
    username = click.prompt("Username")
    pw = click.prompt("New password", hide_input=True, confirmation_prompt=True)
    problem = password_problem(pw, username)
    if problem:
        raise click.ClickException(problem)
    conn = connect()
    cur = conn.execute("UPDATE users SET password_hash=?, must_change=1, active=1, failed_attempts=0, "
                       "locked_until=NULL, pw_version=pw_version+1 WHERE lower(username)=lower(?)",
                       (generate_password_hash(pw), username))
    conn.commit()
    print("Password reset." if cur.rowcount else "No such user.")


if __name__ == "__main__":
    start_scheduler()
    app.run(host=os.environ.get("CRM_HOST", "127.0.0.1"), port=int(os.environ.get("PORT", 5000)))
