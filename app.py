"""Deinony Cash: personal finance dashboard.

Local:  python app.py            -> SQLite file in data/, localhost only. No login unless APP_USERS is set.
Hosted: set DATABASE_URL (Postgres), APP_USERS and SECRET_KEY -> login required.
APP_USERS=name:password,name2:password2  (each account sees only its own data)
"""
import hashlib
import hmac
import io
import os
import re
import secrets
import time
from collections import Counter
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import unquote

import openpyxl
from flask import Flask, jsonify, request, send_from_directory, session
from sqlalchemy import (Column, Float, MetaData, String, Table, create_engine, delete, func,
                        insert, select)
from sqlalchemy.pool import NullPool

ROOT = Path(__file__).parent
if (ROOT / ".env").exists():  # local only: on Vercel set these in Settings, Environment Variables
    for line in (ROOT / ".env").read_text().splitlines():
        k, _, v = line.partition("=")
        if k.strip() and not k.lstrip().startswith("#"):
            os.environ.setdefault(k.strip(), v.strip().strip("'\""))
# Neon via Vercel sets DATABASE_URL; databases migrated from the old Vercel Postgres may only have POSTGRES_URL.
DB_URL = os.environ.get("DATABASE_URL") or os.environ.get("POSTGRES_URL") or ""
# Passwords may not contain ","; a name is everything before the first ":".
USERS = dict(u.strip().partition(":")[::2] for u in os.environ.get("APP_USERS", "").split(",") if u.strip())
SECRET = os.environ.get("SECRET_KEY", "")
HOSTED = bool(os.environ.get("VERCEL") or DB_URL)
LOGIN = HOSTED or bool(USERS)

# Fail closed: never serve financial data online without a login and a real database.
if LOGIN:
    problems = [m for bad, m in [
        (HOSTED and not re.match(r"postgres(ql)?://", DB_URL), "DATABASE_URL must be a Postgres URL"),
        (not USERS, "APP_USERS must list at least one name:password"),
        (any(not n or len(pw) < 10 for n, pw in USERS.items()), "every APP_USERS password needs at least 10 characters"),
        (len(SECRET) < 32, "SECRET_KEY must have at least 32 characters"),
    ] if bad]
    if problems:
        raise RuntimeError("Hosted mode is not configured: " + "; ".join(problems))

app = Flask(__name__, static_folder=None)
app.config.update(
    SECRET_KEY=SECRET or secrets.token_hex(32),
    MAX_CONTENT_LENGTH=4 * 1024 * 1024,  # Vercel rejects bodies above 4.5 MB
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=HOSTED,  # local login runs on plain http
    PERMANENT_SESSION_LIFETIME=timedelta(days=30),
    # Without a login only this computer may ask (also blocks DNS rebinding).
    TRUSTED_HOSTS=None if HOSTED else ["localhost", "127.0.0.1"],
)

# ---------- Database ----------
if HOSTED:
    # NullPool and no prepared statements: safe for serverless and pooled Postgres.
    engine = create_engine(re.sub(r"^postgres(ql)?://", "postgresql+psycopg://", DB_URL),
                           poolclass=NullPool, connect_args={"prepare_threshold": None})
else:
    (ROOT / "data").mkdir(exist_ok=True)
    engine = create_engine(f"sqlite:///{ROOT / 'data' / 'uang.db'}")

meta = MetaData()  # "uang_" prefix: the database may be shared with other projects
# Owner = login name ("" without login). New table names: the old ones had no owner column.
TX = Table("uang_user_tx", meta,
           Column("owner", String(64), primary_key=True),
           Column("id", String(64), primary_key=True),
           Column("day", String(10), nullable=False, index=True),
           Column("account", String, nullable=False),
           Column("note", String, nullable=False),
           Column("amount", Float, nullable=False),
           Column("kind", String(1), nullable=False),  # x expense, i income, t transfer
           Column("category", String, nullable=False))
# Kept apart from tx so corrections survive a re-import of the same file.
EDIT = Table("uang_user_category_edit", meta,
             Column("owner", String(64), primary_key=True),
             Column("tx_id", String(64), primary_key=True),
             Column("category", String, nullable=False))
# Imported rows the owner deleted or edited: a re-import of the same file must not bring them back.
HIDE = Table("uang_user_hidden", meta,
             Column("owner", String(64), primary_key=True),
             Column("tx_id", String(64), primary_key=True))
FAIL = Table("uang_login_fail", meta, Column("at", Float, primary_key=True))
_ready = False


@app.before_request
def prepare():
    global _ready
    if not _ready:
        meta.create_all(engine)
        _ready = True
    # Checked every request, so removing an account from APP_USERS locks it out at once.
    if LOGIN and request.path.startswith("/api/") and request.path != "/api/login" and session.get("user") not in USERS:
        return jsonify(error="Masuk dulu."), 401


def me():
    return session.get("user", "") if LOGIN else ""


@app.after_request
def headers(r):
    r.headers["X-Content-Type-Options"] = "nosniff"
    r.headers["X-Frame-Options"] = "DENY"
    r.headers["Referrer-Policy"] = "no-referrer"
    r.headers.setdefault("Cache-Control", "no-store")
    return r


# ---------- Excel ----------
NAMES = {"food": "Makan", "kost": "Kost", "apparel": "Pakaian", "other": "Lainnya", "family": "Keluarga",
         "coffe": "Kopi", "coffee": "Kopi", "transport": "Transport", "technology": "Teknologi",
         "internet": "Internet", "skincare": "Skincare", "health": "Kesehatan", "salary": "Gaji",
         "project": "Project"}
COLUMNS = ["Period", "Accounts", "Category", "Note", "IDR", "Income/Expense"]


def clean_category(s):
    s = re.sub(r"[^\w &/-]", "", str(s or "")).strip()
    return NAMES.get(s.lower(), s) or "Lainnya"


def to_day(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    m = re.match(r"\d{4}-\d\d-\d\d", str(v or ""))
    try:
        return date.fromisoformat(m[0]).isoformat() if m else None
    except ValueError:
        return None


def parse(data):
    """Return (transactions, number of unreadable rows). Raise ValueError with a user-facing message."""
    try:
        rows = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True)
        head = [str(c or "").strip() for c in next(rows, [])]
        rows = list(rows)
    except Exception:
        raise ValueError("File ini tidak bisa dibaca sebagai Excel .xlsx.")
    missing = [c for c in COLUMNS if c not in head]
    if missing:
        raise ValueError("Kolom tidak ditemukan: " + ", ".join(missing) + ".")
    at = [head.index(c) for c in COLUMNS]  # first match: the export repeats "Accounts"
    out, seen, bad = [], Counter(), 0
    for r in rows:
        if not any(c not in (None, "") for c in r):
            continue
        r = list(r) + [None] * (len(head) - len(r))
        period, account, category, note, amount, kind = (r[i] for i in at)
        day, kind = to_day(period), str(kind or "").lower()
        k = "x" if kind.startswith("exp") else "i" if kind.startswith("income") else "t" if kind.startswith("transfer") else None
        try:
            amount = float(amount)
            valid = abs(amount) < 1e15  # also rejects nan and inf
        except (TypeError, ValueError):
            valid = False
        if not (day and k and valid):
            bad += 1
            continue
        account, note = str(account or "Tanpa akun").strip(), str(note if note is not None else "").strip()
        key = "|".join([day, account, note, f"{amount:.2f}", kind])
        seen[key] += 1  # identical purchases on one day stay separate rows
        out.append(dict(id=hashlib.sha256(f"{key}|{seen[key]}".encode()).hexdigest(), day=day,
                        account="Tanpa akun" if account == "Bank Accounts" else account, note=note,
                        amount=amount, kind=k, category="Transfer" if k == "t" else clean_category(category)))
    if not out:
        raise ValueError("Tidak ada transaksi di file ini.")
    return out, bad


# ---------- Routes ----------
@app.get("/")
def home():
    return send_from_directory(ROOT / "web", "index.html")


# Home-screen icons: iOS ignores SVG favicons and looks for /apple-touch-icon.png.
ICONS = {"apple-touch-icon.png": "icon-180.png", "icon-192.png": "icon-192.png",
         "icon-512.png": "icon-512.png", "manifest.webmanifest": "manifest.webmanifest"}


@app.get("/<any('apple-touch-icon.png', 'icon-192.png', 'icon-512.png', 'manifest.webmanifest'):name>")
def icon(name):
    r = send_from_directory(ROOT / "web", ICONS[name])
    r.headers["Cache-Control"] = "private, max-age=86400"  # private: a logged-in response also refreshes the session cookie
    return r


@app.post("/api/login")
def login():
    if not LOGIN:
        return jsonify(ok=True)
    now = time.time()
    with engine.begin() as c:
        c.execute(delete(FAIL).where(FAIL.c.at < now - 900))
        # ponytail: global limit, so an attacker can block new logins for 15 minutes; go per-IP if that happens
        if c.scalar(select(func.count()).select_from(FAIL)) >= 10:
            return jsonify(error="Terlalu banyak percobaan. Coba lagi 15 menit lagi."), 429
        body = request.get_json(silent=True) or {}
        name, given = str(body.get("username", "")).strip().lower(), str(body.get("password", ""))
        real = USERS.get(name)
        # Compare even for an unknown name, so timing does not reveal which names exist.
        if not hmac.compare_digest(given.encode(), (real or secrets.token_hex(16)).encode()) or real is None:
            c.execute(insert(FAIL).values(at=now))
            return jsonify(error="Username atau kata sandi salah."), 401
    session.clear()
    session.permanent = True
    session["user"] = name
    return jsonify(ok=True)


@app.post("/api/logout")
def logout():
    session.clear()
    return jsonify(ok=True)


@app.get("/api/tx")
def list_tx():
    q = (select(TX, EDIT.c.category.label("edited"))
         .outerjoin(EDIT, (EDIT.c.tx_id == TX.c.id) & (EDIT.c.owner == TX.c.owner))
         .where(TX.c.owner == me()).order_by(TX.c.day.desc(), TX.c.id))
    with engine.connect() as c:
        rows = c.execute(q).all()
    return jsonify(login=LOGIN, user=me(), tx=[dict(id=r.id, d=r.day, a=r.account, n=r.note, v=r.amount, k=r.kind,
                                          c=r.edited or r.category) for r in rows])


@app.post("/api/import")
def import_file():
    f = request.files.get("file")
    if not f:
        return jsonify(error="Pilih file Excel dulu."), 400
    try:
        tx, bad = parse(f.read())
    except ValueError as e:
        return jsonify(error=str(e)), 400
    first, last = min(t["day"] for t in tx), max(t["day"] for t in tx)
    # A file replaces everything inside its own date range, so importing twice never doubles data.
    # Manual entries ("m:" ids) are never replaced: they exist only here.
    inside = (TX.c.owner == me()) & TX.c.day.between(first, last) & ~TX.c.id.startswith(MANUAL)
    with engine.begin() as c:
        hit = c.scalar(select(func.count()).select_from(TX).where(inside))
        if hit and request.form.get("replace") != "1":
            return jsonify(replace=hit, first=first, last=last, count=len(tx)), 409
        hidden = set(c.scalars(select(HIDE.c.tx_id).where(HIDE.c.owner == me())))
        c.execute(delete(TX).where(inside))
        keep = [dict(t, owner=me()) for t in tx if t["id"] not in hidden]
        if keep:
            c.execute(insert(TX), keep)
    return jsonify(count=len(tx), skipped=bad, last=last)


MANUAL = "m:"


BAD_TX = "Isi tanggal, nominal, kategori, dan akun dengan benar."


def read_tx():
    """The posted transaction as a row without owner and id, or None when invalid."""
    b = request.get_json(silent=True) or {}
    day, kind, amount = to_day(b.get("day")), b.get("kind"), b.get("amount")
    category, account, note = (str(b.get(k) or "").strip() for k in ("category", "account", "note"))
    if not (day and kind in ("x", "i") and type(amount) in (int, float) and 0 < amount < 1e15
            and 0 < len(category) <= 60 and 0 < len(account) <= 60 and len(note) <= 200):
        return None
    return dict(day=day, account=account, note=note, amount=float(amount), kind=kind, category=category)


def drop(c, tx_id):
    """Delete one of the owner's rows; an imported one is also hidden from later imports."""
    tx_id = unquote(tx_id)  # Vercel's runtime does not decode the path: "m:" arrives as "m%3A"
    c.execute(delete(EDIT).where(EDIT.c.owner == me(), EDIT.c.tx_id == tx_id))
    n = c.execute(delete(TX).where(TX.c.owner == me(), TX.c.id == tx_id)).rowcount
    if n and not tx_id.startswith(MANUAL):
        c.execute(insert(HIDE).values(owner=me(), tx_id=tx_id))
    return n


@app.post("/api/tx")
def add_tx():
    tx = read_tx()
    if not tx:
        return jsonify(error=BAD_TX), 400
    tx.update(owner=me(), id=MANUAL + secrets.token_hex(16))
    with engine.begin() as c:
        c.execute(insert(TX).values(**tx))
    return jsonify(id=tx["id"])


@app.put("/api/tx/<tx_id>")
def edit_tx(tx_id):
    """An edited row becomes a manual one, so a re-import never overwrites the edit."""
    tx = read_tx()
    if not tx:
        return jsonify(error=BAD_TX), 400
    tx.update(owner=me(), id=MANUAL + secrets.token_hex(16))
    with engine.begin() as c:
        if not drop(c, tx_id):
            return jsonify(error="Transaksi tidak ditemukan."), 404
        c.execute(insert(TX).values(**tx))
    return jsonify(id=tx["id"])


@app.delete("/api/tx/<tx_id>")
def delete_tx(tx_id):
    with engine.begin() as c:
        n = drop(c, tx_id)
    return (jsonify(ok=True), 200) if n else (jsonify(error="Transaksi tidak ditemukan."), 404)


@app.post("/api/category")
def set_category():
    body = request.get_json(silent=True) or {}
    ids, category = body.get("ids"), body.get("category")
    if not (isinstance(ids, list) and 0 < len(ids) <= 5000 and all(isinstance(i, str) for i in ids)
            and isinstance(category, str) and 0 < len(category.strip()) <= 60):
        return jsonify(error="Permintaan tidak valid."), 400
    with engine.begin() as c:
        known = c.scalars(select(TX.c.id).where(TX.c.owner == me(), TX.c.id.in_(ids), TX.c.kind != "t")).all()
        if known:
            c.execute(delete(EDIT).where(EDIT.c.owner == me(), EDIT.c.tx_id.in_(known)))
            c.execute(insert(EDIT), [dict(owner=me(), tx_id=i, category=category.strip()) for i in known])
    return jsonify(count=len(known))


@app.delete("/api/tx")
def wipe():
    with engine.begin() as c:
        for t in (EDIT, HIDE, TX):
            c.execute(delete(t).where(t.c.owner == me()))
    return jsonify(ok=True)


@app.errorhandler(413)
def too_big(_):
    return jsonify(error="File terlalu besar. Batasnya 4 MB."), 413


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", 5001)))
