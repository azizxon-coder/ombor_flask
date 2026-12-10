# -*- coding: utf-8 -*-
"""Ombor hisob-kitob dasturi — Flask + SQLite.

Ishga tushirish:   python app.py      ->  http://127.0.0.1:5000
Birinchi kirish:   admin / admin123   (kirgach parolni almashtirish so'raladi)
"""
import io
import math
import os
import re
import secrets
import sqlite3
from datetime import date, datetime
from functools import wraps
from itertools import islice
from urllib.parse import urlparse

from flask import (Flask, abort, flash, g, redirect, render_template, request,
                   send_file, session, url_for)
from markupsafe import Markup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from werkzeug.security import check_password_hash, generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("OMBOR_DB", os.path.join(BASE_DIR, "ombor.db"))
KEY_PATH = os.path.join(BASE_DIR, "secret.key")
PER_PAGE = 100
MAX_IMPORT_ROWS = 20000
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

MONTHS = ["Yanvar", "Fevral", "Mart", "Aprel", "May", "Iyun", "Iyul",
          "Avgust", "Sentabr", "Oktabr", "Noyabr", "Dekabr"]

STATUS_SQL = ("CASE WHEN stock <= 0 THEN 'out' "
              "WHEN min_stock > 0 AND stock <= min_stock THEN 'low' "
              "ELSE 'ok' END")


def load_secret_key():
    env = os.environ.get("SECRET_KEY")
    if env:
        return env
    if os.path.exists(KEY_PATH):
        with open(KEY_PATH, encoding="utf-8") as fh:
            return fh.read().strip()
    key = secrets.token_hex(32)
    with open(KEY_PATH, "w", encoding="utf-8") as fh:
        fh.write(key)
    try:
        os.chmod(KEY_PATH, 0o600)
    except OSError:
        pass
    return key


app = Flask(__name__)
app.config.update(
    SECRET_KEY=load_secret_key(),
    MAX_CONTENT_LENGTH=10 * 1024 * 1024,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
)

# --------------------------------------------------------------------------
# Ma'lumotlar bazasi
# --------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    username      TEXT NOT NULL UNIQUE COLLATE NOCASE,
    password_hash TEXT NOT NULL,
    is_admin      INTEGER NOT NULL DEFAULT 0,
    must_change   INTEGER NOT NULL DEFAULT 0,
    created_at    TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS products (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    code       TEXT,
    code_key   TEXT UNIQUE,
    name       TEXT NOT NULL,
    name_key   TEXT NOT NULL UNIQUE,
    unit       TEXT NOT NULL DEFAULT 'dona',
    buy_price  REAL NOT NULL DEFAULT 0,
    sell_price REAL NOT NULL DEFAULT 0,
    stock      REAL NOT NULL DEFAULT 0,
    min_stock  REAL NOT NULL DEFAULT 0,
    active     INTEGER NOT NULL DEFAULT 1,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS sales (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    product_id INTEGER NOT NULL REFERENCES products(id),
    sale_date  TEXT NOT NULL,
    qty        REAL NOT NULL,
    price      REAL NOT NULL,
    buy_price  REAL NOT NULL DEFAULT 0,
    deducted   INTEGER NOT NULL DEFAULT 1,
    note       TEXT,
    user_id    INTEGER,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_sales_date ON sales(sale_date);
CREATE INDEX IF NOT EXISTS idx_sales_product ON sales(product_id);
CREATE TABLE IF NOT EXISTS stock_in (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    product_id INTEGER NOT NULL REFERENCES products(id),
    in_date    TEXT NOT NULL,
    qty        REAL NOT NULL,
    buy_price  REAL NOT NULL DEFAULT 0,
    note       TEXT,
    user_id    INTEGER,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_stockin_date ON stock_in(in_date);
"""


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def close_db(_exc):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(DB_PATH)
    try:
        db.execute("PRAGMA journal_mode = WAL")
        db.executescript(SCHEMA)
        if db.execute("SELECT COUNT(*) FROM users").fetchone()[0] == 0:
            db.execute(
                "INSERT INTO users (username, password_hash, is_admin, must_change) "
                "VALUES (?, ?, 1, 1)",
                ("admin", generate_password_hash("admin123")),
            )
        db.commit()
    finally:
        db.close()


# --------------------------------------------------------------------------
# Yordamchi funksiyalar
# --------------------------------------------------------------------------
def clean(s):
    return " ".join(str(s if s is not None else "").split())


def key(s):
    return clean(s).casefold()


def cell_text(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return clean(v)


def parse_num(value, default=0.0):
    """Sonni o'qiydi: 1200, '1 200,50', None -> default. Xato bo'lsa ValueError."""
    if value is None:
        return default
    if isinstance(value, bool):
        raise ValueError("bool")
    if isinstance(value, (int, float)):
        num = float(value)
    else:
        s = str(value).replace(" ", "").replace(" ", "").strip()
        if s == "":
            return default
        num = float(s.replace(",", "."))
    if not math.isfinite(num):
        raise ValueError("finite")
    return num


def parse_date(s):
    try:
        return datetime.strptime((s or "").strip(), "%Y-%m-%d").date()
    except ValueError:
        return None


def like_pattern(q):
    q = key(q).replace("\\", "\\\\").replace("%", "\\%").replace("_", "\\_")
    return f"%{q}%"


def int_arg(name, default=1, minimum=1):
    try:
        return max(int(request.args.get(name, default)), minimum)
    except (TypeError, ValueError):
        return default


def safe_next(target):
    if not target or "\\" in target:
        return None
    u = urlparse(target)
    if u.scheme or u.netloc or not target.startswith("/") or target.startswith("//"):
        return None
    return target


def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(16)
    return session["csrf"]


def csrf_input():
    return Markup('<input type="hidden" name="csrf_token" value="%s">') % csrf_token()


app.jinja_env.globals["csrf_input"] = csrf_input


@app.template_filter("num")
def num_filter(v, digits=3):
    try:
        v = float(v or 0)
    except (TypeError, ValueError):
        return "0"
    if digits == 0:
        s = f"{v:,.0f}"
    else:
        s = f"{v:,.{digits}f}"
        if "." in s:
            s = s.rstrip("0").rstrip(".")
    if s == "-0":
        s = "0"
    return s.replace(",", " ")


@app.template_filter("dmy")
def dmy_filter(s):
    try:
        return datetime.strptime(str(s)[:10], "%Y-%m-%d").strftime("%d.%m.%Y")
    except ValueError:
        return s


# --------------------------------------------------------------------------
# Kirish / xavfsizlik
# --------------------------------------------------------------------------
DUMMY_HASH = generate_password_hash("dummy-password")


@app.before_request
def before_request():
    if request.endpoint == "static":
        return None
    g.user = None
    uid = session.get("uid")
    if uid:
        g.user = get_db().execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
        if g.user is None:
            session.clear()
    if request.method == "POST":
        sent = request.form.get("csrf_token", "")
        token = session.get("csrf", "")
        if not token or not secrets.compare_digest(token.encode(), sent.encode()):
            abort(400, "Xavfsizlik tokeni noto'g'ri yoki eskirgan. Sahifani yangilab, qayta urinib ko'ring.")
    if g.user and g.user["must_change"] and request.endpoint not in ("password", "logout"):
        return redirect(url_for("password"))
    return None


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if g.user is None:
            return redirect(url_for("login", next=request.full_path.rstrip("?")))
        return view(*args, **kwargs)
    return wrapped


def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if g.user is None:
            return redirect(url_for("login"))
        if not g.user["is_admin"]:
            abort(403)
        return view(*args, **kwargs)
    return wrapped


ERROR_TEXT = {
    403: "Bu sahifaga kirish uchun ruxsat yo'q.",
    404: "Sahifa topilmadi.",
    413: "Fayl juda katta (10 MB dan oshmasin).",
}


@app.errorhandler(400)
@app.errorhandler(403)
@app.errorhandler(404)
@app.errorhandler(413)
def http_error(e):
    msg = e.description if e.code == 400 else ERROR_TEXT.get(e.code, "Xatolik yuz berdi.")
    return render_template("error.html", code=e.code, message=msg), e.code


@app.route("/login", methods=["GET", "POST"])
def login():
    if g.user:
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        u = get_db().execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
        ok = check_password_hash(u["password_hash"] if u else DUMMY_HASH, password)
        if u and ok:
            session.clear()
            session["uid"] = u["id"]
            return redirect(safe_next(request.args.get("next")) or url_for("dashboard"))
        flash("Login yoki parol noto'g'ri.", "error")
    return render_template("login.html")


@app.post("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/password", methods=["GET", "POST"])
@login_required
def password():
    if request.method == "POST":
        cur = request.form.get("current", "")
        new = request.form.get("new", "")
        new2 = request.form.get("new2", "")
        if not check_password_hash(g.user["password_hash"], cur):
            flash("Joriy parol noto'g'ri.", "error")
        elif len(new) < 6:
            flash("Yangi parol kamida 6 belgidan iborat bo'lsin.", "error")
        elif new != new2:
            flash("Yangi parol va tasdiqlash mos kelmadi.", "error")
        elif new == cur:
            flash("Yangi parol eskisidan farq qilishi kerak.", "error")
        else:
            db = get_db()
            with db:
                db.execute("UPDATE users SET password_hash = ?, must_change = 0 WHERE id = ?",
                           (generate_password_hash(new), g.user["id"]))
            flash("Parol almashtirildi.", "ok")
            return redirect(url_for("dashboard"))
    return render_template("password.html")


# --------------------------------------------------------------------------
# Foydalanuvchilar (faqat admin)
# --------------------------------------------------------------------------
@app.route("/users")
@admin_required
def users():
    rows = get_db().execute("SELECT * FROM users ORDER BY username").fetchall()
    return render_template("users.html", rows=rows)


@app.post("/users/add")
@admin_required
def user_add():
    username = request.form.get("username", "").strip()
    pw = request.form.get("password", "")
    is_admin = 1 if request.form.get("is_admin") else 0
    if not re.fullmatch(r"[A-Za-z0-9_.-]{3,32}", username):
        flash("Login 3–32 belgi: lotin harflari, raqam, '.', '_' yoki '-'.", "error")
    elif len(pw) < 6:
        flash("Parol kamida 6 belgidan iborat bo'lsin.", "error")
    else:
        db = get_db()
        try:
            with db:
                db.execute(
                    "INSERT INTO users (username, password_hash, is_admin, must_change) VALUES (?, ?, ?, 1)",
                    (username, generate_password_hash(pw), is_admin))
            flash(f"«{username}» foydalanuvchisi qo'shildi. Birinchi kirishda parolni almashtiradi.", "ok")
        except sqlite3.IntegrityError:
            flash("Bunday login allaqachon mavjud.", "error")
    return redirect(url_for("users"))


@app.post("/users/<int:uid>/reset")
@admin_required
def user_reset(uid):
    pw = request.form.get("password", "")
    if len(pw) < 6:
        flash("Parol kamida 6 belgidan iborat bo'lsin.", "error")
    else:
        db = get_db()
        with db:
            db.execute("UPDATE users SET password_hash = ?, must_change = 1 WHERE id = ?",
                       (generate_password_hash(pw), uid))
        flash("Parol yangilandi (foydalanuvchi birinchi kirishda o'zgartiradi).", "ok")
    return redirect(url_for("users"))


@app.post("/users/<int:uid>/delete")
@admin_required
def user_delete(uid):
    if uid == g.user["id"]:
        flash("O'zingizni o'chira olmaysiz.", "error")
    else:
        db = get_db()
        with db:
            db.execute("DELETE FROM users WHERE id = ?", (uid,))
        flash("Foydalanuvchi o'chirildi.", "ok")
    return redirect(url_for("users"))


# --------------------------------------------------------------------------
# Excel yordamchilari
# --------------------------------------------------------------------------
def xlsx_response(sheets, filename):
    """sheets: [(sarlavha, [ustunlar], [qatorlar])]"""
    wb = Workbook()
    wb.remove(wb.active)
    fill = PatternFill("solid", start_color="1F3A5F")
    for title, headers, rows in sheets:
        ws = wb.create_sheet(title[:31])
        ws.append(headers)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            ws.append(list(r))
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.data_type = "s"  # formula emas, oddiy matn
        ws.freeze_panes = "A2"
        for i, h in enumerate(headers, 1):
            width = max([len(str(h))] + [len(str(r[i - 1])) for r in rows[:500] if r[i - 1] is not None])
            ws.column_dimensions[get_column_letter(i)].width = min(max(width + 2, 10), 50)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name=filename, mimetype=XLSX_MIME)


IMPORT_HEADERS = ["Kod", "Nomi", "Birligi", "Kirim narxi", "Sotish narxi", "Qoldiq", "Min. qoldiq"]

HEADER_ALIASES = {
    "code": ["kod", "kodi", "code", "artikul", "shtrix kod", "barcode", "sku"],
    "name": ["nomi", "nom", "mahsulot", "mahsulot nomi", "tovar", "tovar nomi", "name", "product",
             "наименование", "название", "товар", "номи", "ном"],
    "unit": ["birlik", "birligi", "o'lchov birligi", "o'lchov", "unit", "ед", "ед изм", "единица", "бирлик"],
    "buy_price": ["kirim narxi", "kirim narx", "xarid narxi", "tannarx", "tan narxi", "olish narxi",
                  "buy price", "cost", "purchase price", "закупка", "закупочная цена", "себестоимость"],
    "sell_price": ["sotish narxi", "sotuv narxi", "narxi", "narx", "price", "sell price",
                   "цена", "цена продажи", "продажная цена"],
    "stock": ["qoldiq", "qoldiq miqdori", "soni", "miqdor", "miqdori", "ombordagi soni",
              "stock", "qty", "quantity", "количество", "остаток", "кол-во"],
    "min_stock": ["min qoldiq", "minimal qoldiq", "min stock", "minimum", "min",
                  "минимальный остаток", "мин остаток"],
}


def norm_header(v):
    return re.sub(r"[\W_]+", "", str(v if v is not None else "").casefold())


ALIAS_LOOKUP = {}
for _field, _names in HEADER_ALIASES.items():
    for _n in _names:
        ALIAS_LOOKUP.setdefault(norm_header(_n), _field)


def read_sheet_rows(file_storage):
    ext = os.path.splitext(file_storage.filename or "")[1].lower()
    data = file_storage.read()
    if ext in (".xlsx", ".xlsm"):
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            rows = [list(r) for r in islice(ws.iter_rows(values_only=True), MAX_IMPORT_ROWS + 20)]
        finally:
            wb.close()
    elif ext == ".xls":
        import xlrd  # eski format uchun (ixtiyoriy)
        sh = xlrd.open_workbook(file_contents=data).sheet_by_index(0)
        rows = [sh.row_values(i) for i in range(min(sh.nrows, MAX_IMPORT_ROWS + 20))]
    else:
        raise ValueError("Faqat .xlsx (yoki .xls) fayl yuklang.")
    return rows


def process_import(db, rows, stock_mode, user_id):
    header_idx, cols = None, {}
    for i, row in enumerate(rows[:15]):
        m = {}
        for j, cell in enumerate(row):
            f = ALIAS_LOOKUP.get(norm_header(cell))
            if f and f not in m:
                m[f] = j
        if "name" in m:
            header_idx, cols = i, m
            break
    if header_idx is None:
        raise ValueError("Sarlavha qatori topilmadi. Birinchi qatorlarda kamida «Nomi» ustuni bo'lishi kerak.")
    if len(rows) - header_idx - 1 > MAX_IMPORT_ROWS:
        raise ValueError(f"Fayl juda katta: {MAX_IMPORT_ROWS} qatordan oshmasin.")

    by_code, by_name = {}, {}
    for r in db.execute("SELECT * FROM products"):
        d = dict(r)
        by_name[d["name_key"]] = d
        if d["code_key"]:
            by_code[d["code_key"]] = d

    res = {"new": 0, "updated": 0, "skipped": 0, "errors": [], "columns": sorted(cols)}
    today = date.today().isoformat()

    def get(row, f):
        j = cols.get(f)
        return row[j] if j is not None and j < len(row) else None

    def movement(pid, qty, buy):
        db.execute("INSERT INTO stock_in (product_id, in_date, qty, buy_price, note, user_id) "
                   "VALUES (?, ?, ?, ?, 'Excel import', ?)", (pid, today, qty, buy, user_id))

    with db:
        for idx in range(header_idx + 1, len(rows)):
            row, line = rows[idx], idx + 1
            if all(cell_text(c) == "" for c in row):
                continue
            name = cell_text(get(row, "name"))
            if not name:
                res["skipped"] += 1
                res["errors"].append(f"{line}-qator: mahsulot nomi yo'q.")
                continue
            code = cell_text(get(row, "code")) or None
            unit = cell_text(get(row, "unit"))
            vals = {}
            try:
                for f in ("buy_price", "sell_price", "stock", "min_stock"):
                    raw = get(row, f)
                    if raw is None or cell_text(raw) == "":
                        vals[f] = None
                    else:
                        v = parse_num(raw)
                        if v < 0:
                            raise ValueError("manfiy")
                        vals[f] = round(v, 2) if f.endswith("price") else round(v, 3)
            except ValueError:
                res["skipped"] += 1
                res["errors"].append(f"{line}-qator: «{name}» — son noto'g'ri yoki manfiy.")
                continue

            ex = (by_code.get(key(code)) if code else None) or by_name.get(key(name))
            if ex:
                sets = {}
                if not ex["active"]:
                    sets["active"] = 1
                if unit:
                    sets["unit"] = unit
                for f in ("buy_price", "sell_price", "min_stock"):
                    if vals[f] is not None:
                        sets[f] = vals[f]
                if code and not ex["code"] and key(code) not in by_code:
                    sets["code"], sets["code_key"] = code, key(code)
                qty = vals["stock"]
                if qty is not None and stock_mode != "keep":
                    if stock_mode == "add":
                        if qty > 0:
                            sets["stock"] = round(ex["stock"] + qty, 3)
                            movement(ex["id"], qty, vals["buy_price"] if vals["buy_price"] is not None else ex["buy_price"])
                    else:
                        sets["stock"] = qty
                if sets:
                    cols_sql = ", ".join(f"{c} = ?" for c in sets)
                    db.execute(f"UPDATE products SET {cols_sql} WHERE id = ?", list(sets.values()) + [ex["id"]])
                    ex.update(sets)
                    if "code_key" in sets:
                        by_code[sets["code_key"]] = ex
                res["updated"] += 1
            else:
                new = {
                    "code": code, "code_key": key(code) if code else None,
                    "name": name, "name_key": key(name), "unit": unit or "dona",
                    "buy_price": vals["buy_price"] or 0, "sell_price": vals["sell_price"] or 0,
                    "stock": vals["stock"] or 0, "min_stock": vals["min_stock"] or 0, "active": 1,
                }
                cur = db.execute(
                    "INSERT INTO products (code, code_key, name, name_key, unit, buy_price, sell_price, stock, min_stock) "
                    "VALUES (:code, :code_key, :name, :name_key, :unit, :buy_price, :sell_price, :stock, :min_stock)", new)
                new["id"] = cur.lastrowid
                by_name[new["name_key"]] = new
                if new["code_key"]:
                    by_code[new["code_key"]] = new
                if new["stock"] > 0:
                    movement(new["id"], new["stock"], new["buy_price"])
                res["new"] += 1
    return res


# --------------------------------------------------------------------------
# Bosh sahifa
# --------------------------------------------------------------------------
@app.route("/")
@login_required
def dashboard():
    db = get_db()
    today = date.today()
    st = db.execute(
        "SELECT COUNT(*) AS n, COALESCE(SUM(stock * buy_price), 0) AS value, "
        "COALESCE(SUM(stock <= 0), 0) AS out_n, "
        "COALESCE(SUM(stock > 0 AND min_stock > 0 AND stock <= min_stock), 0) AS low_n "
        "FROM products WHERE active = 1").fetchone()
    t = db.execute("SELECT COUNT(*) AS n, COALESCE(SUM(qty * price), 0) AS total FROM sales WHERE sale_date = ?",
                   (today.isoformat(),)).fetchone()
    rep = month_report(db, today.year, today.month)
    low = db.execute(
        f"SELECT *, {STATUS_SQL} AS status FROM products WHERE active = 1 AND ({STATUS_SQL}) IN ('out', 'low') "
        "ORDER BY stock ASC, name_key LIMIT 10").fetchall()
    return render_template("dashboard.html", st=st, today_sales=t, rep=rep, low=low,
                           month_name=MONTHS[today.month - 1], year=today.year,
                           ym=f"{today.year}-{today.month:02d}")


# --------------------------------------------------------------------------
# Mahsulotlar / ombor qoldig'i
# --------------------------------------------------------------------------
def find_existing(db, code, name):
    if code:
        r = db.execute("SELECT * FROM products WHERE code_key = ?", (key(code),)).fetchone()
        if r:
            return r
    return db.execute("SELECT * FROM products WHERE name_key = ?", (key(name),)).fetchone()


def read_product_form(form):
    errors = []
    name = clean(form.get("name"))
    code = clean(form.get("code")) or None
    unit = clean(form.get("unit")) or "dona"
    if not name:
        errors.append("Mahsulot nomini kiriting.")
    if len(name) > 200 or len(unit) > 20 or (code and len(code) > 60):
        errors.append("Nom, kod yoki birlik juda uzun.")
    nums = {}
    for field, label in (("buy_price", "Kirim narxi"), ("sell_price", "Sotish narxi"),
                         ("stock", "Qoldiq"), ("min_stock", "Minimal qoldiq")):
        try:
            v = parse_num(form.get(field), 0.0)
            if v < 0 or v > 1e12:
                raise ValueError
            nums[field] = round(v, 2) if field.endswith("price") else round(v, 3)
        except ValueError:
            errors.append(f"{label} noto'g'ri (0 yoki undan katta son kiriting).")
            nums[field] = 0.0
    return dict(name=name, code=code, unit=unit, **nums), errors


@app.route("/products")
@login_required
def products():
    db = get_db()
    q = request.args.get("q", "").strip()
    status = request.args.get("status", "")
    where, params = ["active = 1"], []
    if q:
        where.append("(name_key LIKE ? ESCAPE '\\' OR IFNULL(code_key, '') LIKE ? ESCAPE '\\')")
        p = like_pattern(q)
        params += [p, p]
    if status in ("low", "out"):
        where.append(f"({STATUS_SQL}) = ?")
        params.append(status)
    else:
        status = ""
    w = " AND ".join(where)
    summ = db.execute(
        f"SELECT COUNT(*) AS n, COALESCE(SUM(stock * buy_price), 0) AS cost_value, "
        f"COALESCE(SUM(stock * sell_price), 0) AS sell_value FROM products WHERE {w}", params).fetchone()
    pages = max(1, math.ceil(summ["n"] / PER_PAGE))
    page = min(int_arg("page"), pages)
    rows = db.execute(
        f"SELECT *, {STATUS_SQL} AS status FROM products WHERE {w} ORDER BY name_key LIMIT ? OFFSET ?",
        params + [PER_PAGE, (page - 1) * PER_PAGE]).fetchall()
    counts = db.execute(
        "SELECT COALESCE(SUM(stock <= 0), 0) AS out_n, "
        "COALESCE(SUM(stock > 0 AND min_stock > 0 AND stock <= min_stock), 0) AS low_n "
        "FROM products WHERE active = 1").fetchone()
    return render_template("products.html", rows=rows, summ=summ, counts=counts, q=q,
                           status=status, page=page, pages=pages)


@app.route("/products/new", methods=["GET", "POST"])
@login_required
def product_new():
    db = get_db()
    form = request.form if request.method == "POST" else {}
    if request.method == "POST":
        data, errors = read_product_form(request.form)
        existing = None
        if not errors:
            existing = find_existing(db, data["code"], data["name"])
            if existing and existing["active"]:
                errors.append("Bunday kod yoki nomli mahsulot allaqachon mavjud.")
        if not errors:
            try:
                with db:
                    params = dict(data, code_key=key(data["code"]) if data["code"] else None,
                                  name_key=key(data["name"]))
                    if existing:  # arxivdagi mahsulotni tiklash
                        params["id"] = existing["id"]
                        db.execute(
                            "UPDATE products SET code=:code, code_key=:code_key, name=:name, name_key=:name_key, "
                            "unit=:unit, buy_price=:buy_price, sell_price=:sell_price, stock=:stock, "
                            "min_stock=:min_stock, active=1 WHERE id=:id", params)
                        pid = existing["id"]
                    else:
                        cur = db.execute(
                            "INSERT INTO products (code, code_key, name, name_key, unit, buy_price, sell_price, stock, min_stock) "
                            "VALUES (:code, :code_key, :name, :name_key, :unit, :buy_price, :sell_price, :stock, :min_stock)",
                            params)
                        pid = cur.lastrowid
                    if data["stock"] > 0:
                        db.execute("INSERT INTO stock_in (product_id, in_date, qty, buy_price, note, user_id) "
                                   "VALUES (?, ?, ?, ?, 'Boshlang''ich qoldiq', ?)",
                                   (pid, date.today().isoformat(), data["stock"], data["buy_price"], g.user["id"]))
                flash("Arxivdagi mahsulot qayta tiklandi." if existing else "Mahsulot qo'shildi.", "ok")
                return redirect(url_for("products"))
            except sqlite3.IntegrityError:
                errors.append("Kod yoki nom boshqa mahsulotga tegishli.")
        for e in errors:
            flash(e, "error")
    return render_template("product_form.html", product=None, form=form)


@app.route("/products/<int:pid>/edit", methods=["GET", "POST"])
@login_required
def product_edit(pid):
    db = get_db()
    product = db.execute("SELECT * FROM products WHERE id = ? AND active = 1", (pid,)).fetchone()
    if not product:
        abort(404)
    form = request.form if request.method == "POST" else dict(product)
    if request.method == "POST":
        data, errors = read_product_form(request.form)
        if not errors:
            try:
                with db:
                    db.execute(
                        "UPDATE products SET code=?, code_key=?, name=?, name_key=?, unit=?, buy_price=?, "
                        "sell_price=?, stock=?, min_stock=? WHERE id=?",
                        (data["code"], key(data["code"]) if data["code"] else None, data["name"],
                         key(data["name"]), data["unit"], data["buy_price"], data["sell_price"],
                         data["stock"], data["min_stock"], pid))
                flash("Mahsulot yangilandi.", "ok")
                return redirect(url_for("products"))
            except sqlite3.IntegrityError:
                errors.append("Bunday kod yoki nomli boshqa mahsulot mavjud.")
        for e in errors:
            flash(e, "error")
    return render_template("product_form.html", product=product, form=form)


@app.post("/products/<int:pid>/delete")
@login_required
def product_delete(pid):
    db = get_db()
    p = db.execute("SELECT * FROM products WHERE id = ?", (pid,)).fetchone()
    if not p:
        abort(404)
    used = db.execute("SELECT (SELECT COUNT(*) FROM sales WHERE product_id = ?) + "
                      "(SELECT COUNT(*) FROM stock_in WHERE product_id = ?)", (pid, pid)).fetchone()[0]
    with db:
        if used:
            db.execute("UPDATE products SET active = 0 WHERE id = ?", (pid,))
            flash(f"«{p['name']}» arxivga olindi (sotuv tarixi saqlanib qoladi).", "ok")
        else:
            db.execute("DELETE FROM products WHERE id = ?", (pid,))
            flash(f"«{p['name']}» o'chirildi.", "ok")
    return redirect(url_for("products"))


@app.route("/products/import", methods=["GET", "POST"])
@login_required
def products_import():
    result = None
    if request.method == "POST":
        f = request.files.get("file")
        mode = request.form.get("stock_mode", "set")
        if mode not in ("set", "add", "keep"):
            mode = "set"
        if not f or not f.filename:
            flash("Excel faylni tanlang.", "error")
        else:
            try:
                rows = read_sheet_rows(f)
                result = process_import(get_db(), rows, mode, g.user["id"])
                flash(f"Import tugadi: {result['new']} ta yangi, {result['updated']} ta yangilandi, "
                      f"{result['skipped']} ta o'tkazib yuborildi.", "ok")
            except ValueError as e:
                flash(str(e), "error")
            except Exception:
                app.logger.exception("Import xatosi")
                flash("Faylni o'qib bo'lmadi. Fayl buzilmaganini va .xlsx formatda ekanini tekshiring.", "error")
    return render_template("import.html", result=result, headers=IMPORT_HEADERS)


@app.route("/products/template")
@login_required
def products_template():
    sample = [["A-001", "Un 1-nav (50 kg)", "qop", 280000, 320000, 20, 5],
              ["A-002", "Shakar", "kg", 11000, 13500, 150, 30],
              ["", "Choy «Ahmad» 100 g", "dona", 9000, 12000, 48, 10]]
    return xlsx_response([("Mahsulotlar", IMPORT_HEADERS, sample)], "mahsulotlar_shablon.xlsx")


@app.route("/products/export")
@login_required
def products_export():
    rows = get_db().execute(
        f"SELECT *, {STATUS_SQL} AS status FROM products WHERE active = 1 ORDER BY name_key").fetchall()
    label = {"out": "Tugagan", "low": "Kam qolgan", "ok": "Yetarli"}
    data = [[r["code"] or "", r["name"], r["unit"], r["buy_price"], r["sell_price"], r["stock"],
             r["min_stock"], round(r["stock"] * r["buy_price"], 2), label[r["status"]]] for r in rows]
    headers = IMPORT_HEADERS + ["Qoldiq qiymati (kirim narxida)", "Holat"]
    return xlsx_response([("Ombor qoldig'i", headers, data)],
                         f"ombor_qoldigi_{date.today().isoformat()}.xlsx")


# --------------------------------------------------------------------------
# Mahsulot tanlash ro'yxati (sotuv va kirim sahifalari uchun)
# --------------------------------------------------------------------------
def picker_data(db):
    rows = db.execute("SELECT id, code, name, unit, buy_price, sell_price, stock "
                      "FROM products WHERE active = 1 ORDER BY name_key").fetchall()
    return [{"id": r["id"], "label": f'{r["code"]} — {r["name"]}' if r["code"] else r["name"],
             "code": r["code"] or "", "unit": r["unit"], "buy_price": r["buy_price"],
             "sell_price": r["sell_price"], "stock": r["stock"]} for r in rows]


# --------------------------------------------------------------------------
# Kunlik sotuv
# --------------------------------------------------------------------------
@app.route("/sales")
@login_required
def sales():
    db = get_db()
    today = date.today()
    day = parse_date(request.args.get("date")) or today
    if day > today:
        day = today
    rows = db.execute(
        "SELECT s.*, p.name, p.code, p.unit, u.username FROM sales s "
        "JOIN products p ON p.id = s.product_id LEFT JOIN users u ON u.id = s.user_id "
        "WHERE s.sale_date = ? ORDER BY s.id DESC", (day.isoformat(),)).fetchall()
    total = sum(r["qty"] * r["price"] for r in rows)
    prev_day = date.fromordinal(day.toordinal() - 1)
    next_day = date.fromordinal(day.toordinal() + 1)
    return render_template("sales.html", rows=rows, total=total, day=day.isoformat(),
                           today=today.isoformat(), prev_day=prev_day.isoformat(),
                           next_day=next_day.isoformat() if next_day <= today else None,
                           picker=picker_data(db))


@app.post("/sales/add")
@login_required
def sale_add():
    db = get_db()
    f = request.form
    today = date.today()
    d = parse_date(f.get("sale_date")) or today
    back = redirect(url_for("sales", date=d.isoformat()))
    try:
        pid = int(f.get("product_id") or 0)
        qty = round(parse_num(f.get("qty"), 0.0), 3)
        price = round(parse_num(f.get("price"), 0.0), 2)
    except ValueError:
        flash("Mahsulot, miqdor yoki narx noto'g'ri kiritildi.", "error")
        return back
    p = db.execute("SELECT * FROM products WHERE id = ? AND active = 1", (pid,)).fetchone()
    if not p:
        flash("Mahsulot ro'yxatdan tanlanmagan yoki topilmadi.", "error")
        return back
    if qty <= 0 or qty > 1e9 or price < 0 or price > 1e12:
        flash("Miqdor 0 dan katta bo'lsin, narx manfiy bo'lmasin.", "error")
        return back
    if d > today:
        flash("Kelajak sanasini kiritib bo'lmaydi.", "error")
        return back
    deduct = 1 if f.get("deduct") else 0
    if deduct and qty > p["stock"] + 0.0005:
        flash(f"«{p['name']}» omborda yetarli emas. Qoldiq: {num_filter(p['stock'])} {p['unit']}.", "error")
        return back
    with db:
        if deduct:
            cur = db.execute("UPDATE products SET stock = ROUND(stock - ?, 3) WHERE id = ? AND stock + 0.0005 >= ?",
                             (qty, pid, qty))
            if cur.rowcount != 1:
                flash("Omborda yetarli mahsulot yo'q.", "error")
                return back
        db.execute("INSERT INTO sales (product_id, sale_date, qty, price, buy_price, deducted, note, user_id) "
                   "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                   (pid, d.isoformat(), qty, price, p["buy_price"], deduct, clean(f.get("note"))[:200] or None,
                    g.user["id"]))
    flash(f"Saqlandi: {p['name']} — {num_filter(qty)} {p['unit']}.", "ok")
    return back


@app.post("/sales/<int:sid>/delete")
@login_required
def sale_delete(sid):
    db = get_db()
    s = db.execute("SELECT * FROM sales WHERE id = ?", (sid,)).fetchone()
    if not s:
        abort(404)
    with db:
        if s["deducted"]:
            db.execute("UPDATE products SET stock = ROUND(stock + ?, 3) WHERE id = ?", (s["qty"], s["product_id"]))
        db.execute("DELETE FROM sales WHERE id = ?", (sid,))
    flash("Sotuv o'chirildi" + (" va mahsulot omborga qaytarildi." if s["deducted"] else "."), "ok")
    return redirect(url_for("sales", date=s["sale_date"]))


# --------------------------------------------------------------------------
# Kirim (omborga mahsulot qo'shish)
# --------------------------------------------------------------------------
@app.route("/stock-in")
@login_required
def stock_in():
    db = get_db()
    rows = db.execute(
        "SELECT i.*, p.name, p.code, p.unit, u.username FROM stock_in i "
        "JOIN products p ON p.id = i.product_id LEFT JOIN users u ON u.id = i.user_id "
        "ORDER BY i.in_date DESC, i.id DESC LIMIT 100").fetchall()
    return render_template("stock_in.html", rows=rows, today=date.today().isoformat(), picker=picker_data(db))


@app.post("/stock-in/add")
@login_required
def stock_in_add():
    db = get_db()
    f = request.form
    today = date.today()
    d = parse_date(f.get("in_date")) or today
    try:
        pid = int(f.get("product_id") or 0)
        qty = round(parse_num(f.get("qty"), 0.0), 3)
        price = round(parse_num(f.get("price"), 0.0), 2)
    except ValueError:
        flash("Mahsulot, miqdor yoki narx noto'g'ri kiritildi.", "error")
        return redirect(url_for("stock_in"))
    p = db.execute("SELECT * FROM products WHERE id = ? AND active = 1", (pid,)).fetchone()
    if not p:
        flash("Mahsulot ro'yxatdan tanlanmagan yoki topilmadi.", "error")
    elif qty <= 0 or qty > 1e9 or price < 0 or price > 1e12:
        flash("Miqdor 0 dan katta bo'lsin, narx manfiy bo'lmasin.", "error")
    elif d > today:
        flash("Kelajak sanasini kiritib bo'lmaydi.", "error")
    else:
        with db:
            db.execute("UPDATE products SET stock = ROUND(stock + ?, 3) WHERE id = ?", (qty, pid))
            if f.get("update_price") and price > 0:
                db.execute("UPDATE products SET buy_price = ? WHERE id = ?", (price, pid))
            db.execute("INSERT INTO stock_in (product_id, in_date, qty, buy_price, note, user_id) "
                       "VALUES (?, ?, ?, ?, ?, ?)",
                       (pid, d.isoformat(), qty, price, clean(f.get("note"))[:200] or None, g.user["id"]))
        flash(f"Kirim saqlandi: {p['name']} +{num_filter(qty)} {p['unit']}.", "ok")
    return redirect(url_for("stock_in"))


@app.post("/stock-in/<int:iid>/delete")
@login_required
def stock_in_delete(iid):
    db = get_db()
    r = db.execute("SELECT * FROM stock_in WHERE id = ?", (iid,)).fetchone()
    if not r:
        abort(404)
    with db:
        cur = db.execute("UPDATE products SET stock = ROUND(stock - ?, 3) WHERE id = ? AND stock + 0.0005 >= ?",
                         (r["qty"], r["product_id"], r["qty"]))
        if cur.rowcount != 1:
            flash("Bu kirimni o'chirib bo'lmaydi: undan keyin mahsulot sotilgan, qoldiq yetarli emas.", "error")
            return redirect(url_for("stock_in"))
        db.execute("DELETE FROM stock_in WHERE id = ?", (iid,))
    flash("Kirim o'chirildi, qoldiq kamaytirildi.", "ok")
    return redirect(url_for("stock_in"))


# --------------------------------------------------------------------------
# Oylik hisobot
# --------------------------------------------------------------------------
def parse_month(s):
    m = re.fullmatch(r"(\d{4})-(\d{2})", s or "")
    if m and 1 <= int(m.group(2)) <= 12 and 2000 <= int(m.group(1)) <= 2100:
        return int(m.group(1)), int(m.group(2))
    t = date.today()
    return t.year, t.month


def month_range(y, m):
    start = date(y, m, 1)
    end = date(y + 1, 1, 1) if m == 12 else date(y, m + 1, 1)
    return start.isoformat(), end.isoformat()


def month_report(db, y, m, sort="qty"):
    start, end = month_range(y, m)
    order = "revenue DESC, qty DESC" if sort == "revenue" else "qty DESC, revenue DESC"
    top = db.execute(
        "SELECT p.id, p.code, p.name, p.unit, SUM(s.qty) AS qty, SUM(s.qty * s.price) AS revenue, "
        "SUM(s.qty * (s.price - s.buy_price)) AS profit, COUNT(*) AS n "
        "FROM sales s JOIN products p ON p.id = s.product_id "
        f"WHERE s.sale_date >= ? AND s.sale_date < ? GROUP BY p.id ORDER BY {order}, p.name_key",
        (start, end)).fetchall()
    daily = db.execute(
        "SELECT sale_date, COUNT(*) AS n, SUM(qty * price) AS revenue FROM sales "
        "WHERE sale_date >= ? AND sale_date < ? GROUP BY sale_date ORDER BY sale_date", (start, end)).fetchall()
    return {"top": top, "daily": daily,
            "revenue": sum(r["revenue"] for r in top),
            "profit": sum(r["profit"] for r in top),
            "lines": sum(r["n"] for r in top)}


def year_overview(db, year):
    rows = db.execute(
        "SELECT substr(s.sale_date, 6, 2) AS mm, p.id, p.code, p.name, p.unit, SUM(s.qty) AS qty, "
        "SUM(s.qty * s.price) AS revenue FROM sales s JOIN products p ON p.id = s.product_id "
        "WHERE s.sale_date >= ? AND s.sale_date < ? GROUP BY mm, p.id",
        (f"{year}-01-01", f"{year + 1}-01-01")).fetchall()
    best, totals = {}, {}
    for r in rows:
        mm = int(r["mm"])
        totals[mm] = totals.get(mm, 0) + r["revenue"]
        cur = best.get(mm)
        if cur is None or (r["qty"], r["revenue"]) > (cur["qty"], cur["revenue"]):
            best[mm] = r
    return [{"month": i, "name": MONTHS[i - 1], "total": totals.get(i, 0), "top": best.get(i)}
            for i in range(1, 13)]


@app.route("/report")
@login_required
def report():
    db = get_db()
    y, m = parse_month(request.args.get("month"))
    sort = "revenue" if request.args.get("sort") == "revenue" else "qty"
    return render_template("report.html", ym=f"{y}-{m:02d}", y=y, m=m, month_name=MONTHS[m - 1],
                           rep=month_report(db, y, m, sort), year_rows=year_overview(db, y), sort=sort)


@app.route("/report/export")
@login_required
def report_export():
    db = get_db()
    y, m = parse_month(request.args.get("month"))
    rep = month_report(db, y, m)
    top_rows = [[i, r["code"] or "", r["name"], r["unit"], r["qty"], r["revenue"], r["profit"], r["n"]]
                for i, r in enumerate(rep["top"], 1)]
    daily_rows = [[dmy_filter(r["sale_date"]), r["n"], r["revenue"]] for r in rep["daily"]]
    year_rows = [[r["name"], r["top"]["name"] if r["top"] else "—", r["top"]["qty"] if r["top"] else 0,
                  r["top"]["unit"] if r["top"] else "", r["total"]] for r in year_overview(db, y)]
    return xlsx_response([
        (f"{MONTHS[m - 1]} {y}", ["№", "Kod", "Mahsulot", "Birlik", "Sotilgan miqdor", "Sotuv summasi",
                                  "Foyda", "Sotuvlar soni"], top_rows),
        ("Kunlik savdo", ["Sana", "Sotuvlar soni", "Summa"], daily_rows),
        (f"{y} — oylar kesimida", ["Oy", "Eng ko'p sotilgan", "Miqdor", "Birlik", "Oy savdosi"], year_rows),
    ], f"hisobot_{y}-{m:02d}.xlsx")


init_db()

if __name__ == "__main__":
    app.run(host=os.environ.get("HOST", "127.0.0.1"), port=int(os.environ.get("PORT", "5000")), debug=False)
