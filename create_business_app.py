#!/usr/bin/env python3
"""
create_business_app.py: scaffolds a ready-to-run small-business management web app.

Usage:
    python3 create_business_app.py [project_name] [--install] [--demo] [--force]

    project_name   Folder to create (default: business-manager)
    --install      Also create a virtualenv (.venv) and install requirements
    --demo         With --install: fill the new database with sample data to explore
    --force        Write into an existing folder, overwriting template files
                   (your database in instance/ is never touched)

The generated app (Flask + SQLite) includes:

    Dashboard        sales, money in/out, amounts owed, stock value, 6-month cash chart
    Stock            products, stock movements, counts/adjustments, low-stock alerts
    Sales            invoices (draft -> issued -> paid / void) with PDF output
    Purchases        supplier purchases that receive stock and update costs
    Contacts         customers and suppliers with balances
    Ledger           money in and out with VAT, custom expenses, CSV export
    Reports          profit & loss, VAT summary, sales by product, aged debtors, stock value
    Import/export    products & contacts from CSV/XLSX/JSON; export everything
    Tools            file converter (docx/pdf/xlsx/csv/images, handwriting -> Word) and a table editor
    Users            login, admin/staff roles, CSRF protection
"""

import argparse
import os
import subprocess
import sys
from pathlib import Path

FILES = {}

FILES['README.md'] = r'''# __APP_NAME__

A small-business management web app: stock, invoicing, purchases, a cash ledger with VAT,
reports, and Excel/CSV import and export. It runs on your own computer or server, and
everything is stored in one SQLite file.

## Run it

```bash
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install --upgrade pip
pip install --prefer-binary -r requirements.txt
python app.py
```

Open http://127.0.0.1:5000. The first visit asks for your business details and creates
the admin account.

**Want to look around first?** Run `python seed_demo.py` *before* you set up your account.
It adds 8 products, 4 customers, 3 suppliers and about five months of invoices, purchases and
expenses. Delete `instance/business.db` to start again with an empty database.

## What it does

| Area | Features |
|------|----------|
| **Dashboard** | This month's sales, money in and out, what customers owe you, what you owe, stock value, a 6-month cash chart, overdue invoices, low stock |
| **Products & stock** | Products with SKU, category, unit, selling price, cost and reorder level. Stock is the sum of every movement (opening, purchase, sale, adjustment), so the full history is kept. Stock counts and adjustments with a reason |
| **Invoices** | Draft → issued → paid, or void. Issuing takes the items out of stock (blocked if there isn't enough, unless you allow it in Settings). Marking paid records the money in the ledger. PDF invoices with your business details |
| **Purchases** | Saving a purchase receives the stock and updates each product's cost. Marking it paid records the expense |
| **Customers & suppliers** | Contact details, what each owes or is owed, their invoices or purchases |
| **Ledger** | Every payment in and out with VAT. Add other income and expenses (rent, wages, bank charges...). Filter by date, type and category; export to CSV |
| **Reports** | Profit & loss, VAT summary, sales and gross profit by product, who owes you (aged by days late), stock value by category |
| **Import & export** | Import products, customers and suppliers from CSV/XLSX/JSON (with templates), export everything to CSV/XLSX/JSON |
| **Tools** | File converter (Word, PDF, Excel, CSV, images, and photos of handwriting to Word) and a table editor for tidying spreadsheets before you import them |
| **Users** | Admins manage settings and users and can void documents; staff do day-to-day work |

## How the money works

- Amounts are stored as whole cents, so there are no rounding surprises.
- Product prices and invoice/purchase lines are **excluding VAT**; VAT is added per line.
  Ledger amounts you type in yourself are **including VAT**, with the VAT worked out from the rate.
- Reports are on a **cash basis**: income and expenses count when money is received or paid.
- Mistakes are fixed by **voiding** (which reverses stock and payments), not by deleting, so
  there's always a trail. Only drafts can be deleted.

## Limits to know about

- One payment per invoice or purchase (no partial payments yet).
- One currency.
- This is a bookkeeping tool, not certified accounting software. Tax rules differ by
  country: have your accountant check the VAT and profit reports before you rely on them
  for official returns.

## Backups

Everything is in `instance/business.db`. Copy that file somewhere safe regularly (while the
app is stopped, or use `sqlite3 instance/business.db ".backup backup.db"` while it runs).

## Running it for real

`python app.py` starts a development server for one computer. To let several people use it on
your network or the internet:

```bash
pip install waitress
waitress-serve --host 0.0.0.0 --port 8000 --call app:create_app
```

Put it behind HTTPS (for example a reverse proxy such as Caddy or nginx) before exposing it to
the internet, and set a `SECRET_KEY` environment variable (otherwise a random key is kept in
`instance/secret_key`).

| Env var | Default | Meaning |
|---------|---------|---------|
| `PORT` | 5000 | Port for `python app.py` |
| `DEBUG` | 1 | Set to 0 to turn off the debugger |
| `DATABASE` | instance/business.db | Database file |
| `SECRET_KEY` | instance/secret_key | Signs login sessions |
| `MAX_UPLOAD_MB` | 50 | Largest file accepted |
| `ANTHROPIC_API_KEY` | (none) | Claude API key for reading handwriting (or run `ant auth login` instead) |
| `HANDWRITING_MODEL` | claude-opus-5-5 | Claude model that reads handwriting |

## Tests

```bash
python tests/test_app.py
python tests/test_converters.py
```

## Project layout

```
app.py            App factory, CSRF protection, error pages
db.py             SQLite schema, settings, numbering
auth.py           First-run setup, login, users
dashboard.py      Home page and cash chart
inventory.py      Products and stock movements
contacts.py       Customers and suppliers
sales.py          Invoices (+ pdf.py for the PDF)
purchases.py      Purchases from suppliers
lines.py          Line items shared by invoices and purchases
ledger.py         Money in and out
reports.py        Reports
settings.py       Business settings
tools.py          Import/export, file converter and table editor
converters/       File conversion engine
seed_demo.py      Sample data
templates/        Pages (Jinja)
static/           CSS and JavaScript
```

## Ideas for next steps

Partial payments, credit notes, quotes that turn into invoices, emailing invoices, recurring
invoices, multiple stock locations, bank statement import, and full double-entry accounts
(a chart of accounts, journal entries, balance sheet).
'''

FILES['requirements.txt'] = r'''flask>=3.0
python-docx>=1.1
pypdf>=4.0
pdfplumber>=0.11
reportlab>=4.0; python_version >= "3.10"
reportlab>=4.0,<4.5; python_version < "3.10"
openpyxl>=3.1
Pillow>=10.0
markdown>=3.5
anthropic>=0.125
'''

FILES['.gitignore'] = r'''__pycache__/
*.pyc
.venv/
instance/
.DS_Store
'''

FILES['app.py'] = r'''"""__APP_NAME__ — Flask application factory.

Run:  python app.py           (development server on http://127.0.0.1:5000)
"""

import os
import secrets
from datetime import timedelta
from pathlib import Path

from flask import Flask, abort, g, render_template, request, session
from werkzeug.routing import IntegerConverter

import db
from utils import fmt_qty, money, money_plain


class _SafeInt(IntegerConverter):
    def __init__(self, url_map, *args, **kwargs):
        kwargs.setdefault("max", 2**63 - 1)
        super().__init__(url_map, *args, **kwargs)


def create_app(test_config=None):
    app = Flask(__name__, instance_relative_config=True)
    instance = Path(app.instance_path)
    instance.mkdir(parents=True, exist_ok=True)

    app.config.update(
        APP_NAME="__APP_NAME__",
        DATABASE=os.environ.get("DATABASE", str(instance / "business.db")),
        SECRET_KEY=os.environ.get("SECRET_KEY") or _secret_key(instance),
        MAX_CONTENT_LENGTH=int(os.environ.get("MAX_UPLOAD_MB", "50")) * 1024 * 1024,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        PERMANENT_SESSION_LIFETIME=timedelta(hours=12),
    )
    if test_config:
        app.config.update(test_config)

    # <int:...> URL parts larger than SQLite's INTEGER range become a 404, not a crash.
    app.url_map.converters["int"] = _SafeInt

    app.teardown_appcontext(db.close_db)
    with app.app_context():
        db.init_db()

    from auth import bp as auth_bp
    from contacts import bp as contacts_bp
    from dashboard import bp as dashboard_bp
    from inventory import bp as inventory_bp
    from ledger import bp as ledger_bp
    from purchases import bp as purchases_bp
    from reports import bp as reports_bp
    from sales import bp as sales_bp
    from settings import bp as settings_bp
    from tools import bp as tools_bp

    for bp in (auth_bp, dashboard_bp, inventory_bp, contacts_bp, sales_bp, purchases_bp,
               ledger_bp, reports_bp, settings_bp, tools_bp):
        app.register_blueprint(bp)

    app.jinja_env.filters.update(money=money, money_plain=money_plain, qty=fmt_qty)
    app.jinja_env.globals["csrf_token"] = csrf_token  # global so imported macros can use it

    @app.context_processor
    def inject():
        return {"settings": db.get_settings(), "user": g.get("user"), "app_name": app.config["APP_NAME"]}

    @app.before_request
    def check_csrf():
        """Every POST must carry the session's token (form field or X-CSRF-Token header)."""
        if request.method == "POST":
            sent = request.form.get("csrf_token") or request.headers.get("X-CSRF-Token") or ""
            expected = session.get("csrf", "")
            if not expected or not secrets.compare_digest(sent, expected):
                abort(400, "Your session expired or the form was out of date. Please try again.")

    @app.errorhandler(400)
    @app.errorhandler(403)
    @app.errorhandler(404)
    @app.errorhandler(413)
    def error_page(err):
        messages = {403: "You don't have permission to do that.", 404: "That page doesn't exist.",
                    413: "That file is too large."}
        message = err.description if err.code == 400 else messages[err.code]
        if request.path.startswith("/api/"):
            return {"error": message}, err.code
        return render_template("error.html", code=err.code, message=message), err.code

    return app


def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_urlsafe(32)
    return session["csrf"]


def _secret_key(instance: Path) -> str:
    """Keep a random key in instance/secret_key so logins survive restarts."""
    path = instance / "secret_key"
    if not path.exists():
        path.write_text(secrets.token_hex(32))
        path.chmod(0o600)
    return path.read_text().strip()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    create_app().run(host="127.0.0.1", port=port, debug=os.environ.get("DEBUG", "1") == "1")
'''

FILES['db.py'] = r'''"""SQLite database: connection handling, schema and settings."""

import sqlite3

from flask import current_app, g

SCHEMA = """
CREATE TABLE IF NOT EXISTS settings (
    key   TEXT PRIMARY KEY,
    value TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS users (
    id            INTEGER PRIMARY KEY,
    username      TEXT NOT NULL UNIQUE COLLATE NOCASE,
    name          TEXT NOT NULL,
    password_hash TEXT NOT NULL,
    role          TEXT NOT NULL CHECK (role IN ('admin', 'staff')),
    active        INTEGER NOT NULL DEFAULT 1,
    created_at    TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS products (
    id            INTEGER PRIMARY KEY,
    sku           TEXT NOT NULL UNIQUE COLLATE NOCASE,
    name          TEXT NOT NULL,
    category      TEXT NOT NULL DEFAULT '',
    unit          TEXT NOT NULL DEFAULT 'each',
    price         INTEGER NOT NULL DEFAULT 0,      -- selling price excl. VAT, in cents
    cost          INTEGER NOT NULL DEFAULT 0,      -- last purchase cost excl. VAT, in cents
    vat_rate      REAL NOT NULL DEFAULT 0,
    reorder_level REAL NOT NULL DEFAULT 0,
    active        INTEGER NOT NULL DEFAULT 1,
    created_at    TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

-- Stock on hand is always the sum of movements, so every change is traceable.
CREATE TABLE IF NOT EXISTS stock_movements (
    id          INTEGER PRIMARY KEY,
    product_id  INTEGER NOT NULL REFERENCES products(id),
    qty         REAL NOT NULL,
    kind        TEXT NOT NULL CHECK (kind IN ('opening', 'purchase', 'sale', 'adjustment', 'return')),
    unit_cost   INTEGER,
    reference   TEXT NOT NULL DEFAULT '',
    note        TEXT NOT NULL DEFAULT '',
    user_id     INTEGER REFERENCES users(id),
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_movements_product ON stock_movements(product_id);

CREATE VIEW IF NOT EXISTS product_stock AS
    SELECT p.*,
           COALESCE((SELECT SUM(m.qty) FROM stock_movements m WHERE m.product_id = p.id), 0) AS on_hand
    FROM products p;

CREATE TABLE IF NOT EXISTS contacts (
    id          INTEGER PRIMARY KEY,
    kind        TEXT NOT NULL CHECK (kind IN ('customer', 'supplier')),
    name        TEXT NOT NULL,
    email       TEXT NOT NULL DEFAULT '',
    phone       TEXT NOT NULL DEFAULT '',
    address     TEXT NOT NULL DEFAULT '',
    vat_number  TEXT NOT NULL DEFAULT '',
    notes       TEXT NOT NULL DEFAULT '',
    active      INTEGER NOT NULL DEFAULT 1,
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS invoices (
    id          INTEGER PRIMARY KEY,
    number      TEXT NOT NULL UNIQUE,
    customer_id INTEGER NOT NULL REFERENCES contacts(id),
    issue_date  TEXT NOT NULL,
    due_date    TEXT NOT NULL,
    status      TEXT NOT NULL DEFAULT 'draft' CHECK (status IN ('draft', 'issued', 'paid', 'void')),
    notes       TEXT NOT NULL DEFAULT '',
    subtotal    INTEGER NOT NULL DEFAULT 0,
    vat         INTEGER NOT NULL DEFAULT 0,
    total       INTEGER NOT NULL DEFAULT 0,
    paid_date   TEXT,
    created_by  INTEGER REFERENCES users(id),
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS invoice_lines (
    id          INTEGER PRIMARY KEY,
    invoice_id  INTEGER NOT NULL REFERENCES invoices(id) ON DELETE CASCADE,
    product_id  INTEGER REFERENCES products(id),
    description TEXT NOT NULL,
    qty         REAL NOT NULL,
    unit_price  INTEGER NOT NULL,
    vat_rate    REAL NOT NULL,
    net         INTEGER NOT NULL,
    vat         INTEGER NOT NULL,
    unit_cost   INTEGER                         -- product cost when issued, for gross profit
);

CREATE TABLE IF NOT EXISTS purchases (
    id          INTEGER PRIMARY KEY,
    number      TEXT NOT NULL UNIQUE,
    supplier_id INTEGER NOT NULL REFERENCES contacts(id),
    date        TEXT NOT NULL,
    due_date    TEXT NOT NULL,
    reference   TEXT NOT NULL DEFAULT '',       -- the supplier's invoice number
    status      TEXT NOT NULL DEFAULT 'unpaid' CHECK (status IN ('unpaid', 'paid', 'void')),
    notes       TEXT NOT NULL DEFAULT '',
    subtotal    INTEGER NOT NULL DEFAULT 0,
    vat         INTEGER NOT NULL DEFAULT 0,
    total       INTEGER NOT NULL DEFAULT 0,
    paid_date   TEXT,
    created_by  INTEGER REFERENCES users(id),
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS purchase_lines (
    id          INTEGER PRIMARY KEY,
    purchase_id INTEGER NOT NULL REFERENCES purchases(id) ON DELETE CASCADE,
    product_id  INTEGER REFERENCES products(id),
    description TEXT NOT NULL,
    qty         REAL NOT NULL,
    unit_price  INTEGER NOT NULL,
    vat_rate    REAL NOT NULL,
    net         INTEGER NOT NULL,
    vat         INTEGER NOT NULL
);

-- The ledger: money in (income) and money out (expense). Amounts include VAT.
CREATE TABLE IF NOT EXISTS transactions (
    id          INTEGER PRIMARY KEY,
    date        TEXT NOT NULL,
    kind        TEXT NOT NULL CHECK (kind IN ('income', 'expense')),
    category    TEXT NOT NULL,
    description TEXT NOT NULL DEFAULT '',
    amount      INTEGER NOT NULL,
    vat         INTEGER NOT NULL DEFAULT 0,
    contact_id  INTEGER REFERENCES contacts(id),
    invoice_id  INTEGER REFERENCES invoices(id),
    purchase_id INTEGER REFERENCES purchases(id),
    created_by  INTEGER REFERENCES users(id),
    created_at  TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);
CREATE INDEX IF NOT EXISTS idx_transactions_date ON transactions(date);
"""

DEFAULT_SETTINGS = {
    "business_name": "My Business",
    "address": "",
    "email": "",
    "phone": "",
    "vat_number": "",
    "currency": "R",
    "vat_rate": "15",
    "payment_terms_days": "30",
    "invoice_prefix": "INV-",
    "invoice_next": "1",
    "purchase_prefix": "PO-",
    "purchase_next": "1",
    "invoice_footer": "Thank you for your business.",
    "allow_negative_stock": "0",
}

INCOME_CATEGORIES = ["Sales", "Services", "Interest", "Other income"]
EXPENSE_CATEGORIES = [
    "Stock purchases", "Rent", "Salaries & wages", "Utilities", "Transport & fuel",
    "Marketing", "Bank charges", "Telephone & internet", "Repairs & maintenance",
    "Insurance", "Professional fees", "Office supplies", "Other expenses",
]


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        g.db = sqlite3.connect(current_app.config["DATABASE"])
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


def close_db(_exc=None):
    # Closing without commit rolls back anything a failed request left half-done.
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = get_db()
    db.executescript(SCHEMA)
    for key, value in DEFAULT_SETTINGS.items():
        db.execute("INSERT OR IGNORE INTO settings (key, value) VALUES (?, ?)", (key, value))
    db.commit()


def query(sql, args=(), one=False):
    rows = get_db().execute(sql, args).fetchall()
    return (rows[0] if rows else None) if one else rows


def scalar(sql, args=()):
    row = get_db().execute(sql, args).fetchone()
    return row[0] if row else None


def execute(sql, args=()):
    return get_db().execute(sql, args).lastrowid


def get_settings() -> dict:
    if "settings" not in g:
        g.settings = {**DEFAULT_SETTINGS, **{r["key"]: r["value"] for r in query("SELECT * FROM settings")}}
    return g.settings


def set_setting(key, value):
    execute("INSERT INTO settings (key, value) VALUES (?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value = excluded.value", (key, str(value)))
    g.pop("settings", None)


def next_number(kind: str) -> str:
    """Take the next invoice/purchase number, e.g. INV-0001 (call inside the saving transaction)."""
    s = get_settings()
    n = int(s[f"{kind}_next"])
    set_setting(f"{kind}_next", n + 1)
    return f"{s[f'{kind}_prefix']}{n:04d}"
'''

FILES['utils.py'] = r'''"""Shared helpers: parsing, money formatting, permissions."""

import re
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from functools import wraps

from flask import abort, g

from db import get_settings


class ValidationError(ValueError):
    """A problem with user input; the message is shown to the user."""


# ---------- parsing --------------------------------------------------------

def parse_decimal(value, field="Value", allow_negative=False, default=None) -> Decimal:
    """Accepts '1234.5', '1,234.50', '1 234,50', 'R 99' and similar."""
    s = re.sub(r"[^\d,.\-]", "", str(value if value is not None else ""))
    if not s or s == "-":
        if default is not None:
            return Decimal(str(default))
        raise ValidationError(f"{field} is required.")
    if "," in s and "." in s:  # whichever comes last is the decimal point
        s = s.replace(",", "") if s.rfind(".") > s.rfind(",") else s.replace(".", "").replace(",", ".")
    elif "," in s:  # '12,5' is a decimal comma, '1,234' is a thousands separator
        s = s.replace(",", ".") if s.count(",") == 1 and re.search(r",\d{1,2}$", s) else s.replace(",", "")
    try:
        d = Decimal(s)
    except InvalidOperation:
        raise ValidationError(f"{field} must be a number.")
    if d < 0 and not allow_negative:
        raise ValidationError(f"{field} can't be negative.")
    return d


def to_cents(value, field="Amount", allow_negative=False, default=None) -> int:
    d = parse_decimal(value, field, allow_negative, default)
    return int((d * 100).quantize(Decimal(1), ROUND_HALF_UP))


def parse_qty(value, field="Quantity", allow_negative=False, default=None) -> float:
    return float(parse_decimal(value, field, allow_negative, default).quantize(Decimal("0.001")))


def parse_rate(value, field="VAT rate", default=None) -> float:
    rate = parse_decimal(value, field, default=default)
    if rate > 100:
        raise ValidationError(f"{field} must be between 0 and 100.")
    return float(rate)


def parse_date(value, field="Date", default=None) -> str:
    value = (value or "").strip()
    if not value:
        if default is not None:
            return default
        raise ValidationError(f"{field} is required.")
    try:
        return date.fromisoformat(value).isoformat()
    except ValueError:
        raise ValidationError(f"{field} must be a date (YYYY-MM-DD).")


def required(value, field) -> str:
    value = (value or "").strip()
    if not value:
        raise ValidationError(f"{field} is required.")
    return value


# ---------- money ----------------------------------------------------------

def _round(d: Decimal) -> int:
    return int(d.quantize(Decimal(1), ROUND_HALF_UP))


def line_amounts(qty: float, unit_cents: int, rate: float):
    """(net, vat) in cents for one invoice/purchase line; prices exclude VAT."""
    net = _round(Decimal(str(qty)) * unit_cents)
    return net, _round(Decimal(net) * Decimal(str(rate)) / 100)


def vat_from_gross(gross_cents: int, rate: float) -> int:
    """VAT included in a VAT-inclusive amount."""
    rate = Decimal(str(rate))
    return _round(Decimal(gross_cents) * rate / (100 + rate)) if rate else 0


def money(cents, symbol=None) -> str:
    if cents is None:
        cents = 0
    symbol = get_settings()["currency"] if symbol is None else symbol
    sign = "-" if cents < 0 else ""
    return f"{sign}{symbol}{abs(cents) / 100:,.2f}"


def money_plain(cents) -> str:
    """Number only, for form fields and exports: 1234.50"""
    return f"{(cents or 0) / 100:.2f}"


def fmt_qty(q) -> str:
    if q is None:
        return "0"
    text = f"{q:,.3f}".rstrip("0").rstrip(".")
    return "0" if text in ("-0", "") else text


# ---------- dates ----------------------------------------------------------

def today() -> str:
    return date.today().isoformat()


def add_days(iso: str, days: int) -> str:
    return (date.fromisoformat(iso) + timedelta(days=days)).isoformat()


def month_start(d: date) -> date:
    return d.replace(day=1)


def shift_month(d: date, months: int) -> date:
    m = d.month - 1 + months
    return date(d.year + m // 12, m % 12 + 1, 1)


def date_presets():
    t = date.today()
    this_m = month_start(t)
    last_m = shift_month(this_m, -1)
    return {
        "This month": (this_m.isoformat(), t.isoformat()),
        "Last month": (last_m.isoformat(), (this_m - timedelta(days=1)).isoformat()),
        "This year": (date(t.year, 1, 1).isoformat(), t.isoformat()),
        "Last year": (date(t.year - 1, 1, 1).isoformat(), date(t.year - 1, 12, 31).isoformat()),
    }


# ---------- permissions ----------------------------------------------------

def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not g.user or g.user["role"] != "admin":
            abort(403)
        return view(*args, **kwargs)
    return wrapped
'''

FILES['auth.py'] = r'''"""First-run setup, login/logout, user management and password changes."""

import hashlib

from flask import Blueprint, abort, flash, g, redirect, render_template, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

from db import execute, get_db, query, scalar, set_setting
from utils import ValidationError, admin_required, parse_rate, required

bp = Blueprint("auth", __name__)

# Some Python builds (e.g. macOS's built-in one) lack scrypt; PBKDF2 is the safe fallback.
HASH_METHOD = "scrypt" if hasattr(hashlib, "scrypt") else "pbkdf2:sha256:600000"


def hash_password(password):
    return generate_password_hash(password, method=HASH_METHOD)


PUBLIC_ENDPOINTS = {"auth.login", "auth.setup", "static"}
MIN_PASSWORD = 8


@bp.before_app_request
def load_user():
    user_id = session.get("user_id")
    g.user = query("SELECT * FROM users WHERE id = ? AND active = 1", (user_id,), one=True) if user_id else None
    if request.endpoint in PUBLIC_ENDPOINTS or request.endpoint is None:
        return None
    if not scalar("SELECT COUNT(*) FROM users"):
        return redirect(url_for("auth.setup"))
    if g.user is None:
        if request.path.startswith("/api/"):
            return {"error": "Please log in again."}, 401
        return redirect(url_for("auth.login", next=request.full_path if request.method == "GET" else None))
    return None


def _check_password(password, confirm=None):
    if len(password or "") < MIN_PASSWORD:
        raise ValidationError(f"Passwords need at least {MIN_PASSWORD} characters.")
    if confirm is not None and password != confirm:
        raise ValidationError("The two passwords don't match.")


def _login(user_id):
    session.clear()
    session["user_id"] = user_id
    session.permanent = True


@bp.route("/setup", methods=["GET", "POST"])
def setup():
    if scalar("SELECT COUNT(*) FROM users"):
        return redirect(url_for("auth.login"))
    form = request.form
    if request.method == "POST":
        try:
            business = required(form.get("business_name"), "Business name")
            name = required(form.get("name"), "Your name")
            username = required(form.get("username"), "Username")
            _check_password(form.get("password"), form.get("confirm"))
            set_setting("business_name", business)
            set_setting("currency", form.get("currency", "").strip() or "R")
            set_setting("vat_rate", parse_rate(form.get("vat_rate"), default=0))
            user_id = execute(
                "INSERT INTO users (username, name, password_hash, role) VALUES (?, ?, ?, 'admin')",
                (username, name, hash_password(form["password"])),
            )
            get_db().commit()
            _login(user_id)
            flash(f"Welcome, {name}! Start by adding your products and customers.", "ok")
            return redirect(url_for("dashboard.index"))
        except ValidationError as exc:
            flash(str(exc), "error")
    return render_template("auth/setup.html", form=form)


@bp.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        user = query("SELECT * FROM users WHERE username = ? AND active = 1",
                     (request.form.get("username", "").strip(),), one=True)
        if user and check_password_hash(user["password_hash"], request.form.get("password", "")):
            _login(user["id"])
            target = request.args.get("next") or ""
            # Only follow local paths, never another site.
            if not target.startswith("/") or target.startswith("//"):
                target = url_for("dashboard.index")
            return redirect(target)
        flash("Wrong username or password.", "error")
    return render_template("auth/login.html")


@bp.post("/logout")
def logout():
    session.clear()
    return redirect(url_for("auth.login"))


@bp.route("/account", methods=["GET", "POST"])
def account():
    if request.method == "POST":
        try:
            if not check_password_hash(g.user["password_hash"], request.form.get("current", "")):
                raise ValidationError("Your current password is wrong.")
            _check_password(request.form.get("password"), request.form.get("confirm"))
            execute("UPDATE users SET password_hash = ? WHERE id = ?",
                    (hash_password(request.form["password"]), g.user["id"]))
            get_db().commit()
            flash("Password changed.", "ok")
            return redirect(url_for("dashboard.index"))
        except ValidationError as exc:
            flash(str(exc), "error")
    return render_template("auth/account.html")


@bp.get("/users")
@admin_required
def users():
    return render_template("auth/users.html", users=query("SELECT * FROM users ORDER BY active DESC, name"))


@bp.route("/users/new", methods=["GET", "POST"], defaults={"user_id": None})
@bp.route("/users/<int:user_id>", methods=["GET", "POST"])
@admin_required
def user_form(user_id):
    user = query("SELECT * FROM users WHERE id = ?", (user_id,), one=True) if user_id else None
    if user_id and not user:
        abort(404)
    form = request.form if request.method == "POST" else (user or {})
    if request.method == "POST":
        try:
            name = required(form.get("name"), "Name")
            role = form.get("role") if form.get("role") in ("admin", "staff") else "staff"
            active = 1 if form.get("active") else 0
            password = form.get("password", "")
            if user is None:
                username = required(form.get("username"), "Username")
                _check_password(password)
                if query("SELECT 1 FROM users WHERE username = ?", (username,), one=True):
                    raise ValidationError("That username is taken.")
                execute("INSERT INTO users (username, name, password_hash, role, active) VALUES (?, ?, ?, ?, ?)",
                        (username, name, hash_password(password), role, active))
            else:
                if user["id"] == g.user["id"] and (role != "admin" or not active):
                    raise ValidationError("You can't remove your own admin access.")
                execute("UPDATE users SET name = ?, role = ?, active = ? WHERE id = ?",
                        (name, role, active, user["id"]))
                if password:
                    _check_password(password)
                    execute("UPDATE users SET password_hash = ? WHERE id = ?",
                            (hash_password(password), user["id"]))
            get_db().commit()
            flash("User saved.", "ok")
            return redirect(url_for("auth.users"))
        except ValidationError as exc:
            flash(str(exc), "error")
    return render_template("auth/user_form.html", user=user, form=form)
'''

FILES['dashboard.py'] = r'''"""Home page: key figures, a 6-month cash chart and things that need attention."""

from datetime import date

from flask import Blueprint, render_template

from db import get_settings, query, scalar
from utils import money, month_start, shift_month, today

bp = Blueprint("dashboard", __name__)


def compact(cents) -> str:
    """Axis label: R950, R12.5K, R1.2M."""
    value, symbol = cents / 100, get_settings()["currency"]
    for limit, suffix in ((1_000_000, "M"), (1_000, "K")):
        if abs(value) >= limit:
            return f"{symbol}{value / limit:.1f}".rstrip("0").rstrip(".") + suffix
    return f"{symbol}{value:,.0f}"


def nice_max(value):
    """Round the axis top up to 1, 2, 2.5 or 5 x 10^n."""
    if value <= 0:
        return 100_00
    magnitude = 10 ** (len(str(int(value))) - 1)
    for step in (1, 2, 2.5, 5, 10):
        if value <= step * magnitude:
            return int(step * magnitude)
    return int(10 * magnitude)


def cash_chart(months=6):
    first = shift_month(month_start(date.fromisoformat(today())), -(months - 1))
    rows = {(r["m"], r["kind"]): r["amount"] for r in query(
        "SELECT substr(date, 1, 7) AS m, kind, SUM(amount) AS amount FROM transactions "
        "WHERE date >= ? GROUP BY m, kind", (first.isoformat(),))}
    data = []
    for i in range(months):
        m = shift_month(first, i)
        key = m.strftime("%Y-%m")
        data.append({"label": m.strftime("%b"), "full": m.strftime("%B %Y"),
                     "income": max(rows.get((key, "income"), 0), 0),
                     "expense": max(rows.get((key, "expense"), 0), 0)})
    top = nice_max(max([d["income"] for d in data] + [d["expense"] for d in data]))

    # Geometry for the SVG (viewBox 640 x 240).
    left, right, top_pad, bottom = 64, 8, 12, 28
    width, height = 640 - left - right, 240 - top_pad - bottom
    group = width / months
    bar = min(28, group * 0.3)
    for i, d in enumerate(data):
        cx = left + group * (i + 0.5)
        d["x"], d["gx"], d["gw"] = cx, left + group * i, group
        for key, x in (("income", cx - bar - 1), ("expense", cx + 1)):  # 2px gap between the pair
            h = height * d[key] / top
            d[key + "_bar"] = {"x": x, "y": top_pad + height - h, "w": bar, "h": h}
        d["income_text"], d["expense_text"] = money(d["income"]), money(d["expense"])
    ticks = [{"y": top_pad + height - height * f, "label": compact(top * f)} for f in (0, 0.25, 0.5, 0.75, 1)]
    return {"data": data, "ticks": ticks, "left": left, "right": 640 - right, "base": top_pad + height,
            "has_data": any(d["income"] or d["expense"] for d in data)}


@bp.get("/")
def index():
    t = today()
    month = t[:7]
    tiles = {
        "sales": scalar("SELECT COALESCE(SUM(total), 0) FROM invoices WHERE status IN ('issued', 'paid') "
                        "AND substr(issue_date, 1, 7) = ?", (month,)),
        "money_in": scalar("SELECT COALESCE(SUM(amount), 0) FROM transactions WHERE kind = 'income' "
                           "AND substr(date, 1, 7) = ?", (month,)),
        "money_out": scalar("SELECT COALESCE(SUM(amount), 0) FROM transactions WHERE kind = 'expense' "
                            "AND substr(date, 1, 7) = ?", (month,)),
        "owed_to_us": scalar("SELECT COALESCE(SUM(total), 0) FROM invoices WHERE status = 'issued'"),
        "overdue": scalar("SELECT COUNT(*) FROM invoices WHERE status = 'issued' AND due_date < ?", (t,)),
        "we_owe": scalar("SELECT COALESCE(SUM(total), 0) FROM purchases WHERE status = 'unpaid'"),
        "stock_value": scalar("SELECT COALESCE(SUM(MAX(on_hand, 0) * cost), 0) FROM product_stock WHERE active = 1"),
        "low_stock": scalar("SELECT COUNT(*) FROM product_stock WHERE active = 1 AND on_hand <= reorder_level"),
    }
    overdue = query("SELECT i.id, i.number, i.total, i.due_date, c.name FROM invoices i "
                    "JOIN contacts c ON c.id = i.customer_id WHERE i.status = 'issued' AND i.due_date < ? "
                    "ORDER BY i.due_date LIMIT 6", (t,))
    low = query("SELECT id, name, sku, on_hand, reorder_level, unit FROM product_stock "
                "WHERE active = 1 AND on_hand <= reorder_level ORDER BY on_hand - reorder_level LIMIT 8")
    recent = query("SELECT t.*, c.name AS contact_name FROM transactions t LEFT JOIN contacts c ON c.id = t.contact_id "
                   "ORDER BY t.date DESC, t.id DESC LIMIT 6")
    return render_template("dashboard.html", tiles=tiles, chart=cash_chart(), overdue=overdue, low=low,
                           recent=recent, today=t)
'''

FILES['inventory.py'] = r'''"""Products and stock movements."""

from flask import Blueprint, abort, flash, g, redirect, render_template, request, url_for

from db import execute, get_db, get_settings, query, scalar
from utils import ValidationError, parse_qty, parse_rate, required, to_cents

bp = Blueprint("stock", __name__, url_prefix="/stock")

MOVEMENT_LABELS = {"opening": "Opening stock", "purchase": "Purchase", "sale": "Sale",
                   "adjustment": "Adjustment", "return": "Returned / reversed"}


# ---------- helpers used by sales & purchases --------------------------------

def record_movement(product_id, qty, kind, reference="", note="", unit_cost=None):
    if qty:
        execute("INSERT INTO stock_movements (product_id, qty, kind, unit_cost, reference, note, user_id) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                (product_id, qty, kind, unit_cost, reference, note, g.user["id"] if g.get("user") else None))


def on_hand(product_id) -> float:
    return scalar("SELECT COALESCE(SUM(qty), 0) FROM stock_movements WHERE product_id = ?", (product_id,))


def product_choices():
    """Active products for invoice/purchase line pickers."""
    return [dict(r) for r in query("SELECT id, sku, name, unit, price, cost, vat_rate, on_hand FROM product_stock "
                                   "WHERE active = 1 ORDER BY name")]


# ---------- views ------------------------------------------------------------

@bp.get("/")
def products():
    q = request.args.get("q", "").strip()
    category = request.args.get("category", "")
    show = request.args.get("show", "active")
    sql, args = "SELECT * FROM product_stock WHERE 1 = 1", []
    if q:
        sql += " AND (name LIKE ? OR sku LIKE ? OR category LIKE ?)"
        args += [f"%{q}%"] * 3
    if category:
        sql += " AND category = ?"
        args.append(category)
    if show == "archived":
        sql += " AND active = 0"
    else:
        sql += " AND active = 1"
        if show == "low":
            sql += " AND on_hand <= reorder_level"
    rows = query(sql + " ORDER BY name", args)
    totals = {
        "value": sum(max(r["on_hand"], 0) * r["cost"] for r in rows),
        "low": scalar("SELECT COUNT(*) FROM product_stock WHERE active = 1 AND on_hand <= reorder_level"),
    }
    categories = [r[0] for r in query("SELECT DISTINCT category FROM products WHERE category != '' ORDER BY 1")]
    return render_template("stock/products.html", products=rows, categories=categories, totals=totals,
                           q=q, category=category, show=show)


@bp.route("/new", methods=["GET", "POST"], defaults={"product_id": None})
@bp.route("/<int:product_id>/edit", methods=["GET", "POST"])
def product_form(product_id):
    product = query("SELECT * FROM products WHERE id = ?", (product_id,), one=True) if product_id else None
    if product_id and not product:
        abort(404)
    form = request.form
    if request.method == "POST":
        try:
            values = product_values(form)
            if query("SELECT 1 FROM products WHERE sku = ? AND id != ?", (values["sku"], product_id or 0), one=True):
                raise ValidationError(f"Another product already uses SKU {values['sku']}.")
            if product:
                execute("UPDATE products SET sku=:sku, name=:name, category=:category, unit=:unit, price=:price, "
                        "cost=:cost, vat_rate=:vat_rate, reorder_level=:reorder_level WHERE id=:id",
                        {**values, "id": product_id})
            else:
                product_id = execute(
                    "INSERT INTO products (sku, name, category, unit, price, cost, vat_rate, reorder_level) "
                    "VALUES (:sku, :name, :category, :unit, :price, :cost, :vat_rate, :reorder_level)", values)
                opening = parse_qty(form.get("opening_qty"), "Opening stock", default=0)
                record_movement(product_id, opening, "opening", unit_cost=values["cost"])
            get_db().commit()
            flash(f"Saved {values['name']}.", "ok")
            return redirect(url_for("stock.product", product_id=product_id))
        except ValidationError as exc:
            flash(str(exc), "error")
    elif product is not None:
        form = dict(product)
        form["price"], form["cost"] = product["price"] / 100, product["cost"] / 100
    else:
        form = {"vat_rate": get_settings()["vat_rate"], "unit": "each"}
    return render_template("stock/product_form.html", product=product, form=form)


def product_values(form):
    return {
        "sku": required(form.get("sku"), "SKU / code"),
        "name": required(form.get("name"), "Name"),
        "category": (form.get("category") or "").strip(),
        "unit": (form.get("unit") or "").strip() or "each",
        "price": to_cents(form.get("price"), "Selling price", default=0),
        "cost": to_cents(form.get("cost"), "Cost price", default=0),
        "vat_rate": parse_rate(form.get("vat_rate"), default=get_settings()["vat_rate"]),
        "reorder_level": parse_qty(form.get("reorder_level"), "Reorder level", default=0),
    }


@bp.get("/<int:product_id>")
def product(product_id):
    p = query("SELECT * FROM product_stock WHERE id = ?", (product_id,), one=True) or abort(404)
    movements = query("SELECT m.*, u.name AS user_name FROM stock_movements m LEFT JOIN users u ON u.id = m.user_id "
                      "WHERE product_id = ? ORDER BY m.id DESC LIMIT 200", (product_id,))
    return render_template("stock/product.html", p=p, movements=movements, labels=MOVEMENT_LABELS)


@bp.post("/<int:product_id>/adjust")
def adjust(product_id):
    p = query("SELECT * FROM products WHERE id = ?", (product_id,), one=True) or abort(404)
    try:
        note = required(request.form.get("note"), "Reason")
        if request.form.get("mode") == "count":
            counted = parse_qty(request.form.get("qty"), "Counted quantity")
            change = round(counted - on_hand(product_id), 3)
        else:
            change = parse_qty(request.form.get("qty"), "Quantity", allow_negative=True)
        if not change:
            raise ValidationError("Nothing to change: the quantity is the same.")
        record_movement(product_id, change, "adjustment", note=note, unit_cost=p["cost"])
        get_db().commit()
        flash(f"Stock adjusted by {change:+g}.", "ok")
    except ValidationError as exc:
        flash(str(exc), "error")
    return redirect(url_for("stock.product", product_id=product_id))


@bp.post("/<int:product_id>/archive")
def archive(product_id):
    p = query("SELECT * FROM products WHERE id = ?", (product_id,), one=True) or abort(404)
    execute("UPDATE products SET active = ? WHERE id = ?", (0 if p["active"] else 1, product_id))
    get_db().commit()
    flash(f"{p['name']} {'archived' if p['active'] else 'restored'}.", "ok")
    return redirect(url_for("stock.product", product_id=product_id))


@bp.get("/movements")
def movements():
    rows = query("SELECT m.*, p.name AS product_name, p.sku, u.name AS user_name FROM stock_movements m "
                 "JOIN products p ON p.id = m.product_id LEFT JOIN users u ON u.id = m.user_id "
                 "ORDER BY m.id DESC LIMIT 500")
    return render_template("stock/movements.html", movements=rows, labels=MOVEMENT_LABELS)
'''

FILES['contacts.py'] = r'''"""Customers and suppliers."""

from flask import Blueprint, abort, flash, redirect, render_template, request, url_for

from db import execute, get_db, query
from utils import ValidationError, required, today

bp = Blueprint("contacts", __name__, url_prefix="/contacts")

KINDS = {"customer": "Customers", "supplier": "Suppliers"}
FIELDS = ("name", "email", "phone", "address", "vat_number", "notes")

# What each contact owes us (customers) or we owe them (suppliers).
BALANCE_SQL = {
    "customer": "SELECT COALESCE(SUM(total), 0) FROM invoices WHERE customer_id = c.id AND status = 'issued'",
    "supplier": "SELECT COALESCE(SUM(total), 0) FROM purchases WHERE supplier_id = c.id AND status = 'unpaid'",
}


def contact_choices(kind):
    return query("SELECT id, name FROM contacts WHERE kind = ? AND active = 1 ORDER BY name", (kind,))


@bp.get("/<kind>")
def index(kind):
    if kind not in KINDS:
        abort(404)
    q = request.args.get("q", "").strip()
    archived = request.args.get("archived") == "1"
    sql = f"SELECT c.*, ({BALANCE_SQL[kind]}) AS balance FROM contacts c WHERE kind = ? AND active = ?"
    args = [kind, 0 if archived else 1]
    if q:
        sql += " AND (name LIKE ? OR email LIKE ? OR phone LIKE ?)"
        args += [f"%{q}%"] * 3
    rows = query(sql + " ORDER BY name", args)
    return render_template("contacts/index.html", kind=kind, title=KINDS[kind], contacts=rows, q=q,
                           archived=archived, total=sum(r["balance"] for r in rows))


@bp.route("/<kind>/new", methods=["GET", "POST"], defaults={"contact_id": None})
@bp.route("/<kind>/<int:contact_id>/edit", methods=["GET", "POST"])
def form(kind, contact_id):
    if kind not in KINDS:
        abort(404)
    contact = query("SELECT * FROM contacts WHERE id = ? AND kind = ?", (contact_id, kind), one=True) if contact_id else None
    if contact_id and not contact:
        abort(404)
    data = request.form if request.method == "POST" else (contact or {})
    if request.method == "POST":
        try:
            values = {f: (data.get(f) or "").strip() for f in FIELDS}
            required(values["name"], "Name")
            if contact:
                execute("UPDATE contacts SET name=:name, email=:email, phone=:phone, address=:address, "
                        "vat_number=:vat_number, notes=:notes WHERE id=:id", {**values, "id": contact_id})
            else:
                contact_id = execute("INSERT INTO contacts (kind, name, email, phone, address, vat_number, notes) "
                                     "VALUES (:kind, :name, :email, :phone, :address, :vat_number, :notes)",
                                     {**values, "kind": kind})
            get_db().commit()
            flash(f"Saved {values['name']}.", "ok")
            next_url = request.args.get("next", "")
            if next_url.startswith("/") and not next_url.startswith("//"):
                return redirect(f"{next_url}{'&' if '?' in next_url else '?'}contact={contact_id}")
            return redirect(url_for("contacts.detail", kind=kind, contact_id=contact_id))
        except ValidationError as exc:
            flash(str(exc), "error")
    return render_template("contacts/form.html", kind=kind, title=KINDS[kind], contact=contact, form=data)


@bp.get("/<kind>/<int:contact_id>")
def detail(kind, contact_id):
    c = query(f"SELECT c.*, ({BALANCE_SQL.get(kind, '0')}) AS balance FROM contacts c WHERE id = ? AND kind = ?",
              (contact_id, kind), one=True) or abort(404)
    if kind == "customer":
        docs = query("SELECT id, number, issue_date AS date, due_date, status, total FROM invoices "
                     "WHERE customer_id = ? ORDER BY id DESC", (contact_id,))
    else:
        docs = query("SELECT id, number, date, due_date, status, total FROM purchases "
                     "WHERE supplier_id = ? ORDER BY id DESC", (contact_id,))
    return render_template("contacts/detail.html", kind=kind, title=KINDS[kind], c=c, docs=docs, today=today())


@bp.post("/<kind>/<int:contact_id>/archive")
def archive(kind, contact_id):
    c = query("SELECT * FROM contacts WHERE id = ? AND kind = ?", (contact_id, kind), one=True) or abort(404)
    execute("UPDATE contacts SET active = ? WHERE id = ?", (0 if c["active"] else 1, contact_id))
    get_db().commit()
    flash(f"{c['name']} {'archived' if c['active'] else 'restored'}.", "ok")
    return redirect(url_for("contacts.detail", kind=kind, contact_id=contact_id))
'''

FILES['sales.py'] = r'''"""Customer invoices: draft -> issued (stock leaves) -> paid (money in), or void."""

from flask import Blueprint, Response, abort, flash, g, redirect, render_template, request, url_for

from contacts import contact_choices
from db import execute, get_db, get_settings, next_number, query
from inventory import on_hand, product_choices, record_movement
from ledger import add_transaction
from lines import lines_for_form, parse_lines, save_lines, totals
from utils import ValidationError, add_days, admin_required, fmt_qty, parse_date, today

bp = Blueprint("sales", __name__, url_prefix="/invoices")

STATUSES = {"": "All", "draft": "Drafts", "unpaid": "Unpaid", "overdue": "Overdue", "paid": "Paid", "void": "Void"}


def _get(invoice_id):
    inv = query("SELECT i.*, c.name AS customer_name FROM invoices i JOIN contacts c ON c.id = i.customer_id "
                "WHERE i.id = ?", (invoice_id,), one=True)
    return inv or abort(404)


@bp.get("/")
def index():
    status, q = request.args.get("status", ""), request.args.get("q", "").strip()
    sql = ("SELECT i.*, c.name AS customer_name FROM invoices i JOIN contacts c ON c.id = i.customer_id "
           "WHERE 1 = 1")
    args = []
    if status in ("draft", "paid", "void"):
        sql += " AND i.status = ?"
        args.append(status)
    elif status == "unpaid":
        sql += " AND i.status = 'issued'"
    elif status == "overdue":
        sql += " AND i.status = 'issued' AND i.due_date < ?"
        args.append(today())
    if q:
        sql += " AND (i.number LIKE ? OR c.name LIKE ?)"
        args += [f"%{q}%"] * 2
    rows = query(sql + " ORDER BY i.id DESC", args)
    return render_template("sales/index.html", invoices=rows, status=status, statuses=STATUSES, q=q, today=today())


@bp.route("/new", methods=["GET", "POST"], defaults={"invoice_id": None})
@bp.route("/<int:invoice_id>/edit", methods=["GET", "POST"])
def form(invoice_id):
    inv = _get(invoice_id) if invoice_id else None
    if inv and inv["status"] != "draft":
        flash("Only draft invoices can be edited.", "error")
        return redirect(url_for("sales.view", invoice_id=invoice_id))
    if request.method == "POST":
        f = request.form
        try:
            customer = f.get("customer_id", "")
            if not customer.isdigit() or not query("SELECT 1 FROM contacts WHERE id = ? AND kind = 'customer'",
                                                    (customer,), one=True):
                raise ValidationError("Choose a customer.")
            issue_date = parse_date(f.get("issue_date"), "Invoice date")
            due_date = parse_date(f.get("due_date"), "Due date",
                                  default=add_days(issue_date, int(get_settings()["payment_terms_days"])))
            lines = parse_lines(f)
            subtotal, vat, total = totals(lines)
            values = (int(customer), issue_date, due_date, f.get("notes", "").strip(), subtotal, vat, total)
            if inv:
                execute("UPDATE invoices SET customer_id=?, issue_date=?, due_date=?, notes=?, subtotal=?, vat=?, "
                        "total=? WHERE id=?", values + (inv["id"],))
                invoice_id = inv["id"]
            else:
                invoice_id = execute("INSERT INTO invoices (number, customer_id, issue_date, due_date, notes, "
                                     "subtotal, vat, total, created_by) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                                     (next_number("invoice"),) + values + (g.user["id"],))
            save_lines("invoice_lines", "invoice_id", invoice_id, lines)
            get_db().commit()
            if f.get("action") == "issue":
                return _issue(invoice_id)
            flash("Draft saved.", "ok")
            return redirect(url_for("sales.view", invoice_id=invoice_id))
        except ValidationError as exc:
            flash(str(exc), "error")
        data, line_rows = f, lines_for_form(form=f)
    elif inv:
        data = inv
        line_rows = lines_for_form(rows=query("SELECT * FROM invoice_lines WHERE invoice_id = ? ORDER BY id", (inv["id"],)))
    else:
        start = today()
        data = {"issue_date": start, "due_date": add_days(start, int(get_settings()["payment_terms_days"])),
                "customer_id": request.args.get("contact", "")}
        line_rows = lines_for_form()
    return render_template("sales/form.html", inv=inv, form=data, lines=line_rows,
                           customers=contact_choices("customer"), products=product_choices())


@bp.get("/<int:invoice_id>")
def view(invoice_id):
    inv = _get(invoice_id)
    customer = query("SELECT * FROM contacts WHERE id = ?", (inv["customer_id"],), one=True)
    lines = query("SELECT l.*, p.sku FROM invoice_lines l LEFT JOIN products p ON p.id = l.product_id "
                  "WHERE invoice_id = ? ORDER BY l.id", (invoice_id,))
    return render_template("sales/view.html", inv=inv, customer=customer, lines=lines, today=today())


@bp.post("/<int:invoice_id>/issue")
def issue(invoice_id):
    return _issue(invoice_id)


def _issue(invoice_id):
    """Mark as issued and take the items out of stock."""
    inv = _get(invoice_id)
    if inv["status"] != "draft":
        flash("This invoice has already been issued.", "error")
        return redirect(url_for("sales.view", invoice_id=invoice_id))
    lines = query("SELECT l.*, p.name, p.cost FROM invoice_lines l LEFT JOIN products p ON p.id = l.product_id "
                  "WHERE invoice_id = ? AND l.product_id IS NOT NULL", (invoice_id,))
    needed = {}
    for l in lines:
        needed[l["product_id"]] = needed.get(l["product_id"], 0) + l["qty"]
    if get_settings()["allow_negative_stock"] != "1":
        short = [f"{l['name']} (have {fmt_qty(on_hand(l['product_id']))}, need {fmt_qty(needed[l['product_id']])})"
                 for l in {l["product_id"]: l for l in lines}.values()
                 if on_hand(l["product_id"]) < needed[l["product_id"]] - 1e-9]
        if short:
            flash("Not enough stock to issue this invoice: " + "; ".join(short) +
                  ". Record a purchase or adjust stock first. The invoice was kept as a draft.", "error")
            return redirect(url_for("sales.view", invoice_id=invoice_id))
    for l in lines:
        record_movement(l["product_id"], -l["qty"], "sale", reference=inv["number"], unit_cost=l["cost"])
        execute("UPDATE invoice_lines SET unit_cost = ? WHERE id = ?", (l["cost"], l["id"]))
    execute("UPDATE invoices SET status = 'issued' WHERE id = ?", (invoice_id,))
    get_db().commit()
    flash(f"Invoice {inv['number']} issued.", "ok")
    return redirect(url_for("sales.view", invoice_id=invoice_id))


@bp.post("/<int:invoice_id>/pay")
def pay(invoice_id):
    inv = _get(invoice_id)
    if inv["status"] != "issued":
        flash("Only issued, unpaid invoices can be marked as paid.", "error")
        return redirect(url_for("sales.view", invoice_id=invoice_id))
    try:
        paid = parse_date(request.form.get("paid_date"), "Payment date", default=today())
    except ValidationError as exc:
        flash(str(exc), "error")
        return redirect(url_for("sales.view", invoice_id=invoice_id))
    execute("UPDATE invoices SET status = 'paid', paid_date = ? WHERE id = ?", (paid, invoice_id))
    add_transaction(paid, "income", "Sales", f"Payment for {inv['number']}", inv["total"], inv["vat"],
                    contact_id=inv["customer_id"], invoice_id=invoice_id)
    get_db().commit()
    flash(f"Payment of {inv['number']} recorded.", "ok")
    return redirect(url_for("sales.view", invoice_id=invoice_id))


@bp.post("/<int:invoice_id>/void")
@admin_required
def void(invoice_id):
    """Cancel an issued/paid invoice: return the stock and reverse any payment."""
    inv = _get(invoice_id)
    if inv["status"] not in ("issued", "paid"):
        flash("Only issued or paid invoices can be voided.", "error")
        return redirect(url_for("sales.view", invoice_id=invoice_id))
    for l in query("SELECT * FROM invoice_lines WHERE invoice_id = ? AND product_id IS NOT NULL", (invoice_id,)):
        record_movement(l["product_id"], l["qty"], "return", reference=inv["number"], note="Invoice voided")
    if inv["status"] == "paid":
        add_transaction(today(), "income", "Sales", f"Reversal: {inv['number']} voided", -inv["total"], -inv["vat"],
                        contact_id=inv["customer_id"], invoice_id=invoice_id)
    execute("UPDATE invoices SET status = 'void' WHERE id = ?", (invoice_id,))
    get_db().commit()
    flash(f"Invoice {inv['number']} voided. Stock was returned.", "ok")
    return redirect(url_for("sales.view", invoice_id=invoice_id))


@bp.post("/<int:invoice_id>/delete")
def delete(invoice_id):
    inv = _get(invoice_id)
    if inv["status"] != "draft":
        flash("Only drafts can be deleted. Void the invoice instead.", "error")
        return redirect(url_for("sales.view", invoice_id=invoice_id))
    execute("DELETE FROM invoices WHERE id = ?", (invoice_id,))
    get_db().commit()
    flash(f"Draft {inv['number']} deleted.", "ok")
    return redirect(url_for("sales.index"))


@bp.get("/<int:invoice_id>.pdf")
def pdf(invoice_id):
    from pdf import invoice_pdf
    inv = _get(invoice_id)
    customer = query("SELECT * FROM contacts WHERE id = ?", (inv["customer_id"],), one=True)
    lines = query("SELECT * FROM invoice_lines WHERE invoice_id = ? ORDER BY id", (invoice_id,))
    disposition = "attachment" if request.args.get("download") else "inline"
    return Response(invoice_pdf(inv, customer, lines), mimetype="application/pdf",
                    headers={"Content-Disposition": f'{disposition}; filename="{inv["number"]}.pdf"'})
'''

FILES['purchases.py'] = r'''"""Purchases from suppliers: saving one receives the stock; paying it records the expense."""

from flask import Blueprint, abort, flash, g, redirect, render_template, request, url_for

from contacts import contact_choices
from db import execute, get_db, get_settings, next_number, query
from inventory import product_choices, record_movement
from ledger import add_transaction
from lines import lines_for_form, parse_lines, save_lines, totals
from utils import ValidationError, add_days, admin_required, parse_date, today

bp = Blueprint("purchases", __name__, url_prefix="/purchases")

STATUSES = {"": "All", "unpaid": "Unpaid", "overdue": "Overdue", "paid": "Paid", "void": "Void"}


def _get(purchase_id):
    p = query("SELECT p.*, c.name AS supplier_name FROM purchases p JOIN contacts c ON c.id = p.supplier_id "
              "WHERE p.id = ?", (purchase_id,), one=True)
    return p or abort(404)


@bp.get("/")
def index():
    status, q = request.args.get("status", ""), request.args.get("q", "").strip()
    sql = ("SELECT p.*, c.name AS supplier_name FROM purchases p JOIN contacts c ON c.id = p.supplier_id "
           "WHERE 1 = 1")
    args = []
    if status in ("unpaid", "paid", "void"):
        sql += " AND p.status = ?"
        args.append(status)
    elif status == "overdue":
        sql += " AND p.status = 'unpaid' AND p.due_date < ?"
        args.append(today())
    if q:
        sql += " AND (p.number LIKE ? OR p.reference LIKE ? OR c.name LIKE ?)"
        args += [f"%{q}%"] * 3
    rows = query(sql + " ORDER BY p.id DESC", args)
    return render_template("purchases/index.html", purchases=rows, status=status, statuses=STATUSES, q=q,
                           today=today())


@bp.route("/new", methods=["GET", "POST"])
def new():
    if request.method == "POST":
        f = request.form
        try:
            supplier = f.get("supplier_id", "")
            if not supplier.isdigit() or not query("SELECT 1 FROM contacts WHERE id = ? AND kind = 'supplier'",
                                                    (supplier,), one=True):
                raise ValidationError("Choose a supplier.")
            date = parse_date(f.get("date"), "Date")
            due = parse_date(f.get("due_date"), "Due date", default=date)
            lines = parse_lines(f)
            subtotal, vat, total = totals(lines)
            number = next_number("purchase")
            purchase_id = execute(
                "INSERT INTO purchases (number, supplier_id, date, due_date, reference, notes, subtotal, vat, total, "
                "created_by) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                (number, int(supplier), date, due, f.get("reference", "").strip(), f.get("notes", "").strip(),
                 subtotal, vat, total, g.user["id"]))
            save_lines("purchase_lines", "purchase_id", purchase_id, lines)
            for l in lines:
                if l["product_id"]:
                    record_movement(l["product_id"], l["qty"], "purchase", reference=number, unit_cost=l["unit_price"])
                    execute("UPDATE products SET cost = ? WHERE id = ?", (l["unit_price"], l["product_id"]))
            if f.get("paid"):
                _pay(purchase_id, parse_date(f.get("paid_date"), "Payment date", default=date))
            get_db().commit()
            flash(f"Purchase {number} saved and stock received.", "ok")
            return redirect(url_for("purchases.view", purchase_id=purchase_id))
        except ValidationError as exc:
            flash(str(exc), "error")
        data, line_rows = f, lines_for_form(form=f)
    else:
        data = {"date": today(), "due_date": add_days(today(), int(get_settings()["payment_terms_days"])),
                "supplier_id": request.args.get("contact", "")}
        line_rows = lines_for_form()
    return render_template("purchases/form.html", form=data, lines=line_rows,
                           suppliers=contact_choices("supplier"), products=product_choices())


@bp.get("/<int:purchase_id>")
def view(purchase_id):
    p = _get(purchase_id)
    supplier = query("SELECT * FROM contacts WHERE id = ?", (p["supplier_id"],), one=True)
    lines = query("SELECT l.*, pr.sku FROM purchase_lines l LEFT JOIN products pr ON pr.id = l.product_id "
                  "WHERE purchase_id = ? ORDER BY l.id", (purchase_id,))
    return render_template("purchases/view.html", p=p, supplier=supplier, lines=lines, today=today())


def _pay(purchase_id, paid_date):
    p = _get(purchase_id)
    execute("UPDATE purchases SET status = 'paid', paid_date = ? WHERE id = ?", (paid_date, purchase_id))
    add_transaction(paid_date, "expense", "Stock purchases", f"Payment for {p['number']} {p['reference']}".strip(),
                    p["total"], p["vat"], contact_id=p["supplier_id"], purchase_id=purchase_id)


@bp.post("/<int:purchase_id>/pay")
def pay(purchase_id):
    p = _get(purchase_id)
    if p["status"] != "unpaid":
        flash("Only unpaid purchases can be marked as paid.", "error")
    else:
        try:
            _pay(purchase_id, parse_date(request.form.get("paid_date"), "Payment date", default=today()))
            get_db().commit()
            flash(f"Payment of {p['number']} recorded.", "ok")
        except ValidationError as exc:
            flash(str(exc), "error")
    return redirect(url_for("purchases.view", purchase_id=purchase_id))


@bp.post("/<int:purchase_id>/void")
@admin_required
def void(purchase_id):
    """Cancel a purchase entered by mistake: remove the stock and reverse any payment."""
    p = _get(purchase_id)
    if p["status"] == "void":
        flash("This purchase is already void.", "error")
        return redirect(url_for("purchases.view", purchase_id=purchase_id))
    for l in query("SELECT * FROM purchase_lines WHERE purchase_id = ? AND product_id IS NOT NULL", (purchase_id,)):
        record_movement(l["product_id"], -l["qty"], "return", reference=p["number"], note="Purchase voided")
    if p["status"] == "paid":
        add_transaction(today(), "expense", "Stock purchases", f"Reversal: {p['number']} voided", -p["total"],
                        -p["vat"], contact_id=p["supplier_id"], purchase_id=purchase_id)
    execute("UPDATE purchases SET status = 'void' WHERE id = ?", (purchase_id,))
    get_db().commit()
    flash(f"Purchase {p['number']} voided. Its stock was removed.", "ok")
    return redirect(url_for("purchases.view", purchase_id=purchase_id))
'''

FILES['lines.py'] = r'''"""Line items shared by invoices and purchases."""

from db import execute, get_settings, query
from utils import ValidationError, line_amounts, money_plain, parse_qty, parse_rate, to_cents


def parse_lines(form):
    """Read line_* lists from a submitted form into validated line dicts."""
    products = {p["id"]: p for p in query("SELECT * FROM products")}
    fields = zip(form.getlist("line_product"), form.getlist("line_description"), form.getlist("line_qty"),
                 form.getlist("line_price"), form.getlist("line_vat"))
    lines = []
    for i, (pid, desc, qty, price, rate) in enumerate(fields, 1):
        desc = desc.strip()
        if not (pid or desc or price.strip()):
            continue  # untouched blank row
        product = products.get(int(pid)) if pid.isdigit() else None
        if pid and not product:
            raise ValidationError(f"Line {i}: that product no longer exists.")
        desc = desc or (product["name"] if product else "")
        if not desc:
            raise ValidationError(f"Line {i}: pick a product or type a description.")
        q = parse_qty(qty, f"Line {i} quantity")
        if q <= 0:
            raise ValidationError(f"Line {i}: quantity must be more than zero.")
        unit = to_cents(price, f"Line {i} price", default=0)
        r = parse_rate(rate, f"Line {i} VAT rate", default=0)
        net, vat = line_amounts(q, unit, r)
        lines.append({"product_id": product["id"] if product else None, "description": desc,
                      "qty": q, "unit_price": unit, "vat_rate": r, "net": net, "vat": vat})
    if not lines:
        raise ValidationError("Add at least one line.")
    return lines


def totals(lines):
    subtotal = sum(l["net"] for l in lines)
    vat = sum(l["vat"] for l in lines)
    return subtotal, vat, subtotal + vat


def save_lines(table, fk, doc_id, lines):
    execute(f"DELETE FROM {table} WHERE {fk} = ?", (doc_id,))
    for l in lines:
        execute(f"INSERT INTO {table} ({fk}, product_id, description, qty, unit_price, vat_rate, net, vat) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                (doc_id, l["product_id"], l["description"], l["qty"], l["unit_price"], l["vat_rate"], l["net"], l["vat"]))


def lines_for_form(form=None, rows=None):
    """Rows to pre-fill the line editor: from a failed submission, saved lines, or one blank row."""
    if form is not None and form.getlist("line_description"):
        return [{"product_id": p, "description": d, "qty": q, "price": pr, "vat": v}
                for p, d, q, pr, v in zip(form.getlist("line_product"), form.getlist("line_description"),
                                          form.getlist("line_qty"), form.getlist("line_price"),
                                          form.getlist("line_vat"))]
    if rows:
        return [{"product_id": r["product_id"] or "", "description": r["description"], "qty": f"{r['qty']:g}",
                 "price": money_plain(r["unit_price"]), "vat": f"{r['vat_rate']:g}"} for r in rows]
    return [{"product_id": "", "description": "", "qty": "1", "price": "", "vat": get_settings()["vat_rate"]}]
'''

FILES['pdf.py'] = r'''"""Invoice PDFs with reportlab."""

from io import BytesIO
from xml.sax.saxutils import escape

from db import get_settings
from utils import fmt_qty, money


def invoice_pdf(inv, customer, lines) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
    from reportlab.lib.units import mm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    s = get_settings()
    styles = getSampleStyleSheet()
    small = ParagraphStyle("small", parent=styles["BodyText"], fontSize=9, leading=12)
    right = ParagraphStyle("right", parent=small, alignment=2)
    title = ParagraphStyle("title", parent=styles["Title"], alignment=2, fontSize=22, spaceAfter=0)
    p = lambda text, style=small: Paragraph(escape(str(text or "")).replace("\n", "<br/>"), style)

    buf = BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm,
                            topMargin=16 * mm, bottomMargin=16 * mm,
                            title=f"Invoice {inv['number']}", author=s["business_name"])
    width = doc.width

    business = "\n".join(x for x in [s["address"], s["phone"], s["email"],
                                     f"VAT no. {s['vat_number']}" if s["vat_number"] else ""] if x)
    heading = "TAX INVOICE" if s["vat_number"] else "INVOICE"
    if inv["status"] == "draft":
        heading = "DRAFT " + heading
    elif inv["status"] == "void":
        heading = "VOID " + heading
    head = Table([[[Paragraph(f"<b>{escape(s['business_name'])}</b>", styles["Heading2"]), p(business)],
                   [Paragraph(heading, title), p(f"No. {inv['number']}", right)]]],
                 colWidths=[width * 0.55, width * 0.45])
    head.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))

    bill_to = "\n".join(x for x in [customer["address"], customer["email"],
                                    f"VAT no. {customer['vat_number']}" if customer["vat_number"] else ""] if x)
    meta = Table([[[p("BILL TO", ParagraphStyle("lbl", parent=small, textColor=colors.grey)),
                    Paragraph(f"<b>{escape(customer['name'])}</b>", small), p(bill_to)],
                   Table([["Invoice date", inv["issue_date"]], ["Due date", inv["due_date"]],
                          ["Status", {"issued": "Unpaid"}.get(inv["status"], inv["status"].capitalize())]],
                         style=[("FONTSIZE", (0, 0), (-1, -1), 9), ("ALIGN", (1, 0), (1, -1), "RIGHT"),
                                ("TEXTCOLOR", (0, 0), (0, -1), colors.grey)])]],
                 colWidths=[width * 0.55, width * 0.45])
    meta.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))

    rows = [["Description", "Qty", "Unit price", "VAT %", "Amount"]]
    for l in lines:
        rows.append([p(l["description"]), fmt_qty(l["qty"]), money(l["unit_price"]),
                     f"{l['vat_rate']:g}", money(l["net"])])
    items = Table(rows, colWidths=[width * 0.44, width * 0.1, width * 0.17, width * 0.1, width * 0.19], repeatRows=1)
    items.setStyle(TableStyle([
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#eeeefc")),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LINEBELOW", (0, 1), (-1, -1), 0.25, colors.HexColor("#dddddd")),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))

    sums = Table([["Subtotal", money(inv["subtotal"])], ["VAT", money(inv["vat"])],
                  ["Total", money(inv["total"])]], colWidths=[width * 0.2, width * 0.19], hAlign="RIGHT")
    sums.setStyle(TableStyle([("ALIGN", (1, 0), (1, -1), "RIGHT"), ("FONTSIZE", (0, 0), (-1, -1), 10),
                              ("FONTNAME", (0, 2), (-1, 2), "Helvetica-Bold"),
                              ("LINEABOVE", (0, 2), (-1, 2), 0.75, colors.black)]))

    story = [head, Spacer(1, 10 * mm), meta, Spacer(1, 8 * mm), items, Spacer(1, 4 * mm), sums]
    if inv["notes"]:
        story += [Spacer(1, 8 * mm), p(inv["notes"])]
    if s["invoice_footer"]:
        story += [Spacer(1, 8 * mm), p(s["invoice_footer"])]
    doc.build(story)
    return buf.getvalue()
'''

FILES['ledger.py'] = r'''"""The ledger: every rand/dollar in and out, with VAT."""

import csv
import io

from flask import Blueprint, Response, abort, flash, g, redirect, render_template, request, url_for

from db import EXPENSE_CATEGORIES, INCOME_CATEGORIES, execute, get_db, get_settings, query
from utils import (ValidationError, admin_required, date_presets, money_plain, parse_date, parse_rate,
                   required, to_cents, today, vat_from_gross)

bp = Blueprint("ledger", __name__, url_prefix="/ledger")


def add_transaction(date, kind, category, description, amount, vat=0, contact_id=None,
                    invoice_id=None, purchase_id=None):
    return execute(
        "INSERT INTO transactions (date, kind, category, description, amount, vat, contact_id, invoice_id, "
        "purchase_id, created_by) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (date, kind, category, description, amount, vat, contact_id, invoice_id, purchase_id,
         g.user["id"] if g.get("user") else None))


def _filtered(args):
    start, end = date_presets()["This month"]
    start, end = args.get("from") or start, args.get("to") or end
    sql = ("SELECT t.*, c.name AS contact_name, i.number AS invoice_number, p.number AS purchase_number "
           "FROM transactions t LEFT JOIN contacts c ON c.id = t.contact_id "
           "LEFT JOIN invoices i ON i.id = t.invoice_id LEFT JOIN purchases p ON p.id = t.purchase_id "
           "WHERE t.date BETWEEN ? AND ?")
    params = [start, end]
    for key in ("kind", "category"):
        if args.get(key):
            sql += f" AND t.{key} = ?"
            params.append(args[key])
    if args.get("q"):
        sql += " AND (t.description LIKE ? OR c.name LIKE ?)"
        params += [f"%{args['q']}%"] * 2
    return query(sql + " ORDER BY t.date DESC, t.id DESC", params), start, end


@bp.get("/")
def index():
    rows, start, end = _filtered(request.args)
    income = sum(r["amount"] for r in rows if r["kind"] == "income")
    expense = sum(r["amount"] for r in rows if r["kind"] == "expense")
    categories = sorted(set(INCOME_CATEGORIES + EXPENSE_CATEGORIES) |
                        {r[0] for r in query("SELECT DISTINCT category FROM transactions")})
    return render_template("ledger/index.html", rows=rows, start=start, end=end, income=income, expense=expense,
                           categories=categories, presets=date_presets(), args=request.args)


@bp.get("/export.csv")
def export():
    rows, start, end = _filtered(request.args)
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["Date", "Type", "Category", "Description", "Contact", "Reference", "Amount (incl VAT)", "VAT"])
    for r in rows:
        w.writerow([r["date"], r["kind"], r["category"], r["description"], r["contact_name"] or "",
                    r["invoice_number"] or r["purchase_number"] or "", money_plain(r["amount"]), money_plain(r["vat"])])
    return Response(out.getvalue(), mimetype="text/csv",
                    headers={"Content-Disposition": f"attachment; filename=ledger_{start}_{end}.csv"})


@bp.route("/new", methods=["GET", "POST"])
def new():
    form = request.form if request.method == "POST" else {
        "date": today(), "kind": request.args.get("kind", "expense"), "vat_rate": get_settings()["vat_rate"]}
    if request.method == "POST":
        try:
            kind = form.get("kind") if form.get("kind") in ("income", "expense") else "expense"
            amount = to_cents(form.get("amount"), "Amount")
            if not amount:
                raise ValidationError("Amount must be more than zero.")
            rate = parse_rate(form.get("vat_rate"), default=0)
            contact = form.get("contact_id")
            add_transaction(parse_date(form.get("date")), kind, required(form.get("category"), "Category"),
                            (form.get("description") or "").strip(), amount, vat_from_gross(amount, rate),
                            int(contact) if contact and contact.isdigit() else None)
            get_db().commit()
            flash("Entry added to the ledger.", "ok")
            return redirect(url_for("ledger.index"))
        except ValidationError as exc:
            flash(str(exc), "error")
    contacts = query("SELECT id, name, kind FROM contacts WHERE active = 1 ORDER BY name")
    return render_template("ledger/form.html", form=form, contacts=contacts,
                           income_categories=INCOME_CATEGORIES, expense_categories=EXPENSE_CATEGORIES)


@bp.post("/<int:tx_id>/delete")
@admin_required
def delete(tx_id):
    tx = query("SELECT * FROM transactions WHERE id = ?", (tx_id,), one=True) or abort(404)
    if tx["invoice_id"] or tx["purchase_id"]:
        flash("This entry belongs to an invoice or purchase. Void that document instead.", "error")
    else:
        execute("DELETE FROM transactions WHERE id = ?", (tx_id,))
        get_db().commit()
        flash("Entry deleted.", "ok")
    return redirect(request.referrer or url_for("ledger.index"))
'''

FILES['reports.py'] = r'''"""Reports: profit & loss, VAT, sales by product, money owed, stock value."""

from datetime import date

from flask import Blueprint, render_template, request

from db import query
from utils import date_presets, today

bp = Blueprint("reports", __name__, url_prefix="/reports")


@bp.get("/")
def index():
    start, end = date_presets()["This month"]
    start, end = request.args.get("from") or start, request.args.get("to") or end

    by_category = query("SELECT kind, category, SUM(amount) AS amount, SUM(vat) AS vat FROM transactions "
                        "WHERE date BETWEEN ? AND ? GROUP BY kind, category ORDER BY amount DESC", (start, end))
    income = [r for r in by_category if r["kind"] == "income"]
    expenses = [r for r in by_category if r["kind"] == "expense"]
    pl = {
        "income": income, "expenses": expenses,
        # Profit is measured excluding VAT: VAT collected belongs to the tax authority.
        "income_net": sum(r["amount"] - r["vat"] for r in income),
        "expense_net": sum(r["amount"] - r["vat"] for r in expenses),
        "vat_out": sum(r["vat"] for r in income),
        "vat_in": sum(r["vat"] for r in expenses),
    }

    products = query(
        "SELECT COALESCE(p.name, l.description) AS name, p.sku, SUM(l.qty) AS qty, SUM(l.net) AS revenue, "
        "SUM(CASE WHEN l.unit_cost IS NULL THEN NULL ELSE ROUND(l.qty * l.unit_cost) END) AS cost "
        "FROM invoice_lines l JOIN invoices i ON i.id = l.invoice_id LEFT JOIN products p ON p.id = l.product_id "
        "WHERE i.status IN ('issued', 'paid') AND i.issue_date BETWEEN ? AND ? "
        "GROUP BY COALESCE(CAST(l.product_id AS TEXT), l.description) ORDER BY revenue DESC LIMIT 50", (start, end))

    t = date.fromisoformat(today())
    aging = []
    for r in query("SELECT c.name, i.total, i.due_date FROM invoices i JOIN contacts c ON c.id = i.customer_id "
                   "WHERE i.status = 'issued' ORDER BY c.name"):
        days = (t - date.fromisoformat(r["due_date"])).days
        bucket = 0 if days <= 0 else 1 if days <= 30 else 2 if days <= 60 else 3 if days <= 90 else 4
        if not aging or aging[-1]["name"] != r["name"]:
            aging.append({"name": r["name"], "buckets": [0] * 5, "total": 0})
        aging[-1]["buckets"][bucket] += r["total"]
        aging[-1]["total"] += r["total"]

    stock = query("SELECT CASE WHEN category = '' THEN 'Uncategorised' ELSE category END AS category, "
                  "COUNT(*) AS items, SUM(MAX(on_hand, 0) * cost) AS value FROM product_stock "
                  "WHERE active = 1 GROUP BY 1 ORDER BY value DESC")

    return render_template("reports/index.html", start=start, end=end, presets=date_presets(), pl=pl,
                           products=products, aging=aging, stock=stock)
'''

FILES['settings.py'] = r'''"""Business settings (admin only)."""

from flask import Blueprint, flash, redirect, render_template, request, url_for

from db import get_db, get_settings, set_setting
from utils import ValidationError, admin_required, parse_rate, required

bp = Blueprint("settings", __name__, url_prefix="/settings")

TEXT_FIELDS = ("address", "email", "phone", "vat_number", "invoice_footer", "invoice_prefix", "purchase_prefix")


@bp.route("/", methods=["GET", "POST"])
@admin_required
def index():
    form = request.form if request.method == "POST" else get_settings()
    if request.method == "POST":
        try:
            set_setting("business_name", required(form.get("business_name"), "Business name"))
            set_setting("currency", form.get("currency", "").strip())
            set_setting("vat_rate", f"{parse_rate(form.get('vat_rate'), default=0):g}")
            for key, label in (("payment_terms_days", "Payment terms"), ("invoice_next", "Next invoice number"),
                               ("purchase_next", "Next purchase number")):
                value = (form.get(key) or "").strip()
                if not value.isdigit():
                    raise ValidationError(f"{label} must be a whole number.")
                set_setting(key, int(value))
            for key in TEXT_FIELDS:
                set_setting(key, (form.get(key) or "").strip())
            set_setting("allow_negative_stock", "1" if form.get("allow_negative_stock") else "0")
            get_db().commit()
            flash("Settings saved.", "ok")
            return redirect(url_for("settings.index"))
        except ValidationError as exc:
            get_db().rollback()
            flash(str(exc), "error")
    return render_template("settings.html", form=form)
'''

FILES['tools.py'] = r'''"""Import/export of products and contacts, plus the file converter and table editor tools."""

import re
import shutil
import tempfile
from pathlib import Path

from flask import (Blueprint, abort, after_this_request, current_app, flash, jsonify, redirect,
                   render_template, request, send_file, url_for)
from werkzeug.utils import secure_filename

from converters import ALIASES, ConversionError, available_targets, convert, supported_map
from converters.data import TABLE_FORMATS, read_table, write_table
from db import get_db, get_settings, query
from inventory import on_hand, product_values, record_movement
from utils import ValidationError, fmt_qty, money_plain, parse_qty


def upload_name(original: str, default: str) -> str:
    """A safe file name for an upload that keeps its extension, even when the name isn't ASCII
    (secure_filename("отчёт.csv") alone gives "csv", which loses the extension)."""
    name = (original or "").replace("\\", "/").rsplit("/", 1)[-1]
    stem, dot, ext = name.rpartition(".")
    if not dot:
        stem, ext = name, ""
    ext = "".join(ch for ch in ext.lower() if ch.isascii() and ch.isalnum())
    stem = secure_filename(stem) or default.rsplit(".", 1)[0]
    return f"{stem}.{ext}" if ext else (secure_filename(name) or default)


def unreadable(source: str) -> str:
    return (f"Couldn't read this file as .{source}. It may be empty, damaged, or not really a .{source} file."
            if source else "Couldn't read this file.")


bp = Blueprint("tools", __name__)

# ---------- import / export -------------------------------------------------

IMPORT_COLUMNS = {
    "products": ["sku", "name", "category", "unit", "price", "cost", "vat_rate", "reorder_level", "quantity"],
    "customers": ["name", "email", "phone", "address", "vat_number", "notes"],
    "suppliers": ["name", "email", "phone", "address", "vat_number", "notes"],
}
REQUIRED = {"products": {"sku", "name"}, "customers": {"name"}, "suppliers": {"name"}}
HEADER_ALIASES = {
    "code": "sku", "item_code": "sku", "product_code": "sku", "product": "name", "description": "name",
    "selling_price": "price", "sell_price": "price", "cost_price": "cost", "vat": "vat_rate", "tax_rate": "vat_rate",
    "qty": "quantity", "stock": "quantity", "on_hand": "quantity", "quantity_on_hand": "quantity",
    "reorder": "reorder_level", "min_stock": "reorder_level", "telephone": "phone", "mobile": "phone",
    "e-mail": "email", "vat_no": "vat_number", "tax_number": "vat_number",
}
EXPORTS = ("products", "customers", "suppliers", "invoices", "purchases")


def _header(h):
    key = re.sub(r"[^a-z0-9-]+", "_", str(h).strip().lower()).strip("_")
    return HEADER_ALIASES.get(key, key)


@bp.route("/import", methods=["GET", "POST"])
def import_page():
    result = None
    if request.method == "POST":
        entity = request.form.get("entity")
        upload = request.files.get("file")
        if entity not in IMPORT_COLUMNS or not upload or not upload.filename:
            flash("Choose what to import and a file.", "error")
            return redirect(url_for("tools.import_page"))
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / upload_name(upload.filename, "upload.csv")
            upload.save(path)
            try:
                rows = read_table(path)
            except ConversionError as exc:
                flash(str(exc), "error")
                return redirect(url_for("tools.import_page"))
            except Exception:
                current_app.logger.exception("Import read failed")
                flash(unreadable(path.suffix.lstrip(".")), "error")
                return redirect(url_for("tools.import_page"))
        result = _import(entity, rows)
        if result["errors"]:
            get_db().rollback()
            flash(f"Nothing was imported: {len(result['errors'])} row(s) need fixing.", "error")
        else:
            get_db().commit()
            flash(f"Imported {entity}: {result['created']} added, {result['updated']} updated.", "ok")
    return render_template("tools/import.html", columns=IMPORT_COLUMNS, required=REQUIRED, exports=EXPORTS,
                           result=result)


def _import(entity, rows):
    header = [_header(h) for h in rows[0]]
    missing = REQUIRED[entity] - set(header)
    if missing:
        return {"errors": [f"Missing column(s): {', '.join(sorted(missing))}. Found: {', '.join(header)}."],
                "created": 0, "updated": 0}
    created = updated = 0
    errors = []
    for n, raw in enumerate(rows[1:], 2):
        row = {h: v.strip() for h, v in zip(header, raw) if h in IMPORT_COLUMNS[entity]}
        try:
            if entity == "products":
                is_new = _import_product(row)
            else:
                is_new = _import_contact(entity[:-1], row)
            created, updated = created + is_new, updated + (not is_new)
        except ValidationError as exc:
            errors.append(f"Row {n}: {exc}")
    return {"errors": errors[:50], "created": created, "updated": updated}


def _import_product(row):
    existing = query("SELECT * FROM products WHERE sku = ?", (row.get("sku", ""),), one=True)
    if existing:  # keep current values for columns the file leaves out
        current = {"sku": existing["sku"], "name": existing["name"], "category": existing["category"],
                   "unit": existing["unit"], "price": money_plain(existing["price"]),
                   "cost": money_plain(existing["cost"]), "vat_rate": f"{existing['vat_rate']:g}",
                   "reorder_level": f"{existing['reorder_level']:g}"}
        row = {**current, **{k: v for k, v in row.items() if v != ""}}
    values = product_values(row)
    if existing:
        get_db().execute("UPDATE products SET name=:name, category=:category, unit=:unit, price=:price, cost=:cost, "
                         "vat_rate=:vat_rate, reorder_level=:reorder_level WHERE id=:id",
                         {**values, "id": existing["id"]})
        product_id = existing["id"]
    else:
        product_id = get_db().execute(
            "INSERT INTO products (sku, name, category, unit, price, cost, vat_rate, reorder_level) "
            "VALUES (:sku, :name, :category, :unit, :price, :cost, :vat_rate, :reorder_level)", values).lastrowid
    if row.get("quantity", "") != "":
        # The quantity column is a stock count: adjust stock to match it.
        counted = parse_qty(row["quantity"], "Quantity", allow_negative=True)
        change = round(counted - (on_hand(product_id) if existing else 0), 3)
        record_movement(product_id, change, "adjustment" if existing else "opening",
                        note="Imported stock count", unit_cost=values["cost"])
    return existing is None


def _import_contact(kind, row):
    name = row.get("name", "")
    if not name:
        raise ValidationError("Name is empty.")
    existing = query("SELECT * FROM contacts WHERE kind = ? AND name = ? COLLATE NOCASE", (kind, name), one=True)
    fields = [f for f in IMPORT_COLUMNS["customers"] if f != "name" and f in row]
    if existing:
        if fields:
            get_db().execute(f"UPDATE contacts SET {', '.join(f'{f} = ?' for f in fields)} WHERE id = ?",
                             [row[f] for f in fields] + [existing["id"]])
        return False
    get_db().execute(f"INSERT INTO contacts (kind, name{''.join(', ' + f for f in fields)}) "
                     f"VALUES (?, ?{', ?' * len(fields)})", [kind, name] + [row[f] for f in fields])
    return True


@bp.get("/import/template/<entity>.csv")
def import_template(entity):
    if entity not in IMPORT_COLUMNS:
        abort(404)
    examples = {
        "products": ["BRD-001", "White bread 700g", "Bakery", "each", "18.99", "12.50", get_settings()["vat_rate"], "10", "40"],
        "customers": ["Acme Traders", "accounts@acme.example", "021 555 0100", "1 Main Road", "", ""],
        "suppliers": ["Fresh Foods Wholesale", "orders@freshfoods.example", "011 555 0199", "", "", "Delivers Tuesdays"],
    }
    return _send_rows([IMPORT_COLUMNS[entity], examples[entity]], f"{entity}_template", "csv")


@bp.get("/export/<entity>.<fmt>")
def export(entity, fmt):
    if entity not in EXPORTS or fmt not in TABLE_FORMATS:
        abort(404)
    if entity == "products":
        data = query("SELECT * FROM product_stock WHERE active = 1 ORDER BY name")
        rows = [IMPORT_COLUMNS["products"]] + [
            [r["sku"], r["name"], r["category"], r["unit"], money_plain(r["price"]), money_plain(r["cost"]),
             f"{r['vat_rate']:g}", f"{r['reorder_level']:g}", fmt_qty(r["on_hand"]).replace(",", "")] for r in data]
    elif entity in ("customers", "suppliers"):
        cols = IMPORT_COLUMNS[entity]
        data = query("SELECT * FROM contacts WHERE kind = ? AND active = 1 ORDER BY name", (entity[:-1],))
        rows = [cols] + [[r[c] for c in cols] for r in data]
    elif entity == "invoices":
        data = query("SELECT i.*, c.name FROM invoices i JOIN contacts c ON c.id = i.customer_id ORDER BY i.id")
        rows = [["number", "customer", "issue_date", "due_date", "status", "subtotal", "vat", "total", "paid_date"]] + [
            [r["number"], r["name"], r["issue_date"], r["due_date"], r["status"], money_plain(r["subtotal"]),
             money_plain(r["vat"]), money_plain(r["total"]), r["paid_date"] or ""] for r in data]
    else:
        data = query("SELECT p.*, c.name FROM purchases p JOIN contacts c ON c.id = p.supplier_id ORDER BY p.id")
        rows = [["number", "supplier", "reference", "date", "due_date", "status", "subtotal", "vat", "total",
                 "paid_date"]] + [
            [r["number"], r["name"], r["reference"], r["date"], r["due_date"], r["status"],
             money_plain(r["subtotal"]), money_plain(r["vat"]), money_plain(r["total"]), r["paid_date"] or ""]
            for r in data]
    return _send_rows(rows, entity, fmt)


def _send_rows(rows, name, fmt):
    workdir = Path(tempfile.mkdtemp(prefix="export-"))
    path = workdir / f"{name}.{fmt}"
    write_table(rows, path)

    @after_this_request
    def cleanup(response):
        response.call_on_close(lambda: shutil.rmtree(workdir, ignore_errors=True))
        return response

    return send_file(path, as_attachment=True, download_name=path.name)


# ---------- file converter & table editor ------------------------------------

@bp.get("/tools/convert")
def convert_page():
    return render_template("tools/convert.html", max_mb=current_app.config["MAX_CONTENT_LENGTH"] // 1024 // 1024)


@bp.get("/tools/editor")
def editor_page():
    return render_template("tools/editor.html", max_mb=current_app.config["MAX_CONTENT_LENGTH"] // 1024 // 1024)


@bp.get("/api/formats")
def formats():
    return jsonify(formats=supported_map(), aliases=ALIASES)


@bp.post("/api/convert")
def api_convert():
    upload = request.files.get("file")
    target = (request.form.get("target") or "").lower().lstrip(".")
    if not upload or not upload.filename:
        return jsonify(error="No file uploaded."), 400
    filename = upload_name(upload.filename, "upload")
    source = Path(filename).suffix.lower().lstrip(".")
    if target not in available_targets(source):
        return jsonify(error=f"Can't convert .{source} to .{target}."), 400

    workdir = Path(tempfile.mkdtemp(prefix="convert-"))
    in_path, out_path = workdir / filename, workdir / f"{Path(filename).stem}.{target}"
    upload.save(in_path)

    @after_this_request
    def cleanup(response):
        response.call_on_close(lambda: shutil.rmtree(workdir, ignore_errors=True))
        return response

    try:
        convert(in_path, out_path, source, target)
    except ConversionError as exc:
        return jsonify(error=str(exc)), 422
    except Exception:  # almost always a damaged or mislabelled upload
        current_app.logger.exception("Conversion failed")
        return jsonify(error=unreadable(source)), 422
    return send_file(out_path, as_attachment=True, download_name=out_path.name)


@bp.post("/api/table/load")
def table_load():
    upload = request.files.get("file")
    if not upload or not upload.filename:
        return jsonify(error="No file uploaded."), 400
    filename = upload_name(upload.filename, "table.csv")
    with tempfile.TemporaryDirectory(prefix="table-") as tmp:
        path = Path(tmp) / filename
        upload.save(path)
        try:
            rows = read_table(path)
        except ConversionError as exc:
            return jsonify(error=str(exc)), 422
        except Exception:
            current_app.logger.exception("Could not read table")
            return jsonify(error=unreadable(Path(filename).suffix.lstrip("."))), 422
    return jsonify(name=Path(filename).stem, rows=rows)


@bp.post("/api/table/export")
def table_export():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        data = {}
    rows, fmt = data.get("rows"), str(data.get("format", "csv")).lower()
    name = secure_filename(str(data.get("name") or "table")) or "table"
    if fmt not in TABLE_FORMATS:
        return jsonify(error=f"Format must be one of: {', '.join(TABLE_FORMATS)}."), 400
    if not isinstance(rows, list) or not all(isinstance(r, list) for r in rows):
        return jsonify(error="rows must be a list of lists."), 400
    return _send_rows(rows, name, fmt)
'''

FILES['seed_demo.py'] = r'''"""Fill an empty database with sample products, contacts, invoices, purchases and expenses.

Run:  python seed_demo.py         (then open the app and create your account)

It only runs on a database with no products, so it never mixes with real data.
Delete instance/business.db to start again from scratch.
"""

import random
import re
from datetime import date, timedelta

from flask import g

from app import create_app
from db import execute, get_db, next_number, scalar
from ledger import add_transaction
from inventory import record_movement
from utils import line_amounts

PRODUCTS = [  # sku, name, category, unit, price, cost, reorder
    ("BRD-001", "White bread 700g", "Bakery", "each", 1899, 1250, 20),
    ("BRD-002", "Brown bread 700g", "Bakery", "each", 1799, 1150, 20),
    ("DRY-010", "Maize meal 5kg", "Groceries", "bag", 6499, 4800, 10),
    ("DRY-011", "Rice 2kg", "Groceries", "bag", 4299, 3100, 10),
    ("DRY-012", "Sugar 2.5kg", "Groceries", "bag", 5199, 3900, 8),
    ("BEV-020", "Rooibos tea 80s", "Beverages", "box", 4599, 2950, 6),
    ("BEV-021", "Instant coffee 200g", "Beverages", "jar", 8999, 6400, 5),
    ("CLN-030", "Dishwashing liquid 750ml", "Cleaning", "bottle", 3299, 2100, 6),
]
CUSTOMERS = ["Corner Café", "Sunrise Guesthouse", "Mthembu Catering", "Green Valley School"]
SUPPLIERS = ["Metro Wholesale", "Fresh Bake Co", "CleanPro Supplies"]


def seed():
    app = create_app()
    with app.test_request_context():
        g.user = None
        if scalar("SELECT COUNT(*) FROM products"):
            print("The database already has products, so no demo data was added.")
            return
        rng = random.Random(42)
        today = date.today()
        start = today - timedelta(days=150)

        products = []
        for sku, name, cat, unit, price, cost, reorder in PRODUCTS:
            pid = execute("INSERT INTO products (sku, name, category, unit, price, cost, vat_rate, reorder_level) "
                          "VALUES (?, ?, ?, ?, ?, ?, 15, ?)", (sku, name, cat, unit, price, cost, reorder))
            record_movement(pid, reorder * 2, "opening", unit_cost=cost)
            products.append({"id": pid, "name": name, "price": price, "cost": cost})
        customers = [execute("INSERT INTO contacts (kind, name, email) VALUES ('customer', ?, ?)",
                             (n, re.sub(r"[^a-z]+", ".", n.lower().replace("é", "e")).strip(".") + "@example.com")) for n in CUSTOMERS]
        suppliers = [execute("INSERT INTO contacts (kind, name) VALUES ('supplier', ?)", (n,)) for n in SUPPLIERS]

        def document(table, number_kind, contact_field, contact, day, items, status, paid_on=None):
            lines = [(p, q, p["price"] if table == "invoices" else p["cost"]) for p, q in items]
            amounts = [line_amounts(q, price, 15) for _, q, price in lines]
            sub, vat = sum(a[0] for a in amounts), sum(a[1] for a in amounts)
            due = (day + timedelta(days=30)).isoformat()
            date_col = "issue_date" if table == "invoices" else "date"
            number = next_number(number_kind)
            doc_id = execute(f"INSERT INTO {table} (number, {contact_field}, {date_col}, due_date, status, subtotal, "
                             f"vat, total, paid_date) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                             (number, contact, day.isoformat(), due, status, sub, vat, sub + vat,
                              paid_on.isoformat() if paid_on else None))
            line_table, fk = ("invoice_lines", "invoice_id") if table == "invoices" else ("purchase_lines", "purchase_id")
            for (p, q, price), (net, lvat) in zip(lines, amounts):
                execute(f"INSERT INTO {line_table} ({fk}, product_id, description, qty, unit_price, vat_rate, net, vat"
                        f"{', unit_cost' if table == 'invoices' else ''}) VALUES (?, ?, ?, ?, ?, 15, ?, ?"
                        f"{', ?' if table == 'invoices' else ''})",
                        (doc_id, p["id"], p["name"], q, price, net, lvat) + ((p["cost"],) if table == "invoices" else ()))
                if status != "draft":
                    record_movement(p["id"], q if table == "purchases" else -q,
                                    "purchase" if table == "purchases" else "sale", reference=number,
                                    unit_cost=p["cost"])
            if paid_on:
                kind, cat = ("income", "Sales") if table == "invoices" else ("expense", "Stock purchases")
                add_transaction(paid_on.isoformat(), kind, cat, f"Payment for {number}", sub + vat, vat,
                                contact_id=contact, **{fk: doc_id})

        day = start
        while day <= today:
            if day.weekday() == 0 and (today - day).days > 10:  # weekly restock (not in the last 10 days)
                stock = {p["id"]: scalar("SELECT on_hand FROM product_stock WHERE id = ?", (p["id"],)) for p in products}
                items = [(p, rng.randint(100, 160)) for p in products if stock[p["id"]] < 120]
                if items:
                    document("purchases", "purchase", "supplier_id", rng.choice(suppliers), day, items, "paid",
                             day + timedelta(days=rng.randint(0, 7)))
            if day.weekday() < 4:  # sales Monday to Thursday
                items = []
                for p in rng.sample(products, 3):
                    available = scalar("SELECT on_hand FROM product_stock WHERE id = ?", (p["id"],))
                    q = min(rng.randint(20, 60), int(available))
                    if q > 0:
                        items.append((p, q))
                age = (today - day).days
                if age > 45:
                    status, paid = "paid", day + timedelta(days=rng.randint(5, 30))
                elif age > 35 and rng.random() < 0.3:
                    status, paid = "issued", None  # overdue
                elif age > 8:
                    status, paid = ("paid", day + timedelta(days=rng.randint(3, 8))) if rng.random() < 0.7 else ("issued", None)
                else:
                    status, paid = rng.choice([("issued", None), ("issued", None), ("draft", None)])
                if items:
                    document("invoices", "invoice", "customer_id", rng.choice(customers), day, items, status,
                             paid if paid and paid <= today else None)
            if day.day == 1:  # monthly running costs
                add_transaction(day.isoformat(), "expense", "Rent", "Shop rent", 650000, 84783)
                add_transaction(day.isoformat(), "expense", "Salaries & wages", "Staff wages", 900000, 0)
                add_transaction(day.isoformat(), "expense", "Utilities", "Electricity & water", 150000, 19565)
            day += timedelta(days=1)

        # Paid status must match whether a payment date fell in the past.
        execute("UPDATE invoices SET status = 'issued' WHERE status = 'paid' AND paid_date IS NULL")
        get_db().commit()
        print("Demo data added: 8 products, 4 customers, 3 suppliers, ~5 months of invoices, purchases and expenses.")


if __name__ == "__main__":
    seed()
'''

FILES['converters/__init__.py'] = r'''"""Converter registry.

Register a conversion with the @converter decorator:

    @converter("csv", "xlsx")
    def csv_to_xlsx(src: Path, dst: Path) -> None: ...

Importing the modules at the bottom of this file registers everything.
"""

from pathlib import Path
from typing import Callable, Dict, Iterable, List, Tuple

ConverterFn = Callable[[Path, Path], None]
_REGISTRY: Dict[Tuple[str, str], ConverterFn] = {}

# File extensions that mean the same thing.
ALIASES = {"jpeg": "jpg", "htm": "html", "markdown": "md", "tif": "tiff"}


class ConversionError(Exception):
    """Raised for problems the user can fix (bad input, missing tool...)."""


def _norm(ext: str) -> str:
    ext = ext.lower().lstrip(".")
    return ALIASES.get(ext, ext)


def converter(sources: "str | Iterable[str]", targets: "str | Iterable[str]"):
    """Register fn for every (source, target) pair given."""
    sources = [sources] if isinstance(sources, str) else list(sources)
    targets = [targets] if isinstance(targets, str) else list(targets)

    def wrap(fn: ConverterFn) -> ConverterFn:
        for s in sources:
            for t in targets:
                if _norm(s) != _norm(t):
                    _REGISTRY[(_norm(s), _norm(t))] = fn
        return fn

    return wrap


def available_targets(source: str) -> List[str]:
    s = _norm(source)
    return sorted(t for (src, t) in _REGISTRY if src == s)


def supported_map() -> Dict[str, List[str]]:
    out: Dict[str, List[str]] = {}
    for s, t in _REGISTRY:
        out.setdefault(s, []).append(t)
    return {k: sorted(v) for k, v in sorted(out.items())}


def convert(src: Path, dst: Path, source: str, target: str) -> None:
    fn = _REGISTRY.get((_norm(source), _norm(target)))
    if fn is None:
        raise ConversionError(f"No converter for .{source} -> .{target}")
    fn(Path(src), Path(dst))
    if not Path(dst).exists():
        raise ConversionError("Converter did not produce an output file.")


# Register built-in converters (import for side effects).
from . import documents, data, images, handwriting  # noqa: E402,F401
'''

FILES['converters/data.py'] = r'''"""Tabular data conversions (csv, xlsx, json) and the table editor's read/write helpers."""

import csv
import json
from pathlib import Path

from . import ConversionError, converter

TABLE_FORMATS = ("csv", "xlsx", "json")


# ---------- readers / writers ----------------------------------------------

def _read_csv(src: Path):
    raw = src.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("latin-1")  # common for files exported from Excel
    try:  # detect ; or tab separated files
        delimiter = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|").delimiter
    except csv.Error:  # uneven rows confuse the sniffer: use the header line
        first = next((line for line in text.splitlines() if line.strip()), "")
        delimiter = max(",;\t|", key=first.count) if any(d in first for d in ";\t|") else ","
    return list(csv.reader(text.splitlines(), delimiter=delimiter))


def _write_csv(rows, dst: Path):
    with dst.open("w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(rows)


def _read_xlsx(src: Path):
    from openpyxl import load_workbook
    ws = load_workbook(str(src), read_only=True, data_only=True).active
    return [["" if v is None else v for v in row] for row in ws.iter_rows(values_only=True)]


def _write_xlsx(rows, dst: Path):
    from openpyxl import Workbook
    wb = Workbook()
    for row in rows:
        wb.active.append([_maybe_number(v) if isinstance(v, str) else v for v in row])
    wb.save(str(dst))


def _read_json(src: Path):
    data = json.loads(src.read_text(encoding="utf-8"))
    if isinstance(data, dict):
        data = [data]
    if not isinstance(data, list) or not all(isinstance(r, dict) for r in data):
        raise ConversionError("JSON must be an object or a list of objects.")
    header = list(dict.fromkeys(k for r in data for k in r))

    def cell(v):
        return v if isinstance(v, (int, float, str)) or v is None else json.dumps(v)

    return [header] + [[cell(r.get(k, "")) for k in header] for r in data]


def _rows_to_records(rows):
    if not rows:
        return []
    header = [str(h) for h in rows[0]]
    return [dict(zip(header, r)) for r in rows[1:]]


def _maybe_number(v: str):
    try:
        return int(v)
    except ValueError:
        try:
            return float(v)
        except ValueError:
            return v


# ---------- table editor helpers ------------------------------------------

def read_table(src: Path):
    """Load csv/xlsx/json into a list of rows of strings (row 0 = header)."""
    ext = src.suffix.lower().lstrip(".")
    readers = {"csv": _read_csv, "xlsx": _read_xlsx, "json": _read_json}
    if ext not in readers:
        raise ConversionError(f"The table editor opens {', '.join(TABLE_FORMATS)} files, not .{ext}.")
    rows = [["" if v is None else str(v) for v in r] for r in readers[ext](src)]
    rows = [r for r in rows if any(c.strip() for c in r)] or [["Column 1"]]
    width = max(len(r) for r in rows)
    return [r + [""] * (width - len(r)) for r in rows]


def write_table(rows, dst: Path):
    """Write rows (row 0 = header) as csv, xlsx or json based on dst's extension."""
    ext = dst.suffix.lower().lstrip(".")
    rows = [["" if v is None else str(v) for v in r] for r in rows]
    if ext == "csv":
        _write_csv(rows, dst)
    elif ext == "xlsx":
        _write_xlsx(rows, dst)
    elif ext == "json":
        dst.write_text(json.dumps(_rows_to_records(rows), indent=2), encoding="utf-8")
    else:
        raise ConversionError(f"Can't save a table as .{ext}.")


# ---------- converters -----------------------------------------------------

@converter("csv", "xlsx")
def csv_to_xlsx(src: Path, dst: Path):
    _write_xlsx(_read_csv(src), dst)


@converter("xlsx", "csv")
def xlsx_to_csv(src: Path, dst: Path):
    _write_csv(_read_xlsx(src), dst)


@converter("csv", "json")
def csv_to_json(src: Path, dst: Path):
    dst.write_text(json.dumps(_rows_to_records(_read_csv(src)), indent=2), encoding="utf-8")


@converter("xlsx", "json")
def xlsx_to_json(src: Path, dst: Path):
    dst.write_text(json.dumps(_rows_to_records(_read_xlsx(src)), indent=2, default=str),
                   encoding="utf-8")


@converter("json", ["csv", "xlsx"])
def json_to_table(src: Path, dst: Path):
    rows = _read_json(src)
    if dst.suffix == ".csv":
        _write_csv(rows, dst)
    else:
        _write_xlsx(rows, dst)
'''

FILES['converters/documents.py'] = r'''"""Document conversions: docx, pdf, txt, md, html."""

import csv
import html
import shutil
import subprocess
import tempfile
from pathlib import Path

from . import ConversionError, converter

# Word documents are XML, which can't hold NUL or most other control characters.
_XML_BAD = dict.fromkeys(c for c in range(32) if c not in (9, 10, 13))


def _xml_safe(text: str) -> str:
    return text.translate(_XML_BAD)


# ---------- helpers ---------------------------------------------------------

def _text_to_pdf(paragraphs, dst: Path, headings=None):
    """Render a list of paragraphs to a simple, clean PDF with reportlab."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.units import cm
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

    styles = getSampleStyleSheet()
    headings = headings or {}
    doc = SimpleDocTemplate(str(dst), pagesize=A4,
                            leftMargin=2 * cm, rightMargin=2 * cm,
                            topMargin=2 * cm, bottomMargin=2 * cm)
    story = []
    for i, para in enumerate(paragraphs):
        style = styles[headings.get(i, "BodyText")]
        if para.strip():
            story.append(Paragraph(html.escape(para).replace("\n", "<br/>"), style))
        else:
            story.append(Spacer(1, 8))
    if not story:
        story.append(Spacer(1, 8))
    doc.build(story)


def _libreoffice(src: Path, dst: Path, fmt: str) -> bool:
    """Convert with LibreOffice if installed (best fidelity). Returns success."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    mac = Path("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    if not exe and mac.exists():
        exe = str(mac)
    if not exe:
        return False
    with tempfile.TemporaryDirectory() as out_dir:
        result = subprocess.run(
            [exe, "--headless", "--convert-to", fmt, "--outdir", out_dir, str(src)],
            capture_output=True, timeout=120,
        )
        produced = Path(out_dir) / f"{src.stem}.{fmt}"
        if result.returncode == 0 and produced.exists():
            shutil.move(str(produced), dst)
            return True
    return False


def _docx_paragraphs(src: Path):
    from docx import Document
    doc = Document(str(src))
    paras, headings = [], {}
    for p in doc.paragraphs:
        name = (p.style.name or "").lower() if p.style is not None else ""
        if name.startswith("heading 1") or name == "title":
            headings[len(paras)] = "Heading1"
        elif name.startswith("heading"):
            headings[len(paras)] = "Heading2"
        paras.append(p.text)
    for table in doc.tables:
        for row in table.rows:
            paras.append(" | ".join(c.text for c in row.cells))
    return paras, headings


def _pdf_text(src: Path) -> str:
    from pypdf import PdfReader
    reader = PdfReader(str(src))
    pages = [(page.extract_text() or "") for page in reader.pages]
    text = "\n\n".join(pages).strip()
    if not text:
        raise ConversionError("No text found in this PDF (it may be a scanned image).")
    return text


# ---------- DOCX ------------------------------------------------------------

@converter("docx", "pdf")
def docx_to_pdf(src: Path, dst: Path):
    # LibreOffice keeps layout, images and styles; fall back to a text render.
    if _libreoffice(src, dst, "pdf"):
        return
    paras, headings = _docx_paragraphs(src)
    _text_to_pdf(paras, dst, headings)


@converter("docx", "txt")
def docx_to_txt(src: Path, dst: Path):
    paras, _ = _docx_paragraphs(src)
    dst.write_text("\n".join(paras), encoding="utf-8")


@converter("docx", "html")
def docx_to_html(src: Path, dst: Path):
    paras, headings = _docx_paragraphs(src)
    tags = {"Heading1": "h1", "Heading2": "h2"}
    body = "\n".join(
        f"<{tags.get(headings.get(i), 'p')}>{html.escape(p)}</{tags.get(headings.get(i), 'p')}>"
        for i, p in enumerate(paras) if p.strip()
    )
    dst.write_text(f"<!DOCTYPE html>\n<html><meta charset='utf-8'><body>\n{body}\n</body></html>",
                   encoding="utf-8")


# ---------- PDF -------------------------------------------------------------

@converter("pdf", "txt")
def pdf_to_txt(src: Path, dst: Path):
    dst.write_text(_pdf_text(src), encoding="utf-8")


@converter("pdf", "csv")
def pdf_to_csv(src: Path, dst: Path):
    """Extract tables; if none are detected, write one row per text line."""
    import pdfplumber

    rows = []
    with pdfplumber.open(str(src)) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                rows.extend([[(c or "").strip() for c in row] for row in table])
                rows.append([])  # blank line between tables
    if not any(rows):
        rows = [[line] for line in _pdf_text(src).splitlines() if line.strip()]
    with dst.open("w", newline="", encoding="utf-8") as f:
        csv.writer(f).writerows(rows)


@converter("pdf", "docx")
def pdf_to_docx(src: Path, dst: Path):
    from docx import Document
    doc = Document()
    for block in _pdf_text(src).split("\n\n"):
        doc.add_paragraph(_xml_safe(block))
    doc.save(str(dst))


# ---------- TXT / MD --------------------------------------------------------

@converter("txt", "pdf")
def txt_to_pdf(src: Path, dst: Path):
    _text_to_pdf(src.read_text(encoding="utf-8", errors="replace").split("\n"), dst)


@converter("txt", "docx")
def txt_to_docx(src: Path, dst: Path):
    from docx import Document
    doc = Document()
    for line in src.read_text(encoding="utf-8", errors="replace").split("\n"):
        doc.add_paragraph(_xml_safe(line))
    doc.save(str(dst))


@converter("md", "html")
def md_to_html(src: Path, dst: Path):
    import markdown
    body = markdown.markdown(src.read_text(encoding="utf-8"), extensions=["tables", "fenced_code"])
    dst.write_text(f"<!DOCTYPE html>\n<html><meta charset='utf-8'><body>\n{body}\n</body></html>",
                   encoding="utf-8")


@converter("md", "pdf")
def md_to_pdf(src: Path, dst: Path):
    lines = src.read_text(encoding="utf-8").split("\n")
    headings, paras = {}, []
    for line in lines:
        if line.startswith("# "):
            headings[len(paras)] = "Heading1"
            line = line[2:]
        elif line.startswith("#"):
            headings[len(paras)] = "Heading2"
            line = line.lstrip("#").strip()
        paras.append(line)
    _text_to_pdf(paras, dst, headings)
'''

FILES['converters/images.py'] = r'''"""Image conversions using Pillow."""

from pathlib import Path

from . import converter

IMAGE_FORMATS = ["png", "jpg", "webp", "bmp", "gif", "tiff"]
PIL_NAMES = {"jpg": "JPEG", "tiff": "TIFF"}


@converter(IMAGE_FORMATS, IMAGE_FORMATS + ["pdf"])
def convert_image(src: Path, dst: Path):
    from PIL import Image

    target = dst.suffix.lower().lstrip(".")
    with Image.open(src) as img:
        # Formats without alpha need RGB.
        if target in ("jpg", "pdf", "bmp") and img.mode not in ("RGB", "L"):
            background = Image.new("RGB", img.size, "white")
            rgba = img.convert("RGBA")
            background.paste(rgba, mask=rgba.split()[-1])
            img = background
        img.save(dst, PIL_NAMES.get(target, target.upper()))
'''

FILES['converters/handwriting.py'] = r'''"""Photo of handwriting (or printed text) -> editable Word document, using Claude's vision.

Needs Claude API access: run `ant auth login`, or set ANTHROPIC_API_KEY. Each image is
one API request (billed to that account). The image is sent to Anthropic's API to be read.
"""

import base64
import io
import os
from pathlib import Path

from . import ConversionError, converter
from .images import IMAGE_FORMATS

MODEL = os.environ.get("HANDWRITING_MODEL", "claude-opus-5-5")
MAX_EDGE = 2000  # px; larger photos are scaled down (enough to read handwriting, keeps uploads small)
NO_TEXT = "[no text found]"

PROMPT = f"""Transcribe all the handwritten and printed text in this image, exactly as written.

- Keep the original wording, spelling, punctuation and line breaks. Put a blank line between paragraphs.
- Write lists as lists, one item per line, keeping any numbers or bullets.
- Don't correct, summarise, translate or add anything, and don't describe the image.
- Write [illegible] in place of any word you can't make out.
- Reply with the transcription only. If the image has no text, reply with exactly: {NO_TEXT}"""

SETUP_HELP = ("Reading handwriting needs Claude API access. On the computer running this app, "
              "run `ant auth login` (or set the ANTHROPIC_API_KEY environment variable), then restart the app.")

# Word documents are XML, which can't hold NUL or most other control characters.
_XML_BAD = dict.fromkeys(c for c in range(32) if c not in (9, 10, 13))


def _prepare_image(src: Path) -> str:
    """Upright, RGB, at most MAX_EDGE px, JPEG, base64."""
    from PIL import Image, ImageOps, UnidentifiedImageError

    try:
        with Image.open(src) as img:
            img = ImageOps.exif_transpose(img)  # phone photos are often stored sideways
            if img.mode != "RGB":
                rgba = img.convert("RGBA")
                img = Image.new("RGB", rgba.size, "white")
                img.paste(rgba, mask=rgba.split()[-1])
            img.thumbnail((MAX_EDGE, MAX_EDGE))
            buf = io.BytesIO()
            img.save(buf, "JPEG", quality=90)
    except (UnidentifiedImageError, OSError) as exc:
        raise ConversionError("Couldn't open that image. It may be damaged or not really an image.") from exc
    return base64.standard_b64encode(buf.getvalue()).decode("ascii")


def transcribe(src: Path, client=None) -> str:
    """Return the text Claude reads from the image at src."""
    try:
        import anthropic
    except ImportError as exc:
        raise ConversionError("Reading handwriting needs the anthropic package: pip install anthropic") from exc

    image = _prepare_image(src)
    try:
        client = client or anthropic.Anthropic()
        response = client.beta.messages.create(
            model=MODEL,
            max_tokens=16000,
            output_config={"effort": "medium"},
            # If the model declines, the API retries the request on a fallback model.
            betas=["server-side-fallback-2026-07-01"],
            fallbacks="default",
            messages=[{
                "role": "user",
                "content": [
                    {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": image}},
                    {"type": "text", "text": PROMPT},
                ],
            }],
        )
    except anthropic.AuthenticationError as exc:
        raise ConversionError("The Claude API key or sign-in was rejected. " + SETUP_HELP) from exc
    except anthropic.PermissionDeniedError as exc:
        raise ConversionError("This Claude API account isn't allowed to use that model.") from exc
    except anthropic.RateLimitError as exc:
        raise ConversionError("The Claude API is busy or this account hit its limit. Try again in a minute.") from exc
    except anthropic.BadRequestError as exc:
        raise ConversionError(f"The Claude API couldn't process that image: {exc.message}") from exc
    except anthropic.APIStatusError as exc:
        raise ConversionError(f"The Claude API returned an error ({exc.status_code}). Try again shortly.") from exc
    except anthropic.APIConnectionError as exc:
        raise ConversionError("Couldn't reach the Claude API. Check this computer's internet connection.") from exc
    except TypeError as exc:  # raised by the SDK when no API key or sign-in is configured
        if "authentication" in str(exc).lower():
            raise ConversionError(SETUP_HELP) from exc
        raise

    if response.stop_reason == "refusal":
        raise ConversionError("Claude declined to read this image.")
    text = "".join(block.text for block in response.content if block.type == "text").strip()
    if not text or text == NO_TEXT:
        raise ConversionError("No text was found in this image.")
    return text


def write_docx(text: str, dst: Path) -> None:
    """One Word paragraph per blank-line-separated block; single line breaks are kept inside it."""
    from docx import Document

    doc = Document()
    for block in text.translate(_XML_BAD).replace("\r\n", "\n").split("\n\n"):
        lines = block.strip("\n").split("\n")
        para = doc.add_paragraph()
        for i, line in enumerate(lines):
            run = para.add_run(line)
            if i < len(lines) - 1:
                run.add_break()
    doc.save(str(dst))


@converter(IMAGE_FORMATS, "docx")
def image_to_docx(src: Path, dst: Path):
    write_docx(transcribe(src), dst)
'''

FILES['static/app.js'] = r'''const $ = (id) => document.getElementById(id);
const form = $("form"), drop = $("drop"), fileInput = $("file");
const target = $("target"), go = $("go"), status = $("status");
let formats = {}, aliases = {};
let file = null;

const ext = (name) => {
  const e = name.includes(".") ? name.split(".").pop().toLowerCase() : "";
  return aliases[e] || e;
};

function setStatus(msg, kind = "") {
  status.textContent = msg;
  status.className = "status " + kind;
}

async function loadFormats() {
  ({ formats, aliases } = await (await fetch("/api/formats")).json());
  $("format-list").innerHTML = Object.entries(formats)
    .map(([src, dsts]) => `<li><b>${src}</b> → ${dsts.join(", ")}</li>`)
    .join("");
}

function pick(f) {
  file = f;
  setStatus("");
  const empty = drop.querySelector(".drop-empty"), info = drop.querySelector(".drop-file");
  if (!f) {
    empty.hidden = false; info.hidden = true;
    target.innerHTML = "<option>Choose a file first</option>";
    target.disabled = go.disabled = true;
    fileInput.value = "";
    return;
  }
  empty.hidden = true; info.hidden = false;
  const src = ext(f.name);
  $("src-badge").textContent = src || "?";
  $("file-name").textContent = f.name;
  const targets = formats[src] || [];
  if (!targets.length) {
    target.innerHTML = "<option>Unsupported file type</option>";
    target.disabled = go.disabled = true;
    setStatus(`Sorry, .${src || "unknown"} files aren't supported yet.`, "error");
    return;
  }
  const IMAGES = ["png", "jpg", "webp", "bmp", "gif", "tiff"];
  const label = (t) => (t === "docx" && IMAGES.includes(src) ? "DOCX (read handwriting / text)" : t.toUpperCase());
  target.innerHTML = targets.map((t) => `<option value="${t}">${label(t)}</option>`).join("");
  target.disabled = go.disabled = false;
}

fileInput.addEventListener("change", () => pick(fileInput.files[0] || null));
$("clear").addEventListener("click", (e) => { e.preventDefault(); pick(null); fileInput.click(); });

["dragenter", "dragover"].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave", "drop"].forEach((ev) =>
  drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
drop.addEventListener("drop", (e) => { if (e.dataTransfer.files[0]) pick(e.dataTransfer.files[0]); });

form.addEventListener("submit", async (e) => {
  e.preventDefault();
  if (!file) return;
  const body = new FormData();
  body.append("file", file);
  body.append("target", target.value);

  go.disabled = true;
  go.innerHTML = '<span class="spinner"></span>Converting…';
  setStatus("");
  try {
    const res = await fetch("/api/convert", { method: "POST", body });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.error || `Server error (${res.status})`);
    }
    const blob = await res.blob();
    const name = file.name.replace(/\.[^.]+$/, "") + "." + target.value;
    const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: name });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    setStatus(`Done! Downloaded ${name}`, "ok");
  } catch (err) {
    setStatus(err.message, "error");
  } finally {
    go.disabled = false;
    go.textContent = "Convert";
  }
});

loadFormats().catch(() => setStatus("Couldn't reach the server.", "error"));
'''

FILES['static/editor.js'] = r'''// Table editor: rows[0] is the header row; every row has the same length.
const $ = (id) => document.getElementById(id);
const grid = $("grid"), status = $("status");
let rows = [];
let dirty = false;

const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));

function setStatus(msg, kind = "") {
  status.textContent = msg;
  status.className = "status " + kind;
}

function setDirty(value) {
  dirty = value;
  $("dirty").hidden = !value;
}

function width() {
  return Math.max(1, ...rows.map((r) => r.length));
}

function updateMeta() {
  $("meta").textContent = `${rows.length - 1} rows × ${width()} columns`;
}

function render() {
  const w = width();
  rows.forEach((r) => { while (r.length < w) r.push(""); });
  const [header, ...body] = rows;
  const del = (attr, i, title) => `<button type="button" class="x" ${attr}="${i}" title="${title}" tabindex="-1">×</button>`;
  grid.innerHTML =
    "<thead><tr><th class=\"idx\"></th>" +
    header.map((h, c) =>
      `<th><div class="cell" contenteditable="plaintext-only" data-r="0" data-c="${c}">${esc(h)}</div>${del("data-del-col", c, "Delete column")}</th>`
    ).join("") +
    "</tr></thead><tbody>" +
    body.map((r, i) =>
      `<tr><td class="idx"><span>${i + 1}</span>${del("data-del-row", i + 1, "Delete row")}</td>` +
      r.map((v, c) => `<td><div class="cell" contenteditable="plaintext-only" data-r="${i + 1}" data-c="${c}">${esc(v)}</div></td>`).join("") +
      "</tr>"
    ).join("") +
    "</tbody>";
  updateMeta();
  applyFilter();
}

function show(table, name) {
  rows = table.map((r) => r.map(String));
  $("name").value = name || "table";
  $("drop").hidden = true;
  $("editor").hidden = false;
  $("search").value = "";
  setDirty(false);
  render();
}

function focusCell(r, c) {
  const el = grid.querySelector(`.cell[data-r="${r}"][data-c="${c}"]`);
  if (!el) return;
  el.focus();
  const range = document.createRange();
  range.selectNodeContents(el);
  range.collapse(false);
  const sel = getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
}

// ---- editing --------------------------------------------------------------

grid.addEventListener("input", (e) => {
  const cell = e.target.closest(".cell");
  if (!cell) return;
  rows[+cell.dataset.r][+cell.dataset.c] = cell.innerText.replace(/\n$/, "");
  setDirty(true);
});

grid.addEventListener("keydown", (e) => {
  const cell = e.target.closest(".cell");
  if (!cell || e.key !== "Enter" || e.shiftKey) return;
  e.preventDefault();
  const r = +cell.dataset.r + 1, c = +cell.dataset.c;
  if (r >= rows.length) addRow();
  focusCell(r, c);
});

// Browsers without contenteditable="plaintext-only": paste as plain text.
grid.addEventListener("paste", (e) => {
  if (!e.target.closest(".cell")) return;
  e.preventDefault();
  document.execCommand("insertText", false, e.clipboardData.getData("text/plain"));
});

grid.addEventListener("click", (e) => {
  const btn = e.target.closest("button.x");
  if (!btn) return;
  if (btn.dataset.delRow) {
    rows.splice(+btn.dataset.delRow, 1);
  } else if (width() > 1) {
    const c = +btn.dataset.delCol;
    rows.forEach((r) => r.splice(c, 1));
  } else {
    return setStatus("A table needs at least one column.", "error");
  }
  setDirty(true);
  render();
});

function addRow() {
  rows.push(new Array(width()).fill(""));
  setDirty(true);
  render();
}

$("add-row").addEventListener("click", () => { addRow(); focusCell(rows.length - 1, 0); });
$("add-col").addEventListener("click", () => {
  const w = width();
  rows.forEach((r, i) => r.push(i === 0 ? `Column ${w + 1}` : ""));
  setDirty(true);
  render();
  focusCell(0, w);
});
$("name").addEventListener("input", () => setDirty(true));

// ---- filter ---------------------------------------------------------------

function applyFilter() {
  const q = $("search").value.trim().toLowerCase();
  grid.querySelectorAll("tbody tr").forEach((tr, i) => {
    tr.hidden = q && !rows[i + 1].some((v) => v.toLowerCase().includes(q));
  });
}
$("search").addEventListener("input", applyFilter);

// ---- open -----------------------------------------------------------------

async function open(file) {
  if (dirty && !confirm("Discard your unsaved changes?")) return;
  setStatus("Opening…");
  const body = new FormData();
  body.append("file", file);
  try {
    const res = await fetch("/api/table/load", { method: "POST", body });
    const data = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(data.error || `Server error (${res.status})`);
    show(data.rows, data.name);
    setStatus(`Opened ${file.name}`, "ok");
  } catch (err) {
    setStatus(err.message, "error");
  }
}

const fileInput = $("file"), drop = $("drop");
fileInput.addEventListener("change", () => { if (fileInput.files[0]) open(fileInput.files[0]); fileInput.value = ""; });
$("open").addEventListener("click", () => fileInput.click());
$("blank").addEventListener("click", (e) => {
  e.preventDefault();
  show([["Column 1", "Column 2", "Column 3"], ["", "", ""]], "table");
  focusCell(0, 0);
});

["dragenter", "dragover"].forEach((ev) =>
  document.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("over"); }));
["dragleave", "drop"].forEach((ev) =>
  document.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.remove("over"); }));
document.addEventListener("drop", (e) => { if (e.dataTransfer.files[0]) open(e.dataTransfer.files[0]); });

// ---- download -------------------------------------------------------------

$("download").addEventListener("click", async () => {
  const format = $("format").value;
  const name = $("name").value.trim() || "table";
  const btn = $("download");
  btn.disabled = true;
  try {
    const res = await fetch("/api/table/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name, format, rows }),
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      throw new Error(err.error || `Server error (${res.status})`);
    }
    const blob = await res.blob();
    const a = Object.assign(document.createElement("a"), { href: URL.createObjectURL(blob), download: `${name}.${format}` });
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    setDirty(false);
    setStatus(`Downloaded ${name}.${format}`, "ok");
  } catch (err) {
    setStatus(err.message, "error");
  } finally {
    btn.disabled = false;
  }
});

addEventListener("beforeunload", (e) => { if (dirty) e.preventDefault(); });
'''

FILES['static/lines.js'] = r'''// Line-item editor: product autofill, live amounts and totals.
(() => {
  const table = document.getElementById("lines");
  if (!table) return;
  const body = table.tBodies[0];
  const priceField = table.dataset.priceField; // "price" or "cost"
  const products = Object.fromEntries((window.PRODUCTS || []).map((p) => [String(p.id), p]));

  const parse = (value) => {
    let s = String(value || "").replace(/[^\d.,-]/g, "");
    if (s.includes(",") && s.includes(".")) {
      s = s.lastIndexOf(".") > s.lastIndexOf(",") ? s.replace(/,/g, "") : s.replace(/\./g, "").replace(",", ".");
    } else if (s.includes(",")) {
      s = /^[^,]*,\d{1,2}$/.test(s) ? s.replace(",", ".") : s.replace(/,/g, "");
    }
    const n = parseFloat(s);
    return Number.isFinite(n) ? n : 0;
  };
  const money = (cents) =>
    (cents < 0 ? "-" : "") + window.CURRENCY +
    (Math.abs(cents) / 100).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });

  function recalc() {
    let sub = 0, vat = 0;
    for (const row of body.rows) {
      const qty = parse(row.querySelector(".line-qty").value);
      const price = Math.round(parse(row.querySelector(".line-price").value) * 100);
      const rate = parse(row.querySelector(".line-vat").value);
      const net = Math.round(qty * price);
      const lineVat = Math.round(net * rate / 100);
      row.querySelector(".line-amount").textContent = net ? money(net) : "—";
      sub += net; vat += lineVat;
    }
    document.getElementById("t-sub").textContent = money(sub);
    document.getElementById("t-vat").textContent = money(vat);
    document.getElementById("t-total").textContent = money(sub + vat);
  }

  body.addEventListener("change", (e) => {
    if (!e.target.classList.contains("line-product")) return;
    const row = e.target.closest("tr");
    const p = products[e.target.value];
    if (!p) return recalc();
    const desc = row.querySelector(".line-desc");
    if (!desc.value || desc.dataset.auto === "1") { desc.value = p.name; desc.dataset.auto = "1"; }
    row.querySelector(".line-price").value = (p[priceField] / 100).toFixed(2);
    row.querySelector(".line-vat").value = p.vat_rate;
    recalc();
  });
  body.addEventListener("input", (e) => {
    if (e.target.classList.contains("line-desc")) e.target.dataset.auto = "0";
    recalc();
  });
  body.addEventListener("click", (e) => {
    if (!e.target.classList.contains("remove-line")) return;
    const row = e.target.closest("tr");
    if (body.rows.length > 1) {
      row.remove();
    } else { // keep one row: just clear it
      row.querySelector("select").value = "";
      row.querySelector(".line-desc").value = "";
      row.querySelector(".line-price").value = "";
      row.querySelector(".line-qty").value = "1";
    }
    recalc();
  });
  document.getElementById("add-line").addEventListener("click", () => {
    body.append(document.getElementById("line-template").content.cloneNode(true));
    body.rows[body.rows.length - 1].querySelector("select").focus();
    recalc();
  });
  recalc();
})();
'''

FILES['static/style.css'] = r'''/* ===== Theme ===== */
:root {
  --bg: #f4f5fb; --card: #ffffff; --text: #1c1e2b; --muted: #6b6f85; --border: #e2e4ee;
  --accent: #5b5bd6; --accent-hover: #4949c4; --accent-soft: #eeeefc;
  --good: #1f8a5b; --good-soft: #e3f4ec; --warn: #9a5b00; --warn-soft: #fdf1dc;
  --bad: #c62f3b; --bad-soft: #fbe7e9; --neutral-soft: #eef0f4;
  --series-1: #257de0; --series-2: #f47230;
  --radius: 12px; --sidebar: 232px;
  color-scheme: light;
}
@media (prefers-color-scheme: dark) {
  :root {
    --bg: #11121a; --card: #1a1c27; --text: #ecedf5; --muted: #9a9db3; --border: #2b2e3d;
    --accent-soft: #24253a; --good: #4cc38a; --good-soft: #17301f; --warn: #f0b354; --warn-soft: #33270f;
    --bad: #f0707a; --bad-soft: #3a1a1e; --neutral-soft: #262838;
    --series-1: #338ced; --series-2: #e76624;
    color-scheme: dark;
  }
}
* { box-sizing: border-box; }
[hidden] { display: none !important; }
body { margin: 0; font: 15px/1.5 system-ui, -apple-system, "Segoe UI", Roboto, sans-serif; background: var(--bg); color: var(--text); }
a { color: var(--accent); }
h1 { font-size: 24px; margin: 0; }
h2 { font-size: 17px; margin: 0 0 12px; }
.muted { color: var(--muted); }
.small { font-size: 13px; }
.num { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
.neg { color: var(--bad); }

/* ===== Layout ===== */
.sidebar {
  position: fixed; inset: 0 auto 0 0; width: var(--sidebar); padding: 18px 12px; overflow-y: auto;
  background: var(--card); border-right: 1px solid var(--border); display: flex; flex-direction: column;
}
.brand { display: flex; align-items: center; gap: 10px; padding: 4px 8px 18px; font-weight: 700; }
.brand .logo { width: 32px; height: 32px; border-radius: 9px; background: var(--accent); color: #fff; display: grid; place-items: center; flex: none; }
.brand span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.nav-group { margin: 14px 8px 4px; font-size: 11px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; color: var(--muted); }
.sidebar nav a {
  display: flex; align-items: center; gap: 10px; padding: 7px 10px; border-radius: 8px;
  color: var(--text); text-decoration: none; font-size: 14px;
}
.sidebar nav a:hover { background: var(--neutral-soft); }
.sidebar nav a.active { background: var(--accent-soft); color: var(--accent); font-weight: 600; }
.sidebar nav svg { width: 18px; height: 18px; flex: none; }
.sidebar .me { margin-top: auto; padding: 12px 8px 0; border-top: 1px solid var(--border); font-size: 13px; }
.sidebar .me form { display: inline; }
.main { margin-left: var(--sidebar); padding: 28px 32px 60px; max-width: calc(1240px + var(--sidebar)); }
.menu-toggle { display: none; }
@media (max-width: 860px) {
  .sidebar { transform: translateX(-100%); transition: transform .2s; z-index: 20; }
  body.nav-open .sidebar { transform: none; box-shadow: 0 0 40px rgba(0,0,0,.25); }
  .main { margin-left: 0; padding: 64px 16px 40px; }
  .menu-toggle { display: block; position: fixed; top: 12px; left: 12px; z-index: 21; }
}

.page-head { display: flex; flex-wrap: wrap; align-items: center; gap: 12px; margin-bottom: 20px; }
.page-head .actions { margin-left: auto; display: flex; flex-wrap: wrap; gap: 8px; }
.crumb { font-size: 13px; margin-bottom: 4px; }
.crumb a { color: var(--muted); text-decoration: none; }
.panel { background: var(--card); border: 1px solid var(--border); border-radius: var(--radius); padding: 20px; margin-bottom: 20px; }
.panel.flush { padding: 0; overflow: hidden; }
.panel.flush h2 { padding: 16px 20px 0; }
.grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(340px, 1fr)); gap: 20px; }
.grid-2 > .panel { margin-bottom: 0; }

/* ===== Buttons ===== */
.btn, .primary, .ghost, button.danger {
  display: inline-flex; align-items: center; justify-content: center; gap: 6px; padding: 8px 14px;
  border-radius: 9px; border: 1px solid var(--border); background: var(--card); color: var(--text);
  font: inherit; font-size: 14px; font-weight: 600; text-decoration: none; cursor: pointer; white-space: nowrap;
}
.btn:hover, .ghost:hover { border-color: var(--accent); color: var(--accent); }
.btn.primary, .primary { background: var(--accent); border-color: var(--accent); color: #fff; }
.btn.primary:hover, .primary:hover:not(:disabled) { background: var(--accent-hover); color: #fff; }
.primary:disabled { opacity: .5; cursor: not-allowed; }
.btn.danger, button.danger { color: var(--bad); }
.btn.danger:hover, button.danger:hover { border-color: var(--bad); background: var(--bad-soft); }
.btn.sm { padding: 4px 10px; font-size: 13px; }
.link { border: 0; background: none; color: var(--accent); padding: 0; font: inherit; text-decoration: underline; cursor: pointer; }
form.inline { display: inline; }

/* ===== Flash ===== */
.flash { padding: 10px 14px; border-radius: 10px; margin-bottom: 16px; font-size: 14px; border: 1px solid transparent; }
.flash.ok { background: var(--good-soft); color: var(--good); }
.flash.error { background: var(--bad-soft); color: var(--bad); }

/* ===== Tables ===== */
.table-scroll { overflow-x: auto; }
table.data { width: 100%; border-collapse: collapse; font-size: 14px; }
table.data th { text-align: left; font-size: 12px; font-weight: 600; color: var(--muted); text-transform: uppercase; letter-spacing: .03em; padding: 10px 12px; border-bottom: 1px solid var(--border); white-space: nowrap; }
table.data td { padding: 10px 12px; border-bottom: 1px solid var(--border); vertical-align: top; }
table.data tr:last-child td { border-bottom: 0; }
table.data tbody tr:hover td { background: var(--neutral-soft); }
table.data th.num { text-align: right; }
table.data tfoot td { font-weight: 700; border-top: 2px solid var(--border); }
table.data a.row-link { color: var(--text); text-decoration: none; font-weight: 600; }
table.data a.row-link:hover { color: var(--accent); }
.empty { padding: 36px 20px; text-align: center; color: var(--muted); }

/* ===== Status pills (icon + label, never colour alone) ===== */
.pill { display: inline-flex; align-items: center; gap: 4px; padding: 2px 9px; border-radius: 999px; font-size: 12px; font-weight: 600; white-space: nowrap; background: var(--neutral-soft); color: var(--muted); }
.pill::before { font-size: 10px; }
.pill.draft::before { content: "✎"; }
.pill.issued, .pill.unpaid { background: var(--warn-soft); color: var(--warn); }
.pill.issued::before, .pill.unpaid::before { content: "●"; }
.pill.overdue { background: var(--bad-soft); color: var(--bad); }
.pill.overdue::before { content: "!"; font-weight: 800; }
.pill.paid, .pill.in { background: var(--good-soft); color: var(--good); }
.pill.paid::before { content: "✓"; }
.pill.void { text-decoration: line-through; }
.pill.void::before { content: "⊘"; }
.pill.low { background: var(--bad-soft); color: var(--bad); }
.pill.low::before { content: "▼"; }

/* ===== Filters ===== */
.filters { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-bottom: 16px; }
.tabs { display: flex; gap: 4px; padding: 4px; background: var(--neutral-soft); border-radius: 10px; flex-wrap: wrap; }
.tabs a { padding: 5px 12px; border-radius: 7px; font-size: 13px; font-weight: 600; color: var(--muted); text-decoration: none; }
.tabs a.active { background: var(--card); color: var(--text); box-shadow: 0 1px 3px rgba(0,0,0,.1); }

/* ===== Forms ===== */
input, select, textarea {
  font: inherit; font-size: 14px; color: var(--text); background: var(--card);
  border: 1px solid var(--border); border-radius: 9px; padding: 8px 10px; min-width: 0;
}
input:focus, select:focus, textarea:focus { outline: 2px solid var(--accent); outline-offset: -1px; border-color: var(--accent); }
textarea { width: 100%; min-height: 70px; resize: vertical; }
.form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; }
.field { display: flex; flex-direction: column; gap: 6px; }
.field > span { font-size: 13px; font-weight: 600; }
.field small { color: var(--muted); font-size: 12px; }
.field.wide { grid-column: 1 / -1; }
.check { display: flex; gap: 8px; align-items: center; font-size: 14px; }
.form-actions { display: flex; gap: 8px; margin-top: 20px; flex-wrap: wrap; }

/* ===== Line items ===== */
.lines input, .lines select { width: 100%; }
.lines td { padding: 6px; border-bottom: 1px solid var(--border); }
.lines th { padding: 6px; }
.lines .col-product { width: 22%; } .lines .col-qty { width: 9%; } .lines .col-price { width: 13%; }
.lines .col-vat { width: 8%; } .lines .col-amount { width: 13%; } .lines .col-del { width: 40px; }
.totals { margin-left: auto; width: min(320px, 100%); margin-top: 12px; font-size: 14px; }
.totals div { display: flex; justify-content: space-between; padding: 4px 0; }
.totals .grand { font-size: 17px; font-weight: 700; border-top: 2px solid var(--border); padding-top: 8px; margin-top: 4px; }
.remove-line { border: 0; background: none; color: var(--muted); font-size: 18px; cursor: pointer; border-radius: 6px; width: 30px; height: 30px; }
.remove-line:hover { background: var(--bad-soft); color: var(--bad); }

/* ===== Dashboard ===== */
.tiles { display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 14px; margin-bottom: 20px; }
.tiles.cols-3 { grid-template-columns: repeat(3, minmax(0, 1fr)); }
@media (max-width: 1000px) { .tiles.cols-3 { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
@media (max-width: 560px) { .tiles.cols-3 { grid-template-columns: 1fr; } }
.tile { background: var(--card); border: 1px solid var(--border); border-radius: var(--radius); padding: 16px 18px; text-decoration: none; color: var(--text); display: block; }
a.tile:hover { border-color: var(--accent); }
.tile .label { font-size: 13px; color: var(--muted); }
.tile .value { font-size: 24px; font-weight: 600; margin-top: 4px; font-variant-numeric: tabular-nums; }
.tile .sub { font-size: 12px; color: var(--muted); margin-top: 2px; }
.tile .sub.bad { color: var(--bad); font-weight: 600; }
.quick { display: flex; flex-wrap: wrap; gap: 8px; }

.chart { position: relative; }
.chart svg { width: 100%; height: auto; display: block; overflow: visible; }
.chart .grid line { stroke: var(--border); stroke-width: 1; }
.chart .grid text, .chart .x text { fill: var(--muted); font-size: 11px; }
.chart .bar-in { fill: var(--series-1); }
.chart .bar-out { fill: var(--series-2); }
.chart .hit { fill: transparent; cursor: default; }
.chart .hit:hover, .chart .hit.on { fill: var(--neutral-soft); fill-opacity: .6; }
.legend { display: flex; gap: 16px; font-size: 13px; color: var(--text); margin-bottom: 8px; }
.legend i { display: inline-block; width: 10px; height: 10px; border-radius: 3px; margin-right: 6px; vertical-align: -1px; }
.tooltip {
  position: absolute; pointer-events: none; background: var(--card); color: var(--text); border: 1px solid var(--border);
  border-radius: 8px; padding: 8px 10px; font-size: 13px; box-shadow: 0 6px 20px rgba(0,0,0,.12); white-space: nowrap; z-index: 5;
}
.tooltip b { display: block; margin-bottom: 2px; }
details.table-view { margin-top: 10px; font-size: 13px; }
details.table-view summary { cursor: pointer; color: var(--muted); }

/* ===== Auth pages ===== */
.auth { min-height: 100vh; display: grid; place-items: center; padding: 24px; }
.auth .panel { width: 100%; max-width: 440px; padding: 28px; }
.auth .logo { width: 44px; height: 44px; border-radius: 12px; background: var(--accent); color: #fff; display: grid; place-items: center; font-size: 22px; margin-bottom: 14px; }
.auth form { display: grid; gap: 14px; margin-top: 18px; }
.auth .primary { width: 100%; padding: 10px; }

/* ===== Tools: converter & table editor ===== */
.convert-card { max-width: 560px; }
.convert-card .primary { width: 100%; padding: 11px; }
.drop { display: block; border: 2px dashed var(--border); border-radius: var(--radius); padding: 28px 16px; text-align: center; cursor: pointer; transition: border-color .15s, background .15s; }
.drop:hover, .drop.over { border-color: var(--accent); background: var(--accent-soft); }
.drop-empty { display: flex; flex-direction: column; align-items: center; gap: 4px; color: var(--muted); }
.drop-empty svg { color: var(--accent); margin-bottom: 4px; }
.drop-empty strong { color: var(--text); }
.drop-empty span { font-size: 13px; }
.drop .link { margin-top: 10px; font-size: 14px; }
.drop-file { display: flex; align-items: center; gap: 10px; justify-content: center; word-break: break-all; }
.badge { text-transform: uppercase; font-size: 11px; font-weight: 700; letter-spacing: .04em; padding: 3px 8px; border-radius: 6px; background: var(--accent-soft); color: var(--accent); }
.row { display: flex; align-items: center; gap: 12px; margin: 20px 0; }
.row label { font-weight: 600; white-space: nowrap; }
.row select { flex: 1; }
.status { min-height: 1.5em; margin: 12px 0 0; font-size: 14px; }
.status.error { color: var(--bad); }
.status.ok { color: var(--good); }
.formats { margin-top: 20px; font-size: 14px; color: var(--muted); }
.formats summary { cursor: pointer; }
.formats ul { margin: 8px 0 0; padding-left: 18px; columns: 2; }
.formats b { color: var(--text); text-transform: uppercase; font-size: 12px; }
.spinner { display: inline-block; width: 14px; height: 14px; margin-right: 8px; vertical-align: -2px; border: 2px solid rgba(255,255,255,.4); border-top-color: #fff; border-radius: 50%; animation: spin .7s linear infinite; }
@keyframes spin { to { transform: rotate(360deg); } }

.toolbar { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; margin-bottom: 12px; }
.toolbar .spacer { flex: 1; }
.toolbar .name { font-weight: 700; width: 14em; border-color: transparent; background: transparent; }
.toolbar .name:hover, .toolbar .name:focus { border-color: var(--border); }
.meta { color: var(--muted); font-size: 13px; }
.dirty { font-size: 12px; color: var(--warn); background: var(--warn-soft); padding: 2px 8px; border-radius: 6px; }
.split { display: inline-flex; }
.split select { border-radius: 9px 0 0 9px; border-right: 0; }
.split .primary { border-radius: 0 9px 9px 0; }
.table-wrap { overflow: auto; max-height: 65vh; border: 1px solid var(--border); border-radius: 10px; background: var(--card); }
#grid { border-collapse: separate; border-spacing: 0; width: 100%; font-size: 14px; }
#grid th, #grid td { position: relative; padding: 0; min-width: 120px; vertical-align: top; text-align: left; border-right: 1px solid var(--border); border-bottom: 1px solid var(--border); }
#grid thead th { position: sticky; top: 0; z-index: 1; background: var(--accent-soft); }
#grid .cell { padding: 8px 10px; min-height: 1.5em; outline: none; white-space: pre-wrap; word-break: break-word; }
#grid thead .cell { font-weight: 700; padding-right: 28px; }
#grid .cell:focus { background: var(--card); box-shadow: inset 0 0 0 2px var(--accent); }
#grid .idx { position: sticky; left: 0; z-index: 1; width: 44px; min-width: 44px; text-align: center; color: var(--muted); font-size: 12px; background: var(--bg); }
#grid thead .idx { z-index: 2; }
#grid td.idx span { display: inline-block; padding-top: 9px; }
.x { position: absolute; top: 6px; right: 4px; width: 20px; height: 20px; padding: 0; border: 0; border-radius: 5px; background: transparent; color: var(--muted); font-size: 15px; line-height: 1; opacity: 0; cursor: pointer; }
#grid td.idx .x { left: 50%; right: auto; transform: translateX(-50%); top: 7px; }
#grid th:hover .x, #grid tr:hover td.idx .x, .x:focus { opacity: 1; }
#grid tr:hover td.idx span { visibility: hidden; }
.x:hover { background: var(--bad); color: #fff; }
.hint { margin: 8px 0 0; font-size: 12px; color: var(--muted); }

@media print {
  .sidebar, .menu-toggle, .page-head .actions, .filters, .flash { display: none !important; }
  .main { margin: 0; padding: 0; }
  .panel { border: 0; }
}
'''

FILES['templates/_lines.html'] = r'''{# Line-item editor shared by invoices and purchases.
   Needs: lines, products, price_field ("price" for sales, "cost" for purchases). #}
{% macro line_row(l) %}
<tr>
  <td>
    <select name="line_product" class="line-product" aria-label="Product">
      <option value="">— Custom line —</option>
      {% for p in products %}
      <option value="{{ p.id }}" {{ 'selected' if l.product_id|string == p.id|string }}>{{ p.name }} ({{ p.sku }}){% if price_field == "price" %} · {{ p.on_hand|qty }} in stock{% endif %}</option>
      {% endfor %}
    </select>
  </td>
  <td><input name="line_description" class="line-desc" value="{{ l.description }}" aria-label="Description"></td>
  <td><input name="line_qty" class="line-qty num" value="{{ l.qty }}" inputmode="decimal" aria-label="Quantity"></td>
  <td><input name="line_price" class="line-price num" value="{{ l.price }}" inputmode="decimal" aria-label="Unit price"></td>
  <td><input name="line_vat" class="line-vat num" value="{{ l.vat }}" inputmode="decimal" aria-label="VAT %"></td>
  <td class="num line-amount">—</td>
  <td><button type="button" class="remove-line" title="Remove line" aria-label="Remove line">×</button></td>
</tr>
{% endmacro %}

<div class="table-scroll">
<table class="data lines" id="lines" data-price-field="{{ price_field }}">
  <thead><tr>
    <th class="col-product">Product</th><th>Description</th><th class="col-qty num">Qty</th>
    <th class="col-price num">{{ "Unit price" if price_field == "price" else "Unit cost" }} <span class="muted">(excl. VAT)</span></th>
    <th class="col-vat num">VAT %</th><th class="col-amount num">Amount</th><th class="col-del"></th>
  </tr></thead>
  <tbody>
    {% for l in lines %}{{ line_row(l) }}{% endfor %}
  </tbody>
</table>
</div>
<template id="line-template">{{ line_row({"product_id": "", "description": "", "qty": "1", "price": "", "vat": settings.vat_rate}) }}</template>
<button type="button" class="btn sm" id="add-line" style="margin-top:10px">+ Add line</button>
<div class="totals">
  <div><span>Subtotal</span><span id="t-sub" class="num">—</span></div>
  <div><span>VAT</span><span id="t-vat" class="num">—</span></div>
  <div class="grand"><span>Total</span><span id="t-total" class="num">—</span></div>
</div>
<script>
  window.PRODUCTS = {{ products|tojson }};
  window.CURRENCY = {{ settings.currency|tojson }};
</script>
<script src="{{ url_for('static', filename='lines.js') }}"></script>
'''

FILES['templates/_macros.html'] = r'''{% macro icon(name) -%}
{%- set paths = {
  "home": "M3 11l9-7 9 7M5 10v10h5v-6h4v6h5V10",
  "invoice": "M7 3h8l4 4v14H7zM15 3v4h4M10 12h6M10 16h6",
  "people": "M9 11a4 4 0 1 0 0-8 4 4 0 0 0 0 8zM2 21a7 7 0 0 1 14 0M17 11a3 3 0 1 0 0-6M22 21a6 6 0 0 0-4-5.6",
  "cart": "M3 4h2l2.4 11h11.2L21 7H6.2M9 20a1 1 0 1 0 0-2 1 1 0 0 0 0 2zM18 20a1 1 0 1 0 0-2 1 1 0 0 0 0 2z",
  "truck": "M3 6h11v10H3zM14 10h4l3 3v3h-7M7 19a2 2 0 1 0 0-4 2 2 0 0 0 0 4zM17 19a2 2 0 1 0 0-4 2 2 0 0 0 0 4z",
  "box": "M21 8l-9-5-9 5 9 5 9-5zM3 8v8l9 5 9-5V8M12 13v8",
  "arrows": "M7 4v16M3 8l4-4 4 4M17 20V4M13 16l4 4 4-4",
  "book": "M4 5a2 2 0 0 1 2-2h14v16H6a2 2 0 0 0-2 2zM4 5v16M8 7h8",
  "chart": "M4 20V10M10 20V4M16 20v-7M22 20H2",
  "upload": "M12 16V4M7 9l5-5 5 5M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3",
  "swap": "M4 7h14l-3-3M20 17H6l3 3",
  "table": "M3 5h18v14H3zM3 10h18M3 15h18M9 5v14",
  "gear": "M12 15a3 3 0 1 0 0-6 3 3 0 0 0 0 6zM19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z",
  "user": "M12 12a4 4 0 1 0 0-8 4 4 0 0 0 0 8zM4 21a8 8 0 0 1 16 0",
} -%}
<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="{{ paths[name] }}"/></svg>
{%- endmacro %}

{% macro status_pill(status, due_date=None, today=None) -%}
{%- if status in ("issued", "unpaid") and due_date and today and due_date < today -%}
<span class="pill overdue">Overdue</span>
{%- else -%}
<span class="pill {{ status }}">{{ {"draft": "Draft", "issued": "Unpaid", "unpaid": "Unpaid", "paid": "Paid", "void": "Void"}[status] }}</span>
{%- endif -%}
{%- endmacro %}

{% macro csrf() %}<input type="hidden" name="csrf_token" value="{{ csrf_token() }}">{% endmacro %}

{% macro post_button(url, label, cls="btn", confirm=None) -%}
<form method="post" action="{{ url }}" class="inline"{% if confirm %} onsubmit="return confirm({{ confirm|tojson|forceescape }})"{% endif %}>
  <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
  <button class="{{ cls }}">{{ label }}</button>
</form>
{%- endmacro %}

{% macro date_filters(endpoint, start, end, presets, extra={}) %}
<form class="filters" method="get" action="{{ url_for(endpoint) }}">
  <div class="tabs">
    {% for label, (s, e) in presets.items() %}
    <a href="{{ url_for(endpoint, **dict(extra, **{'from': s, 'to': e})) }}" class="{{ 'active' if s == start and e == end }}">{{ label }}</a>
    {% endfor %}
  </div>
  <input type="date" name="from" value="{{ start }}" aria-label="From">
  <span class="muted">to</span>
  <input type="date" name="to" value="{{ end }}" aria-label="To">
  {% for k, v in extra.items() %}<input type="hidden" name="{{ k }}" value="{{ v }}">{% endfor %}
  {{ caller() if caller }}
  <button class="btn">Apply</button>
</form>
{% endmacro %}
'''

FILES['templates/base.html'] = r'''{% from "_macros.html" import icon %}
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <meta name="csrf-token" content="{{ csrf_token() }}">
  <title>{% block title %}{% endblock %} · {{ settings.business_name }}</title>
  <link rel="stylesheet" href="{{ url_for('static', filename='style.css') }}">
  <script>
    // Send the CSRF token with every same-origin fetch that changes data.
    (() => {
      const token = document.querySelector('meta[name="csrf-token"]').content;
      const original = window.fetch;
      window.fetch = (input, init = {}) => {
        const method = (init.method || "GET").toUpperCase();
        if (method !== "GET" && method !== "HEAD") {
          init.headers = new Headers(init.headers || {});
          init.headers.set("X-CSRF-Token", token);
        }
        return original(input, init);
      };
    })();
  </script>
</head>
<body>
{% if user %}
  {% set bp, ep, kind = request.blueprint, request.endpoint, (request.view_args or {}).get('kind') %}
  {% macro link(endpoint, label, icon_name, active, args={}) -%}
    <a href="{{ url_for(endpoint, **args) }}" class="{{ 'active' if active }}">{{ icon(icon_name) }}{{ label }}</a>
  {%- endmacro %}
  <button class="btn menu-toggle" onclick="document.body.classList.toggle('nav-open')" aria-label="Menu">☰</button>
  <aside class="sidebar">
    <div class="brand"><div class="logo">{{ settings.business_name[:1] }}</div><span>{{ settings.business_name }}</span></div>
    <nav>
      {{ link("dashboard.index", "Dashboard", "home", bp == "dashboard") }}
      <div class="nav-group">Sales</div>
      {{ link("sales.index", "Invoices", "invoice", bp == "sales") }}
      {{ link("contacts.index", "Customers", "people", bp == "contacts" and kind == "customer", {"kind": "customer"}) }}
      <div class="nav-group">Buying</div>
      {{ link("purchases.index", "Purchases", "cart", bp == "purchases") }}
      {{ link("contacts.index", "Suppliers", "truck", bp == "contacts" and kind == "supplier", {"kind": "supplier"}) }}
      <div class="nav-group">Stock</div>
      {{ link("stock.products", "Products", "box", bp == "stock" and ep != "stock.movements") }}
      {{ link("stock.movements", "Stock movements", "arrows", ep == "stock.movements") }}
      <div class="nav-group">Money</div>
      {{ link("ledger.index", "Ledger", "book", bp == "ledger") }}
      {{ link("reports.index", "Reports", "chart", bp == "reports") }}
      <div class="nav-group">Data &amp; tools</div>
      {{ link("tools.import_page", "Import & export", "upload", ep == "tools.import_page") }}
      {{ link("tools.convert_page", "Convert files", "swap", ep == "tools.convert_page") }}
      {{ link("tools.editor_page", "Table editor", "table", ep == "tools.editor_page") }}
      {% if user.role == "admin" %}
      <div class="nav-group">Admin</div>
      {{ link("settings.index", "Settings", "gear", bp == "settings") }}
      {{ link("auth.users", "Users", "user", ep in ("auth.users", "auth.user_form")) }}
      {% endif %}
    </nav>
    <div class="me">
      <div><b>{{ user.name }}</b> <span class="muted">· {{ user.role }}</span></div>
      <a href="{{ url_for('auth.account') }}">Change password</a> ·
      <form method="post" action="{{ url_for('auth.logout') }}">
        <input type="hidden" name="csrf_token" value="{{ csrf_token() }}">
        <button class="link">Log out</button>
      </form>
    </div>
  </aside>
{% endif %}
  <main class="{{ 'main' if user else '' }}">
    {% with messages = get_flashed_messages(with_categories=true) %}
      {% for category, message in messages %}<div class="flash {{ category }}" role="status">{{ message }}</div>{% endfor %}
    {% endwith %}
    {% block content %}{% endblock %}
  </main>
  {% block scripts %}{% endblock %}
</body>
</html>
'''

FILES['templates/dashboard.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import status_pill %}
{% block title %}Dashboard{% endblock %}
{% macro bar(b, cls) -%}
  {%- if b.h > 0.5 -%}
  {%- set r = [4, b.h, b.w / 2]|min -%}
  <path class="{{ cls }}" d="M{{ b.x|round(1) }},{{ (b.y + b.h)|round(1) }} V{{ (b.y + r)|round(1) }} Q{{ b.x|round(1) }},{{ b.y|round(1) }} {{ (b.x + r)|round(1) }},{{ b.y|round(1) }} H{{ (b.x + b.w - r)|round(1) }} Q{{ (b.x + b.w)|round(1) }},{{ b.y|round(1) }} {{ (b.x + b.w)|round(1) }},{{ (b.y + r)|round(1) }} V{{ (b.y + b.h)|round(1) }} Z"/>
  {%- endif -%}
{%- endmacro %}
{% block content %}
<div class="page-head">
  <div><h1>Dashboard</h1><div class="muted small">{{ settings.business_name }} · {{ today }}</div></div>
  <div class="actions quick">
    <a class="btn" href="{{ url_for('stock.product_form') }}">+ Product</a>
    <a class="btn" href="{{ url_for('ledger.new', kind='expense') }}">+ Expense</a>
    <a class="btn" href="{{ url_for('purchases.new') }}">+ Purchase</a>
    <a class="btn primary" href="{{ url_for('sales.form') }}">+ Invoice</a>
  </div>
</div>

<div class="tiles cols-3">
  <a class="tile" href="{{ url_for('sales.index') }}"><div class="label">Invoiced this month</div><div class="value">{{ tiles.sales|money }}</div><div class="sub">incl. VAT</div></a>
  <a class="tile" href="{{ url_for('ledger.index', kind='income') }}"><div class="label">Money in this month</div><div class="value">{{ tiles.money_in|money }}</div></a>
  <a class="tile" href="{{ url_for('ledger.index', kind='expense') }}"><div class="label">Money out this month</div><div class="value">{{ tiles.money_out|money }}</div></a>
  <a class="tile" href="{{ url_for('sales.index', status='unpaid') }}"><div class="label">Customers owe you</div><div class="value">{{ tiles.owed_to_us|money }}</div>
    {% if tiles.overdue %}<div class="sub bad">! {{ tiles.overdue }} overdue invoice{{ "s" if tiles.overdue != 1 }}</div>{% else %}<div class="sub">nothing overdue</div>{% endif %}</a>
  <a class="tile" href="{{ url_for('purchases.index', status='unpaid') }}"><div class="label">You owe suppliers</div><div class="value">{{ tiles.we_owe|money }}</div></a>
  <a class="tile" href="{{ url_for('stock.products') }}"><div class="label">Stock value</div><div class="value">{{ tiles.stock_value|round|int|money }}</div>
    {% if tiles.low_stock %}<div class="sub bad">▼ {{ tiles.low_stock }} product{{ "s" if tiles.low_stock != 1 }} low</div>{% else %}<div class="sub">at cost</div>{% endif %}</a>
</div>

<div class="panel">
  <h2>Money in vs money out, last 6 months</h2>
  <div class="legend"><span><i style="background:var(--series-1)"></i>Money in</span><span><i style="background:var(--series-2)"></i>Money out</span></div>
  {% if chart.has_data %}
  <div class="chart" id="cash-chart">
    <svg viewBox="0 0 640 240" role="img" aria-label="Bar chart of money in and money out per month">
      <g class="grid">
        {% for t in chart.ticks %}
        <line x1="{{ chart.left }}" x2="{{ chart.right }}" y1="{{ t.y|round(1) }}" y2="{{ t.y|round(1) }}"/>
        <text x="{{ chart.left - 8 }}" y="{{ (t.y + 4)|round(1) }}" text-anchor="end">{{ t.label }}</text>
        {% endfor %}
      </g>
      {% for d in chart.data %}
      <rect class="hit" x="{{ d.gx|round(1) }}" y="0" width="{{ d.gw|round(1) }}" height="{{ chart.base }}"
            data-month="{{ d.full }}" data-in="{{ d.income_text }}" data-out="{{ d.expense_text }}" tabindex="0"/>
      {{ bar(d.income_bar, "bar-in") }}
      {{ bar(d.expense_bar, "bar-out") }}
      <g class="x"><text x="{{ d.x|round(1) }}" y="{{ chart.base + 18 }}" text-anchor="middle">{{ d.label }}</text></g>
      {% endfor %}
    </svg>
    <div class="tooltip" hidden></div>
  </div>
  <details class="table-view">
    <summary>Show as a table</summary>
    <table class="data">
      <thead><tr><th>Month</th><th class="num">Money in</th><th class="num">Money out</th><th class="num">Net</th></tr></thead>
      <tbody>{% for d in chart.data %}<tr><td>{{ d.full }}</td><td class="num">{{ d.income_text }}</td><td class="num">{{ d.expense_text }}</td><td class="num">{{ (d.income - d.expense)|money }}</td></tr>{% endfor %}</tbody>
    </table>
  </details>
  {% else %}
  <div class="empty">Nothing in the ledger yet. Payments on invoices and purchases, and expenses you add, will show up here.</div>
  {% endif %}
</div>

<div class="grid-2">
  <div class="panel flush">
    <h2>Overdue invoices</h2>
    {% if overdue %}
    <table class="data"><tbody>
      {% for i in overdue %}
      <tr><td><a class="row-link" href="{{ url_for('sales.view', invoice_id=i.id) }}">{{ i.number }}</a><div class="muted small">{{ i.name }}</div></td>
        <td class="small">due {{ i.due_date }}</td><td class="num">{{ i.total|money }}</td></tr>
      {% endfor %}
    </tbody></table>
    {% else %}<div class="empty">✓ No overdue invoices.</div>{% endif %}
  </div>
  <div class="panel flush">
    <h2>Low stock</h2>
    {% if low %}
    <table class="data"><tbody>
      {% for p in low %}
      <tr><td><a class="row-link" href="{{ url_for('stock.product', product_id=p.id) }}">{{ p.name }}</a><div class="muted small">{{ p.sku }}</div></td>
        <td class="num"><span class="pill low">{{ p.on_hand|qty }} {{ p.unit }}</span></td><td class="num small muted">reorder at {{ p.reorder_level|qty }}</td></tr>
      {% endfor %}
    </tbody></table>
    {% else %}<div class="empty">✓ Everything is above its reorder level.</div>{% endif %}
  </div>
</div>

<div class="panel flush" style="margin-top:20px">
  <h2>Recent ledger activity</h2>
  {% if recent %}
  <table class="data"><tbody>
    {% for r in recent %}
    <tr><td class="small muted">{{ r.date }}</td><td>{{ r.description or r.category }}{% if r.contact_name %}<div class="muted small">{{ r.contact_name }}</div>{% endif %}</td>
      <td>{{ r.category }}</td><td class="num {{ 'neg' if r.kind == 'expense' or r.amount < 0 }}">{{ "−" if r.kind == "expense" else "+" }}{{ r.amount|abs|money }}</td></tr>
    {% endfor %}
  </tbody></table>
  {% else %}<div class="empty">No activity yet.</div>{% endif %}
</div>
{% endblock %}
{% block scripts %}
<script>
  (() => {
    const chart = document.getElementById("cash-chart");
    if (!chart) return;
    const tip = chart.querySelector(".tooltip");
    const show = (hit) => {
      chart.querySelectorAll(".hit.on").forEach((h) => h.classList.remove("on"));
      hit.classList.add("on");
      tip.innerHTML = "";
      const title = document.createElement("b");
      title.textContent = hit.dataset.month;
      const lines = [["Money in", hit.dataset.in, "var(--series-1)"], ["Money out", hit.dataset.out, "var(--series-2)"]];
      tip.append(title, ...lines.map(([label, value, color]) => {
        const row = document.createElement("div");
        row.innerHTML = `<i style="display:inline-block;width:8px;height:8px;border-radius:2px;margin-right:6px;background:${color}"></i>`;
        row.append(`${label}: ${value}`);
        return row;
      }));
      tip.hidden = false;
      const box = chart.getBoundingClientRect(), r = hit.getBoundingClientRect();
      let left = r.left - box.left + r.width / 2 - tip.offsetWidth / 2;
      tip.style.left = Math.max(0, Math.min(left, box.width - tip.offsetWidth)) + "px";
      tip.style.top = "0px";
    };
    const hide = () => { tip.hidden = true; chart.querySelectorAll(".hit.on").forEach((h) => h.classList.remove("on")); };
    chart.querySelectorAll(".hit").forEach((hit) => {
      hit.addEventListener("mouseenter", () => show(hit));
      hit.addEventListener("focus", () => show(hit));
      hit.addEventListener("blur", hide);
    });
    chart.addEventListener("mouseleave", hide);
  })();
</script>
{% endblock %}
'''

FILES['templates/error.html'] = r'''{% extends "base.html" %}
{% block title %}Error {{ code }}{% endblock %}
{% block content %}
<div class="panel empty">
  <h1>{{ code }}</h1>
  <p>{{ message }}</p>
  <a class="btn" href="{{ url_for('dashboard.index') }}">Back to the dashboard</a>
</div>
{% endblock %}
'''

FILES['templates/settings.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}Settings{% endblock %}
{% block content %}
<div class="page-head"><h1>Settings</h1></div>
<form method="post">
  {{ csrf() }}
  <div class="panel">
    <h2>Business details</h2>
    <p class="muted small" style="margin-top:-6px">Shown on your invoices.</p>
    <div class="form-grid">
      <label class="field"><span>Business name</span><input name="business_name" value="{{ form.business_name }}" required></label>
      <label class="field"><span>VAT / tax number</span><input name="vat_number" value="{{ form.vat_number }}"><small>If set, invoices are titled "Tax invoice".</small></label>
      <label class="field"><span>Email</span><input name="email" value="{{ form.email }}"></label>
      <label class="field"><span>Phone</span><input name="phone" value="{{ form.phone }}"></label>
      <label class="field wide"><span>Address</span><textarea name="address">{{ form.address }}</textarea></label>
      <label class="field wide"><span>Invoice footer</span><textarea name="invoice_footer">{{ form.invoice_footer }}</textarea><small>Banking details and payment instructions go well here.</small></label>
    </div>
  </div>
  <div class="panel">
    <h2>Money &amp; numbering</h2>
    <div class="form-grid">
      <label class="field"><span>Currency symbol</span><input name="currency" value="{{ form.currency }}" maxlength="5"></label>
      <label class="field"><span>Default VAT rate %</span><input name="vat_rate" value="{{ form.vat_rate }}" inputmode="decimal"></label>
      <label class="field"><span>Payment terms (days)</span><input name="payment_terms_days" value="{{ form.payment_terms_days }}" inputmode="numeric"></label>
      <label class="field"><span>Invoice prefix</span><input name="invoice_prefix" value="{{ form.invoice_prefix }}"></label>
      <label class="field"><span>Next invoice number</span><input name="invoice_next" value="{{ form.invoice_next }}" inputmode="numeric"></label>
      <label class="field"><span>Purchase prefix</span><input name="purchase_prefix" value="{{ form.purchase_prefix }}"></label>
      <label class="field"><span>Next purchase number</span><input name="purchase_next" value="{{ form.purchase_next }}" inputmode="numeric"></label>
    </div>
    <label class="check" style="margin-top:16px"><input type="checkbox" name="allow_negative_stock" value="1" {{ 'checked' if form.allow_negative_stock == '1' }}> Allow invoices to be issued when there isn't enough stock</label>
  </div>
  <div class="form-actions"><button class="btn primary">Save settings</button></div>
</form>
{% endblock %}
'''

FILES['tests/test_app.py'] = r'''"""End-to-end tests of the main business flows.

Run:  python tests/test_app.py      (or: python -m pytest)
"""

import io
import os
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app import create_app  # noqa: E402
from db import query  # noqa: E402
from utils import parse_decimal, to_cents  # noqa: E402

TOKEN = "test-token"


def make_client():
    db_path = os.path.join(tempfile.mkdtemp(), "test.db")
    app = create_app({"DATABASE": db_path, "TESTING": True, "SECRET_KEY": "test"})
    return app, app.test_client()


def post(client, url, data=None, **kwargs):
    with client.session_transaction() as s:
        s["csrf"] = TOKEN
    return client.post(url, data={**(data or {}), "csrf_token": TOKEN}, **kwargs)


def lines(*rows):
    """rows of (product_id, description, qty, price, vat) -> form fields."""
    keys = ("line_product", "line_description", "line_qty", "line_price", "line_vat")
    return {k: [str(r[i]) for r in rows] for i, k in enumerate(keys)}


def one(app, sql, args=()):
    with app.app_context():
        return query(sql, args, one=True)


def stock(app, product_id):
    return one(app, "SELECT on_hand FROM product_stock WHERE id = ?", (product_id,))["on_hand"]


def setup_business(client):
    assert client.get("/").headers["Location"].endswith("/setup")
    r = post(client, "/setup", {"business_name": "Test Shop", "currency": "R", "vat_rate": "15", "name": "Ada",
                                "username": "ada", "password": "password123", "confirm": "password123"})
    assert r.status_code == 302


def test_parsing():
    assert parse_decimal("1,234.50") == parse_decimal("1 234,50") == parse_decimal("R1234.5")
    assert to_cents("12,5") == 1250 and to_cents("1,234") == 123400 and to_cents("0.005") == 1


def test_full_flow():
    app, c = make_client()
    setup_business(c)
    assert c.get("/").status_code == 200

    post(c, "/contacts/customer/new", {"name": "Acme"})
    post(c, "/contacts/supplier/new", {"name": "Wholesale Co"})
    customer = one(app, "SELECT id FROM contacts WHERE name = 'Acme'")["id"]
    supplier = one(app, "SELECT id FROM contacts WHERE name = 'Wholesale Co'")["id"]

    post(c, "/stock/new", {"sku": "A1", "name": "Widget", "price": "10.00", "cost": "6.00", "vat_rate": "15",
                           "reorder_level": "2", "opening_qty": "5"})
    widget = one(app, "SELECT id FROM products WHERE sku = 'A1'")["id"]
    assert stock(app, widget) == 5

    # Invoice 3 widgets and issue it: stock goes down.
    r = post(c, "/invoices/new", {"customer_id": customer, "issue_date": "2026-01-10", "due_date": "2026-02-09",
                                  "action": "issue", **lines((widget, "", 3, "10.00", 15))})
    assert r.status_code == 302
    inv = one(app, "SELECT * FROM invoices ORDER BY id DESC")
    assert (inv["status"], inv["subtotal"], inv["vat"], inv["total"]) == ("issued", 3000, 450, 3450)
    assert inv["number"] == "INV-0001"
    assert stock(app, widget) == 2

    # Not enough stock: second invoice stays a draft.
    post(c, "/invoices/new", {"customer_id": customer, "issue_date": "2026-01-11", "action": "issue",
                              **lines((widget, "", 5, "10.00", 15))})
    assert one(app, "SELECT status FROM invoices WHERE number = 'INV-0002'")["status"] == "draft"
    assert stock(app, widget) == 2

    # Payment lands in the ledger.
    post(c, f"/invoices/{inv['id']}/pay", {"paid_date": "2026-01-20"})
    tx = one(app, "SELECT * FROM transactions WHERE invoice_id = ?", (inv["id"],))
    assert (tx["kind"], tx["amount"], tx["vat"]) == ("income", 3450, 450)

    # Purchase 10 at 7.00, already paid: stock up, cost updated, expense recorded.
    post(c, "/purchases/new", {"supplier_id": supplier, "date": "2026-01-15", "paid": "1", "paid_date": "2026-01-15",
                               **lines((widget, "", 10, "7.00", 15))})
    assert stock(app, widget) == 12
    assert one(app, "SELECT cost FROM products WHERE id = ?", (widget,))["cost"] == 700
    assert one(app, "SELECT amount FROM transactions WHERE kind = 'expense'")["amount"] == 8050

    # Manual expense with VAT worked out from the gross amount.
    post(c, "/ledger/new", {"date": "2026-01-25", "kind": "expense", "category": "Rent", "amount": "1150",
                            "vat_rate": "15"})
    assert one(app, "SELECT vat FROM transactions WHERE category = 'Rent'")["vat"] == 15000

    # Pages render.
    for url in ["/", "/stock/", f"/stock/{widget}", "/stock/movements", "/contacts/customer", "/invoices/",
                f"/invoices/{inv['id']}", "/purchases/", "/purchases/1", "/ledger/?from=2026-01-01&to=2026-01-31",
                "/reports/?from=2026-01-01&to=2026-01-31", "/settings/", "/users", "/import", "/tools/convert",
                "/tools/editor", "/invoices/new", "/purchases/new", "/ledger/new"]:
        assert c.get(url).status_code == 200, url
    report = c.get("/reports/?from=2026-01-01&to=2026-01-31").get_data(as_text=True)
    assert "R30.00" in report and "R18.00" in report  # sales and cost, excl. VAT
    assert c.get(f"/invoices/{inv['id']}.pdf").data[:4] == b"%PDF"

    # Voiding a paid invoice returns stock and reverses the payment.
    post(c, f"/invoices/{inv['id']}/void")
    assert stock(app, widget) == 15
    assert one(app, "SELECT SUM(amount) AS s FROM transactions WHERE invoice_id = ?", (inv["id"],))["s"] == 0

    # Import: semicolon CSV, updates by SKU, quantity is a stock count.
    csv_data = "SKU;Name;Selling price;Qty\nA1;Widget;12,50;20\nB2;Gadget;5;8\n".encode()
    r = post(c, "/import", {"entity": "products", "file": (io.BytesIO(csv_data), "items.csv")},
             content_type="multipart/form-data")
    assert "1 added, 1 updated" in r.get_data(as_text=True)
    assert stock(app, widget) == 20
    assert one(app, "SELECT price FROM products WHERE sku = 'A1'")["price"] == 1250
    assert one(app, "SELECT cost FROM products WHERE sku = 'A1'")["cost"] == 700  # left out of file: unchanged
    assert stock(app, one(app, "SELECT id FROM products WHERE sku = 'B2'")["id"]) == 8

    bad = post(c, "/import", {"entity": "products", "file": (io.BytesIO(b"sku,name\n,No code\n"), "x.csv")},
               content_type="multipart/form-data")
    assert "Nothing was imported" in bad.get_data(as_text=True)

    assert c.get("/export/products.xlsx").data[:2] == b"PK"
    assert b"Widget" in c.get("/export/products.csv").data


def test_security():
    app, c = make_client()
    setup_business(c)
    # POST without the CSRF token is refused.
    assert c.post("/contacts/customer/new", data={"name": "X"}).status_code == 400
    # Staff can't open admin pages.
    post(c, "/users/new", {"name": "Sam", "username": "sam", "password": "password123", "role": "staff",
                           "active": "1"})
    post(c, "/logout")
    post(c, "/login", {"username": "sam", "password": "password123"})
    assert c.get("/settings/").status_code == 403
    assert c.get("/").status_code == 200
    # Logged out users are sent to the login page.
    post(c, "/logout")
    assert "/login" in c.get("/invoices/").headers["Location"]
    assert post(c, "/login", {"username": "sam", "password": "wrong"}).status_code == 200



def test_huge_ids_are_not_found():
    app, c = make_client()
    setup_business(c)
    for url in ("/invoices/99999999999999999999", "/purchases/99999999999999999999",
                "/stock/99999999999999999999", "/contacts/customer/99999999999999999999"):
        assert c.get(url).status_code == 404, url


if __name__ == "__main__":
    test_parsing()
    test_full_flow()
    test_security()
    test_huge_ids_are_not_found()
    print("All tests passed")
'''

FILES['tests/test_converters.py'] = r'''"""Smoke tests: python -m pytest  (or: python tests/test_converters.py)"""

import csv
import json
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from converters import convert  # noqa: E402


def test_round_trips():
    tmp = Path(tempfile.mkdtemp())
    (tmp / "a.csv").write_text("name,age\nAda,36\nAlan,41\n")
    convert(tmp / "a.csv", tmp / "a.xlsx", "csv", "xlsx")
    convert(tmp / "a.xlsx", tmp / "b.csv", "xlsx", "csv")
    assert list(csv.reader((tmp / "b.csv").open()))[1] == ["Ada", "36"]

    convert(tmp / "a.csv", tmp / "a.json", "csv", "json")
    assert json.loads((tmp / "a.json").read_text())[0]["name"] == "Ada"

    (tmp / "n.txt").write_text("Hello\nWorld")
    convert(tmp / "n.txt", tmp / "n.pdf", "txt", "pdf")
    convert(tmp / "n.pdf", tmp / "back.txt", "pdf", "txt")
    assert "Hello" in (tmp / "back.txt").read_text()

    convert(tmp / "n.txt", tmp / "n.docx", "txt", "docx")
    convert(tmp / "n.docx", tmp / "d.pdf", "docx", "pdf")
    assert (tmp / "d.pdf").stat().st_size > 0


def test_table_editor_helpers():
    from converters.data import read_table, write_table
    tmp = Path(tempfile.mkdtemp())
    (tmp / "semi.csv").write_text("name;city\nZanele;Durban\nPieter\n", encoding="latin-1")
    rows = read_table(tmp / "semi.csv")
    assert rows == [["name", "city"], ["Zanele", "Durban"], ["Pieter", ""]]
    for fmt in ("csv", "xlsx", "json"):
        write_table(rows, tmp / f"out.{fmt}")
        assert read_table(tmp / f"out.{fmt}") == rows


def test_handwriting_to_docx():
    """Image -> Word via a stand-in for the Claude API client (no network, no key needed)."""
    from types import SimpleNamespace

    from docx import Document
    from PIL import Image

    import converters.handwriting as hw
    from converters import ConversionError

    def fake_client(reply=None, stop="end_turn", error=None):
        def create(**kwargs):
            if error:
                raise error
            assert kwargs["messages"][0]["content"][0]["source"]["media_type"] == "image/jpeg"
            return SimpleNamespace(stop_reason=stop, content=[SimpleNamespace(type="text", text=reply)])
        return SimpleNamespace(beta=SimpleNamespace(messages=SimpleNamespace(create=create)))

    tmp = Path(tempfile.mkdtemp())
    Image.new("RGBA", (3000, 1200), (255, 255, 255, 0)).save(tmp / "note.png")

    real = hw.transcribe
    try:
        hw.transcribe = lambda src: real(src, client=fake_client("Dear Ada,\nSee you at 3.\n\nThanks\x07"))
        convert(tmp / "note.png", tmp / "note.docx", "png", "docx")
    finally:
        hw.transcribe = real
    paras = [p.text for p in Document(str(tmp / "note.docx")).paragraphs]
    assert paras == ["Dear Ada,\nSee you at 3.", "Thanks"], paras

    for client, message in [
        (fake_client(hw.NO_TEXT), "No text"),
        (fake_client("x", stop="refusal"), "declined"),
        (fake_client(error=TypeError("Could not resolve authentication method.")), "ant auth login"),
    ]:
        try:
            real(tmp / "note.png", client=client)
            raise AssertionError("expected ConversionError")
        except ConversionError as exc:
            assert message in str(exc), exc


if __name__ == "__main__":
    test_round_trips()
    test_table_editor_helpers()
    test_handwriting_to_docx()
    print("All conversions OK")
'''

FILES['templates/auth/account.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}Change password{% endblock %}
{% block content %}
<div class="page-head"><h1>Change password</h1></div>
<form method="post" class="panel" style="max-width:480px">
  {{ csrf() }}
  <div class="form-grid" style="grid-template-columns:1fr">
    <label class="field"><span>Current password</span><input type="password" name="current" required autocomplete="current-password"></label>
    <label class="field"><span>New password</span><input type="password" name="password" required minlength="8" autocomplete="new-password"></label>
    <label class="field"><span>Confirm new password</span><input type="password" name="confirm" required minlength="8" autocomplete="new-password"></label>
  </div>
  <div class="form-actions"><button class="btn primary">Change password</button></div>
</form>
{% endblock %}
'''

FILES['templates/auth/login.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}Log in{% endblock %}
{% block content %}
<div class="auth">
  <div class="panel">
    <div class="logo">{{ settings.business_name[:1] }}</div>
    <h1>{{ settings.business_name }}</h1>
    <p class="muted">Log in to continue.</p>
    <form method="post">
      {{ csrf() }}
      <label class="field"><span>Username</span><input name="username" required autofocus autocomplete="username"></label>
      <label class="field"><span>Password</span><input type="password" name="password" required autocomplete="current-password"></label>
      <button class="primary">Log in</button>
    </form>
  </div>
</div>
{% endblock %}
'''

FILES['templates/auth/setup.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}Set up{% endblock %}
{% block content %}
<div class="auth">
  <div class="panel" style="max-width:520px">
    <div class="logo">★</div>
    <h1>Set up {{ app_name }}</h1>
    <p class="muted">Tell us about your business and create the first (admin) account. You can change all of this later in Settings.</p>
    <form method="post">
      {{ csrf() }}
      <label class="field"><span>Business name</span><input name="business_name" value="{{ form.business_name }}" required autofocus></label>
      <div class="form-grid">
        <label class="field"><span>Currency symbol</span><input name="currency" value="{{ form.currency or 'R' }}" maxlength="5"></label>
        <label class="field"><span>VAT / sales tax rate %</span><input name="vat_rate" value="{{ form.vat_rate or '15' }}" inputmode="decimal"><small>Use 0 if you aren't registered for VAT.</small></label>
      </div>
      <hr style="border:0;border-top:1px solid var(--border);width:100%">
      <label class="field"><span>Your name</span><input name="name" value="{{ form.name }}" required></label>
      <label class="field"><span>Username</span><input name="username" value="{{ form.username }}" required autocomplete="username"></label>
      <div class="form-grid">
        <label class="field"><span>Password</span><input type="password" name="password" required minlength="8" autocomplete="new-password"></label>
        <label class="field"><span>Confirm password</span><input type="password" name="confirm" required minlength="8" autocomplete="new-password"></label>
      </div>
      <button class="primary">Create my account</button>
    </form>
  </div>
</div>
{% endblock %}
'''

FILES['templates/auth/user_form.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}{{ user.name if user else "New user" }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('auth.users') }}">← Users</a></div>
<div class="page-head"><h1>{{ user.name if user else "New user" }}</h1></div>
<form method="post" class="panel" style="max-width:640px">
  {{ csrf() }}
  <div class="form-grid">
    <label class="field"><span>Name</span><input name="name" value="{{ form.name }}" required></label>
    <label class="field"><span>Username</span>
      {% if user %}<input value="{{ user.username }}" disabled>{% else %}<input name="username" value="{{ form.username }}" required autocomplete="off">{% endif %}
    </label>
    <label class="field"><span>Role</span>
      <select name="role">
        <option value="staff" {{ 'selected' if form.role != 'admin' }}>Staff</option>
        <option value="admin" {{ 'selected' if form.role == 'admin' }}>Admin</option>
      </select>
    </label>
    <label class="field"><span>{{ "New password (leave blank to keep)" if user else "Password" }}</span>
      <input type="password" name="password" {{ '' if user else 'required' }} minlength="8" autocomplete="new-password"></label>
  </div>
  <label class="check" style="margin-top:16px"><input type="checkbox" name="active" value="1" {{ 'checked' if not user or form.active }}> Account is active (can log in)</label>
  <div class="form-actions"><button class="btn primary">Save user</button><a class="btn" href="{{ url_for('auth.users') }}">Cancel</a></div>
</form>
{% endblock %}
'''

FILES['templates/auth/users.html'] = r'''{% extends "base.html" %}
{% block title %}Users{% endblock %}
{% block content %}
<div class="page-head">
  <div><h1>Users</h1><div class="muted small">Admins can change settings, manage users and void documents. Staff do day-to-day work.</div></div>
  <div class="actions"><a class="btn primary" href="{{ url_for('auth.user_form') }}">+ Add user</a></div>
</div>
<div class="panel flush table-scroll">
  <table class="data">
    <thead><tr><th>Name</th><th>Username</th><th>Role</th><th>Status</th><th></th></tr></thead>
    <tbody>
    {% for u in users %}
      <tr>
        <td><b>{{ u.name }}</b></td><td>{{ u.username }}</td><td>{{ u.role|capitalize }}</td>
        <td>{% if u.active %}<span class="pill paid">Active</span>{% else %}<span class="pill void">Disabled</span>{% endif %}</td>
        <td class="num"><a class="btn sm" href="{{ url_for('auth.user_form', user_id=u.id) }}">Edit</a></td>
      </tr>
    {% endfor %}
    </tbody>
  </table>
</div>
{% endblock %}
'''

FILES['templates/contacts/detail.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import post_button, status_pill %}
{% block title %}{{ c.name }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('contacts.index', kind=kind) }}">← {{ title }}</a></div>
<div class="page-head">
  <div><h1>{{ c.name }}</h1>{% if not c.active %}<span class="pill void">Archived</span>{% endif %}</div>
  <div class="actions">
    {% if kind == "customer" %}<a class="btn primary" href="{{ url_for('sales.form', contact=c.id) }}">+ New invoice</a>
    {% else %}<a class="btn primary" href="{{ url_for('purchases.new', contact=c.id) }}">+ Record purchase</a>{% endif %}
    <a class="btn" href="{{ url_for('contacts.form', kind=kind, contact_id=c.id) }}">Edit</a>
    {{ post_button(url_for('contacts.archive', kind=kind, contact_id=c.id), "Restore" if not c.active else "Archive") }}
  </div>
</div>
<div class="grid-2" style="grid-template-columns: minmax(260px, 1fr) 2fr">
  <div class="panel">
    <h2>Details</h2>
    <div class="small" style="display:grid;gap:8px">
      {% if c.email %}<div><span class="muted">Email</span><br><a href="mailto:{{ c.email }}">{{ c.email }}</a></div>{% endif %}
      {% if c.phone %}<div><span class="muted">Phone</span><br>{{ c.phone }}</div>{% endif %}
      {% if c.vat_number %}<div><span class="muted">VAT number</span><br>{{ c.vat_number }}</div>{% endif %}
      {% if c.address %}<div><span class="muted">Address</span><br>{{ c.address|replace("\n", ", ") }}</div>{% endif %}
      {% if c.notes %}<div><span class="muted">Notes</span><br>{{ c.notes }}</div>{% endif %}
      <div><span class="muted">{{ "Owes you" if kind == "customer" else "You owe" }}</span><br><b style="font-size:18px">{{ c.balance|money }}</b></div>
    </div>
  </div>
  <div class="panel flush table-scroll">
    <h2>{{ "Invoices" if kind == "customer" else "Purchases" }}</h2>
    {% if docs %}
    <table class="data">
      <thead><tr><th>Number</th><th>Date</th><th>Due</th><th>Status</th><th class="num">Total</th></tr></thead>
      <tbody>
      {% for d in docs %}
        <tr>
          <td><a class="row-link" href="{{ url_for('sales.view', invoice_id=d.id) if kind == 'customer' else url_for('purchases.view', purchase_id=d.id) }}">{{ d.number }}</a></td>
          <td>{{ d.date }}</td><td>{{ d.due_date }}</td>
          <td>{{ status_pill(d.status, d.due_date, today) }}</td>
          <td class="num">{{ d.total|money }}</td>
        </tr>
      {% endfor %}
      </tbody>
    </table>
    {% else %}<div class="empty">Nothing yet.</div>{% endif %}
  </div>
</div>
{% endblock %}
'''

FILES['templates/contacts/form.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}{{ contact.name if contact else "New " ~ kind }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('contacts.index', kind=kind) }}">← {{ title }}</a></div>
<div class="page-head"><h1>{{ "Edit " ~ contact.name if contact else "New " ~ kind }}</h1></div>
<form method="post" class="panel">
  {{ csrf() }}
  <div class="form-grid">
    <label class="field"><span>Name</span><input name="name" value="{{ form.name }}" required autofocus></label>
    <label class="field"><span>Email</span><input type="email" name="email" value="{{ form.email }}"></label>
    <label class="field"><span>Phone</span><input name="phone" value="{{ form.phone }}"></label>
    <label class="field"><span>VAT / tax number</span><input name="vat_number" value="{{ form.vat_number }}"></label>
    <label class="field wide"><span>Address</span><textarea name="address">{{ form.address }}</textarea></label>
    <label class="field wide"><span>Notes</span><textarea name="notes">{{ form.notes }}</textarea></label>
  </div>
  <div class="form-actions"><button class="btn primary">Save</button><a class="btn" href="{{ url_for('contacts.index', kind=kind) }}">Cancel</a></div>
</form>
{% endblock %}
'''

FILES['templates/contacts/index.html'] = r'''{% extends "base.html" %}
{% block title %}{{ title }}{% endblock %}
{% block content %}
<div class="page-head">
  <div><h1>{{ title }}</h1>
    <div class="muted small">{{ contacts|length }} shown · {{ "owed to you" if kind == "customer" else "you owe" }}: {{ total|money }}</div></div>
  <div class="actions">
    <a class="btn" href="{{ url_for('tools.import_page') }}">Import</a>
    <a class="btn primary" href="{{ url_for('contacts.form', kind=kind) }}">+ Add {{ kind }}</a>
  </div>
</div>
<form class="filters" method="get">
  <div class="tabs">
    <a href="{{ url_for('contacts.index', kind=kind) }}" class="{{ 'active' if not archived }}">Active</a>
    <a href="{{ url_for('contacts.index', kind=kind, archived=1) }}" class="{{ 'active' if archived }}">Archived</a>
  </div>
  {% if archived %}<input type="hidden" name="archived" value="1">{% endif %}
  <input type="search" name="q" value="{{ q }}" placeholder="Search name, email, phone…">
  <button class="btn">Search</button>
</form>
<div class="panel flush table-scroll">
  {% if contacts %}
  <table class="data">
    <thead><tr><th>Name</th><th>Email</th><th>Phone</th><th class="num">{{ "Owes you" if kind == "customer" else "You owe" }}</th></tr></thead>
    <tbody>
    {% for c in contacts %}
      <tr>
        <td><a class="row-link" href="{{ url_for('contacts.detail', kind=kind, contact_id=c.id) }}">{{ c.name }}</a></td>
        <td>{{ c.email }}</td><td>{{ c.phone }}</td>
        <td class="num">{{ c.balance|money if c.balance else "—" }}</td>
      </tr>
    {% endfor %}
    </tbody>
  </table>
  {% else %}<div class="empty">No {{ title|lower }} yet. <a href="{{ url_for('contacts.form', kind=kind) }}">Add one</a>.</div>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/ledger/form.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}New ledger entry{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('ledger.index') }}">← Ledger</a></div>
<div class="page-head"><div><h1>New ledger entry</h1><div class="muted small">For money that isn't an invoice or purchase: rent, wages, bank charges, cash sales, interest…</div></div></div>
<form method="post" class="panel" style="max-width:760px">
  {{ csrf() }}
  <div class="tabs" style="width:fit-content;margin-bottom:16px" id="kind-tabs">
    <label class="check" style="padding:4px 10px"><input type="radio" name="kind" value="expense" {{ 'checked' if form.kind != 'income' }}> Money out (expense)</label>
    <label class="check" style="padding:4px 10px"><input type="radio" name="kind" value="income" {{ 'checked' if form.kind == 'income' }}> Money in (income)</label>
  </div>
  <div class="form-grid">
    <label class="field"><span>Date</span><input type="date" name="date" value="{{ form.date }}" required></label>
    <label class="field"><span>Category</span><input name="category" id="category" value="{{ form.category }}" required autocomplete="off"><small>Pick from the list or type your own.</small></label>
    <label class="field"><span>Amount (including VAT)</span><input name="amount" value="{{ form.amount }}" inputmode="decimal" required></label>
    <label class="field"><span>VAT rate %</span><input name="vat_rate" value="{{ form.vat_rate }}" inputmode="decimal"><small>0 if there's no VAT on it (e.g. wages).</small></label>
    <label class="field"><span>Customer / supplier (optional)</span>
      <select name="contact_id"><option value="">—</option>
        {% for c in contacts %}<option value="{{ c.id }}" {{ 'selected' if form.contact_id|string == c.id|string }}>{{ c.name }} ({{ c.kind }})</option>{% endfor %}
      </select></label>
    <label class="field"><span>Description</span><input name="description" value="{{ form.description }}"></label>
  </div>
  <datalist id="cats-expense">{% for c in expense_categories %}<option value="{{ c }}">{% endfor %}</datalist>
  <datalist id="cats-income">{% for c in income_categories %}<option value="{{ c }}">{% endfor %}</datalist>
  <div class="form-actions"><button class="btn primary">Add entry</button><a class="btn" href="{{ url_for('ledger.index') }}">Cancel</a></div>
</form>
{% endblock %}
{% block scripts %}
<script>
  const cat = document.getElementById("category");
  const sync = () => cat.setAttribute("list", "cats-" + document.querySelector("input[name=kind]:checked").value);
  document.querySelectorAll("input[name=kind]").forEach((r) => r.addEventListener("change", sync));
  sync();
</script>
{% endblock %}
'''

FILES['templates/ledger/index.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import date_filters, post_button %}
{% block title %}Ledger{% endblock %}
{% block content %}
<div class="page-head">
  <div><h1>Ledger</h1><div class="muted small">All money in and out. Invoice and purchase payments land here automatically; add other income and expenses yourself.</div></div>
  <div class="actions">
    <a class="btn" href="{{ url_for('ledger.export', **args) }}">Export CSV</a>
    <a class="btn" href="{{ url_for('ledger.new', kind='income') }}">+ Money in</a>
    <a class="btn primary" href="{{ url_for('ledger.new', kind='expense') }}">+ Expense</a>
  </div>
</div>
{% call date_filters("ledger.index", start, end, presets) %}
  <select name="kind" aria-label="Type">
    <option value="">In &amp; out</option>
    <option value="income" {{ 'selected' if args.kind == 'income' }}>Money in</option>
    <option value="expense" {{ 'selected' if args.kind == 'expense' }}>Money out</option>
  </select>
  <select name="category" aria-label="Category">
    <option value="">All categories</option>
    {% for c in categories %}<option {{ 'selected' if args.category == c }}>{{ c }}</option>{% endfor %}
  </select>
  <input type="search" name="q" value="{{ args.q }}" placeholder="Search…">
{% endcall %}
<div class="tiles">
  <div class="tile"><div class="label">Money in</div><div class="value">{{ income|money }}</div></div>
  <div class="tile"><div class="label">Money out</div><div class="value">{{ expense|money }}</div></div>
  <div class="tile"><div class="label">Net cash flow</div><div class="value {{ 'neg' if income - expense < 0 }}">{{ (income - expense)|money }}</div><div class="sub">{{ start }} to {{ end }}</div></div>
</div>
<div class="panel flush table-scroll">
  {% if rows %}
  <table class="data">
    <thead><tr><th>Date</th><th>Description</th><th>Category</th><th>Ref.</th><th class="num">In</th><th class="num">Out</th><th class="num">VAT</th><th></th></tr></thead>
    <tbody>
    {% for r in rows %}
      <tr>
        <td>{{ r.date }}</td>
        <td>{{ r.description }}{% if r.contact_name %}<div class="muted small">{{ r.contact_name }}</div>{% endif %}</td>
        <td>{{ r.category }}</td>
        <td>{% if r.invoice_number %}<a href="{{ url_for('sales.view', invoice_id=r.invoice_id) }}">{{ r.invoice_number }}</a>
            {% elif r.purchase_number %}<a href="{{ url_for('purchases.view', purchase_id=r.purchase_id) }}">{{ r.purchase_number }}</a>{% endif %}</td>
        <td class="num {{ 'neg' if r.amount < 0 }}">{{ r.amount|money if r.kind == "income" else "" }}</td>
        <td class="num {{ 'neg' if r.amount < 0 }}">{{ r.amount|money if r.kind == "expense" else "" }}</td>
        <td class="num muted">{{ r.vat|money if r.vat else "" }}</td>
        <td class="num">{% if user.role == "admin" and not r.invoice_id and not r.purchase_id %}{{ post_button(url_for('ledger.delete', tx_id=r.id), "Delete", "btn sm danger", "Delete this entry?") }}{% endif %}</td>
      </tr>
    {% endfor %}
    </tbody>
  </table>
  {% else %}<div class="empty">No entries in this period.</div>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/purchases/form.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}Record purchase{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('purchases.index') }}">← Purchases</a></div>
<div class="page-head"><div><h1>Record purchase</h1><div class="muted small">Enter what you bought. Product lines are added to stock and update the product's cost price.</div></div></div>
<form method="post" class="panel">
  {{ csrf() }}
  <div class="form-grid">
    <label class="field"><span>Supplier</span>
      <select name="supplier_id" required>
        <option value="">Choose…</option>
        {% for s in suppliers %}<option value="{{ s.id }}" {{ 'selected' if form.supplier_id|string == s.id|string }}>{{ s.name }}</option>{% endfor %}
      </select>
      <small><a href="{{ url_for('contacts.form', kind='supplier', next=url_for('purchases.new')) }}">+ New supplier</a></small>
    </label>
    <label class="field"><span>Supplier's invoice number</span><input name="reference" value="{{ form.reference }}"></label>
    <label class="field"><span>Date</span><input type="date" name="date" value="{{ form.date }}" required></label>
    <label class="field"><span>Payment due</span><input type="date" name="due_date" value="{{ form.due_date }}"></label>
  </div>
  <h2 style="margin-top:24px">Items</h2>
  {% with price_field = "cost" %}{% include "_lines.html" %}{% endwith %}
  <label class="field wide" style="margin-top:16px"><span>Notes</span><textarea name="notes">{{ form.notes }}</textarea></label>
  <div class="filters" style="margin-top:16px">
    <label class="check"><input type="checkbox" name="paid" value="1" {{ 'checked' if form.paid }}> Already paid</label>
    <label class="small">on <input type="date" name="paid_date" value="{{ form.paid_date or form.date }}"></label>
  </div>
  <div class="form-actions"><button class="btn primary">Save purchase &amp; receive stock</button><a class="btn" href="{{ url_for('purchases.index') }}">Cancel</a></div>
</form>
{% endblock %}
'''

FILES['templates/purchases/index.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import status_pill %}
{% block title %}Purchases{% endblock %}
{% block content %}
<div class="page-head">
  <div><h1>Purchases</h1><div class="muted small">Stock and supplies bought from suppliers. Saving a purchase adds its items to stock.</div></div>
  <div class="actions"><a class="btn primary" href="{{ url_for('purchases.new') }}">+ Record purchase</a></div>
</div>
<form class="filters" method="get">
  <div class="tabs">
    {% for key, label in statuses.items() %}
    <a href="{{ url_for('purchases.index', status=key, q=q) }}" class="{{ 'active' if status == key }}">{{ label }}</a>
    {% endfor %}
  </div>
  <input type="hidden" name="status" value="{{ status }}">
  <input type="search" name="q" value="{{ q }}" placeholder="Number, reference or supplier…">
  <button class="btn">Search</button>
</form>
<div class="panel flush table-scroll">
  {% if purchases %}
  <table class="data">
    <thead><tr><th>Number</th><th>Supplier</th><th>Their ref.</th><th>Date</th><th>Due</th><th>Status</th><th class="num">Total</th></tr></thead>
    <tbody>
    {% for p in purchases %}
      <tr>
        <td><a class="row-link" href="{{ url_for('purchases.view', purchase_id=p.id) }}">{{ p.number }}</a></td>
        <td>{{ p.supplier_name }}</td><td>{{ p.reference }}</td><td>{{ p.date }}</td><td>{{ p.due_date }}</td>
        <td>{{ status_pill(p.status, p.due_date, today) }}</td>
        <td class="num">{{ p.total|money }}</td>
      </tr>
    {% endfor %}
    </tbody>
    <tfoot><tr><td colspan="6">Total shown (excluding void)</td><td class="num">{{ purchases|rejectattr("status", "equalto", "void")|sum(attribute="total")|money }}</td></tr></tfoot>
  </table>
  {% else %}<div class="empty">No purchases here. <a href="{{ url_for('purchases.new') }}">Record one</a>.</div>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/purchases/view.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf, post_button, status_pill %}
{% block title %}{{ p.number }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('purchases.index') }}">← Purchases</a></div>
<div class="page-head">
  <div><h1>Purchase {{ p.number }} {{ status_pill(p.status, p.due_date, today) }}</h1>
    <div class="muted small">{{ p.supplier_name }}{% if p.reference %} · their ref. {{ p.reference }}{% endif %} · {{ p.total|money }}</div></div>
  <div class="actions">
    {% if p.status != "void" and user.role == "admin" %}
      {{ post_button(url_for('purchases.void', purchase_id=p.id), "Void", "btn danger", "Void this purchase? Its items will be removed from stock" ~ (" and the payment reversed" if p.status == "paid" else "") ~ ".") }}
    {% endif %}
  </div>
</div>
{% if p.status == "unpaid" %}
<form method="post" action="{{ url_for('purchases.pay', purchase_id=p.id) }}" class="panel filters" style="margin-bottom:20px">
  {{ csrf() }}
  <b>Record payment of {{ p.total|money }}</b>
  <label class="small">paid on <input type="date" name="paid_date" value="{{ today }}"></label>
  <button class="btn primary">Mark as paid</button>
</form>
{% elif p.status == "paid" %}
<div class="flash ok">✓ Paid on {{ p.paid_date }}. The payment is in the <a href="{{ url_for('ledger.index', **{'from': p.paid_date, 'to': p.paid_date}) }}">ledger</a>.</div>
{% endif %}
<div class="panel">
  <div class="form-grid" style="margin-bottom:20px">
    <div><div class="muted small">Supplier</div><b>{{ supplier.name }}</b><div class="small">{{ supplier.email }}</div></div>
    <div><div class="muted small">Date</div>{{ p.date }}</div>
    <div><div class="muted small">Payment due</div>{{ p.due_date }}</div>
  </div>
  <div class="table-scroll">
  <table class="data">
    <thead><tr><th>Description</th><th class="num">Qty</th><th class="num">Unit cost</th><th class="num">VAT %</th><th class="num">Amount</th></tr></thead>
    <tbody>
    {% for l in lines %}
      <tr><td>{{ l.description }}{% if l.sku %} <span class="muted small">{{ l.sku }}</span>{% endif %}</td>
        <td class="num">{{ l.qty|qty }}</td><td class="num">{{ l.unit_price|money }}</td>
        <td class="num">{{ '%g'|format(l.vat_rate) }}</td><td class="num">{{ l.net|money }}</td></tr>
    {% endfor %}
    </tbody>
  </table>
  </div>
  <div class="totals">
    <div><span>Subtotal</span><span class="num">{{ p.subtotal|money }}</span></div>
    <div><span>VAT</span><span class="num">{{ p.vat|money }}</span></div>
    <div class="grand"><span>Total</span><span class="num">{{ p.total|money }}</span></div>
  </div>
  {% if p.notes %}<p class="small" style="white-space:pre-line">{{ p.notes }}</p>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/reports/index.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import date_filters %}
{% block title %}Reports{% endblock %}
{% block content %}
<div class="page-head">
  <div><h1>Reports</h1><div class="muted small">{{ start }} to {{ end }}</div></div>
  <div class="actions"><button class="btn" onclick="print()">Print</button></div>
</div>
{{ date_filters("reports.index", start, end, presets) }}

<div class="grid-2">
  <div class="panel">
    <h2>Profit &amp; loss</h2>
    <p class="muted small" style="margin-top:-6px">Cash basis: counts money when it was received or paid. Amounts exclude VAT.</p>
    <table class="data">
      <tbody>
        <tr><td colspan="2"><b>Income</b></td></tr>
        {% for r in pl.income %}<tr><td>&nbsp;&nbsp;{{ r.category }}</td><td class="num">{{ (r.amount - r.vat)|money }}</td></tr>{% endfor %}
        <tr><td><b>Total income</b></td><td class="num"><b>{{ pl.income_net|money }}</b></td></tr>
        <tr><td colspan="2"><b>Expenses</b></td></tr>
        {% for r in pl.expenses %}<tr><td>&nbsp;&nbsp;{{ r.category }}</td><td class="num">{{ (r.amount - r.vat)|money }}</td></tr>{% endfor %}
        <tr><td><b>Total expenses</b></td><td class="num"><b>{{ pl.expense_net|money }}</b></td></tr>
      </tbody>
      <tfoot><tr><td>{{ "Profit" if pl.income_net >= pl.expense_net else "Loss" }}</td>
        <td class="num {{ 'neg' if pl.income_net < pl.expense_net }}">{{ (pl.income_net - pl.expense_net)|money }}</td></tr></tfoot>
    </table>
  </div>

  <div>
    <div class="panel">
      <h2>VAT summary</h2>
      <table class="data">
        <tr><td>VAT collected on sales (output)</td><td class="num">{{ pl.vat_out|money }}</td></tr>
        <tr><td>VAT paid on purchases &amp; expenses (input)</td><td class="num">{{ pl.vat_in|money }}</td></tr>
        <tfoot><tr><td>{{ "VAT payable" if pl.vat_out >= pl.vat_in else "VAT refundable" }}</td><td class="num">{{ (pl.vat_out - pl.vat_in)|abs|money }}</td></tr></tfoot>
      </table>
      <p class="muted small">Based on payments made and received in the period. Check with your accountant which basis your VAT returns use.</p>
    </div>
    <div class="panel flush">
      <h2>Stock value (at cost)</h2>
      <table class="data">
        <thead><tr><th>Category</th><th class="num">Products</th><th class="num">Value</th></tr></thead>
        <tbody>{% for s in stock %}<tr><td>{{ s.category }}</td><td class="num">{{ s.items }}</td><td class="num">{{ (s.value or 0)|round|int|money }}</td></tr>{% endfor %}</tbody>
        <tfoot><tr><td>Total</td><td class="num">{{ stock|sum(attribute="items") }}</td><td class="num">{{ (stock|map(attribute="value")|map("default", 0, true)|sum)|round|int|money }}</td></tr></tfoot>
      </table>
    </div>
  </div>
</div>

<div class="panel flush table-scroll" style="margin-top:20px">
  <h2>Sales by product</h2>
  <p class="muted small" style="padding:0 20px">Issued and paid invoices dated in the period. Gross profit uses each product's cost when the invoice was issued.</p>
  {% if products %}
  <table class="data">
    <thead><tr><th>Product</th><th class="num">Qty sold</th><th class="num">Sales (excl. VAT)</th><th class="num">Cost</th><th class="num">Gross profit</th><th class="num">Margin</th></tr></thead>
    <tbody>
    {% for p in products %}
      <tr><td>{{ p.name }} <span class="muted small">{{ p.sku or "" }}</span></td><td class="num">{{ p.qty|qty }}</td>
        <td class="num">{{ p.revenue|money }}</td>
        <td class="num">{{ p.cost|int|money if p.cost is not none else "—" }}</td>
        <td class="num">{{ (p.revenue - p.cost)|int|money if p.cost is not none else "—" }}</td>
        <td class="num">{{ '%.0f%%'|format((p.revenue - p.cost) / p.revenue * 100) if p.cost is not none and p.revenue else "—" }}</td></tr>
    {% endfor %}
    </tbody>
  </table>
  {% else %}<div class="empty">No sales in this period.</div>{% endif %}
</div>

<div class="panel flush table-scroll">
  <h2>Who owes you (unpaid invoices, today)</h2>
  {% if aging %}
  <table class="data">
    <thead><tr><th>Customer</th><th class="num">Not yet due</th><th class="num">1–30 days late</th><th class="num">31–60</th><th class="num">61–90</th><th class="num">90+</th><th class="num">Total</th></tr></thead>
    <tbody>
    {% for a in aging %}
      <tr><td>{{ a.name }}</td>{% for b in a.buckets %}<td class="num {{ 'neg' if loop.index > 1 and b }}">{{ b|money if b else "—" }}</td>{% endfor %}<td class="num"><b>{{ a.total|money }}</b></td></tr>
    {% endfor %}
    </tbody>
  </table>
  {% else %}<div class="empty">Nobody owes you anything right now.</div>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/sales/form.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}{{ "Edit " ~ inv.number if inv else "New invoice" }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('sales.index') }}">← Invoices</a></div>
<div class="page-head"><h1>{{ "Edit " ~ inv.number if inv else "New invoice" }}</h1></div>
<form method="post" class="panel">
  {{ csrf() }}
  <div class="form-grid">
    <label class="field"><span>Customer</span>
      <select name="customer_id" required>
        <option value="">Choose…</option>
        {% for c in customers %}<option value="{{ c.id }}" {{ 'selected' if form.customer_id|string == c.id|string }}>{{ c.name }}</option>{% endfor %}
      </select>
      <small><a href="{{ url_for('contacts.form', kind='customer', next=url_for('sales.form')) }}">+ New customer</a></small>
    </label>
    <label class="field"><span>Invoice date</span><input type="date" name="issue_date" value="{{ form.issue_date }}" required></label>
    <label class="field"><span>Due date</span><input type="date" name="due_date" value="{{ form.due_date }}"></label>
  </div>
  <h2 style="margin-top:24px">Items</h2>
  {% with price_field = "price" %}{% include "_lines.html" %}{% endwith %}
  <label class="field wide" style="margin-top:16px"><span>Notes for the customer</span><textarea name="notes">{{ form.notes }}</textarea></label>
  <div class="form-actions">
    <button class="btn" name="action" value="draft">Save draft</button>
    <button class="btn primary" name="action" value="issue">Save &amp; issue</button>
    <span class="muted small" style="align-self:center">Issuing takes the items out of stock.</span>
  </div>
</form>
{% endblock %}
'''

FILES['templates/sales/index.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import status_pill %}
{% block title %}Invoices{% endblock %}
{% block content %}
<div class="page-head">
  <h1>Invoices</h1>
  <div class="actions"><a class="btn primary" href="{{ url_for('sales.form') }}">+ New invoice</a></div>
</div>
<form class="filters" method="get">
  <div class="tabs">
    {% for key, label in statuses.items() %}
    <a href="{{ url_for('sales.index', status=key, q=q) }}" class="{{ 'active' if status == key }}">{{ label }}</a>
    {% endfor %}
  </div>
  <input type="hidden" name="status" value="{{ status }}">
  <input type="search" name="q" value="{{ q }}" placeholder="Number or customer…">
  <button class="btn">Search</button>
</form>
<div class="panel flush table-scroll">
  {% if invoices %}
  <table class="data">
    <thead><tr><th>Number</th><th>Customer</th><th>Date</th><th>Due</th><th>Status</th><th class="num">Total</th></tr></thead>
    <tbody>
    {% for i in invoices %}
      <tr>
        <td><a class="row-link" href="{{ url_for('sales.view', invoice_id=i.id) }}">{{ i.number }}</a></td>
        <td>{{ i.customer_name }}</td><td>{{ i.issue_date }}</td><td>{{ i.due_date }}</td>
        <td>{{ status_pill(i.status, i.due_date, today) }}</td>
        <td class="num">{{ i.total|money }}</td>
      </tr>
    {% endfor %}
    </tbody>
    <tfoot><tr><td colspan="5">Total shown (excluding void)</td><td class="num">{{ invoices|rejectattr("status", "equalto", "void")|sum(attribute="total")|money }}</td></tr></tfoot>
  </table>
  {% else %}<div class="empty">No invoices here. <a href="{{ url_for('sales.form') }}">Create one</a>.</div>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/sales/view.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf, post_button, status_pill %}
{% block title %}{{ inv.number }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('sales.index') }}">← Invoices</a></div>
<div class="page-head">
  <div><h1>Invoice {{ inv.number }} {{ status_pill(inv.status, inv.due_date, today) }}</h1>
    <div class="muted small">{{ inv.customer_name }} · {{ inv.total|money }}</div></div>
  <div class="actions">
    {% if inv.status == "draft" %}
      <a class="btn" href="{{ url_for('sales.form', invoice_id=inv.id) }}">Edit</a>
      {{ post_button(url_for('sales.delete', invoice_id=inv.id), "Delete", "btn danger", "Delete this draft?") }}
      {{ post_button(url_for('sales.issue', invoice_id=inv.id), "Issue invoice", "btn primary") }}
    {% endif %}
    <a class="btn" href="{{ url_for('sales.pdf', invoice_id=inv.id) }}" target="_blank">View PDF</a>
    <a class="btn" href="{{ url_for('sales.pdf', invoice_id=inv.id, download=1) }}">Download PDF</a>
    {% if inv.status in ("issued", "paid") and user.role == "admin" %}
      {{ post_button(url_for('sales.void', invoice_id=inv.id), "Void", "btn danger", "Void this invoice? Stock will be returned" ~ (" and the payment reversed" if inv.status == "paid" else "") ~ ".") }}
    {% endif %}
  </div>
</div>

{% if inv.status == "issued" %}
<form method="post" action="{{ url_for('sales.pay', invoice_id=inv.id) }}" class="panel filters" style="margin-bottom:20px">
  {{ csrf() }}
  <b>Record payment of {{ inv.total|money }}</b>
  <label class="small">received on <input type="date" name="paid_date" value="{{ today }}"></label>
  <button class="btn primary">Mark as paid</button>
</form>
{% elif inv.status == "paid" %}
<div class="flash ok">✓ Paid on {{ inv.paid_date }}. The payment is in the <a href="{{ url_for('ledger.index', **{'from': inv.paid_date, 'to': inv.paid_date}) }}">ledger</a>.</div>
{% endif %}

<div class="panel">
  <div class="form-grid" style="margin-bottom:20px">
    <div><div class="muted small">Bill to</div><b>{{ customer.name }}</b>
      <div class="small">{{ customer.address|replace("\n", ", ") }}</div><div class="small">{{ customer.email }}</div></div>
    <div><div class="muted small">Invoice date</div>{{ inv.issue_date }}</div>
    <div><div class="muted small">Due date</div>{{ inv.due_date }}</div>
  </div>
  <div class="table-scroll">
  <table class="data">
    <thead><tr><th>Description</th><th class="num">Qty</th><th class="num">Unit price</th><th class="num">VAT %</th><th class="num">Amount</th></tr></thead>
    <tbody>
    {% for l in lines %}
      <tr><td>{{ l.description }}{% if l.sku %} <span class="muted small">{{ l.sku }}</span>{% endif %}</td>
        <td class="num">{{ l.qty|qty }}</td><td class="num">{{ l.unit_price|money }}</td>
        <td class="num">{{ '%g'|format(l.vat_rate) }}</td><td class="num">{{ l.net|money }}</td></tr>
    {% endfor %}
    </tbody>
  </table>
  </div>
  <div class="totals">
    <div><span>Subtotal</span><span class="num">{{ inv.subtotal|money }}</span></div>
    <div><span>VAT</span><span class="num">{{ inv.vat|money }}</span></div>
    <div class="grand"><span>Total</span><span class="num">{{ inv.total|money }}</span></div>
  </div>
  {% if inv.notes %}<p class="small" style="white-space:pre-line">{{ inv.notes }}</p>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/stock/movements.html'] = r'''{% extends "base.html" %}
{% block title %}Stock movements{% endblock %}
{% block content %}
<div class="page-head"><div><h1>Stock movements</h1><div class="muted small">Every change to stock, newest first (last 500).</div></div></div>
<div class="panel flush table-scroll">
  {% if movements %}
  <table class="data">
    <thead><tr><th>When</th><th>Product</th><th>Type</th><th>Reference</th><th class="num">Change</th><th>By</th></tr></thead>
    <tbody>
    {% for m in movements %}
      <tr>
        <td class="muted small">{{ m.created_at[:16] }}</td>
        <td><a class="row-link" href="{{ url_for('stock.product', product_id=m.product_id) }}">{{ m.product_name }}</a> <span class="muted small">{{ m.sku }}</span></td>
        <td>{{ labels[m.kind] }}{% if m.note %}<div class="muted small">{{ m.note }}</div>{% endif %}</td>
        <td>{{ m.reference }}</td>
        <td class="num {{ 'neg' if m.qty < 0 }}">{{ '+' if m.qty > 0 }}{{ m.qty|qty }}</td>
        <td class="muted small">{{ m.user_name or "" }}</td>
      </tr>
    {% endfor %}
    </tbody>
  </table>
  {% else %}<div class="empty">No stock movements yet.</div>{% endif %}
</div>
{% endblock %}
'''

FILES['templates/stock/product.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf, post_button %}
{% block title %}{{ p.name }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('stock.products') }}">← Products</a></div>
<div class="page-head">
  <div><h1>{{ p.name }}</h1><div class="muted small">{{ p.sku }}{% if p.category %} · {{ p.category }}{% endif %}{% if not p.active %} · <span class="pill void">Archived</span>{% endif %}</div></div>
  <div class="actions">
    <a class="btn" href="{{ url_for('stock.product_form', product_id=p.id) }}">Edit</a>
    {{ post_button(url_for('stock.archive', product_id=p.id), "Restore" if not p.active else "Archive") }}
  </div>
</div>
<div class="tiles">
  <div class="tile"><div class="label">On hand</div><div class="value">{{ p.on_hand|qty }} <span class="small muted">{{ p.unit }}</span></div>
    {% if p.on_hand <= p.reorder_level %}<div class="sub bad">▼ At or below reorder level ({{ p.reorder_level|qty }})</div>{% else %}<div class="sub">Reorder at {{ p.reorder_level|qty }}</div>{% endif %}</div>
  <div class="tile"><div class="label">Selling price</div><div class="value">{{ p.price|money }}</div><div class="sub">excl. VAT · VAT {{ '%g'|format(p.vat_rate) }}%</div></div>
  <div class="tile"><div class="label">Cost price</div><div class="value">{{ p.cost|money }}</div>
    <div class="sub">{% if p.price %}Margin {{ '%.0f'|format((p.price - p.cost) / p.price * 100) }}%{% else %}&nbsp;{% endif %}</div></div>
  <div class="tile"><div class="label">Stock value</div><div class="value">{{ ([p.on_hand, 0]|max * p.cost)|round|int|money }}</div><div class="sub">at cost</div></div>
</div>
<div class="grid-2" style="grid-template-columns: minmax(280px, 1fr) 2fr">
  <form method="post" action="{{ url_for('stock.adjust', product_id=p.id) }}" class="panel">
    {{ csrf() }}
    <h2>Adjust stock</h2>
    <div class="form-grid" style="grid-template-columns:1fr">
      <label class="field"><span>Type</span>
        <select name="mode">
          <option value="count">Stock count: set the quantity on hand</option>
          <option value="change">Add or remove (e.g. -2 for breakage)</option>
        </select></label>
      <label class="field"><span>Quantity</span><input name="qty" inputmode="decimal" required></label>
      <label class="field"><span>Reason</span><input name="note" required placeholder="Monthly count, damaged, sample…"></label>
    </div>
    <div class="form-actions"><button class="btn primary">Save adjustment</button></div>
    <p class="muted small">To receive stock from a supplier, <a href="{{ url_for('purchases.new') }}">record a purchase</a> instead, so the cost and the bill are tracked.</p>
  </form>
  <div class="panel flush table-scroll">
    <h2>History</h2>
    {% if movements %}
    <table class="data">
      <thead><tr><th>When</th><th>Type</th><th>Reference</th><th class="num">Change</th><th>By</th></tr></thead>
      <tbody>
      {% for m in movements %}
        <tr>
          <td class="muted small">{{ m.created_at[:16] }}</td>
          <td>{{ labels[m.kind] }}{% if m.note %}<div class="muted small">{{ m.note }}</div>{% endif %}</td>
          <td>{{ m.reference }}</td>
          <td class="num {{ 'neg' if m.qty < 0 }}">{{ '+' if m.qty > 0 }}{{ m.qty|qty }}</td>
          <td class="muted small">{{ m.user_name or "" }}</td>
        </tr>
      {% endfor %}
      </tbody>
    </table>
    {% else %}<div class="empty">No stock movements yet.</div>{% endif %}
  </div>
</div>
{% endblock %}
'''

FILES['templates/stock/product_form.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}{{ product.name if product else "New product" }}{% endblock %}
{% block content %}
<div class="crumb"><a href="{{ url_for('stock.products') }}">← Products</a></div>
<div class="page-head"><h1>{{ "Edit " ~ product.name if product else "New product" }}</h1></div>
<form method="post" class="panel">
  {{ csrf() }}
  <div class="form-grid">
    <label class="field"><span>SKU / code</span><input name="sku" value="{{ form.sku }}" required autofocus></label>
    <label class="field"><span>Name</span><input name="name" value="{{ form.name }}" required></label>
    <label class="field"><span>Category</span><input name="category" value="{{ form.category }}" list="categories"></label>
    <label class="field"><span>Unit</span><input name="unit" value="{{ form.unit }}" placeholder="each, kg, box…"></label>
    <label class="field"><span>Selling price (excl. VAT)</span><input name="price" value="{{ form.price }}" inputmode="decimal"></label>
    <label class="field"><span>Cost price (excl. VAT)</span><input name="cost" value="{{ form.cost }}" inputmode="decimal"><small>Updated automatically when you record a purchase.</small></label>
    <label class="field"><span>VAT rate %</span><input name="vat_rate" value="{{ form.vat_rate }}" inputmode="decimal"></label>
    <label class="field"><span>Reorder level</span><input name="reorder_level" value="{{ form.reorder_level }}" inputmode="decimal"><small>Flagged as low stock at or below this.</small></label>
    {% if not product %}
    <label class="field"><span>Opening stock</span><input name="opening_qty" value="{{ form.opening_qty }}" inputmode="decimal" placeholder="0"><small>How many you have right now.</small></label>
    {% endif %}
  </div>
  <div class="form-actions">
    <button class="btn primary">Save product</button>
    <a class="btn" href="{{ url_for('stock.product', product_id=product.id) if product else url_for('stock.products') }}">Cancel</a>
  </div>
</form>
{% endblock %}
'''

FILES['templates/stock/products.html'] = r'''{% extends "base.html" %}
{% block title %}Products{% endblock %}
{% block content %}
<div class="page-head">
  <div><h1>Products</h1><div class="muted small">{{ products|length }} shown · stock value {{ totals.value|money }} at cost</div></div>
  <div class="actions">
    <a class="btn" href="{{ url_for('tools.import_page') }}">Import</a>
    <a class="btn primary" href="{{ url_for('stock.product_form') }}">+ Add product</a>
  </div>
</div>
<form class="filters" method="get">
  <div class="tabs">
    {% for key, label in [("active", "All"), ("low", "Low stock (" ~ totals.low ~ ")"), ("archived", "Archived")] %}
    <a href="{{ url_for('stock.products', show=key, q=q, category=category) }}" class="{{ 'active' if show == key }}">{{ label }}</a>
    {% endfor %}
  </div>
  <input type="hidden" name="show" value="{{ show }}">
  <input type="search" name="q" value="{{ q }}" placeholder="Search name, SKU, category…">
  {% if categories %}
  <select name="category" onchange="this.form.submit()">
    <option value="">All categories</option>
    {% for c in categories %}<option {{ 'selected' if c == category }}>{{ c }}</option>{% endfor %}
  </select>
  {% endif %}
  <button class="btn">Search</button>
</form>
<div class="panel flush table-scroll">
  {% if products %}
  <table class="data">
    <thead><tr><th>SKU</th><th>Name</th><th>Category</th><th class="num">On hand</th><th class="num">Reorder at</th><th class="num">Price</th><th class="num">Cost</th><th class="num">Value</th></tr></thead>
    <tbody>
    {% for p in products %}
      <tr>
        <td class="muted">{{ p.sku }}</td>
        <td><a class="row-link" href="{{ url_for('stock.product', product_id=p.id) }}">{{ p.name }}</a></td>
        <td>{{ p.category }}</td>
        <td class="num">{% if p.on_hand <= p.reorder_level %}<span class="pill low">{{ p.on_hand|qty }}</span>{% else %}{{ p.on_hand|qty }}{% endif %} <span class="muted small">{{ p.unit }}</span></td>
        <td class="num muted">{{ p.reorder_level|qty }}</td>
        <td class="num">{{ p.price|money }}</td>
        <td class="num">{{ p.cost|money }}</td>
        <td class="num">{{ ([p.on_hand, 0]|max * p.cost)|round|int|money }}</td>
      </tr>
    {% endfor %}
    </tbody>
  </table>
  {% else %}
  <div class="empty">No products here yet. <a href="{{ url_for('stock.product_form') }}">Add one</a> or <a href="{{ url_for('tools.import_page') }}">import a list</a>.</div>
  {% endif %}
</div>
{% endblock %}
'''

FILES['templates/tools/convert.html'] = r'''{% extends "base.html" %}
{% block title %}Convert files{% endblock %}
{% block content %}
<div class="page-head"><div><h1>Convert files</h1><div class="muted small">Word to PDF, PDF to CSV, Excel to CSV, images and more.</div></div></div>
<div class="panel convert-card">
  <form id="form">
    <label id="drop" class="drop" for="file">
      <input id="file" type="file" name="file" hidden>
      <div class="drop-empty">
        <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3"/></svg>
        <strong>Drop a file here</strong>
        <span>or click to browse · up to {{ max_mb }} MB</span>
      </div>
      <div class="drop-file" hidden>
        <span class="badge" id="src-badge"></span>
        <span id="file-name"></span>
        <button type="button" id="clear" class="link">Change</button>
      </div>
    </label>
    <div class="row">
      <label for="target">Convert to</label>
      <select id="target" name="target" disabled><option>Choose a file first</option></select>
    </div>
    <button id="go" class="primary" type="submit" disabled>Convert</button>
    <p id="status" class="status" role="status"></p>
  </form>
  <details class="formats">
    <summary>Supported conversions</summary>
    <ul id="format-list"></ul>
  </details>
</div>
{% endblock %}
{% block scripts %}<script src="{{ url_for('static', filename='app.js') }}"></script>{% endblock %}
'''

FILES['templates/tools/editor.html'] = r'''{% extends "base.html" %}
{% block title %}Table editor{% endblock %}
{% block content %}
<div class="page-head"><div><h1>Table editor</h1><div class="muted small">Open a CSV, Excel or JSON file, edit it, then download it. Handy for tidying a file before importing it.</div></div></div>
<div class="panel">
  <label id="drop" class="drop" for="file">
    <input id="file" type="file" accept=".csv,.xlsx,.json" hidden>
    <div class="drop-empty">
      <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"><path d="M12 16V4M7 9l5-5 5 5"/><path d="M4 16v3a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1v-3"/></svg>
      <strong>Drop a CSV, XLSX or JSON file here</strong>
      <span>or click to browse · up to {{ max_mb }} MB</span>
      <button type="button" id="blank" class="link">or start with a blank table</button>
    </div>
  </label>
  <section id="editor" hidden>
    <div class="toolbar">
      <input id="name" class="name" aria-label="File name" spellcheck="false">
      <span id="meta" class="meta"></span>
      <span id="dirty" class="dirty" hidden>Unsaved changes</span>
      <span class="spacer"></span>
      <input id="search" type="search" placeholder="Filter rows…" aria-label="Filter rows">
      <button type="button" id="add-row" class="ghost">+ Row</button>
      <button type="button" id="add-col" class="ghost">+ Column</button>
      <button type="button" id="open" class="ghost">Open…</button>
      <span class="split">
        <select id="format" aria-label="Download format"><option value="csv">CSV</option><option value="xlsx">XLSX</option><option value="json">JSON</option></select>
        <button type="button" id="download" class="primary">Download</button>
      </span>
    </div>
    <div id="table-wrap" class="table-wrap"><table id="grid"></table></div>
    <p class="hint">Click a cell to edit · Enter moves down · Tab moves right · the first row is the header</p>
  </section>
  <p id="status" class="status" role="status"></p>
</div>
{% endblock %}
{% block scripts %}<script src="{{ url_for('static', filename='editor.js') }}"></script>{% endblock %}
'''

FILES['templates/tools/import.html'] = r'''{% extends "base.html" %}
{% from "_macros.html" import csrf %}
{% block title %}Import & export{% endblock %}
{% block content %}
<div class="page-head"><div><h1>Import &amp; export</h1><div class="muted small">Bring in products, customers and suppliers from Excel or CSV, or download your data.</div></div></div>

{% if result and result.errors %}
<div class="panel" style="border-color:var(--bad)">
  <h2 style="color:var(--bad)">Fix these rows and try again</h2>
  <ul class="small">{% for e in result.errors %}<li>{{ e }}</li>{% endfor %}</ul>
  <p class="muted small">Tip: open the file in the <a href="{{ url_for('tools.editor_page') }}">table editor</a> to fix it, then download it and import again.</p>
</div>
{% endif %}

<div class="grid-2">
  <form method="post" enctype="multipart/form-data" class="panel">
    {{ csrf() }}
    <h2>Import</h2>
    <div class="form-grid" style="grid-template-columns:1fr">
      <label class="field"><span>What are you importing?</span>
        <select name="entity" id="entity">
          {% for e in columns %}<option value="{{ e }}">{{ e|capitalize }}</option>{% endfor %}
        </select></label>
      <label class="field"><span>File (CSV, XLSX or JSON)</span><input type="file" name="file" accept=".csv,.xlsx,.json" required></label>
    </div>
    <div class="form-actions"><button class="btn primary">Import</button></div>
    <p class="muted small">Rows that match an existing product (same SKU) or contact (same name) are updated; the rest are added. If any row has a problem, nothing is imported.</p>
  </form>
  <div class="panel">
    <h2>Columns</h2>
    {% for e, cols in columns.items() %}
    <div style="margin-bottom:14px">
      <b>{{ e|capitalize }}</b> · <a class="small" href="{{ url_for('tools.import_template', entity=e) }}">download template</a>
      <div class="small muted">{% for c in cols %}{% if c in required[e] %}<b>{{ c }}*</b>{% else %}{{ c }}{% endif %}{{ ", " if not loop.last }}{% endfor %}</div>
    </div>
    {% endfor %}
    <p class="muted small">* required. Column names aren't case sensitive, and common alternatives like "code", "qty" or "selling price" work too.
      For products, <b>quantity</b> is a stock count: stock is adjusted to match it.</p>
  </div>
</div>

<div class="panel">
  <h2>Export</h2>
  <table class="data">
    <tbody>
    {% for e in exports %}
    <tr><td>{{ e|capitalize }}</td><td class="num">
      {% for fmt in ("csv", "xlsx", "json") %}<a class="btn sm" href="{{ url_for('tools.export', entity=e, fmt=fmt) }}">{{ fmt|upper }}</a> {% endfor %}
    </td></tr>
    {% endfor %}
    <tr><td>Ledger</td><td class="num"><a class="btn sm" href="{{ url_for('ledger.index') }}">From the ledger page</a></td></tr>
    </tbody>
  </table>
</div>
{% endblock %}
'''


# --------------------------------------------------------------------------- #
#  Generator
# --------------------------------------------------------------------------- #

def display_name(folder: str) -> str:
    return " ".join(w.capitalize() for w in folder.replace("_", "-").split("-") if w) or "Business Manager"


def main():
    parser = argparse.ArgumentParser(description="Create a small-business management web app.")
    parser.add_argument("name", nargs="?", default="business-manager", help="project folder to create")
    parser.add_argument("--install", action="store_true", help="create .venv and install requirements")
    parser.add_argument("--demo", action="store_true", help="with --install, add sample data")
    parser.add_argument("--force", action="store_true", help="write into an existing folder, overwriting template files")
    args = parser.parse_args()

    root = Path(args.name).resolve()
    if root.exists() and any(root.iterdir()):
        if not args.force:
            sys.exit(f"'{root}' already exists and is not empty. Use --force to overwrite the template files.")
        print("  --force: overwriting template files (your database and other files are kept)")

    app_name = display_name(root.name)
    for rel, content in FILES.items():
        path = root / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(content.replace("__APP_NAME__", app_name), encoding="utf-8")
        print(f"  created {rel}")

    py = root / ".venv" / ("Scripts" if os.name == "nt" else "bin") / ("python.exe" if os.name == "nt" else "python")
    if args.install:
        print("\nCreating virtualenv and installing requirements…")
        subprocess.check_call([sys.executable, "-m", "venv", str(root / ".venv")])
        # Old bundled pips can't find prebuilt wheels and try to compile dependencies.
        subprocess.check_call([str(py), "-m", "pip", "install", "-q", "--upgrade", "pip"])
        subprocess.check_call([str(py), "-m", "pip", "install", "-q", "--prefer-binary", "-r",
                               str(root / "requirements.txt")])
        if args.demo:
            subprocess.check_call([str(py), "seed_demo.py"], cwd=root)
    elif args.demo:
        print("\n--demo needs --install; run `python seed_demo.py` yourself after installing.")

    activate = r".venv\Scripts\activate" if os.name == "nt" else "source .venv/bin/activate"
    print(f"\n✔ {app_name} created in {root}\n\nNext steps:")
    print(f"  cd {root.name}")
    if not args.install:
        print("  python3 -m venv .venv")
        print(f"  {activate}")
        print("  pip install --upgrade pip")
        print("  pip install --prefer-binary -r requirements.txt")
        print("  python seed_demo.py   # optional: sample data to explore")
    else:
        print(f"  {activate}")
    print("  python app.py          # then open http://127.0.0.1:5000 and create your account")


if __name__ == "__main__":
    main()
