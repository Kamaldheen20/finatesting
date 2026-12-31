# ==========================
# IMPORTS
# ==========================
from datetime import datetime
from sqlalchemy.exc import IntegrityError
import re
import os
import secrets
import logging
import json
from dotenv import load_dotenv
import io

from flask import (
    Flask,
    render_template,
    request,
    redirect,
    url_for,
    flash,
    send_file,
    session,
    jsonify
)


from flask_login import (
    LoginManager,
    login_user,
    login_required,
    logout_user,
    current_user
)

from werkzeug.security import (
    generate_password_hash,
    check_password_hash
)

from itsdangerous import URLSafeTimedSerializer

from openpyxl import Workbook
from models import (
    db,
    Admin,
    Customer,
    Payment,
    PendingCustomer
)

# ==========================
# APP CONFIG
# ==========================

import sys

# ---------------------------------------------------------------------
# FIX: locate .env correctly whether running as a normal script or as
# a PyInstaller-built .exe.
#
# - Normal `python app.py`: base dir = folder containing this file.
# - Frozen .exe (PyInstaller): sys.frozen is True and sys.executable
#   points at the .exe itself. We use the folder the .exe lives in
#   (NOT sys._MEIPASS, which is a temp extraction folder that gets
#   deleted after the app closes and isn't where you'd want users
#   editing credentials anyway).
#
# This means: ship a `.env` file in the SAME FOLDER as the built
# .exe (e.g. dist/YourApp/.env), and users can edit DB credentials
# there without rebuilding the exe.
# ---------------------------------------------------------------------
if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ---------------------------------------------------------------------
# CUSTOMER-SPECIFIC DESKTOP BUILD DATABASE
#
# For the public GitHub source, leave this value EMPTY.
# For a customer-specific EXE, make a PRIVATE local copy of this file
# and put that customer's Supabase PostgreSQL URL in EMBEDDED_DATABASE_URL
# before running PyInstaller.
#
# Example (PRIVATE BUILD ONLY):
# EMBEDDED_DATABASE_URL = "postgresql://USER:PASSWORD@HOST:5432/DATABASE"
#
# Never commit a real customer DATABASE_URL to GitHub.
# ---------------------------------------------------------------------
EMBEDDED_DATABASE_URL = ""

# .env is still supported for development/Render. In a customer EXE,
# the embedded URL takes priority, so the customer does not need a .env.
env_path = os.path.join(BASE_DIR, ".env")
load_dotenv(env_path)

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

app = Flask(__name__)

# ---------------------------------------------------------------------
# FIX (Security): the old fallback was a fixed, publicly-known string
# ("change-this-secret-key"). If SECRET_KEY was ever left unset, every
# session cookie in production would be signed with a secret an
# attacker could read straight out of this source file, letting them
# forge login sessions. We now fall back to a random key instead, and
# log a loud warning so the missing .env value gets noticed. Sessions
# just won't survive an app restart until SECRET_KEY is set properly -
# no worse than before, but no longer a static, guessable secret.
# ---------------------------------------------------------------------
_secret_key = os.getenv("SECRET_KEY")
if not _secret_key:
    _secret_key = secrets.token_hex(32)
    logger.warning(
        "SECRET_KEY not set in .env - using a random key for this run. "
        "Sessions will be invalidated on every restart. Set SECRET_KEY in "
        "your .env file for stable, secure sessions."
    )
app.config["SECRET_KEY"] = _secret_key

# Harden session cookies for production (safe no-ops for local/dev use).
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
# NOTE: defaults to False because the PyInstaller desktop build serves
# the UI over plain http://127.0.0.1 (no TLS) - a Secure cookie would
# silently break login there. Set SESSION_COOKIE_SECURE=true in the
# Render .env (HTTPS-only deployment) to enable it there.
app.config["SESSION_COOKIE_SECURE"] = os.getenv("SESSION_COOKIE_SECURE", "false").lower() == "true"
# Cap upload size (restore_database accepts file uploads) to prevent
# large-file / decompression-bomb style denial-of-service uploads.
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25 MB

# Customer EXE builds use the embedded URL.
# Development/Render builds continue to use DATABASE_URL from the environment.
database_url = EMBEDDED_DATABASE_URL.strip() or os.getenv("DATABASE_URL")

if not database_url:
    # Fail loudly with a clear, actionable message instead of letting
    # Flask-SQLAlchemy raise its generic "SQLALCHEMY_DATABASE_URI must
    # be set" RuntimeError with no context about WHY it's missing.
    error_msg = (
        f"DATABASE_URL not configured.\\n\\n"
        f"For development/Render, set DATABASE_URL in .env/environment.\\n"
        f"For a customer EXE, put that customer's database URL in\\n"
        f"EMBEDDED_DATABASE_URL in app.py before building the EXE."
    )
    if getattr(sys, "frozen", False):
        # Show a native Windows message box since there's no console
        # attached to a windowed PyInstaller build to print to.
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, error_msg, "Configuration Error", 0x10)
        sys.exit(1)
    else:
        raise RuntimeError(error_msg)

app.config["SQLALCHEMY_DATABASE_URI"] = database_url

# Recycle stale Supabase/PostgreSQL SSL connections and validate pooled
# connections before reuse. This prevents intermittent "bad record mac"
# errors after Render workers have been idle.
app.config["SQLALCHEMY_ENGINE_OPTIONS"] = {
    "pool_pre_ping": True,
    "pool_recycle": 300,
    "pool_timeout": 30,
    "pool_size": 2,
    "max_overflow": 1,
}

app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db.init_app(app)

login_manager = LoginManager()

login_manager.init_app(app)

login_manager.login_view = "login"


@login_manager.user_loader
def load_user(user_id):
    # FIX: a tampered/stale session cookie could contain a non-numeric
    # user_id. int() on that previously raised an uncaught ValueError,
    # turning EVERY request (any page load) into a 500 error until the
    # cookie was manually cleared. Fail safe -> treat as logged-out.
    try:
        return db.session.get(Admin, int(user_id))
    except (TypeError, ValueError):
        return None

# ==========================
# COMPANY SETTINGS MODEL
# ==========================

class CompanySettings(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, nullable=False)
    company_name = db.Column(db.String(200))
    address = db.Column(db.String(500))
    phone = db.Column(db.String(50))



class MobileCustomerLocation(db.Model):
    """One optional destination per customer; customer ownership is authoritative."""
    __tablename__ = "mobile_customer_locations"
    customer_pk = db.Column(db.Integer, db.ForeignKey("customers.id", ondelete="CASCADE"), primary_key=True)
    latitude = db.Column(db.Float, nullable=False)
    longitude = db.Column(db.Float, nullable=False)
    source = db.Column(db.String(12), nullable=False)
    accuracy_m = db.Column(db.Float)
    updated_at = db.Column(db.DateTime(timezone=True), nullable=False, server_default=db.func.now())
    __table_args__ = (
        db.CheckConstraint("latitude >= -90 AND latitude <= 90", name="ck_mobile_location_latitude"),
        db.CheckConstraint("longitude >= -180 AND longitude <= 180", name="ck_mobile_location_longitude"),
        db.CheckConstraint("source IN ('gps', 'manual')", name="ck_mobile_location_source"),
    )



class MobileCollectionWorker(db.Model):
    __tablename__ = "mobile_collection_workers"
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admins.id", ondelete="CASCADE"), nullable=False, index=True)
    username = db.Column(db.String(40), nullable=False)
    name = db.Column(db.String(100), nullable=False)
    password = db.Column(db.String(255), nullable=False)
    active = db.Column(db.Boolean, nullable=False, default=True)
    token_version = db.Column(db.String(32), nullable=False, default=lambda: secrets.token_hex(16))
    failed_attempts = db.Column(db.Integer, nullable=False, default=0)
    locked_until = db.Column(db.DateTime)
    __table_args__ = (db.UniqueConstraint("user_id", "username", name="uq_worker_company_username"),)


class MobileTrustedRecovery(db.Model):
    __tablename__ = "mobile_trusted_recovery"
    user_id = db.Column(db.Integer, db.ForeignKey("admins.id", ondelete="CASCADE"), primary_key=True)
    digest = db.Column(db.String(64), nullable=False, unique=True)
    password_fingerprint = db.Column(db.String(64), nullable=False)
    expires_at = db.Column(db.DateTime, nullable=False)


class MobileRetiredWorker(db.Model):
    __tablename__ = "mobile_retired_workers"
    worker_id = db.Column(db.Integer, db.ForeignKey("mobile_collection_workers.id", ondelete="CASCADE"), primary_key=True)
    retired_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)


class MobileCollectionRoute(db.Model):
    __tablename__ = "mobile_collection_routes"
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("admins.id", ondelete="CASCADE"), nullable=False, index=True)
    worker_id = db.Column(db.Integer, db.ForeignKey("mobile_collection_workers.id", ondelete="CASCADE"), nullable=False, index=True)
    route_date = db.Column(db.String(10), nullable=False, index=True)
    cancelled = db.Column(db.Boolean, nullable=False, default=False)


class MobileRouteStop(db.Model):
    __tablename__ = "mobile_collection_route_stops"
    id = db.Column(db.Integer, primary_key=True)
    route_id = db.Column(db.Integer, db.ForeignKey("mobile_collection_routes.id", ondelete="CASCADE"), nullable=False, index=True)
    customer_pk = db.Column(db.Integer, db.ForeignKey("customers.id", ondelete="CASCADE"), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey("admins.id", ondelete="CASCADE"), nullable=False)
    route_date = db.Column(db.String(10), nullable=False)
    position = db.Column(db.Integer, nullable=False)
    status = db.Column(db.String(12), nullable=False, default="pending")
    payment_id = db.Column(db.Integer, db.ForeignKey("payments.id", ondelete="SET NULL"))
    __table_args__ = (
        db.UniqueConstraint("user_id", "customer_pk", "route_date", name="uq_assigned_customer_date"),
        db.CheckConstraint("status IN ('pending','skipped','collected')", name="ck_route_stop_status"),
    )


# ==========================
# PDF FONT HELPER
# Supports Tamil AND English (Latin) in the same PDF — including mixed
# names like "குmaரெசன்" (Tamil + Latin letters in one string).
#
# Root cause of the bug:
#   NotoSans-Regular does NOT contain Tamil glyphs (U+0B80–U+0BFF).
#   NotoSansTamil does NOT contain Latin glyphs.
#   Neither font alone can render mixed-script text.
#
# Fix — dual-font split-span approach:
#   1. Register NotoSansTamil  (for Tamil characters)
#   2. Register NotoSans       (for Latin/English characters)
#   3. _pdf_text(s) wraps every character in the correct <font> tag
#      so ReportLab Paragraph can render both scripts in one cell/line.
# ==========================

_FONT_CACHE = {}

def _get_company_settings_for_pdf():
    """Return the logged-in user's company print header settings."""
    try:
        settings = CompanySettings.query.filter_by(user_id=current_user.id).first()
        if not settings:
            return {"company_name": "", "address": "", "phone": ""}
        return {
            "company_name": (settings.company_name or "").strip(),
            "address": (settings.address or "").strip(),
            "phone": (settings.phone or "").strip(),
        }
    except Exception:
        # PDF generation must still work if optional company-header data
        # cannot be read.
        logger.exception("Could not load company settings for PDF header")
        return {"company_name": "", "address": "", "phone": ""}


def _add_company_pdf_header(elements, normal_style, title, company=None):
    """Add company details above the report title on every generated PDF."""
    # ParagraphStyle is imported inside this helper because each PDF route
    # historically imported ReportLab styling classes locally.
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Spacer, Table, TableStyle
    from reportlab.lib import colors

    company = company or _get_company_settings_for_pdf()

    if company["company_name"]:
        company_style = ParagraphStyle(
            "PdfCompanyName",
            parent=normal_style,
            fontSize=16,
            leading=19,
            alignment=1,
            spaceAfter=3,
        )
        elements.append(Paragraph(_pdf_text(company["company_name"]), company_style))

    contact_parts = [p for p in (company["address"], company["phone"]) if p]
    if contact_parts:
        contact_style = ParagraphStyle(
            "PdfCompanyContact",
            parent=normal_style,
            fontSize=9,
            leading=12,
            alignment=1,
            spaceAfter=6,
        )
        elements.append(Paragraph(_pdf_text(" | ".join(contact_parts)), contact_style))

    title_style = ParagraphStyle(
        "PdfReportTitle",
        parent=normal_style,
        fontName=_FONT_CACHE.get("result", (None, "Helvetica", "Helvetica-Bold", False))[2],
        fontSize=14,
        leading=17,
        alignment=1,
        textColor=colors.black,
        spaceAfter=0,
    )
    # Print-friendly title: white background with black text. This avoids
    # the dark navy header consuming ink and makes the title clearly visible
    # on normal office printers.
    title_box = Table(
        [[Paragraph(_pdf_text(title), title_style)]],
        colWidths=[None],
        hAlign="CENTER",
    )
    title_box.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.white),
        ("BOX", (0, 0), (-1, -1), 0.8, colors.HexColor("#6b7280")),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elements.append(title_box)
    elements.append(Spacer(1, 8))





def _find_font_file(candidates):
    for path in candidates:
        if path and os.path.exists(path):
            return path
    return None


def _download_font(url, save_path):
    import urllib.request
    try:
        os.makedirs(os.path.dirname(save_path), exist_ok=True)
        print(f"[PDF font] Downloading {os.path.basename(save_path)} …")
        urllib.request.urlretrieve(url, save_path)
        print(f"[PDF font] Saved to {save_path}")
        return True
    except Exception as e:
        print(f"[PDF font] Download failed: {e}")
        return False


def _ensure_font(fname, github_subpath):
    """Locate font on disk across common paths, or auto-download it."""
    app_fonts = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")
    windir = os.environ.get("WINDIR", "C:\\Windows")

    candidates = [
        os.path.join(app_fonts, fname),
        os.path.join("C:\\FinanceManager", "fonts", fname),
        os.path.join(windir, "Fonts", fname),
        f"/usr/share/fonts/truetype/noto/{fname}",
        f"/usr/share/fonts/opentype/noto/{fname}",
        f"/Library/Fonts/{fname}",
        f"/System/Library/Fonts/{fname}",
    ]
    path = _find_font_file(candidates)
    if path:
        return path

    save_path = os.path.join(app_fonts, fname)
    url = (
        "https://github.com/googlefonts/noto-fonts/raw/main/"
        f"hinted/ttf/{github_subpath}"
    )
    return save_path if _download_font(url, save_path) else None


def _try_register(reg_name, path):
    """Register a TTFont. Returns True if already registered or success."""
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    try:
        pdfmetrics.getFont(reg_name)
        return True
    except KeyError:
        pass
    if path and os.path.exists(path):
        try:
            pdfmetrics.registerFont(TTFont(reg_name, path))
            return True
        except Exception as e:
            print(f"[PDF font] Cannot register {reg_name}: {e}")
    return False


def _register_pdf_fonts():
    """
    Register both NotoSansTamil and NotoSans with ReportLab.
    Returns (tamil_font, latin_font, bold_font, has_tamil).
    Always call this before building any PDF.
    """
    if "result" in _FONT_CACHE:
        return _FONT_CACHE["result"]

    # ── Tamil font (NotoSansTamil covers U+0B80–U+0BFF) ────────────────────
    tamil_path = _ensure_font(
        "NotoSansTamil-Regular.ttf",
        "NotoSansTamil/NotoSansTamil-Regular.ttf"
    )
    tamil_ok = _try_register("NotoSansTamil", tamil_path)
    if tamil_ok:
        _try_register("NotoSansTamil-Bold", tamil_path)  # reuse same file

    # ── Latin font (NotoSans covers A–Z, a–z, digits, punctuation) ─────────
    latin_path = _ensure_font(
        "NotoSans-Regular.ttf",
        "NotoSans/NotoSans-Regular.ttf"
    )
    latin_bold_path = _ensure_font(
        "NotoSans-Bold.ttf",
        "NotoSans/NotoSans-Bold.ttf"
    )
    latin_ok = _try_register("NotoSans", latin_path)
    if latin_ok:
        if not _try_register("NotoSans-Bold", latin_bold_path or latin_path):
            pass  # bold falls back to regular below

    if tamil_ok and latin_ok:
        print("[PDF font] Dual-font mode: NotoSansTamil + NotoSans (Tamil + Latin)")
        result = ("NotoSansTamil", "NotoSans", "NotoSans-Bold", True)
    elif tamil_ok:
        print("[PDF font] Tamil-only mode: NotoSansTamil (Latin may look basic)")
        result = ("NotoSansTamil", "NotoSansTamil", "NotoSansTamil-Bold", True)
    elif latin_ok:
        print("[PDF font] Latin-only mode: NotoSans (Tamil will not render)")
        result = ("NotoSans", "NotoSans", "NotoSans-Bold", False)
    else:
        print("[PDF font] WARNING: No Unicode fonts found. Using Helvetica.")
        result = ("Helvetica", "Helvetica", "Helvetica-Bold", False)

    _FONT_CACHE["result"] = result
    return result


def _pdf_text(text):
    """
    Wrap each character in the correct <font> tag so ReportLab Paragraph
    renders both Tamil and Latin characters correctly in the same string.

    Tamil Unicode block: U+0B80 – U+0BFF
    Everything else (Latin, digits, spaces, punctuation) uses the Latin font.
    """
    cached = _FONT_CACHE.get("result")
    if cached is None:
        _register_pdf_fonts()
        cached = _FONT_CACHE["result"]

    tamil_font = cached[0]
    latin_font = cached[1]

    # If no dual-font support, just return plain text
    if tamil_font == latin_font:
        return text

    result = []
    current_font = None
    for ch in str(text):
        cp = ord(ch)
        font = tamil_font if 0x0B80 <= cp <= 0x0BFF else latin_font
        if font != current_font:
            if current_font is not None:
                result.append("</font>")
            result.append(f'<font name="{font}">')
            current_font = font
        # Escape XML special characters
        if ch == "&":
            result.append("&amp;")
        elif ch == "<":
            result.append("&lt;")
        elif ch == ">":
            result.append("&gt;")
        else:
            result.append(ch)
    if current_font:
        result.append("</font>")
    return "".join(result)


# Backward-compat alias used throughout the rest of the file
def _register_tamil_font():
    tamil_font, latin_font, bold_font, has_tamil = _register_pdf_fonts()
    # Return (normal_font, bold_font, has_tamil) as before — callers use
    # the normal_font for body text; _pdf_text() handles per-char switching.
    return tamil_font, bold_font, has_tamil


# Pre-register at startup so the first PDF is fast
try:
    _register_pdf_fonts()
except Exception:
    pass


# ==========================
# CUSTOMER SORT HELPER
# Sorts customers by customer_id numerically (1, 2, 8, 22, 88, 888, 11112)
# instead of alphabetically (1, 11112, 2, 22, 8, 88, 888), since
# customer_id is stored as a string in the database.
# ==========================

def _sort_customers(customers):
    def _id_sort_key(c):
        try:
            return (0, int(c.customer_id))
        except (ValueError, TypeError):
            return (1, c.customer_id)
    return sorted(customers, key=_id_sort_key)


# ==========================
# CUSTOMER ALERT HELPER
# Used by the Customer Ledger page. Computes a finer-grained status than
# the plain Active/Closed `status` field:
#   - "Settled"             -> status is already Closed (fully paid off)
#   - "Collection Required" -> loan term (end_date) has passed but a
#                               balance is still owed
#   - "Active"               -> everything else (within term, still owing)
# NOTE: this is display-only. It's set as a plain Python attribute on
# each Customer object for template rendering and is never committed to
# the database.
# ==========================

def _compute_alert(customer):
    if customer.status == "Closed":
        return "Settled"

    try:
        if customer.end_date:
            end_dt = datetime.strptime(str(customer.end_date), "%Y-%m-%d")
            today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
            if today > end_dt and (customer.remaining_balance or 0) > 0:
                return "Collection Required"
    except (ValueError, TypeError):
        pass  # malformed/missing end_date -> fall through to "Active"

    return "Active"


# ==========================
# HOME / REDIRECT
# ==========================

@app.route("/")
def home():
    return redirect(url_for("login"))


# ==========================
# LOGIN
# ==========================

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form["username"]
        password = request.form["password"]

        admin = Admin.query.filter_by(username=username).first()

        if admin and check_password_hash(admin.password, password):
            login_user(admin)
            return redirect(url_for("dashboard"))

        flash("Invalid Username or Password")

    return render_template("login.html")


# ==========================
# REGISTER
# ==========================

@app.route("/register", methods=["GET", "POST"])
def register():
    

    if request.method == "POST":

        username = request.form["username"].strip()
        mobile = request.form["mobile"].strip()
        password = request.form["password"]

        # Check username
        if Admin.query.filter_by(username=username).first():
            flash("Username already exists", "danger")
            return redirect(url_for("register"))

        # Check mobile
        if Admin.query.filter_by(mobile=mobile).first():
            flash("Mobile number already registered", "danger")
            return redirect(url_for("register"))

        admin = Admin(
            username=username,
            mobile=mobile,
            password=generate_password_hash(password)
        )

        db.session.add(admin)
        db.session.commit()

        flash("Account Created Successfully", "success")
        return redirect(url_for("login"))
    return render_template("register.html")
#forget pass
@app.route("/forgot_password", methods=["GET", "POST"])
def forgot_password():
    flash("For account recovery, contact your administrator for a one-time recovery code and use the KARA Finance mobile app.", "info")
    return redirect(url_for("login"))

# ==========================
# DASHBOARD
# ==========================

@app.route("/dashboard")
@login_required
def dashboard():
    customers = Customer.query.filter_by(user_id=current_user.id).all()
    customers = _sort_customers(customers)

    total_customers = len(customers)
    active_customers = len([c for c in customers if c.status == "Active"])
    closed_customers = len([c for c in customers if c.status == "Closed"])

    total_loan = sum(c.loan_amount for c in customers)
    total_paid = sum(c.total_paid for c in customers)
    total_balance = sum(c.remaining_balance for c in customers)

    today = datetime.now().strftime("%Y-%m-%d")
    current_month = datetime.now().strftime("%Y-%m")

    # FIX (Performance): the old code loaded EVERY payment row for the
    # user into Python just to sum two numbers. At ~1,000 customers with
    # years of daily payment history that's an ever-growing, unbounded
    # query on every single dashboard load. Let Postgres do the sum.
    from sqlalchemy import func

    today_collection = db.session.query(
        func.coalesce(func.sum(Payment.amount), 0)
    ).filter(
        Payment.user_id == current_user.id,
        Payment.payment_date == today
    ).scalar()

    month_collection = db.session.query(
        func.coalesce(func.sum(Payment.amount), 0)
    ).filter(
        Payment.user_id == current_user.id,
        Payment.payment_date.like(f"{current_month}%")
    ).scalar()

    return render_template(
        "dashboard.html",
        customers=customers,
        total_customers=total_customers,
        active_customers=active_customers,
        closed_customers=closed_customers,
        total_loan=total_loan,
        total_paid=total_paid,
        total_balance=total_balance,
        today_collection=today_collection,
        month_collection=month_collection
    )


# ==========================
# ADD CUSTOMER
# ==========================
@app.route("/add_customer", methods=["POST"])
@login_required
def add_customer():

    customer_id = request.form["customer_id"].strip()

    existing = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first()

    if existing:
        flash(f"Customer ID '{customer_id}' already exists.", "danger")
        return redirect(url_for("dashboard"))

    # FIX: float() on bad/missing input used to raise an uncaught
    # ValueError -> 500 error page instead of a friendly flash message.
    try:
        loan_amount = float(request.form["loan_amount"])
        daily_due = float(request.form["daily_due"])
    except (ValueError, TypeError):
        flash("Loan Amount and Daily Due must be valid numbers.", "danger")
        return redirect(url_for("dashboard"))

    if loan_amount < 0 or daily_due < 0:
        flash("Loan Amount and Daily Due cannot be negative.", "danger")
        return redirect(url_for("dashboard"))

    start_date = request.form.get("start_date", "")
    end_date = request.form.get("end_date", "")
    address = request.form.get("address", "").strip()

    if not end_date and start_date:
        try:
            start_dt = datetime.strptime(start_date, "%Y-%m-%d")
            # Fixed 3-month loan term, regardless of loan amount / daily due
            month = start_dt.month - 1 + 3
            year = start_dt.year + month // 12
            month = month % 12 + 1
            day = min(start_dt.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                                      31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
            end_dt = start_dt.replace(year=year, month=month, day=day)
            end_date = end_dt.strftime("%Y-%m-%d")
        except ValueError:
            end_date = ""

    customer = Customer(
        customer_id=customer_id,
        name=request.form["name"],
        mobile=request.form["mobile"],
        address=address,
        loan_amount=loan_amount,
        daily_due=daily_due,
        total_paid=0,
        remaining_balance=loan_amount,
        status="Active",
        start_date=start_date,
        end_date=end_date,
        user_id=current_user.id
    )

    try:
        db.session.add(customer)
        db.session.commit()
        flash("Customer Added Successfully", "success")

    except IntegrityError:
        db.session.rollback()
        flash(f"Customer ID '{customer_id}' already exists.", "danger")

    except Exception as e:
        db.session.rollback()
        flash(f"Error: {str(e)}", "danger")

    return redirect(url_for("dashboard"))
# ==========================
# ADD PAYMENT
# ==========================

@app.route("/add_payment", methods=["POST"])
@login_required
def add_payment():
    # FIX: float() on bad/missing input used to raise an uncaught
    # ValueError -> 500 error page instead of a friendly flash message.
    try:
        amount = float(request.form["amount"])
    except (ValueError, TypeError):
        flash("Payment amount must be a valid number.", "danger")
        return redirect(url_for("dashboard"))

    if amount < 0:
        flash("Payment amount cannot be negative.", "danger")
        return redirect(url_for("dashboard"))

    # FIX: the dashboard's Daily Due Collection now uses a searchable
    # "Reg. No. - Name" field (datalist) instead of a <select>, backed by
    # a hidden #customer_id_hidden input that only gets filled in when the
    # typed text exactly matches a real customer. If nothing was matched
    # (blank search, JS didn't run, stale page, etc.) that hidden field
    # posts as "" - previously that empty string was accepted here, a
    # Payment row got created with customer_id="", and it silently never
    # showed up in the Collection Sheet / Daily Report / Customer Ledger
    # because nothing joins to an empty customer_id. Reject it up front
    # instead of saving an orphaned payment.
    customer_id = request.form.get("customer_id", "").strip()

    if not customer_id:
        flash("Please pick a customer from the search box before saving the payment.", "danger")
        return redirect(url_for("dashboard"))

    payment_date = request.form["payment_date"]

    # FIX (Transaction safety): lock the customer row for the duration of
    # this transaction with SELECT ... FOR UPDATE. Without this, two
    # payments submitted for the same customer at nearly the same time
    # could both read the same starting total_paid, and the second
    # commit would silently overwrite (lose) the first payment's balance
    # update - a real risk for a finance app where staff may double-tap
    # "Save" or two collectors record the same customer concurrently.
    # This is a no-op on SQLite but takes effect on PostgreSQL/Supabase.
    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).with_for_update().first()

    # FIX: if the id made it through non-empty but still doesn't match any
    # customer of this user (typo, stale/duplicate id, wrong account),
    # the old code carried on anyway - inserting a Payment row that has
    # no matching Customer and, again, never appears in any report.
    if not customer:
        flash(f"No customer found with ID '{customer_id}'. Payment was not saved.", "danger")
        return redirect(url_for("dashboard"))

    # Check if a payment already exists for this customer on this date.
    # If it does, update it instead of inserting a duplicate row -
    # this prevents the amount from being double-counted when the
    # same id/date is submitted again (accidentally or otherwise).
    existing_payment = Payment.query.filter_by(
        customer_id=customer_id,
        payment_date=payment_date,
        user_id=current_user.id
    ).first()

    if existing_payment:
        old_amount = existing_payment.amount
        existing_payment.amount = amount
        amount_diff = amount - old_amount

        if customer:
            customer.total_paid += amount_diff

        flash("Existing payment for this date was updated (no duplicate created)")
    else:
        payment = Payment(
            customer_id=customer_id,
            payment_date=payment_date,
            amount=amount,
            user_id=current_user.id
        )
        db.session.add(payment)

        if customer:
            customer.total_paid += amount

        flash("Payment Added Successfully")

    if customer:
        customer.remaining_balance = customer.loan_amount - customer.total_paid

        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

    db.session.commit()

    return redirect(url_for("dashboard"))


# ==========================
# CUSTOMER AMOUNT UPDATE
# Fast, dedicated collection-entry page (replaces the old Daily Due
# Collection form that used to live on the dashboard). Reuses the same
# Customer/Payment models and financial logic as /add_payment, but:
#   - Talks JSON over fetch() instead of doing full-page form posts.
#   - Blocks duplicate collections for the same customer/date outright,
#     rather than silently upserting like the legacy dashboard form did
#     (see requirement: prevent accidental double-entry during fast,
#     continuous reg-no scanning).
#   - Never trusts customer_id / amount / date sent by JS; everything is
#     re-validated server-side exactly like the legacy route.
# The Working Date itself is still a client-only (localStorage) concept,
# same as before - it's passed in on every request rather than stored
# server-side, so this page automatically follows whatever Working Date
# is set elsewhere in the app.
# ==========================

@app.route("/customer-amount-update")
@login_required
def customer_amount_update():
    return render_template("customer_amount_update.html")


@app.route("/api/customer-amount-update/lookup", methods=["POST"])
@login_required
def api_customer_amount_update_lookup():
    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    working_date = str(data.get("working_date", "")).strip()

    if not customer_id:
        return jsonify({"error": "Please enter a registration number."}), 400

    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first()

    if not customer:
        return jsonify({
            "error": "Customer not found. Please check the registration number."
        }), 404

    already_collected = False
    if working_date:
        already_collected = Payment.query.filter_by(
            customer_id=customer.customer_id,
            payment_date=working_date,
            user_id=current_user.id
        ).first() is not None

    # ---- Overdue days (O.D column) ----
    # expected_paid = how much should have been collected by "today" if
    # every due day was paid, based on daily_due * days elapsed since
    # start_date (inclusive, same convention as customer_details()).
    # overdue_days = how many full daily_due installments behind the
    # customer currently is, based on what's actually been paid.
    overdue_days = 0
    try:
        daily_due = customer.daily_due or 0
        if customer.start_date and daily_due > 0:
            fmt = "%Y-%m-%d"
            start = datetime.strptime(str(customer.start_date), fmt)
            today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

            if today < start:
                days_passed = 0
            else:
                # Total days passed since start_date, uncapped by end_date,
                # so OD reflects the real number of days overdue (e.g. 365+),
                # not just up to the 3-month loan tenure.
                days_passed = (today - start).days + 1

            expected_paid = daily_due * days_passed
            overdue_amount = expected_paid - (customer.total_paid or 0)

            if overdue_amount > 0:
                overdue_days = int(overdue_amount // daily_due)
    except (ValueError, TypeError):
        overdue_days = 0

    return jsonify({
        "customer_id": customer.customer_id,
        "name": customer.name,
        "daily_due": customer.daily_due or 0,
        "remaining_balance": customer.remaining_balance or 0,
        "status": customer.status,
        "already_collected": already_collected,
        "overdue_days": overdue_days
    })


@app.route("/api/customer-amount-update/upload", methods=["POST"])
@login_required
def api_customer_amount_update_upload():
    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    payment_date = str(data.get("payment_date", "")).strip()
    raw_amount = data.get("amount", "")

    if not customer_id:
        return jsonify({"error": "Customer registration number is required."}), 400

    if not payment_date:
        return jsonify({"error": "Working Date is missing. Please reload the page."}), 400

    try:
        datetime.strptime(payment_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({"error": "Invalid Working Date."}), 400

    # FIX: reject non-numeric / missing amounts before touching the DB,
    # same reasoning as /add_payment.
    try:
        amount = float(raw_amount)
    except (ValueError, TypeError):
        return jsonify({"error": "Please enter a valid amount."}), 400

    if amount <= 0:
        return jsonify({"error": "Amount must be greater than zero."}), 400

    try:
        # Lock the customer row for the duration of this transaction -
        # same reasoning as /add_payment: prevents two near-simultaneous
        # collections for the same customer from losing an update.
        customer = Customer.query.filter_by(
            customer_id=customer_id,
            user_id=current_user.id
        ).with_for_update().first()

        if not customer:
            db.session.rollback()
            return jsonify({
                "error": "Customer not found. Please check the registration number."
            }), 404

        # Duplicate protection: unlike the legacy /add_payment route
        # (which updates an existing same-day payment instead of
        # rejecting it), this quick-entry flow must not silently
        # overwrite a prior collection - block it outright per spec.
        existing_payment = Payment.query.filter_by(
            customer_id=customer.customer_id,
            payment_date=payment_date,
            user_id=current_user.id
        ).with_for_update().first()

        if existing_payment:
            db.session.rollback()
            return jsonify({
                "error": f"{customer.customer_id} has already been collected for this date."
            }), 409

        payment = Payment(
            customer_id=customer.customer_id,
            payment_date=payment_date,
            amount=amount,
            user_id=current_user.id
        )
        db.session.add(payment)

        customer.total_paid = (customer.total_paid or 0) + amount
        customer.remaining_balance = customer.loan_amount - customer.total_paid

        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

        db.session.commit()

    except Exception:
        db.session.rollback()
        logging.exception("Error saving collection via Customer Amount Update")
        return jsonify({
            "error": "Something went wrong while saving. Please try again."
        }), 500

    return jsonify({
        "success": True,
        "customer_id": customer.customer_id,
        "name": customer.name,
        "amount": amount,
        "total_paid": customer.total_paid,
        "remaining_balance": customer.remaining_balance,
        "status": customer.status,
        "message": f"₹{amount:,.0f} successfully added for {customer.customer_id}."
    })


def _normalize_amount(raw):
    """Best-effort clean-up of a CSV amount cell before float().

    Accepts values like "1,000", "Rs. 500", "₹1000", " 250.50 ", or
    "(200)" for a negative amount. Kept in sync with the client-side
    normalizeAmountCell() in customer_amount_update.html so validation
    and the actual save agree on what's a valid number, even if a row
    reaches this endpoint without going through the browser's CSV parser.
    """
    s = str(raw if raw is not None else "").strip()
    if not s:
        return s
    negative = s.startswith("(") and s.endswith(")")
    s = re.sub(r"[^0-9.\-]", "", s)
    if negative and not s.startswith("-"):
        s = "-" + s
    return s


@app.route("/api/customer-amount-update/add-customer", methods=["POST"])
@login_required
def api_customer_amount_update_add_customer():
    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    name = str(data.get("name", "")).strip()
    mobile = str(data.get("mobile", "")).strip()
    address = str(data.get("address", "")).strip()
    start_date = str(data.get("start_date", "")).strip()
    end_date = str(data.get("end_date", "")).strip()

    if not customer_id:
        return jsonify({"error": "Registration number is required."}), 400
    if not name:
        return jsonify({"error": "Customer name is required."}), 400

    try:
        loan_amount = float(data.get("loan_amount", 0))
        daily_due = float(data.get("daily_due", 0))
    except (ValueError, TypeError):
        return jsonify({"error": "Loan Amount and Daily Due must be valid numbers."}), 400

    if loan_amount < 0 or daily_due < 0:
        return jsonify({"error": "Loan Amount and Daily Due cannot be negative."}), 400

    existing = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first()
    if existing:
        return jsonify({"error": f"Customer ID '{customer_id}' already exists."}), 409

    if not end_date and start_date:
        try:
            start_dt = datetime.strptime(start_date, "%Y-%m-%d")
            month = start_dt.month - 1 + 3
            year = start_dt.year + month // 12
            month = month % 12 + 1
            day = min(start_dt.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                                      31, 30, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
            end_dt = start_dt.replace(year=year, month=month, day=day)
            end_date = end_dt.strftime("%Y-%m-%d")
        except ValueError:
            end_date = ""

    customer = Customer(
        customer_id=customer_id,
        name=name,
        mobile=mobile,
        address=address,
        loan_amount=loan_amount,
        daily_due=daily_due,
        total_paid=0,
        remaining_balance=loan_amount,
        status="Active",
        start_date=start_date,
        end_date=end_date,
        user_id=current_user.id
    )

    try:
        db.session.add(customer)
        db.session.commit()
    except IntegrityError:
        db.session.rollback()
        return jsonify({"error": f"Customer ID '{customer_id}' already exists."}), 409
    except Exception:
        db.session.rollback()
        logger.exception("Error adding customer from bulk CSV validation")
        return jsonify({"error": "Could not add the customer. Please try again."}), 500

    return jsonify({
        "success": True,
        "customer": {
            "customer_id": customer.customer_id,
            "name": customer.name,
            "mobile": customer.mobile,
            "address": customer.address or "",
            "loan_amount": customer.loan_amount,
            "daily_due": customer.daily_due,
            "remaining_balance": customer.remaining_balance,
            "status": customer.status,
            "start_date": customer.start_date or "",
            "end_date": customer.end_date or ""
        },
        "message": f"Customer {customer.customer_id} added successfully."
    })


def _upsert_pending_customer(customer_id, amount, payment_date, reason="Customer not found"):
    pending = PendingCustomer.query.filter_by(
        customer_id=customer_id, payment_date=payment_date, user_id=current_user.id
    ).first()
    if pending:
        pending.amount = amount
        pending.reason = reason
        pending.updated_at = datetime.utcnow()
        return pending
    pending = PendingCustomer(
        customer_id=customer_id, amount=amount, payment_date=payment_date,
        reason=reason, user_id=current_user.id
    )
    db.session.add(pending)
    return pending


@app.route("/api/customer-amount-update/bulk-validate", methods=["POST"])
@login_required
def api_customer_amount_update_bulk_validate():
    """Validate a CSV-shaped list of collection rows without writing data."""
    data = request.get_json(silent=True) or {}
    working_date = str(data.get("working_date", "")).strip()
    rows = data.get("rows")

    if not working_date:
        return jsonify({"error": "Working Date is missing."}), 400
    try:
        datetime.strptime(working_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({"error": "Invalid Working Date."}), 400
    if not isinstance(rows, list) or not rows:
        return jsonify({"error": "No CSV rows were supplied."}), 400
    if len(rows) > 10000:
        return jsonify({"error": "Maximum 10,000 CSV rows can be imported at once."}), 400

    seen = set()
    results = []
    valid_count = 0
    pending_count = 0
    pending_to_save = []

    for index, item in enumerate(rows, start=1):
        customer_id = str((item or {}).get("customer_id", "")).strip()
        raw_amount = (item or {}).get("amount", "")
        message = ""
        valid = True
        name = ""

        if not customer_id:
            valid, message = False, "Registration number is missing."
        elif customer_id in seen:
            valid, message = False, "Duplicate registration number in CSV."
        else:
            seen.add(customer_id)

        amount = None
        if valid:
            try:
                amount = float(_normalize_amount(raw_amount))
            except (ValueError, TypeError):
                valid, message = False, "Amount is not a valid number."
            if valid and amount <= 0:
                valid, message = False, "Amount must be greater than zero."

        customer = None
        if valid:
            customer = Customer.query.filter_by(
                customer_id=customer_id, user_id=current_user.id
            ).first()
            if not customer:
                valid, message = False, "Customer not found."
                if amount is not None and amount > 0:
                    # Queue missing customers during validation itself.
                    # Keep the original working date and amount so the
                    # record is available even if the user never clicks
                    # "Upload Valid Customers".
                    pending_to_save.append(
                        (customer_id, amount, working_date, message)
                    )
                    pending_count += 1
            else:
                name = customer.name or ""
                existing = Payment.query.filter_by(
                    customer_id=customer_id,
                    payment_date=working_date,
                    user_id=current_user.id
                ).first()
                if existing:
                    valid, message = False, "Already collected for this date."

        if valid:
            valid_count += 1

        results.append({
            "row": int((item or {}).get("csv_row", index)),
            "customer_id": customer_id,
            "name": name,
            "valid": valid,
            "message": message
        })

    # Persist the complete pending queue in one transaction after all
    # rows have been validated. This is safer than committing once per row
    # and guarantees the pending records exist before the 200 response is
    # returned to the browser.
    try:
        for customer_id, amount, payment_date, reason in pending_to_save:
            _upsert_pending_customer(customer_id, amount, payment_date, reason)
        if pending_to_save:
            db.session.commit()
    except Exception:
        db.session.rollback()
        logger.exception(
            "Could not persist %s pending customer row(s) during CSV validation",
            len(pending_to_save)
        )
        return jsonify({
            "error": "CSV validation completed, but the pending customer records could not be saved."
        }), 500

    return jsonify({
        "valid_count": valid_count,
        "invalid_count": len(results) - valid_count,
        "pending_count": pending_count,
        "rows": results
    })


@app.route("/api/customer-amount-update/bulk-upload", methods=["POST"])
@login_required
def api_customer_amount_update_bulk_upload():
    """Atomically save a validated collection batch."""
    data = request.get_json(silent=True) or {}
    working_date = str(data.get("working_date", "")).strip()
    rows = data.get("rows")

    try:
        datetime.strptime(working_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({"error": "Invalid Working Date."}), 400
    if not isinstance(rows, list) or not rows:
        return jsonify({"error": "No CSV rows were supplied."}), 400
    if len(rows) > 10000:
        return jsonify({"error": "Maximum 10,000 CSV rows can be imported at once."}), 400

    # Validate everything again immediately before writing. The preview is
    # never treated as authorization for a financial write.
    seen = set()
    prepared = []
    try:
        for item in rows:
            customer_id = str((item or {}).get("customer_id", "")).strip()
            if not customer_id or customer_id in seen:
                raise ValueError("CSV contains a missing or duplicate registration number.")
            seen.add(customer_id)

            try:
                amount = float(_normalize_amount((item or {}).get("amount", "")))
            except (ValueError, TypeError):
                raise ValueError(f"Invalid amount for {customer_id}.")
            if amount <= 0:
                raise ValueError(f"Amount must be greater than zero for {customer_id}.")

            customer = Customer.query.filter_by(
                customer_id=customer_id, user_id=current_user.id
            ).with_for_update().first()
            if not customer:
                raise ValueError(f"Customer {customer_id} was not found.")

            existing = Payment.query.filter_by(
                customer_id=customer_id,
                payment_date=working_date,
                user_id=current_user.id
            ).with_for_update().first()
            if existing:
                raise ValueError(f"{customer_id} has already been collected for this date.")

            prepared.append((customer, amount))

        result_rows = []
        total_amount = 0
        for customer, amount in prepared:
            payment = Payment(
                customer_id=customer.customer_id,
                payment_date=working_date,
                amount=amount,
                user_id=current_user.id
            )
            db.session.add(payment)
            customer.total_paid = (customer.total_paid or 0) + amount
            customer.remaining_balance = customer.loan_amount - customer.total_paid
            if customer.remaining_balance <= 0:
                customer.remaining_balance = 0
                customer.status = "Closed"
            else:
                customer.status = "Active"

            total_amount += amount
            result_rows.append({
                "customer_id": customer.customer_id,
                "name": customer.name,
                "amount": amount,
                "remaining_balance": customer.remaining_balance,
                "status": customer.status
            })

        db.session.commit()
        return jsonify({
            "success": True,
            "count": len(result_rows),
            "total_amount": total_amount,
            "rows": result_rows,
            "message": f"{len(result_rows)} payment(s) uploaded successfully"
        })

    except ValueError as exc:
        db.session.rollback()
        return jsonify({"error": str(exc)}), 400
    except Exception:
        db.session.rollback()
        logger.exception("Bulk CSV collection upload failed")
        return jsonify({"error": "Bulk upload failed. No entries were saved."}), 500


@app.route("/pending-customers")
@login_required
def pending_customers():
    pending = PendingCustomer.query.filter_by(user_id=current_user.id).order_by(
        PendingCustomer.payment_date.desc(), PendingCustomer.customer_id.asc()
    ).all()
    return render_template("pending_customers.html", pending=pending)


@app.route("/api/customer-amount-update/pending/<int:pending_id>", methods=["GET"])
@login_required
def api_pending_customer_get(pending_id):
    p = PendingCustomer.query.filter_by(id=pending_id, user_id=current_user.id).first_or_404()
    return jsonify({
        "id": p.id, "customer_id": p.customer_id, "amount": p.amount,
        "payment_date": p.payment_date, "reason": p.reason, "name": p.name or "",
        "mobile": p.mobile or "", "address": p.address or "",
        "loan_amount": p.loan_amount or 0, "daily_due": p.daily_due or 0,
        "start_date": p.start_date or "", "end_date": p.end_date or ""
    })


@app.route("/api/customer-amount-update/pending/<int:pending_id>/save", methods=["POST"])
@login_required
def api_pending_customer_save(pending_id):
    data = request.get_json(silent=True) or {}
    p = PendingCustomer.query.filter_by(id=pending_id, user_id=current_user.id).first_or_404()
    customer_id = str(data.get("customer_id", p.customer_id)).strip()
    name = str(data.get("name", "")).strip()
    mobile = str(data.get("mobile", "")).strip()
    address = str(data.get("address", "")).strip()
    start_date = str(data.get("start_date", "")).strip()
    end_date = str(data.get("end_date", "")).strip()

    if not customer_id or not name:
        return jsonify({"error": "Registration number and customer name are required."}), 400
    try:
        loan_amount = float(data.get("loan_amount", 0))
        daily_due = float(data.get("daily_due", 0))
        amount = float(p.amount)
    except (ValueError, TypeError):
        return jsonify({"error": "Loan Amount, Daily Due and collection amount must be valid numbers."}), 400
    if loan_amount < 0 or daily_due < 0 or amount <= 0:
        return jsonify({"error": "Enter valid Loan Amount, Daily Due and collection amount."}), 400

    existing = Customer.query.filter_by(customer_id=customer_id, user_id=current_user.id).with_for_update().first()
    existing_payment = Payment.query.filter_by(
        customer_id=customer_id, payment_date=p.payment_date, user_id=current_user.id
    ).first()
    if existing_payment:
        return jsonify({"error": "A collection already exists for this customer and date."}), 409

    # If this customer was created from an earlier pending date, keep the
    # later pending rows as a persistent queue and apply this row directly
    # to the existing customer instead of asking the user to create the
    # customer again.
    if existing:
        try:
            existing.total_paid = (existing.total_paid or 0) + amount
            existing.remaining_balance = (existing.loan_amount or 0) - existing.total_paid
            if existing.remaining_balance <= 0:
                existing.remaining_balance = 0
                existing.status = "Closed"
            else:
                existing.status = "Active"
            db.session.add(Payment(
                customer_id=existing.customer_id,
                payment_date=p.payment_date,
                amount=amount,
                user_id=current_user.id
            ))
            db.session.delete(p)
            db.session.commit()
        except Exception:
            db.session.rollback()
            logger.exception("Could not apply pending collection %s to existing customer", pending_id)
            return jsonify({"error": "Could not apply the pending collection. Nothing was changed."}), 500
        return jsonify({
            "success": True,
            "message": f"Collection ₹{amount:,.2f} applied to existing customer {existing.customer_id} for {p.payment_date}."
        })

    if not end_date and start_date:
        try:
            start_dt = datetime.strptime(start_date, "%Y-%m-%d")
            month = start_dt.month - 1 + 3
            year = start_dt.year + month // 12
            month = month % 12 + 1
            day = min(start_dt.day, [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                                      31, 30, 31, 31, 30, 31, 31, 30, 31, 30, 31][month - 1])
            end_date = start_dt.replace(year=year, month=month, day=day).strftime("%Y-%m-%d")
        except ValueError:
            end_date = ""

    customer = Customer(
        customer_id=customer_id, name=name, mobile=mobile, address=address,
        loan_amount=loan_amount, daily_due=daily_due, total_paid=amount,
        remaining_balance=max(0, loan_amount - amount),
        status="Closed" if loan_amount - amount <= 0 else "Active",
        start_date=start_date, end_date=end_date, user_id=current_user.id
    )
    payment = Payment(customer_id=customer_id, payment_date=p.payment_date, amount=amount, user_id=current_user.id)
    try:
        db.session.add(customer)
        db.session.add(payment)
        db.session.delete(p)
        db.session.commit()
    except IntegrityError:
        db.session.rollback()
        return jsonify({"error": f"Customer ID '{customer_id}' already exists."}), 409
    except Exception:
        db.session.rollback()
        logger.exception("Could not create customer from pending row %s", pending_id)
        return jsonify({"error": "Could not save customer and collection. Nothing was changed."}), 500
    return jsonify({"success": True, "message": f"Customer {customer_id} added and {amount:,.2f} collected for {p.payment_date}."})


@app.route("/api/pending-customers/clear-all", methods=["POST"])
@login_required
def api_pending_customer_clear_all():
    try:
        deleted = PendingCustomer.query.filter_by(user_id=current_user.id).delete(
            synchronize_session=False
        )
        db.session.commit()
        return jsonify({
            "success": True,
            "deleted_count": deleted,
            "message": f"{deleted} pending customer record(s) cleared."
        })
    except Exception:
        db.session.rollback()
        logger.exception("Could not clear pending customer queue")
        return jsonify({"error": "Could not clear the pending customer queue."}), 500


@app.route("/api/customer-amount-update/pending/<int:pending_id>/delete", methods=["POST"])
@login_required
def api_pending_customer_delete(pending_id):
    p = PendingCustomer.query.filter_by(id=pending_id, user_id=current_user.id).first_or_404()
    db.session.delete(p)
    db.session.commit()
    return jsonify({"success": True, "message": "Pending customer removed."})


@app.route("/api/customer-amount-update/delete", methods=["POST"])
@login_required
def api_customer_amount_update_delete():
    # Undo a payment created via the Customer Amount Update screen, e.g.
    # after an accidental wrong-amount upload, so the customer can be
    # re-added and the correct amount entered. Reverses the exact math
    # /api/customer-amount-update/upload applied.
    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    payment_date = str(data.get("payment_date", "")).strip()

    if not customer_id:
        return jsonify({"error": "Customer registration number is required."}), 400

    if not payment_date:
        return jsonify({"error": "Working Date is missing. Please reload the page."}), 400

    try:
        datetime.strptime(payment_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({"error": "Invalid Working Date."}), 400

    try:
        customer = Customer.query.filter_by(
            customer_id=customer_id,
            user_id=current_user.id
        ).with_for_update().first()

        if not customer:
            db.session.rollback()
            return jsonify({
                "error": "Customer not found. Please check the registration number."
            }), 404

        payment = Payment.query.filter_by(
            customer_id=customer_id,
            payment_date=payment_date,
            user_id=current_user.id
        ).with_for_update().first()

        if not payment:
            db.session.rollback()
            return jsonify({
                "error": "No payment found for this customer on this date."
            }), 404

        amount = payment.amount or 0
        db.session.delete(payment)

        customer.total_paid = (customer.total_paid or 0) - amount
        if customer.total_paid < 0:
            customer.total_paid = 0
        customer.remaining_balance = customer.loan_amount - customer.total_paid

        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

        db.session.commit()

    except Exception:
        db.session.rollback()
        logging.exception("Error deleting collection via Customer Amount Update")
        return jsonify({
            "error": "Something went wrong while deleting. Please try again."
        }), 500

    return jsonify({
        "success": True,
        "customer_id": customer.customer_id,
        "amount": amount,
        "total_paid": customer.total_paid,
        "remaining_balance": customer.remaining_balance,
        "status": customer.status,
        "message": f"Deleted ₹{amount:,.0f} for {customer.customer_id}."
    })


@app.route("/api/customer-amount-update/delete-all", methods=["POST"])
@login_required
def api_customer_amount_update_delete_all():
    """Delete all collection payments for the current user and working date."""
    data = request.get_json(silent=True) or {}
    payment_date = str(data.get("payment_date", "")).strip()

    if not payment_date:
        return jsonify({"error": "Working Date is missing."}), 400

    try:
        datetime.strptime(payment_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({"error": "Invalid Working Date."}), 400

    try:
        payments = Payment.query.filter_by(
            payment_date=payment_date,
            user_id=current_user.id
        ).all()

        if not payments:
            return jsonify({
                "success": True,
                "deleted_count": 0,
                "total_amount": 0,
                "message": f"No collection entries found for {payment_date}."
            })

        customer_ids = list({p.customer_id for p in payments})
        customers = Customer.query.filter(
            Customer.customer_id.in_(customer_ids),
            Customer.user_id == current_user.id
        ).all()
        customers_by_id = {c.customer_id: c for c in customers}

        total_amount = 0
        for payment in payments:
            amount = float(payment.amount or 0)
            total_amount += amount
            customer = customers_by_id.get(payment.customer_id)
            if customer:
                customer.total_paid = max(0, (customer.total_paid or 0) - amount)

        for customer in customers:
            customer.remaining_balance = customer.loan_amount - customer.total_paid
            if customer.remaining_balance <= 0:
                customer.remaining_balance = 0
                customer.status = "Closed"
            else:
                customer.status = "Active"

        deleted_count = len(payments)
        for payment in payments:
            db.session.delete(payment)

        db.session.commit()

        return jsonify({
            "success": True,
            "deleted_count": deleted_count,
            "total_amount": total_amount,
            "message": f"Deleted {deleted_count} collection entr{'y' if deleted_count == 1 else 'ies'} for {payment_date}."
        })

    except Exception:
        db.session.rollback()
        logging.exception("Error deleting all collections via Customer Amount Update")
        return jsonify({
            "error": "Something went wrong while deleting the entries. No changes were saved."
        }), 500


# ==========================
# COLLECTION SHEET
# ==========================

@app.route("/collection_sheet")
@login_required
def collection_sheet():
    selected_month = request.args.get(
        "month",
        datetime.now().strftime("%Y-%m")
    )

    customers = Customer.query.filter_by(user_id=current_user.id).all()
    payments = Payment.query.filter_by(user_id=current_user.id).all()

    customers = _sort_customers(customers)

    # FIX (500 error): this bucketing used to happen inside the Jinja
    # template with payment.payment_date.split('-')[2]|int, run inside
    # THREE nested loops (customer x day x payment) for every page
    # load. Any payment_date that wasn't a clean "YYYY-MM-DD" string -
    # blank, None, or a "YYYY-MM-DD HH:MM:SS" string left over from an
    # Excel restore - raised an uncaught IndexError/ValueError deep
    # inside template rendering, which Flask turns into a 500 for the
    # whole page with no useful message. Doing it here in Python lets
    # us skip bad rows instead of crashing, and log them so they're
    # easy to find and fix in the data.
    daily_totals = {}                    # {customer_id: {day: amount}}
    day_totals = {d: 0 for d in range(1, 32)}
    month_totals = {}                    # {customer_id: total}
    month_collection = 0

    for payment in payments:
        pd = (payment.payment_date or "").strip()
        if not pd.startswith(selected_month):
            continue
        try:
            day = int(pd.split("-")[2][:2])
        except (IndexError, ValueError):
            logger.warning(
                f"collection_sheet: skipping payment id={payment.id} "
                f"with unparseable payment_date={pd!r}"
            )
            continue
        if not (1 <= day <= 31):
            continue

        cust_days = daily_totals.setdefault(payment.customer_id, {})
        cust_days[day] = cust_days.get(day, 0) + payment.amount

        day_totals[day] += payment.amount
        month_totals[payment.customer_id] = (
            month_totals.get(payment.customer_id, 0) + payment.amount
        )
        month_collection += payment.amount

    total_paid_all = sum(c.total_paid or 0 for c in customers)
    total_balance_all = sum(c.remaining_balance or 0 for c in customers)

    return render_template(
        "collection_sheet.html",
        customers=customers,
        selected_month=selected_month,
        daily_totals=daily_totals,
        day_totals=day_totals,
        month_totals=month_totals,
        month_collection=month_collection,
        total_paid_all=total_paid_all,
        total_balance_all=total_balance_all,
    )


# ==========================
# DAILY REPORT
# ==========================

@app.route("/daily_report")
@login_required
def daily_report():
    selected_date = request.args.get(
        "date",
        datetime.now().strftime("%Y-%m-%d")
    )

    payments = Payment.query.filter_by(
        payment_date=selected_date,
        user_id=current_user.id
    ).all()

    total_collection = sum(payment.amount for payment in payments)

    return render_template(
        "daily_report.html",
        payments=payments,
        selected_date=selected_date,
        total_collection=total_collection
    )


# ==========================
# PENDING REPORT
# ==========================

@app.route("/pending_report")
@login_required
def pending_report():
    customers = Customer.query.filter(
        Customer.remaining_balance > 0,
        Customer.user_id == current_user.id
    ).all()

    total_pending = sum(
        customer.remaining_balance for customer in customers
    )

    return render_template(
        "pending_report.html",
        customers=customers,
        total_pending=total_pending
    )


# ==========================
# EXPORT DAILY REPORT EXCEL
# ==========================

@app.route("/export_daily_report_excel/<date>")
@login_required
def export_daily_report_excel(date):
    payments = Payment.query.filter_by(
        payment_date=date,
        user_id=current_user.id
    ).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Daily Report"
    ws.append(["Date", "Customer ID", "Amount"])

    for payment in payments:
        ws.append([payment.payment_date, payment.customer_id, payment.amount])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"Daily_Report_{date}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================
# EXPORT DAILY REPORT PDF
# ==========================

@app.route("/export_daily_report_pdf/<date>")
@login_required
def export_daily_report_pdf(date):
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.pagesizes import A4

    normal_font, bold_font, has_tamil = _register_tamil_font()

    payments = Payment.query.filter_by(
        payment_date=date,
        user_id=current_user.id
    ).all()

    total_collection = sum(p.amount for p in payments)

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4)
    styles = getSampleStyleSheet()

    _reg = _FONT_CACHE.get("result", (None, "Helvetica", "Helvetica-Bold", False))
    base_font = _reg[1]   # NotoSans  (Latin)
    hdr_font  = _reg[2]   # NotoSans-Bold

    normal_style = ParagraphStyle(
        "DailyNormal",
        parent=styles["Normal"],
        fontName=base_font
    )

    elements = []
    _add_company_pdf_header(elements, normal_style, f"Daily Report - {date}")

    data = [["No", "Customer ID", "Date", "Amount"]]
    for i, p in enumerate(payments, start=1):
        data.append([
            Paragraph(_pdf_text(str(i)), normal_style),
            Paragraph(_pdf_text(str(p.customer_id)), normal_style),
            Paragraph(_pdf_text(p.payment_date), normal_style),
            Paragraph(_pdf_text(f"RS-{p.amount}"), normal_style)
        ])

    data.append([
        "",
        Paragraph(_pdf_text("TOTAL"), normal_style),
        "",
        Paragraph(_pdf_text(f"RS-{total_collection}"), normal_style)
    ])

    table = Table(data)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("BACKGROUND", (0, -1), (-1, -1), colors.lightyellow),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("FONTNAME", (0, 0), (-1, 0), hdr_font),
        ("FONTNAME", (0, -1), (-1, -1), hdr_font),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
    ]))

    elements.append(table)
    doc.build(elements)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Daily_Report_{date}.pdf",
        mimetype="application/pdf"
    )


# ==========================
# EXPORT MONTHLY COLLECTION EXCEL
# ==========================

@app.route("/export_collection/<month>")
@login_required
def export_collection(month):
    from sqlalchemy import func, cast, Integer
    from collections import defaultdict

    wb = Workbook()
    ws = wb.active
    ws.title = "Collection Sheet"

    headers = ["ID", "Name", "Loan"]
    for day in range(1, 32):
        headers.append(str(day))
    headers.extend(["Month Total", "Total Paid", "Balance", "Status"])
    ws.append(headers)

    customers = Customer.query.filter_by(user_id=current_user.id).all()
    customers = _sort_customers(customers)

    # ------------------------------------------------------------------
    # FIX (N+1 query / performance): the old code ran ONE
    # Payment.query.filter_by(...).all() PER CUSTOMER inside this loop,
    # plus a second full-table Payment.query.filter_by(...).all() below
    # for the summary row - for ~1,000 customers that's 1,000+ separate
    # round trips to Supabase on every export. This is the exact N+1
    # problem that was already fixed in export_collection_pdf but was
    # left unfixed here in the Excel export. We now pull every payment
    # for this user+month ONCE, pre-aggregated (SUM + GROUP BY) inside
    # Postgres, into a small in-memory lookup:
    #   payments_by_customer[customer_id][day] = total_amount_that_day
    # ------------------------------------------------------------------
    day_expr = cast(func.substr(Payment.payment_date, 9, 2), Integer)
    payment_query = (
        db.session.query(
            Payment.customer_id,
            day_expr.label("day"),
            func.sum(Payment.amount).label("day_total")
        )
        .filter(
            Payment.user_id == current_user.id,
            Payment.payment_date.like(f"{month}%")
        )
        .group_by(Payment.customer_id, day_expr)
    )

    payments_by_customer = defaultdict(dict)   # {customer_id: {day: amount}}
    day_totals = defaultdict(float)            # {day: total across ALL customers}
    month_total_all = 0

    for cust_id, day, day_total in payment_query.yield_per(500):
        payments_by_customer[cust_id][day] = day_total
        day_totals[day] += day_total
        month_total_all += day_total

    for customer in customers:
        row = [customer.customer_id, customer.name, customer.loan_amount]
        month_total = 0
        cust_payments = payments_by_customer.get(customer.customer_id, {})

        for day in range(1, 32):
            amt = cust_payments.get(day)
            if amt is None:
                row.append("-")
            else:
                row.append(amt)
                month_total += amt

        row.extend([
            month_total,
            customer.total_paid,
            customer.remaining_balance,
            customer.status
        ])
        ws.append(row)

    # DAY TOTAL SUMMARY ROW - built entirely from the aggregates computed
    # in the single pass above (no second full-table Payment query).
    total_paid_all = sum(c.total_paid for c in customers)
    total_balance_all = sum(c.remaining_balance for c in customers)

    summary_row = ["DAY TOTAL", "", ""]
    for day in range(1, 32):
        summary_row.append(day_totals.get(day, 0))

    summary_row.extend([month_total_all, total_paid_all, total_balance_all, "-"])
    ws.append(summary_row)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"Monthly_Collection_{month}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================
# EXPORT MONTHLY COLLECTION PDF
# (Tamil Language Rendering Fixed)
# ==========================

@app.route("/export_collection_pdf/<month>")
@login_required
def export_collection_pdf(month):
    """Generate the 31-day monthly collection register as an A4 landscape PDF.

    Print layout:
      Reg No | Customer Name | Loan | Days 1-31 | Month | Paid | Balance

    The Status column is intentionally removed. All 31 collection days remain
    on the same A4 landscape sheet, and daily amounts are rendered as compact
    single-line values so digits do not wrap vertically.
    """
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.pagesizes import landscape, A4
    from reportlab.lib.enums import TA_CENTER, TA_LEFT
    from sqlalchemy import func, cast, Integer
    from collections import defaultdict

    _register_tamil_font()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        rightMargin=14,
        leftMargin=14,
        topMargin=18,
        bottomMargin=20,
        title=f"Monthly Collection Register - {month}",
    )

    styles = getSampleStyleSheet()
    font_cache = _FONT_CACHE.get(
        "result",
        ("Helvetica", "Helvetica", "Helvetica-Bold", False)
    )
    base_font = font_cache[1]
    hdr_font = font_cache[2]

    title_style = ParagraphStyle(
        "MonthlyA4Title",
        parent=styles["Normal"],
        fontName=hdr_font,
        fontSize=9.5,
        leading=11,
        alignment=TA_CENTER,
        textColor=colors.black,
        spaceAfter=0,
    )
    name_style = ParagraphStyle(
        "MonthlyA4Name",
        parent=styles["Normal"],
        fontName=base_font,
        fontSize=5.2,
        leading=5.5,
        alignment=TA_LEFT,
        textColor=colors.black,
    )
    head_style = ParagraphStyle(
        "MonthlyA4Head",
        parent=styles["Normal"],
        fontName=hdr_font,
        fontSize=4.2,
        leading=4.5,
        alignment=TA_CENTER,
        textColor=colors.black,
    )
    day_style = ParagraphStyle(
        "MonthlyA4Day",
        parent=styles["Normal"],
        fontName=base_font,
        fontSize=3.9,
        leading=4.1,
        alignment=TA_CENTER,
        textColor=colors.black,
    )
    summary_style = ParagraphStyle(
        "MonthlyA4Summary",
        parent=styles["Normal"],
        fontName=base_font,
        fontSize=4.4,
        leading=4.7,
        alignment=TA_CENTER,
        textColor=colors.black,
    )
    total_style = ParagraphStyle(
        "MonthlyA4Total",
        parent=styles["Normal"],
        fontName=hdr_font,
        fontSize=4.0,
        leading=4.3,
        alignment=TA_CENTER,
        textColor=colors.black,
    )

    elements = []
    _add_company_pdf_header(
        elements,
        ParagraphStyle(
            "MonthlyA4CompanyBase",
            parent=styles["Normal"],
            fontName=base_font,
            fontSize=8,
            leading=9,
            alignment=TA_CENTER,
        ),
        f"Monthly Collection Register - {month}",
    )

    # Use one compact register table. There is no artificial page split
    # between sections; ReportLab repeats the two header rows automatically.
    day_expr = cast(func.substr(Payment.payment_date, 9, 2), Integer)
    payment_query = (
        db.session.query(
            Payment.customer_id,
            day_expr.label("day"),
            func.sum(Payment.amount).label("day_total"),
        )
        .filter(
            Payment.user_id == current_user.id,
            Payment.payment_date.like(f"{month}%"),
        )
        .group_by(Payment.customer_id, day_expr)
    )

    payments_by_customer = defaultdict(dict)
    day_totals = defaultdict(float)
    month_total_all = 0.0

    for cust_id, day, day_total in payment_query.yield_per(500):
        value = float(day_total or 0)
        payments_by_customer[cust_id][day] = value
        day_totals[day] += value
        month_total_all += value

    customers = list(
        Customer.query
        .filter_by(user_id=current_user.id)
        .order_by(func.length(Customer.customer_id), Customer.customer_id)
        .yield_per(200)
    )

    total_paid_all = sum(float(c.total_paid or 0) for c in customers)
    total_balance_all = sum(float(c.remaining_balance or 0) for c in customers)

    def money(value):
        if value is None:
            return "-"
        number = float(value)
        if number == int(number):
            return f"₹{number:,.0f}"
        return f"₹{number:,.2f}"

    def day_amount(value):
        if value is None:
            return "-"
        number = float(value)
        # Day cells deliberately omit the currency symbol. This keeps the
        # 31 daily amounts on one line on A4 while preserving the exact value.
        if number == int(number):
            return f"{number:,.0f}"
        return f"{number:,.2f}"

    # Column widths are calculated for A4 landscape. The 31 daily columns
    # are deliberately compact, while the customer name remains readable.
    # Total width = 790.2pt, safely inside the printable A4 landscape width.
    col_widths = (
        [40, 92, 43]
        + [15.2] * 31
        + [45, 47, 52]
    )

    top_header = [
        Paragraph("<b>Reg No</b>", head_style),
        Paragraph("<b>Customer Name</b>", head_style),
        Paragraph("<b>Loan</b>", head_style),
        Paragraph("<b>COLLECTION DATE</b>", head_style),
    ] + [""] * 30 + [
        Paragraph("<b>Month</b>", head_style),
        Paragraph("<b>Paid</b>", head_style),
        Paragraph("<b>Balance</b>", head_style),
    ]

    day_header = (
        ["", "", ""]
        + [Paragraph(f"<b>{day}</b>", head_style) for day in range(1, 32)]
        + ["", "", ""]
    )

    table_rows = [top_header, day_header]

    for customer in customers:
        cust_payments = payments_by_customer.get(customer.customer_id, {})
        month_total = sum(
            float(cust_payments.get(day, 0) or 0)
            for day in range(1, 32)
        )

        row = [
            Paragraph(_pdf_text(str(customer.customer_id)), summary_style),
            Paragraph(_pdf_text(customer.name or ""), name_style),
            Paragraph(_pdf_text(money(customer.loan_amount)), summary_style),
        ]

        for day in range(1, 32):
            amount = cust_payments.get(day)
            row.append(
                Paragraph(_pdf_text(day_amount(amount)), day_style)
                if amount is not None
                else "-"
            )

        row.extend([
            Paragraph(_pdf_text(money(month_total)), summary_style),
            Paragraph(_pdf_text(money(customer.total_paid)), summary_style),
            Paragraph(_pdf_text(money(customer.remaining_balance)), summary_style),
        ])
        table_rows.append(row)

    # DAY TOTAL remains inside the same table and has no Status cell.
    total_row = [
        Paragraph("<b>DAY TOTAL</b>", total_style),
        "",
        "",
    ]
    for day in range(1, 32):
        total_row.append(
            Paragraph(
                _pdf_text(day_amount(day_totals.get(day, 0))),
                total_style,
            )
        )
    total_row.extend([
        Paragraph(_pdf_text(money(month_total_all)), total_style),
        Paragraph(_pdf_text(money(total_paid_all)), total_style),
        Paragraph(_pdf_text(money(total_balance_all)), total_style),
    ])
    table_rows.append(total_row)

    table = Table(
        table_rows,
        colWidths=col_widths,
        repeatRows=2,
        hAlign="CENTER",
        splitByRow=1,
    )

    total_idx = len(table_rows) - 1

    style_cmds = [
        # White/black print layout.
        ("BACKGROUND", (0, 0), (-1, 1), colors.white),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.black),

        # Two-level header.
        ("SPAN", (0, 0), (0, 1)),
        ("SPAN", (1, 0), (1, 1)),
        ("SPAN", (2, 0), (2, 1)),
        ("SPAN", (3, 0), (33, 0)),
        ("SPAN", (34, 0), (34, 1)),
        ("SPAN", (35, 0), (35, 1)),
        ("SPAN", (36, 0), (36, 1)),

        # Strong but compact print grid.
        ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#374151")),
        ("BOX", (0, 0), (-1, -1), 0.9, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("ALIGN", (1, 2), (1, -1), "LEFT"),

        # Compact row sizing prevents vertical wrapping in day cells.
        ("LEFTPADDING", (0, 0), (-1, -1), 0.8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0.8),
        ("TOPPADDING", (0, 0), (-1, 1), 2.2),
        ("BOTTOMPADDING", (0, 0), (-1, 1), 2.2),
        ("TOPPADDING", (0, 2), (-1, -1), 1.7),
        ("BOTTOMPADDING", (0, 2), (-1, -1), 1.7),

        # Slightly stronger separators around the summary columns.
        ("LINEBEFORE", (34, 0), (34, -1), 0.9, colors.black),
        ("LINEBEFORE", (0, 0), (0, -1), 0.9, colors.black),
        ("LINEAFTER", (36, 0), (36, -1), 0.9, colors.black),
    ]

    # Light alternating rows improve scanning without adding heavy ink.
    for row_idx in range(2, 2 + len(customers)):
        if (row_idx - 2) % 2 == 1:
            style_cmds.append(
                ("BACKGROUND", (0, row_idx), (-1, row_idx), colors.HexColor("#f8fafc"))
            )

    # The DAY TOTAL row is part of the same table and gets a strong border.
    style_cmds.extend([
        ("SPAN", (0, total_idx), (2, total_idx)),
        ("BACKGROUND", (0, total_idx), (-1, total_idx), colors.white),
        ("FONTNAME", (0, total_idx), (-1, total_idx), hdr_font),
        ("LINEABOVE", (0, total_idx), (-1, total_idx), 1.1, colors.black),
        ("LINEBELOW", (0, total_idx), (-1, total_idx), 1.1, colors.black),
        ("BOX", (0, total_idx), (-1, total_idx), 1.0, colors.black),
        ("INNERGRID", (0, total_idx), (-1, total_idx), 0.5, colors.HexColor("#374151")),
        ("TOPPADDING", (0, total_idx), (-1, total_idx), 2.5),
        ("BOTTOMPADDING", (0, total_idx), (-1, total_idx), 2.5),
    ])

    table.setStyle(TableStyle(style_cmds))
    elements.append(table)

    def draw_footer(canvas, pdf_doc):
        canvas.saveState()
        canvas.setFont(base_font, 6.5)
        canvas.setFillColor(colors.HexColor("#6b7280"))
        canvas.drawString(14, 9, "Monthly Collection Register")
        canvas.drawRightString(
            pdf_doc.pagesize[0] - 14,
            9,
            f"Page {pdf_doc.page}",
        )
        canvas.restoreState()

    db.session.expunge_all()
    doc.build(elements, onFirstPage=draw_footer, onLaterPages=draw_footer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"Monthly_Collection_{month}.pdf",
        mimetype="application/pdf",
    )

# ==========================
# CUSTOMER LEDGER
# ==========================

@app.route("/customer_ledger")
@login_required
def customer_ledger():
    customers = Customer.query.filter_by(user_id=current_user.id).all()
    customers = _sort_customers(customers)

    # FIX (Bug): customer_ledger.html reads customer.alert to render the
    # Alert column and drive the "Collection Required" filter, but that
    # attribute was never set here -> every row silently showed "Active"
    # and the filter option matched nothing.
    for customer in customers:
        customer.alert = _compute_alert(customer)

    return render_template("customer_ledger.html", customers=customers)


# ==========================
# EXPORT CUSTOMER LEDGER EXCEL
# (Fixed: now filters by user_id)
# ==========================

@app.route("/export_customers")
@login_required
def export_customers():
    wb = Workbook()
    ws = wb.active
    ws.title = "Customers"

    headers = [
        "Customer ID", "Name", "Mobile", "Loan Amount",
        "Daily Due", "Total Paid", "Balance", "Status"
    ]
    ws.append(headers)

    # FIX: filter by current user (was missing user_id filter)
    customers = Customer.query.filter_by(user_id=current_user.id).all()
    customers = _sort_customers(customers)

    for customer in customers:
        ws.append([
            customer.customer_id,
            customer.name,
            customer.mobile,
            customer.loan_amount,
            customer.daily_due,
            customer.total_paid,
            customer.remaining_balance,
            customer.status
        ])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="customer_ledger.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================
# CUSTOMER DETAILS
# ==========================

@app.route("/customer/<customer_id>")
@login_required
def customer_details(customer_id):
    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first_or_404()

    payments = Payment.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).all()

    # Calculate day-based fields from start_date and end_date
    total_days = "-"
    days_passed = "-"
    remaining_days = "-"

    try:
        if customer.start_date and customer.end_date:
            fmt = "%Y-%m-%d"
            start = datetime.strptime(str(customer.start_date), fmt)
            end   = datetime.strptime(str(customer.end_date),   fmt)
            today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)

            # Inclusive counting: the start date itself counts as Day 1.
            total_days = (end - start).days + 1

            if today < start:
                # Loan hasn't started yet
                days_passed = 0
            else:
                days_passed = (today - start).days + 1
                days_passed = min(days_passed, total_days)

            remaining_days = max(0, total_days - days_passed)
    except (ValueError, TypeError):
        pass  # leave defaults as "-" if dates are missing / malformed

    return render_template(
        "customer_details.html",
        customer=customer,
        payments=payments,
        total_days=total_days,
        days_passed=days_passed,
        remaining_days=remaining_days
    )


# ==========================
# EDIT CUSTOMER
# ==========================

@app.route("/edit_customer/<customer_id>", methods=["GET", "POST"])
@login_required
def edit_customer(customer_id):
    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first_or_404()

    if request.method == "POST":
        # FIX: float() on bad/missing input used to raise an uncaught
        # ValueError -> 500 error page instead of a friendly flash message.
        try:
            new_loan_amount = float(request.form["loan_amount"])
            new_daily_due = float(request.form["daily_due"])
        except (ValueError, TypeError):
            flash("Loan Amount and Daily Due must be valid numbers.", "danger")
            return redirect(url_for("edit_customer", customer_id=customer_id))

        if new_loan_amount < 0 or new_daily_due < 0:
            flash("Loan Amount and Daily Due cannot be negative.", "danger")
            return redirect(url_for("edit_customer", customer_id=customer_id))

        customer.name        = request.form["name"]
        customer.mobile      = request.form["mobile"]
        customer.address     = request.form.get("address", customer.address or "")
        customer.loan_amount = new_loan_amount
        customer.daily_due   = new_daily_due
        customer.end_date    = request.form.get("end_date", customer.end_date or "")
        customer.remaining_balance = customer.loan_amount - customer.total_paid

        # Re-apply the same Closed/Active rule used everywhere else so
        # editing the loan amount can't leave status out of sync with
        # the recalculated balance (e.g. increasing the loan on a
        # previously "Closed" customer used to leave it stuck "Closed").
        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

        # FIX (Missing rollback): a DB error mid-commit (lost connection,
        # constraint violation) previously left the session in a broken
        # state with no rollback, which can poison subsequent requests
        # sharing the same pooled connection.
        try:
            db.session.commit()
            flash("Customer Updated Successfully")
        except Exception as e:
            db.session.rollback()
            flash(f"Error updating customer: {str(e)}", "danger")
        return redirect(url_for("customer_ledger"))

    return render_template("edit_customer.html", customer=customer)


# ==========================
# DELETE CUSTOMER
# ==========================

@app.route("/delete_customer/<customer_id>")
@login_required
def delete_customer(customer_id):
    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first()

    if customer:
        Payment.query.filter_by(
            customer_id=customer_id,
            user_id=current_user.id
        ).delete()

        db.session.delete(customer)
        db.session.commit()
        flash("Customer Deleted Successfully")

    return redirect(url_for("customer_ledger"))


# ==========================
# EDIT PAYMENT
# ==========================

@app.route("/edit_payment/<int:payment_id>", methods=["GET", "POST"])
@login_required
def edit_payment(payment_id):
    payment = Payment.query.filter_by(
        id=payment_id,
        user_id=current_user.id
    ).first_or_404()

    if request.method == "POST":
        # FIX (Transaction safety): lock the customer row, same reasoning
        # as add_payment - prevents lost updates if two edits land
        # concurrently on the same customer's balance.
        customer = Customer.query.filter_by(
            customer_id=payment.customer_id,
            user_id=current_user.id
        ).with_for_update().first()

        # FIX (Bug): if the customer record this payment points to was
        # deleted separately (data drift) this used to raise
        # AttributeError on customer.total_paid below -> 500 error.
        if not customer:
            flash("Cannot update this payment: its customer record no longer exists.", "danger")
            return redirect(url_for("dashboard"))

        old_amount = payment.amount
        try:
            new_amount = float(request.form["amount"])
        except (ValueError, TypeError):
            flash("Payment amount must be a valid number.", "danger")
            return redirect(url_for("edit_payment", payment_id=payment_id))

        if new_amount < 0:
            flash("Payment amount cannot be negative.", "danger")
            return redirect(url_for("edit_payment", payment_id=payment_id))

        new_date = request.form["payment_date"]

        # If moving this payment to a date that already has a different
        # payment for the same customer, merge into that one instead of
        # creating a second row for the same day.
        duplicate = Payment.query.filter(
            Payment.customer_id == payment.customer_id,
            Payment.payment_date == new_date,
            Payment.user_id == current_user.id,
            Payment.id != payment.id
        ).first()

        if duplicate:
            duplicate.amount += new_amount
            customer.total_paid = customer.total_paid - old_amount + new_amount
            db.session.delete(payment)
            flash("Merged into existing payment for that date")
        else:
            payment.payment_date = new_date
            payment.amount = new_amount
            customer.total_paid = customer.total_paid - old_amount + new_amount
            flash("Payment Updated Successfully")

        customer.remaining_balance = customer.loan_amount - customer.total_paid

        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

        db.session.commit()
        return redirect(url_for("customer_details", customer_id=customer.customer_id))

    return render_template("edit_payment.html", payment=payment)


# ==========================
# DELETE PAYMENT
# ==========================

@app.route("/delete_payment/<int:payment_id>")
@login_required
def delete_payment(payment_id):
    payment = Payment.query.filter_by(
        id=payment_id,
        user_id=current_user.id
    ).first_or_404()

    # FIX (Transaction safety): lock the row, same reasoning as add_payment.
    customer = Customer.query.filter_by(
        customer_id=payment.customer_id,
        user_id=current_user.id
    ).with_for_update().first()

    # FIX (Bug): previously this crashed with AttributeError (500) if the
    # customer record no longer existed for this payment.
    if not customer:
        db.session.delete(payment)
        db.session.commit()
        flash("Payment Deleted Successfully (its customer record was already gone)")
        return redirect(url_for("dashboard"))

    customer.total_paid -= payment.amount
    customer.remaining_balance = customer.loan_amount - customer.total_paid

    if customer.remaining_balance <= 0:
        customer.remaining_balance = 0
        customer.status = "Closed"
    else:
        customer.status = "Active"

    db.session.delete(payment)
    db.session.commit()

    flash("Payment Deleted Successfully")
    return redirect(url_for("customer_details", customer_id=customer.customer_id))


# ==========================
# EXPORT SINGLE CUSTOMER EXCEL
# ==========================

@app.route("/export_customer/<customer_id>")
@login_required
def export_customer(customer_id):
    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first_or_404()

    payments = Payment.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Customer Statement"

    ws.append(["Customer ID", customer.customer_id])
    ws.append(["Name", customer.name])
    ws.append(["Mobile", customer.mobile])
    ws.append(["Loan Amount", customer.loan_amount])
    ws.append(["Daily Due", customer.daily_due])
    ws.append(["Total Paid", customer.total_paid])
    ws.append(["Balance", customer.remaining_balance])
    ws.append(["Status", customer.status])
    ws.append([])
    ws.append(["Payment History"])
    ws.append(["Date", "Amount"])

    for payment in payments:
        ws.append([payment.payment_date, payment.amount])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"{customer.customer_id}_statement.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================
# CUSTOMER STATEMENT PDF
# (Tamil Language Rendering Fixed)
# ==========================

@app.route("/customer_statement_pdf/<customer_id>")
@login_required
def customer_statement_pdf(customer_id):
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib import colors
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.pagesizes import A4

    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).first_or_404()

    payments = Payment.query.filter_by(
        customer_id=customer_id,
        user_id=current_user.id
    ).all()

    # Register both Tamil and Latin fonts
    normal_font, bold_font, has_tamil = _register_tamil_font()

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4)
    styles = getSampleStyleSheet()

    # Use NotoSans (Latin) as base font; _pdf_text() switches to NotoSansTamil
    # per-character for Tamil Unicode ranges, so both scripts render correctly.
    # _register_tamil_font returns (tamil_font, bold_font, has_tamil);
    # retrieve the latin font name directly from the cache for the base style.
    _reg = _FONT_CACHE.get("result", (normal_font, normal_font, bold_font, has_tamil))
    base_font = _reg[1]   # latin_font (NotoSans)
    hdr_font  = _reg[2]   # bold font  (NotoSans-Bold)

    normal_style = ParagraphStyle(
        "StmtNormal",
        parent=styles["Normal"],
        fontName=base_font
    )

    elements = []
    _add_company_pdf_header(elements, normal_style, "CUSTOMER STATEMENT")

    # _pdf_text() wraps Tamil chars with NotoSansTamil, Latin stays NotoSans
    info_lines = [
        _pdf_text(f"Customer ID: {customer.customer_id}"),
        _pdf_text(f"Name: {customer.name}"),
        _pdf_text(f"Mobile: {customer.mobile}"),
        _pdf_text(f"Loan Amount: RS-{customer.loan_amount}"),
        _pdf_text(f"Total Paid: RS-{customer.total_paid}"),
        _pdf_text(f"Balance: RS-{customer.remaining_balance}"),
    ]
    for line in info_lines:
        elements.append(Paragraph(line, normal_style))

    elements.append(Spacer(1, 15))

    data = [["No", "Date", "Amount"]]
    for index, payment in enumerate(payments, start=1):
        data.append([
            Paragraph(_pdf_text(str(index)), normal_style),
            Paragraph(_pdf_text(payment.payment_date), normal_style),
            Paragraph(_pdf_text(f"RS-{payment.amount}"), normal_style)
        ])

    table = Table(data)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
        ("GRID", (0, 0), (-1, -1), 1, colors.black),
        ("FONTNAME", (0, 0), (-1, 0), hdr_font),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
    ]))

    elements.append(table)
    doc.build(elements)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name=f"{customer.customer_id}_statement.pdf",
        mimetype="application/pdf"
    )


# ==========================
# BACKUP DATABASE
# ==========================

@app.route("/backup_database")
@login_required
def backup_database():
    # NOTE: the app now runs on PostgreSQL (Supabase), so there is no local
    # .db file to send anymore. Export all of this user's data to Excel
    # instead, with one sheet per table, so backups actually work.
    wb = Workbook()

    ws_customers = wb.active
    ws_customers.title = "Customers"
    ws_customers.append([
        "Customer ID", "Name", "Mobile", "Address", "Loan Amount",
        "Daily Due", "Total Paid", "Remaining Balance", "Status",
        "Start Date", "End Date"
    ])
    customers = Customer.query.filter_by(user_id=current_user.id).all()
    for c in customers:
        ws_customers.append([
            c.customer_id, c.name, c.mobile, c.address, c.loan_amount,
            c.daily_due, c.total_paid, c.remaining_balance, c.status,
            c.start_date, c.end_date
        ])

    ws_payments = wb.create_sheet("Payments")
    ws_payments.append(["Customer ID", "Payment Date", "Amount"])
    payments = Payment.query.filter_by(user_id=current_user.id).all()
    for p in payments:
        ws_payments.append([p.customer_id, p.payment_date, p.amount])

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    backup_name = f"finance_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=backup_name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


# ==========================
# RESTORE DATABASE
# ==========================

@app.route("/restore_database", methods=["GET", "POST"])
@login_required
def restore_database():
    if request.method == "POST":
        backup_file = request.files.get("backup_file")

        if backup_file and backup_file.filename.endswith(".xlsx"):
            from openpyxl import load_workbook
            try:
                wb = load_workbook(backup_file, data_only=True)

                # Wipe this user's existing data before restoring
                Payment.query.filter_by(user_id=current_user.id).delete()
                Customer.query.filter_by(user_id=current_user.id).delete()

                if "Customers" in wb.sheetnames:
                    ws = wb["Customers"]
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if not row or row[0] is None:
                            continue
                        (customer_id, name, mobile, address, loan_amount,
                         daily_due, total_paid, remaining_balance, status,
                         start_date, end_date) = row
                        db.session.add(Customer(
                            customer_id=str(customer_id),
                            name=name,
                            mobile=mobile,
                            address=address,
                            loan_amount=loan_amount or 0,
                            daily_due=daily_due or 0,
                            total_paid=total_paid or 0,
                            remaining_balance=remaining_balance or 0,
                            status=status or "Active",
                            start_date=start_date,
                            end_date=end_date,
                            user_id=current_user.id
                        ))

                if "Payments" in wb.sheetnames:
                    ws = wb["Payments"]
                    for row in ws.iter_rows(min_row=2, values_only=True):
                        if not row or row[0] is None:
                            continue
                        customer_id, payment_date, amount = row
                        db.session.add(Payment(
                            customer_id=str(customer_id),
                            payment_date=str(payment_date),
                            amount=amount or 0,
                            user_id=current_user.id
                        ))

                db.session.commit()
                flash("Database Restored Successfully")
            except Exception as e:
                db.session.rollback()
                flash(f"Restore failed: {str(e)}", "danger")

            return redirect(url_for("dashboard"))

        flash("Please upload a valid .xlsx backup file")

    return render_template("restore_database.html")


# ==========================
# COMPANY SETTINGS
# ==========================

@app.route("/company_settings", methods=["GET", "POST"])
@login_required
def company_settings():
    settings = CompanySettings.query.filter_by(user_id=current_user.id).first()

    if not settings:
        settings = CompanySettings(user_id=current_user.id)
        db.session.add(settings)
        db.session.commit()

    if request.method == "POST":
        settings.company_name = request.form["company_name"]
        settings.address = request.form["address"]
        settings.phone = request.form["phone"]

        try:
            db.session.commit()
            flash("Settings Saved Successfully")
        except Exception as e:
            db.session.rollback()
            flash(f"Error saving settings: {str(e)}", "danger")
        return redirect(url_for("company_settings"))

    return render_template("company_settings.html", settings=settings)


# ==========================
# MOBILE API - AUTHENTICATION
# ==========================

@app.route("/api/mobile/login", methods=["POST"])
def mobile_login():
    data = request.get_json(silent=True) or {}

    username = str(data.get("username", "")).strip()
    password = str(data.get("password", ""))

    if not username or not password:
        return jsonify({
            "success": False,
            "message": "Username and password are required."
        }), 400

    admin = Admin.query.filter_by(username=username).first()

    if not admin or not check_password_hash(admin.password, password):
        return jsonify({
            "success": False,
            "message": "Invalid Username or Password"
        }), 401

    token_serializer = URLSafeTimedSerializer(app.config["SECRET_KEY"])
    access_token = token_serializer.dumps({
        "user_id": admin.id,
        "username": admin.username,
        "pwd": _mobile_password_fingerprint(admin),
    })

    return jsonify({
        "success": True,
        "message": "Login successful.",
        "accessToken": access_token,
        "user": {
            "id": admin.id,
            "username": admin.username,
            "mobile": admin.mobile,
        }
    }), 200


# ==========================
# MOBILE DASHBOARD API
# ==========================

def _get_mobile_admin():
    auth_header = request.headers.get("Authorization", "")
    if not auth_header.startswith("Bearer "):
        return None, "Authentication token is required."

    token = auth_header[7:].strip()
    if not token:
        return None, "Authentication token is required."

    try:
        token_serializer = URLSafeTimedSerializer(app.config["SECRET_KEY"])
        payload = token_serializer.loads(token, max_age=86400)
        user_id = int(payload.get("user_id"))
    except Exception:
        return None, "Invalid or expired authentication token."

    admin = db.session.get(Admin, user_id)
    if not admin:
        return None, "User account not found."
    if not hmac.compare_digest(str(payload.get("pwd", "")), _mobile_password_fingerprint(admin)):
        return None, "Session expired. Please sign in again."

    return admin, None


# ---------------- Mobile v3: account, company and collection administration ----------------
# All company and payment writes are scoped to the authenticated account.
import hashlib
import hmac
import math
from decimal import Decimal, InvalidOperation

def _mobile_password_fingerprint(admin):
    return hashlib.sha256(admin.password.encode("utf-8")).hexdigest()

def _mobile_error(message, status=400):
    return jsonify({"success": False, "message": message}), status


# ---------------- Mobile v5: optional, tenant-scoped customer destinations ----------------
def _mobile_location_values(data):
    """Validate coordinates before creating or changing any record."""
    if not isinstance(data, dict):
        raise ValueError("A valid location is required.")
    if data.get("consent_confirmed") is not True:
        raise ValueError("Confirm customer permission before saving a location.")
    lat, lon = data.get("latitude"), data.get("longitude")
    if type(lat) not in (int, float) or type(lon) not in (int, float):
        raise ValueError("Enter valid latitude and longitude.")
    try:
        lat, lon = float(lat), float(lon)
    except (OverflowError, TypeError, ValueError):
        raise ValueError("Enter valid latitude and longitude.")
    if not math.isfinite(lat) or not math.isfinite(lon) or not (-90 <= lat <= 90 and -180 <= lon <= 180):
        raise ValueError("Enter valid latitude and longitude.")
    source = data.get("source")
    if source not in ("gps", "manual"):
        raise ValueError("A valid location is required.")
    accuracy = data.get("accuracy_m")
    if source == "gps":
        if type(accuracy) not in (int, float):
            raise ValueError("GPS accuracy is too low. Set the pin manually or try again.")
        try:
            accuracy = float(accuracy)
        except (OverflowError, TypeError, ValueError):
            raise ValueError("GPS accuracy is too low. Set the pin manually or try again.")
        if not math.isfinite(accuracy) or not 0 < accuracy <= 100:
            raise ValueError("GPS accuracy is too low. Set the pin manually or try again.")
    else:
        accuracy = None
    return dict(latitude=round(lat, 7), longitude=round(lon, 7), source=source, accuracy_m=accuracy)


def _mobile_location_json(pin):
    if pin is None:
        return None
    return dict(latitude=pin.latitude, longitude=pin.longitude, source=pin.source,
                accuracy_m=pin.accuracy_m,
                updated_at=pin.updated_at.isoformat() if pin.updated_at else None)


@app.route("/api/mobile/customers/<path:customer_id>/location", methods=["GET", "PUT", "DELETE"])
def mobile_customer_location(customer_id):
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    try:
        query = Customer.query.filter_by(customer_id=customer_id.strip(), user_id=admin.id)
        if request.method != "GET":
            query = query.with_for_update()
        customer = query.first()
        if customer is None:
            return _mobile_error("Customer not found.", 404)
        pin = db.session.get(MobileCustomerLocation, customer.id)
        if request.method == "GET":
            return jsonify(success=True, location=_mobile_location_json(pin))
        if request.method == "DELETE":
            if pin is not None:
                db.session.delete(pin)
            db.session.commit()
            return jsonify(success=True, location=None, message="Customer location removed.")
        try:
            values = _mobile_location_values(request.get_json(silent=True))
        except ValueError as exc:
            return _mobile_error(str(exc))
        if pin is None:
            pin = MobileCustomerLocation(customer_pk=customer.id)
            db.session.add(pin)
        for key, value in values.items():
            setattr(pin, key, value)
        pin.updated_at = db.func.now()
        db.session.commit()
        return jsonify(success=True, location=_mobile_location_json(pin), message="Customer location saved.")
    except Exception:
        db.session.rollback()
        logger.warning("Customer location request failed.")
        return _mobile_error("Could not update customer location. Please try again.", 500)


@app.route("/api/mobile/customer-locations", methods=["GET"])
def mobile_customer_locations():
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    try:
        rows = (db.session.query(Customer, MobileCustomerLocation)
                .join(MobileCustomerLocation, MobileCustomerLocation.customer_pk == Customer.id)
                .filter(Customer.user_id == admin.id)
                .order_by(Customer.name, Customer.customer_id).all())
        return jsonify(success=True, locations=[
            dict(customer_id=customer.customer_id, name=customer.name,
                 status=customer.status or "Active", location=_mobile_location_json(pin))
            for customer, pin in rows])
    except Exception:
        logger.warning("Customer location list failed.")
        return _mobile_error("Could not load customer locations. Please try again.", 500)


def _mobile_company_json(settings):
    return {key: (getattr(settings, key, "") or "").strip() for key in ("company_name", "address", "phone")}

@app.route("/api/mobile/company-settings", methods=["GET", "PUT"])
def mobile_company_settings():
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    if request.method == "GET":
        settings = CompanySettings.query.filter_by(user_id=admin.id).order_by(CompanySettings.id).first()
        return jsonify({"success": True, "settings": _mobile_company_json(settings)})
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    values = {}
    for field, limit in (("company_name", 200), ("address", 500), ("phone", 50)):
        value = data.get(field)
        if not isinstance(value, str) or len(value.strip()) > limit:
            return _mobile_error(f"Invalid {field.replace('_', ' ')} (maximum {limit} characters).")
        values[field] = value.strip()
    if not values["company_name"]:
        return _mobile_error("Company name is required.")
    try:
        # Serialize concurrent settings writes on the account row without changing the schema.
        db.session.query(Admin).filter_by(id=admin.id).with_for_update().one()
        settings = CompanySettings.query.filter_by(user_id=admin.id).order_by(CompanySettings.id).first()
        if settings is None:
            settings = CompanySettings(user_id=admin.id)
            db.session.add(settings)
        for field, value in values.items():
            setattr(settings, field, value)
        db.session.commit()
        return jsonify({"success": True, "message": "Company settings saved.", "settings": _mobile_company_json(settings)})
    except Exception:
        db.session.rollback()
        logger.exception("Mobile company settings write failed")
        return _mobile_error("Could not save company settings. Try again.", 500)

def _mobile_money(value):
    if isinstance(value, bool):
        raise ValueError("invalid amount")
    try:
        number = Decimal(str(value))
    except (InvalidOperation, ValueError, TypeError):
        raise ValueError("invalid amount")
    if not number.is_finite() or number <= 0 or number > Decimal("100000000000"):
        raise ValueError("invalid amount")
    if number != number.quantize(Decimal("0.01")):
        raise ValueError("invalid precision")
    return number

@app.route("/api/mobile/payments/<int:payment_id>", methods=["PUT"])
def mobile_edit_payment(payment_id):
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    try:
        amount = _mobile_money(data.get("amount"))
        previous_amount = _mobile_money(data.get("original_amount"))
        new_date = datetime.strptime(data["payment_date"], "%Y-%m-%d").strftime("%Y-%m-%d")
        old_date = datetime.strptime(data["original_date"], "%Y-%m-%d").strftime("%Y-%m-%d")
        if new_date != data["payment_date"] or old_date != data["original_date"]:
            raise ValueError("invalid date")
    except (ValueError, TypeError, KeyError, InvalidOperation):
        return _mobile_error("Enter a valid date and a positive amount with up to two decimal places.")
    try:
        original = Payment.query.filter_by(id=payment_id, user_id=admin.id).first()
        if original is None:
            return _mobile_error("Payment not found.", 404)
        customer = Customer.query.filter_by(customer_id=original.customer_id, user_id=admin.id).with_for_update().first()
        if customer is None:
            db.session.rollback()
            return _mobile_error("Customer not found.", 404)
        payment = Payment.query.filter_by(id=payment_id, user_id=admin.id).populate_existing().with_for_update().first()
        if payment is None:
            db.session.rollback()
            return _mobile_error("Payment no longer exists.", 404)
        if payment.payment_date != old_date or Decimal(str(payment.amount)) != previous_amount:
            db.session.rollback()
            return _mobile_error("This payment has changed. Reload the ledger and try again.", 409)
        if Payment.query.filter(Payment.user_id == admin.id, Payment.customer_id == customer.customer_id,
                Payment.payment_date == new_date, Payment.id != payment.id).first():
            db.session.rollback()
            return _mobile_error("A different payment already exists on the selected date.", 409)
        total = Decimal(str(customer.total_paid or 0)) - previous_amount + amount
        loan = Decimal(str(customer.loan_amount or 0))
        # Replicate the web balance bookkeeping, but prevent overpayments and stale writes.
        if not total.is_finite() or not loan.is_finite() or total < 0 or total > loan + Decimal("0.005"):
            db.session.rollback()
            return _mobile_error("The change would produce an invalid customer balance.")
        remaining = max(Decimal("0"), loan - total).quantize(Decimal("0.01"))
        payment.payment_date = new_date
        payment.amount = float(amount)
        customer.total_paid = float(total.quantize(Decimal("0.01")))
        customer.remaining_balance = float(remaining)
        customer.status = "Closed" if remaining == 0 else "Active"
        db.session.commit()
        return jsonify({"success": True, "message": "Payment updated.", "payment": {"id": payment_id, "amount": float(amount), "payment_date": new_date}})
    except Exception:
        db.session.rollback()
        logger.exception("Mobile payment edit failed")
        return _mobile_error("Could not update payment. Reload the ledger before retrying.", 500)

@app.route("/api/mobile/payments/<int:payment_id>", methods=["DELETE"])
def mobile_delete_ledger_payment(payment_id):
    """Delete exactly one admin-owned payment after checking its displayed version."""
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    try:
        raw = data["original_amount"]
        if isinstance(raw, bool) or not isinstance(raw, (str, int, float)) or len(str(raw)) > 64:
            raise ValueError("invalid amount")
        expected_amount = Decimal(str(raw))
        expected_date = data["original_date"]
        expected_customer = data["customer_id"]
        if (not expected_amount.is_finite() or not isinstance(expected_date, str)
                or not 1 <= len(expected_date) <= 50 or not isinstance(expected_customer, str)
                or not 1 <= len(expected_customer) <= 50 or data.get("confirmed") is not True):
            raise ValueError("invalid confirmation")
    except (KeyError, TypeError, ValueError, InvalidOperation):
        return _mobile_error("Confirm the selected payment before deleting.")
    try:
        original = Payment.query.filter_by(id=payment_id, user_id=admin.id).first()
        if original is None:
            return _mobile_error("Payment not found.", 404)
        # Worker collect locks a stop before its customer. Acquire linked stops
        # first, preserving that lock order when reversing a route payment.
        linked = MobileRouteStop.query.filter_by(user_id=admin.id, payment_id=payment_id).order_by(
            MobileRouteStop.id).with_for_update().all()
        customer = Customer.query.filter_by(customer_id=original.customer_id,
                                            user_id=admin.id).with_for_update().first()
        if customer is None:
            db.session.rollback()
            return _mobile_error("Customer not found.", 404)
        payment = Payment.query.filter_by(id=payment_id, user_id=admin.id,
                                          customer_id=customer.customer_id).populate_existing().with_for_update().first()
        if payment is None:
            db.session.rollback()
            return _mobile_error("Payment no longer exists.", 404)
        if (payment.customer_id != expected_customer or payment.payment_date != expected_date
                or Decimal(str(payment.amount)) != expected_amount):
            db.session.rollback()
            return _mobile_error("This payment has changed. Reload the ledger and try again.", 409)
        # Preserve the collected visit as historical review rather than
        # automatically authorizing the worker to collect again.
        for stop in linked:
            stop.payment_id = None
        db.session.delete(payment)
        db.session.flush()
        from sqlalchemy import func
        remaining_total = db.session.query(func.coalesce(func.sum(Payment.amount), 0)).filter(
            Payment.customer_id == customer.customer_id, Payment.user_id == admin.id).scalar()
        total = Decimal(str(remaining_total or 0)).quantize(Decimal("0.01"))
        loan = Decimal(str(customer.loan_amount or 0))
        if not total.is_finite() or not loan.is_finite() or total < 0 or loan < 0:
            db.session.rollback()
            return _mobile_error("The change would produce an invalid customer balance.")
        balance = max(Decimal("0"), loan - total).quantize(Decimal("0.01"))
        customer.total_paid = float(total)
        customer.remaining_balance = float(balance)
        customer.status = "Closed" if balance == 0 else "Active"
        db.session.commit()
        return jsonify(success=True, message="Collection deleted and customer balance restored successfully.",
                       payment_id=payment_id, customer=dict(customer_id=customer.customer_id,
                       total_paid=float(total), remaining_balance=float(balance), status=customer.status))
    except Exception:
        db.session.rollback()
        logger.exception("Mobile ledger payment deletion failed")
        return _mobile_error("Could not delete payment. Reload the ledger before retrying.", 500)


# ---------------- Mobile v6.3: deletion of one fully settled customer ----------------
def _mobile_delete_customer_serializer():
    return URLSafeTimedSerializer(app.config["SECRET_KEY"], salt="kara-mobile-customer-delete-v1")


def _mobile_customer_delete_snapshot(admin, customer_pk):
    """Lock in the same order as route payment reversal: admin, stops, customer,
    then payment rows. All financial and personal records stay tenant scoped.
    The caller must release this transaction even if validation fails.
    """
    import json
    Admin.query.filter_by(id=admin.id).with_for_update().one()
    # Check ownership before locking a location/stop for this customer.
    owned = Customer.query.filter_by(id=customer_pk, user_id=admin.id).first()
    if owned is None:
        return None, _mobile_error("Customer not found.", 404)
    stops = MobileRouteStop.query.filter_by(customer_pk=customer_pk).order_by(
        MobileRouteStop.id).with_for_update().all()
    if any(stop.user_id != admin.id for stop in stops):
        return None, _mobile_error("Customer records are inconsistent. Deletion is blocked.", 409)
    customer = Customer.query.filter_by(id=customer_pk, user_id=admin.id).populate_existing().with_for_update().first()
    if customer is None:
        return None, _mobile_error("Customer not found.", 404)
    if str(customer.status or "").strip().lower() != "closed":
        return None, _mobile_error("Only fully settled customers can be deleted.", 409)
    payments = Payment.query.filter_by(user_id=admin.id, customer_id=customer.customer_id).order_by(
        Payment.id).with_for_update().all()
    def money(value):
        if value is None or isinstance(value, bool):
            raise ValueError("missing amount")
        n = Decimal(str(value))
        if not n.is_finite() or n < 0:
            raise ValueError("invalid amount")
        return n
    try:
        loan = money(customer.loan_amount)
        balance = money(customer.remaining_balance)
        recorded_paid = money(customer.total_paid)
        total = sum((money(p.amount) for p in payments), Decimal("0"))
        # Stored balances are floats: compare at currency precision, but
        # reject any positive stored balance instead of rounding a debt away.
        cent = Decimal("0.01")
        if balance != 0 or total.quantize(cent) < loan.quantize(cent):
            return None, _mobile_error("Only fully settled customers can be deleted.", 409)
        if total.quantize(cent) != recorded_paid.quantize(cent):
            return None, _mobile_error("Customer records are inconsistent. Deletion is blocked.", 409)
    except (ValueError, TypeError, InvalidOperation, ArithmeticError):
        return None, _mobile_error("Customer records are inconsistent. Deletion is blocked.", 409)
    pending = PendingCustomer.query.filter_by(user_id=admin.id, customer_id=customer.customer_id).order_by(
        PendingCustomer.id).with_for_update().all()
    location = MobileCustomerLocation.query.filter_by(customer_pk=customer.id).with_for_update().first()
    # Never alter another customer's route stop if the schema contains an
    # inconsistent reference to one of these payment rows.
    invalid_link = db.session.query(MobileRouteStop.id).join(
        Payment, Payment.id == MobileRouteStop.payment_id).filter(
            Payment.user_id == admin.id, Payment.customer_id == customer.customer_id,
            MobileRouteStop.customer_pk != customer.id).first()
    if invalid_link:
        return None, _mobile_error("Customer records are inconsistent. Deletion is blocked.", 409)
    # Hash all linked record fields. The token is a signed, expiring receipt
    # for the exact preview, never a bearer credential or a deletion itself.
    def fields(row):
        return [str(getattr(row, column.name)) for column in row.__table__.columns]
    snapshot = [fields(customer), [fields(p) for p in payments], [fields(p) for p in pending],
                [fields(s) for s in stops], fields(location) if location else None]
    fingerprint = hashlib.sha256(json.dumps(snapshot, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).hexdigest()
    preview = dict(customer_pk=customer.id, customer_id=customer.customer_id,
                   name=customer.name, loan_amount=float(loan), total_paid=float(total),
                   payment_count=len(payments), pending_count=len(pending),
                   location_count=int(location is not None), route_stop_count=len(stops))
    return (customer, payments, pending, location, stops, fingerprint, preview), None


@app.route("/api/mobile/customer-management/<int:customer_pk>", methods=["GET", "DELETE"])
def mobile_manage_customer_delete(customer_pk):
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    try:
        if request.method == "DELETE":
            data = request.get_json(silent=True)
            if (not isinstance(data, dict) or data.get("confirmed") is not True
                    or not isinstance(data.get("confirmation_token"), str)
                    or not 1 <= len(data["confirmation_token"]) <= 2048
                    or not isinstance(data.get("customer_id"), str)):
                return _mobile_error("Confirm the selected customer before deleting.")
            try:
                receipt = _mobile_delete_customer_serializer().loads(
                    data["confirmation_token"], max_age=600)
                if (not isinstance(receipt, dict) or receipt.get("user_id") != admin.id
                        or receipt.get("customer_pk") != customer_pk):
                    raise ValueError("wrong receipt")
            except Exception:
                return _mobile_error("Deletion confirmation expired or changed. Review the customer again.", 409)
        result, error = _mobile_customer_delete_snapshot(admin, customer_pk)
        if error:
            return error
        customer, payments, pending, location, stops, fingerprint, preview = result
        if request.method == "GET":
            receipt = _mobile_delete_customer_serializer().dumps(
                dict(user_id=admin.id, customer_pk=customer.id, fingerprint=fingerprint))
            response = jsonify(success=True, preview=preview, confirmation_token=receipt)
            response.headers["Cache-Control"] = "no-store"
            return response, 200
        if (data["customer_id"] != customer.customer_id
                or not hmac.compare_digest(str(receipt.get("fingerprint", "")), fingerprint)):
            return _mobile_error("Deletion confirmation expired or changed. Review the customer again.", 409)
        # Stops first, since some link to payments. Preserve route headers,
        # worker accounts and all other customers, including identical IDs
        # belonging to different companies.
        for stop in stops:
            db.session.delete(stop)
        db.session.flush()
        for row in payments + pending:
            db.session.delete(row)
        if location is not None:
            db.session.delete(location)
        db.session.flush()
        db.session.delete(customer)
        db.session.commit()
        return jsonify(success=True, message="Customer and linked records deleted successfully.",
                       deleted=preview), 200
    except Exception:
        logger.exception("Mobile completed customer deletion failed")
        return _mobile_error("Could not delete customer. Reload the customer list before retrying.", 500)
    finally:
        # Roll back any failed or read-only path, and release its locks.
        db.session.rollback()


def _valid_mobile_password(password):
    return isinstance(password, str) and 8 <= len(password) <= 128 and password.strip() != ""

@app.route("/api/mobile/register", methods=["POST"])
def mobile_register():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    username, mobile, password = data.get("username"), data.get("mobile"), data.get("password")
    if not isinstance(username, str) or not 1 <= len(username.strip()) <= 100:
        return _mobile_error("Enter a username of up to 100 characters.")
    if not isinstance(mobile, str) or not re.fullmatch(r"\+?[0-9]{7,15}", mobile.strip()):
        return _mobile_error("Enter a valid mobile number, including country code if needed.")
    if not _valid_mobile_password(password):
        return _mobile_error("Use a password of 8 to 128 characters.")
    username, mobile = username.strip(), mobile.strip()
    try:
        if Admin.query.filter((Admin.username == username) | (Admin.mobile == mobile)).first():
            return _mobile_error("Username or mobile number is already registered.", 409)
        db.session.add(Admin(username=username, mobile=mobile, password=generate_password_hash(password)))
        db.session.commit()
        return jsonify({"success": True, "message": "Account created. Sign in to continue."}), 201
    except IntegrityError:
        db.session.rollback()
        return _mobile_error("Username or mobile number is already registered.", 409)
    except Exception:
        db.session.rollback()
        logger.exception("Mobile account registration failed")
        return _mobile_error("Unable to register. Try again later.", 500)

@app.route("/api/mobile/change-password", methods=["POST"])
def mobile_change_password():
    admin, error = _get_mobile_admin()
    if error:
        return _mobile_error(error, 401)
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    current, new = data.get("current_password"), data.get("new_password")
    if not isinstance(current, str) or len(current) > 128 or not _valid_mobile_password(new) or current == new:
        return _mobile_error("Enter your current password and a different new password of 8 to 128 characters.")
    try:
        locked = Admin.query.filter_by(id=admin.id).populate_existing().with_for_update().one()
        if not check_password_hash(locked.password, current):
            db.session.rollback()
            return _mobile_error("Current password is incorrect.")
        locked.password = generate_password_hash(new)
        db.session.commit()
        return jsonify({"success": True, "message": "Password changed. Sign in again."})
    except Exception:
        db.session.rollback()
        logger.exception("Mobile password change failed")
        return _mobile_error("Could not change password. Try again later.", 500)

# Operator-assisted recovery: the operator must independently verify the customer's identity.
# No email/SMS provider is assumed, and a known mobile number is not proof of identity.
def _mobile_recovery_serializer():
    return URLSafeTimedSerializer(app.config["SECRET_KEY"], salt="kara-mobile-recovery-v1")

import click

@app.cli.command("issue-mobile-recovery-code")
@click.argument("username")
def issue_mobile_recovery_code(username):
    """Issue a 15-minute code after the operator independently verifies identity."""
    admin = Admin.query.filter_by(username=username).first()
    if admin is None:
        raise click.ClickException("Account not found.")
    click.echo(_mobile_recovery_serializer().dumps({"user_id": admin.id, "pwd": _mobile_password_fingerprint(admin)}))

@app.route("/api/mobile/reset-password", methods=["POST"])
def mobile_reset_password():
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    code, password = data.get("code"), data.get("new_password")
    if not isinstance(code, str) or len(code) > 2048 or not _valid_mobile_password(password):
        return _mobile_error("Enter a valid recovery code and new password of 8 to 128 characters.")
    try:
        payload = _mobile_recovery_serializer().loads(code.strip(), max_age=900)
        admin = Admin.query.filter_by(id=int(payload["user_id"])).with_for_update().first()
        if admin is None or not hmac.compare_digest(str(payload.get("pwd", "")), _mobile_password_fingerprint(admin)):
            db.session.rollback()
            return _mobile_error("Recovery code is invalid, expired or already used.", 400)
        admin.password = generate_password_hash(password)
        db.session.commit()
        return jsonify({"success": True, "message": "Password reset. Sign in with the new password."})
    except (ValueError, KeyError, TypeError):
        db.session.rollback()
        return _mobile_error("Recovery code is invalid or expired.")
    except Exception as exc:
        from itsdangerous import BadData
        db.session.rollback()
        if isinstance(exc, BadData):
            return _mobile_error("Recovery code is invalid or expired.")
        logger.exception("Mobile password reset failed")
        return _mobile_error("Could not reset password. Try again later.", 500)


# Mobile v7.4: recovery proof created during explicit authenticated enrollment.
# Never use a mobile number alone as proof of identity.
def _trusted_reply(body, status=200):
    response = jsonify(body)
    response.status_code = status
    response.headers["Cache-Control"] = "no-store, private"
    return response


def _trusted_error(message, status=400):
    return _trusted_reply({"success": False, "message": message}, status)


@app.route("/api/mobile/trusted-recovery/enroll", methods=["POST"])
def mobile_trusted_recovery_enroll():
    admin, error = _get_mobile_admin()
    if error:
        return _trusted_error(error, 401)
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _trusted_error("Invalid request.")
    digest, current = data.get("device_digest"), data.get("current_password")
    if (data.get("confirmed") is not True or not isinstance(digest, str)
        or not re.fullmatch(r"[0-9a-f]{64}", digest)
        or not isinstance(current, str) or not 1 <= len(current) <= 128):
        return _trusted_error("Confirm trusted-device recovery using your current password.")
    try:
        # Possession of an ordinary session alone cannot enroll a recovery device.
        locked = Admin.query.filter_by(id=admin.id).with_for_update().populate_existing().first()
        if not locked or not check_password_hash(locked.password, current):
            return _trusted_error("Current password is incorrect.", 403)
        credential = MobileTrustedRecovery.query.filter_by(user_id=locked.id).with_for_update().first()
        if credential is None:
            credential = MobileTrustedRecovery(user_id=locked.id)
            db.session.add(credential)
        credential.digest = digest
        credential.password_fingerprint = _mobile_password_fingerprint(locked)
        credential.expires_at = datetime.now(timezone.utc).replace(tzinfo=None) + timedelta(days=180)
        db.session.commit()
        return _trusted_reply({"success": True, "message": "Trusted phone enabled."})
    except IntegrityError:
        db.session.rollback()
        return _trusted_error("Could not enable trusted-phone recovery. Please sign in again.", 409)
    except Exception:
        db.session.rollback()
        logger.exception("Trusted recovery enrollment failed")
        return _trusted_error("Could not enable trusted-phone recovery. Please sign in again.", 500)
    finally:
        db.session.rollback()


@app.route("/api/mobile/trusted-recovery/reset", methods=["POST"])
def mobile_trusted_recovery_reset():
    # A randomly generated 256-bit token is only decrypted after Android
    # screen-lock authentication. The database stores only its SHA-256 digest.
    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return _trusted_error("Invalid request.")
    mobile, token = data.get("mobile"), data.get("device_token")
    password, confirm = data.get("new_password"), data.get("confirm_password")
    invalid = "Trusted phone could not be verified. Use the recovery code or sign in to enable recovery again."
    if not isinstance(mobile, str) or not re.fullmatch(r"\+?[0-9]{7,15}", mobile.strip()):
        return _trusted_error("Enter a valid mobile number, including country code if needed.")
    if not _valid_mobile_password(password) or password != confirm:
        return _trusted_error("Enter matching passwords of 8 to 128 characters.")
    if not isinstance(token, str) or not re.fullmatch(r"[0-9a-f]{64}", token):
        return _trusted_error(invalid, 403)
    digest = hashlib.sha256(token.encode("ascii")).hexdigest()
    try:
        # Digest lookup (not phone lookup) avoids account enumeration.
        candidate = MobileTrustedRecovery.query.filter_by(digest=digest).first()
        if candidate is None:
            return _trusted_error(invalid, 403)
        user_id = candidate.user_id
        # Same lock order as enrollment and ordinary password changes.
        admin = Admin.query.filter_by(id=user_id).with_for_update().populate_existing().first()
        credential = MobileTrustedRecovery.query.filter_by(user_id=user_id).with_for_update().populate_existing().first()
        if (not admin or not credential or not hmac.compare_digest(credential.digest, digest)
            or credential.expires_at <= datetime.now(timezone.utc).replace(tzinfo=None)
            or not hmac.compare_digest(credential.password_fingerprint, _mobile_password_fingerprint(admin))
            or not hmac.compare_digest(str(admin.mobile).strip().encode(), mobile.strip().encode())):
            return _trusted_error(invalid, 403)
        # Password update and single-use token consumption are one transaction.
        admin.password = generate_password_hash(password)
        db.session.delete(credential)
        db.session.commit()
        return _trusted_reply({"success": True, "message": "Password reset. Sign in with the new password."})
    except Exception:
        db.session.rollback()
        logger.exception("Trusted recovery reset failed")
        return _trusted_error("Could not reset password. Try again later.", 500)
    finally:
        db.session.rollback()


# ==========================
# OWNER-ONLY ACCOUNT RECOVERY (v7.2)
# ==========================
# No ordinary admin, worker, or web cookie can authorize these routes.
# Configure only the SHA-256 digest of a client-generated 256-bit random key.
# The raw owner key never belongs in the APK, repo, database, or server logs.
_OWNER_SESSION_SECONDS = 600
_OWNER_PREVIEW_SECONDS = 120

def _owner_key_digest():
    value = os.getenv("KARA_OWNER_KEY_SHA256", "").strip().lower()
    return value if re.fullmatch(r"[0-9a-f]{64}", value) else None

def _owner_reply(body, status=200):
    response = jsonify(body)
    response.status_code = status
    response.headers["Cache-Control"] = "no-store, private"
    response.headers["Pragma"] = "no-cache"
    return response

def _owner_fail(message, status):
    return _owner_reply({"success": False, "message": message}, status)

def _owner_session_serializer():
    return URLSafeTimedSerializer(app.config["SECRET_KEY"], salt="kara-owner-session-v1")

def _owner_preview_serializer():
    return URLSafeTimedSerializer(app.config["SECRET_KEY"], salt="kara-owner-recovery-preview-v1")

def _owner_session():
    digest = _owner_key_digest()
    if not digest:
        return None, _owner_fail("Owner console is not configured.", 403)
    header = request.headers.get("Authorization", "")
    if not header.startswith("Bearer ") or len(header) > 2055:
        return None, _owner_fail("Owner session expired. Unlock the console again.", 401)
    try:
        data = _owner_session_serializer().loads(header[7:].strip(), max_age=_OWNER_SESSION_SECONDS)
        if (not isinstance(data, dict) or data.get("role") != "owner-recovery"
                or not hmac.compare_digest(str(data.get("key", "")), digest)
                or not re.fullmatch(r"[0-9a-f]{32}", str(data.get("session", "")))):
            raise ValueError("Invalid owner session")
        return data, None
    except Exception:
        return None, _owner_fail("Owner session expired. Unlock the console again.", 401)

def _owner_json():
    # These operations contain only small JSON payloads. Do not parse large
    # uploads or accept query parameters / a browser's standard login cookie.
    if request.content_length is None or request.content_length > 8192:
        return None
    value = request.get_json(silent=True)
    return value if isinstance(value, dict) else None

def _owner_mobile_digits(value):
    if not isinstance(value, str) or not re.fullmatch(r"\+?[0-9 ()-]{7,20}", value.strip()):
        return None
    digits = re.sub(r"[^0-9]", "", value)
    return digits if 7 <= len(digits) <= 15 else None

def _owner_identity_fingerprint(admin):
    # Include the identity fields in a private keyed digest to invalidate a
    # preview if either account detail changes, without embedding the mobile.
    data = f"{admin.id}\0{admin.username}\0{admin.mobile}".encode("utf-8")
    return hmac.new(app.config["SECRET_KEY"].encode("utf-8"), data, hashlib.sha256).hexdigest()

@app.route("/api/mobile/owner/login", methods=["POST"])
def mobile_owner_login():
    digest = _owner_key_digest()
    if not digest:
        return _owner_fail("Owner console is not configured.", 403)
    data = _owner_json()
    key = data.get("owner_key") if data else None
    if not isinstance(key, str) or not re.fullmatch(r"[0-9a-f]{64}", key):
        return _owner_fail("Invalid owner access key.", 401)
    supplied = hashlib.sha256(key.encode("ascii")).hexdigest()
    if not hmac.compare_digest(supplied, digest):
        return _owner_fail("Invalid owner access key.", 401)
    token = _owner_session_serializer().dumps({
        "role": "owner-recovery", "key": digest, "session": secrets.token_hex(16),
    })
    logger.info("Owner recovery console unlocked")
    return _owner_reply({"success": True, "owner_token": token, "expires_in": _OWNER_SESSION_SECONDS})

@app.route("/api/mobile/owner/recovery-preview", methods=["POST"])
def mobile_owner_recovery_preview():
    owner, error = _owner_session()
    if error is not None:
        return error
    data = _owner_json()
    username = data.get("username") if data else None
    mobile = _owner_mobile_digits(data.get("mobile")) if data else None
    if not isinstance(username, str) or not 1 <= len(username.strip()) <= 100 or mobile is None:
        return _owner_fail("Enter the exact username and registered mobile number.", 400)
    username = username.strip()
    try:
        admin = Admin.query.filter_by(username=username).first()
        # Only authenticated owners can reach this lookup. A full matching
        # number is required, not merely a suffix. No broad account listing.
        if admin is None or not hmac.compare_digest(_owner_mobile_digits(admin.mobile) or "", mobile):
            return _owner_fail("Account details did not match.", 404)
        preview = _owner_preview_serializer().dumps({
            "user_id": admin.id, "pwd": _mobile_password_fingerprint(admin),
            "identity": _owner_identity_fingerprint(admin),
            "session": owner["session"], "key": owner["key"],
        })
        return _owner_reply({
            "success": True, "username": admin.username,
            "masked_mobile": "••••" + mobile[-4:], "preview_token": preview,
            "expires_in": _OWNER_PREVIEW_SECONDS,
        })
    except Exception:
        db.session.rollback()
        logger.error("Owner recovery preview failed")
        return _owner_fail("Could not verify account. Please try again.", 500)

@app.route("/api/mobile/owner/recovery-issue", methods=["POST"])
def mobile_owner_recovery_issue():
    owner, error = _owner_session()
    if error is not None:
        return error
    data = _owner_json()
    token = data.get("preview_token") if data else None
    if not isinstance(token, str) or len(token) > 2048 or data.get("identity_verified") is not True:
        return _owner_fail("Confirm that you have independently verified the client's identity.", 400)
    try:
        preview = _owner_preview_serializer().loads(token, max_age=_OWNER_PREVIEW_SECONDS)
        if (not isinstance(preview, dict)
                or not hmac.compare_digest(str(preview.get("session", "")), owner["session"])
                or not hmac.compare_digest(str(preview.get("key", "")), owner["key"])):
            raise ValueError("Wrong session")
        uid = int(preview["user_id"])
    except Exception:
        return _owner_fail("Account verification expired. Verify the account again.", 409)
    try:
        admin = Admin.query.filter_by(id=uid).populate_existing().with_for_update().first()
        if (admin is None
                or not hmac.compare_digest(str(preview.get("pwd", "")), _mobile_password_fingerprint(admin))
                or not hmac.compare_digest(str(preview.get("identity", "")), _owner_identity_fingerprint(admin))):
            db.session.rollback()
            return _owner_fail("Account details changed. Verify the account again.", 409)
        # The ordinary reset endpoint consumes this existing recovery format.
        # Issuing the code does not change any password or any financial record.
        code = _mobile_recovery_serializer().dumps({
            "user_id": admin.id, "pwd": _mobile_password_fingerprint(admin),
            "nonce": secrets.token_hex(16),
        })
        username = admin.username
        db.session.rollback()   # release the read lock; absolutely no write
        logger.info("Owner recovery code issued for account_id=%d", uid)
        return _owner_reply({"success": True, "username": username, "recovery_code": code, "expires_in": 900})
    except Exception:
        db.session.rollback()
        logger.error("Owner recovery issuance failed")
        return _owner_fail("Could not issue recovery code. Please try again.", 500)


@app.route("/api/mobile/dashboard", methods=["GET"])
def mobile_dashboard():
    admin, error = _get_mobile_admin()
    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    from sqlalchemy import func

    working_date = request.args.get(
        "date",
        datetime.now().strftime("%Y-%m-%d"),
    ).strip()

    try:
        if datetime.strptime(working_date, "%Y-%m-%d").strftime("%Y-%m-%d") != working_date:
            raise ValueError()
    except ValueError:
        return _mobile_error("Invalid working date.")
    current_month = working_date[:7]
    customers = Customer.query.filter_by(user_id=admin.id).all()

    total_customers = len(customers)
    active_customers = sum(1 for customer in customers if customer.status == "Active")
    closed_customers = sum(1 for customer in customers if customer.status == "Closed")
    total_loan = sum(customer.loan_amount or 0 for customer in customers)
    total_paid = sum(customer.total_paid or 0 for customer in customers)
    total_balance = sum(customer.remaining_balance or 0 for customer in customers)

    today_collection = db.session.query(
        func.coalesce(func.sum(Payment.amount), 0)
    ).filter(
        Payment.user_id == admin.id,
        Payment.payment_date == working_date,
    ).scalar() or 0

    month_collection = db.session.query(
        func.coalesce(func.sum(Payment.amount), 0)
    ).filter(
        Payment.user_id == admin.id,
        Payment.payment_date.like(f"{current_month}%"),
    ).scalar() or 0

    today_payments = db.session.query(
        Payment.customer_id,
        func.coalesce(func.sum(Payment.amount), 0),
    ).filter(
        Payment.user_id == admin.id,
        Payment.payment_date == working_date,
    ).group_by(Payment.customer_id).all()

    paid_by_customer = {
        customer_id: float(amount or 0)
        for customer_id, amount in today_payments
    }

    today_due = sum(
        max(
            0,
            float(customer.daily_due or 0)
            - paid_by_customer.get(customer.customer_id, 0),
        )
        for customer in customers
        if customer.status == "Active"
    )

    return jsonify({
        "success": True,
        "workingDate": working_date,
        "company_name": _mobile_company_json(CompanySettings.query.filter_by(user_id=admin.id).order_by(CompanySettings.id).first())["company_name"],
        "user": {
            "id": admin.id,
            "username": admin.username,
            "mobile": admin.mobile,
        },
        "stats": {
            "totalCustomers": total_customers,
            "activeCustomers": active_customers,
            "closedCustomers": closed_customers,
            "totalLoan": float(total_loan),
            "totalPaid": float(total_paid),
            "totalBalance": float(total_balance),
            "todayCollection": float(today_collection),
            "monthCollection": float(month_collection),
            "todayDue": float(today_due),
        },
    }), 200


# ==========================
# MOBILE CUSTOMER REGISTRATION API
# ==========================

@app.route("/api/mobile/customers", methods=["POST"])
def mobile_add_customer():
    admin, error = _get_mobile_admin()
    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    data = request.get_json(silent=True) or {}
    if not isinstance(data, dict):
        return _mobile_error("A valid JSON request body is required.")
    pin_values = None
    if "location" in data:
        try:
            pin_values = _mobile_location_values(data["location"])
        except ValueError as exc:
            return _mobile_error(str(exc))

    customer_id = str(data.get("customer_id", "")).strip()
    name = str(data.get("name", "")).strip()
    mobile = str(data.get("mobile", "")).strip()
    address = str(data.get("address", "")).strip()
    start_date = str(data.get("start_date", "")).strip()
    end_date = str(data.get("end_date", "")).strip()

    if not customer_id:
        return jsonify({
            "success": False,
            "message": "Customer ID is required.",
        }), 400

    if not name:
        return jsonify({
            "success": False,
            "message": "Customer name is required.",
        }), 400

    try:
        loan_amount = float(data.get("loan_amount", 0))
        daily_due = float(data.get("daily_due", 0))
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Loan Amount and Daily Due must be valid numbers.",
        }), 400

    if loan_amount < 0 or daily_due < 0:
        return jsonify({
            "success": False,
            "message": "Loan Amount and Daily Due cannot be negative.",
        }), 400

    existing = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=admin.id,
    ).first()

    if existing:
        return jsonify({
            "success": False,
            "message": f"Customer ID '{customer_id}' already exists.",
        }), 409

    if not end_date and start_date:
        try:
            start_dt = datetime.strptime(start_date, "%Y-%m-%d")

            # Keep the web application's existing rule:
            # the default loan term is exactly 3 calendar months.
            month = start_dt.month - 1 + 3
            year = start_dt.year + month // 12
            month = month % 12 + 1

            days_in_month = [
                31,
                29 if year % 4 == 0 and (
                    year % 100 != 0 or year % 400 == 0
                ) else 28,
                31, 30, 31, 30, 31, 31, 30, 31, 30, 31,
            ]

            day = min(start_dt.day, days_in_month[month - 1])
            end_dt = start_dt.replace(
                year=year,
                month=month,
                day=day,
            )
            end_date = end_dt.strftime("%Y-%m-%d")

        except ValueError:
            end_date = ""

    customer = Customer(
        customer_id=customer_id,
        name=name,
        mobile=mobile,
        address=address,
        loan_amount=loan_amount,
        daily_due=daily_due,
        total_paid=0,
        remaining_balance=loan_amount,
        status="Active",
        start_date=start_date,
        end_date=end_date,
        user_id=admin.id,
    )

    try:
        db.session.add(customer)
        if pin_values is not None:
            db.session.flush()
            db.session.add(MobileCustomerLocation(customer_pk=customer.id, **pin_values))
        db.session.commit()

    except IntegrityError:
        db.session.rollback()
        return jsonify({
            "success": False,
            "message": f"Customer ID '{customer_id}' already exists.",
        }), 409

    except Exception:
        db.session.rollback()
        logger.exception("Error adding customer through mobile API.")
        return jsonify({
            "success": False,
            "message": "Could not add the customer. Please try again.",
        }), 500

    return jsonify({
        "success": True,
        "message": "Customer added successfully.",
        "customer": {
            "id": customer.id,
            "customer_id": customer.customer_id,
            "name": customer.name,
            "mobile": customer.mobile or "",
            "address": customer.address or "",
            "loan_amount": float(customer.loan_amount or 0),
            "daily_due": float(customer.daily_due or 0),
            "total_paid": float(customer.total_paid or 0),
            "remaining_balance": float(customer.remaining_balance or 0),
            "status": customer.status or "Active",
            "start_date": customer.start_date or "",
            "end_date": customer.end_date or "",
        },
    }), 201



# ==========================
# MOBILE EDIT CUSTOMER API
# ==========================

@app.route("/api/mobile/customers/<customer_id>", methods=["GET", "PUT"])
def mobile_edit_customer(customer_id):
    """Fetch or update one customer belonging to the authenticated admin."""
    admin, error = _get_mobile_admin()
    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    customer = Customer.query.filter_by(
        customer_id=customer_id.strip(),
        user_id=admin.id,
    ).first()

    if not customer:
        return jsonify({
            "success": False,
            "message": "Customer not found.",
        }), 404

    if request.method == "GET":
        return jsonify({
            "success": True,
            "customer": {
                "customer_id": customer.customer_id,
                "name": customer.name or "",
                "mobile": customer.mobile or "",
                "address": customer.address or "",
                "loan_amount": float(customer.loan_amount or 0),
                "daily_due": float(customer.daily_due or 0),
                "total_paid": float(customer.total_paid or 0),
                "remaining_balance": float(customer.remaining_balance or 0),
                "status": customer.status or "Active",
                "start_date": customer.start_date or "",
                "end_date": customer.end_date or "",
            },
        }), 200

    data = request.get_json(silent=True)
    if not isinstance(data, dict):
        return jsonify({
            "success": False,
            "message": "A valid JSON request body is required.",
        }), 400

    name = str(data.get("name", "")).strip()
    mobile = str(data.get("mobile", "")).strip()
    address = str(data.get("address", "")).strip()

    if not name:
        return jsonify({
            "success": False,
            "message": "Customer name is required.",
        }), 400

    if len(name) > 200:
        return jsonify({
            "success": False,
            "message": "Customer name cannot exceed 200 characters.",
        }), 400

    if len(mobile) > 20:
        return jsonify({
            "success": False,
            "message": "Mobile number cannot exceed 20 characters.",
        }), 400

    try:
        loan_amount = float(data.get("loan_amount"))
        daily_due = float(data.get("daily_due"))
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Loan Amount and Daily Due must be valid numbers.",
        }), 400

    # Reject NaN and infinity as well as negative values.
    import math
    if (
        not math.isfinite(loan_amount)
        or not math.isfinite(daily_due)
        or loan_amount < 0
        or daily_due < 0
    ):
        return jsonify({
            "success": False,
            "message": "Loan Amount and Daily Due must be finite, non-negative numbers.",
        }), 400

    # Lock the row while recalculating the balance so concurrent payment
    # updates cannot silently overwrite the customer's latest balance.
    try:
        customer = Customer.query.filter_by(
            customer_id=customer_id.strip(),
            user_id=admin.id,
        ).with_for_update().first()

        if not customer:
            db.session.rollback()
            return jsonify({
                "success": False,
                "message": "Customer not found.",
            }), 404

        customer.name = name
        customer.mobile = mobile
        customer.address = address
        customer.loan_amount = loan_amount
        customer.daily_due = daily_due

        # Preserve the existing web application's balance/status rule.
        total_paid = float(customer.total_paid or 0)
        calculated_balance = loan_amount - total_paid
        if calculated_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.remaining_balance = calculated_balance
            customer.status = "Active"

        # end_date is optional; omission leaves the existing value unchanged.
        if "end_date" in data:
            customer.end_date = str(data.get("end_date") or "").strip()

        db.session.commit()

    except Exception:
        db.session.rollback()
        logger.exception(
            "Error updating customer %s through mobile API.",
            customer_id,
        )
        return jsonify({
            "success": False,
            "message": "Could not update the customer. Please try again.",
        }), 500

    return jsonify({
        "success": True,
        "message": "Customer updated successfully.",
        "customer": {
            "customer_id": customer.customer_id,
            "name": customer.name or "",
            "mobile": customer.mobile or "",
            "address": customer.address or "",
            "loan_amount": float(customer.loan_amount or 0),
            "daily_due": float(customer.daily_due or 0),
            "total_paid": float(customer.total_paid or 0),
            "remaining_balance": float(customer.remaining_balance or 0),
            "status": customer.status or "Active",
            "start_date": customer.start_date or "",
            "end_date": customer.end_date or "",
        },
    }), 200


# ==========================
# MOBILE CUSTOMER AMOUNT UPDATE API
# ==========================

@app.route("/api/mobile/customer-amount-update/lookup", methods=["POST"])
def mobile_customer_amount_lookup():
    admin, error = _get_mobile_admin()
    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    working_date = str(data.get("working_date", "")).strip()

    if not customer_id:
        return jsonify({
            "success": False,
            "message": "Customer registration number is required.",
        }), 400

    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=admin.id,
    ).first()

    if not customer:
        return jsonify({
            "success": False,
            "message": "Customer not found. Please check the registration number.",
        }), 404

    already_collected = False

    if working_date:
        try:
            datetime.strptime(working_date, "%Y-%m-%d")
        except (ValueError, TypeError):
            return jsonify({
                "success": False,
                "message": "Invalid Working Date.",
            }), 400

        already_collected = Payment.query.filter_by(
            customer_id=customer.customer_id,
            payment_date=working_date,
            user_id=admin.id,
        ).first() is not None

    overdue_days = 0

    try:
        daily_due = float(customer.daily_due or 0)

        if customer.start_date and daily_due > 0:
            start = datetime.strptime(
                str(customer.start_date),
                "%Y-%m-%d",
            )

            today = datetime.now().replace(
                hour=0,
                minute=0,
                second=0,
                microsecond=0,
            )

            if today < start:
                days_passed = 0
            else:
                days_passed = (today - start).days + 1

            expected_paid = daily_due * days_passed
            overdue_amount = expected_paid - float(
                customer.total_paid or 0
            )

            if overdue_amount > 0:
                overdue_days = int(
                    overdue_amount // daily_due
                )

    except (ValueError, TypeError):
        overdue_days = 0

    return jsonify({
        "success": True,
        "customer": {
            "id": customer.id,
            "customer_id": customer.customer_id,
            "name": customer.name or "",
            "daily_due": float(customer.daily_due or 0),
            "remaining_balance": float(
                customer.remaining_balance or 0
            ),
            "status": customer.status or "Active",
            "overdue_days": overdue_days,
            "already_collected": already_collected,
        },
    }), 200


@app.route("/api/mobile/customer-amount-update", methods=["POST"])
def mobile_customer_amount_update():
    admin, error = _get_mobile_admin()
    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    payment_date = str(data.get("payment_date", "")).strip()
    raw_amount = data.get("amount", "")

    if not customer_id:
        return jsonify({
            "success": False,
            "message": "Customer registration number is required.",
        }), 400

    if not payment_date:
        return jsonify({
            "success": False,
            "message": "Working Date is required.",
        }), 400

    try:
        datetime.strptime(payment_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Invalid Working Date.",
        }), 400

    try:
        amount = float(raw_amount)
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Please enter a valid amount.",
        }), 400

    if not math.isfinite(amount) or amount <= 0:
        return jsonify({
            "success": False,
            "message": "Amount must be greater than zero.",
        }), 400

    try:
        customer = Customer.query.filter_by(
            customer_id=customer_id,
            user_id=admin.id,
        ).with_for_update().first()

        if not customer:
            db.session.rollback()
            return jsonify({
                "success": False,
                "message": "Customer not found. Please check the registration number.",
            }), 404

        existing_payment = Payment.query.filter_by(
            customer_id=customer.customer_id,
            payment_date=payment_date,
            user_id=admin.id,
        ).with_for_update().first()

        if existing_payment:
            db.session.rollback()
            return jsonify({
                "success": False,
                "message": (
                    f"{customer.customer_id} has already been "
                    "collected for this date."
                ),
            }), 409

        if not math.isfinite(float(customer.remaining_balance or 0)) or amount > float(customer.remaining_balance or 0) + 0.005:
            db.session.rollback()
            return _mobile_error("Amount exceeds the customer remaining balance.")

        payment = Payment(
            customer_id=customer.customer_id,
            payment_date=payment_date,
            amount=amount,
            user_id=admin.id,
        )

        db.session.add(payment)

        customer.total_paid = (
            float(customer.total_paid or 0) + amount
        )

        customer.remaining_balance = (
            float(customer.loan_amount or 0)
            - customer.total_paid
        )

        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

        db.session.commit()

    except Exception:
        db.session.rollback()
        logger.exception(
            "Error saving collection through mobile API."
        )
        return jsonify({
            "success": False,
            "message": "Something went wrong while saving. Please try again.",
        }), 500

    return jsonify({
        "success": True,
        "message": "Collection saved successfully.",
        "payment": {
            "id": payment.id,
            "customer_id": payment.customer_id,
            "payment_date": payment.payment_date,
            "amount": float(payment.amount or 0),
        },
        "customer": {
            "customer_id": customer.customer_id,
            "total_paid": float(customer.total_paid or 0),
            "remaining_balance": float(
                customer.remaining_balance or 0
            ),
            "status": customer.status or "Active",
        },
    }), 201

# ==========================
# MOBILE CUSTOMER AMOUNT UPDATE - DELETE / REVERSE
# ==========================

@app.route("/api/mobile/customer-amount-update", methods=["DELETE"])
def mobile_customer_amount_delete():
    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    data = request.get_json(silent=True) or {}

    customer_id = str(data.get("customer_id", "")).strip()
    payment_date = str(data.get("payment_date", "")).strip()

    if not customer_id:
        return jsonify({
            "success": False,
            "message": "Customer registration number is required.",
        }), 400

    if not payment_date:
        return jsonify({
            "success": False,
            "message": "Payment Date is required.",
        }), 400

    try:
        datetime.strptime(payment_date, "%Y-%m-%d")
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Invalid Payment Date.",
        }), 400

    try:
        customer = Customer.query.filter_by(
            customer_id=customer_id,
            user_id=admin.id,
        ).with_for_update().first()

        if not customer:
            db.session.rollback()
            return jsonify({
                "success": False,
                "message": (
                    "Customer not found. "
                    "Please check the registration number."
                ),
            }), 404

        payment = Payment.query.filter_by(
            customer_id=customer.customer_id,
            payment_date=payment_date,
            user_id=admin.id,
        ).first()

        if not payment:
            db.session.rollback()
            return jsonify({
                "success": False,
                "message": (
                    "No collection was found for this "
                    "customer on this date."
                ),
            }), 404

        deleted_amount = float(payment.amount or 0)

        db.session.delete(payment)
        db.session.flush()

        from sqlalchemy import func

        recalculated_total_paid = db.session.query(
            func.coalesce(func.sum(Payment.amount), 0)
        ).filter(
            Payment.customer_id == customer.customer_id,
            Payment.user_id == admin.id,
        ).scalar() or 0

        customer.total_paid = float(recalculated_total_paid)
        customer.remaining_balance = (
            float(customer.loan_amount or 0)
            - customer.total_paid
        )

        if customer.remaining_balance <= 0:
            customer.remaining_balance = 0
            customer.status = "Closed"
        else:
            customer.status = "Active"

        db.session.commit()

    except Exception:
        db.session.rollback()
        logger.exception(
            "Error deleting collection through mobile API."
        )
        return jsonify({
            "success": False,
            "message": (
                "Something went wrong while deleting "
                "the collection. Please try again."
            ),
        }), 500

    return jsonify({
        "success": True,
        "message": (
            "Collection deleted and customer balance "
            "restored successfully."
        ),
        "payment": {
            "id": payment.id,
            "customer_id": customer.customer_id,
            "payment_date": payment_date,
            "amount": deleted_amount,
        },
        "customer": {
            "customer_id": customer.customer_id,
            "total_paid": float(customer.total_paid or 0),
            "remaining_balance": float(
                customer.remaining_balance or 0
            ),
            "status": customer.status or "Active",
        },
    }), 200



# ==========================
# MOBILE DAILY REPORT API
# ==========================

@app.route("/api/mobile/daily-report", methods=["GET"])
def mobile_daily_report():
    """
    Return the daily collection report for the authenticated
    mobile application user.

    Query parameter:
        date=YYYY-MM-DD

    If date is not supplied, today's date is used.
    """

    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    selected_date = request.args.get(
        "date",
        datetime.now().strftime("%Y-%m-%d")
    ).strip()

    try:
        selected_date = datetime.strptime(
            selected_date,
            "%Y-%m-%d"
        ).strftime("%Y-%m-%d")

    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Invalid date. Use YYYY-MM-DD.",
        }), 400

    payments = Payment.query.filter_by(
        payment_date=selected_date,
        user_id=admin.id
    ).order_by(
        Payment.id.asc()
    ).all()

    total_collection = sum(
        float(payment.amount or 0)
        for payment in payments
    )

    payment_items = []

    for index, payment in enumerate(
        payments,
        start=1
    ):
        payment_items.append({
            "no": index,
            "id": payment.id,
            "payment_date": payment.payment_date,
            "customer_id": payment.customer_id,
            "amount": float(payment.amount or 0),
        })

    return jsonify({
        "success": True,
        "date": selected_date,
        "payments": payment_items,
        "total_collection": total_collection,
        "transaction_count": len(payment_items),
    }), 200


# ==========================
# ==========================
# MOBILE PENDING REPORT API
# ==========================

@app.route("/api/mobile/pending-report", methods=["GET"])
def mobile_pending_report():
    """Return customers with a positive remaining balance for the mobile app."""

    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    customers = Customer.query.filter(
        Customer.remaining_balance > 0,
        Customer.user_id == admin.id,
    ).order_by(
        Customer.customer_id.asc()
    ).all()

    total_pending = sum(
        float(customer.remaining_balance or 0)
        for customer in customers
    )

    return jsonify({
        "success": True,
        "customers": [
            {
                "customer_id": customer.customer_id,
                "name": customer.name or "",
                "mobile": customer.mobile or "",
                "loan_amount": float(customer.loan_amount or 0),
                "total_paid": float(customer.total_paid or 0),
                "remaining_balance": float(
                    customer.remaining_balance or 0
                ),
            }
            for customer in customers
        ],
        "total_pending": total_pending,
        "customer_count": len(customers),
    }), 200


# MOBILE COLLECTION SHEET API
# ==========================

@app.route("/api/mobile/collection-sheet", methods=["GET"])
def mobile_collection_sheet():
    """Return the monthly collection matrix for the authenticated user."""
    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    selected_month = request.args.get(
        "month",
        datetime.now().strftime("%Y-%m"),
    ).strip()

    try:
        selected_month = datetime.strptime(
            selected_month,
            "%Y-%m",
        ).strftime("%Y-%m")
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Invalid month. Use YYYY-MM format.",
        }), 400

    from collections import defaultdict
    from sqlalchemy import func, cast, Integer

    customers = Customer.query.filter_by(
        user_id=admin.id
    ).all()
    customers = _sort_customers(customers)

    # The web sheet displays one amount per customer/day. If multiple
    # payments exist for the same customer on the same date, sum them.
    day_expr = cast(
        func.substr(Payment.payment_date, 9, 2),
        Integer,
    )

    payment_query = (
        db.session.query(
            Payment.customer_id,
            day_expr.label("day"),
            func.sum(Payment.amount).label("day_total"),
        )
        .filter(
            Payment.user_id == admin.id,
            Payment.payment_date.like(f"{selected_month}%"),
        )
        .group_by(
            Payment.customer_id,
            day_expr,
        )
    )

    payments_by_customer = defaultdict(dict)
    day_totals = {
        day: 0.0
        for day in range(1, 32)
    }

    month_collection = 0.0

    for customer_id, day, day_total in payment_query.yield_per(500):
        if day is None or not 1 <= int(day) <= 31:
            continue

        amount = float(day_total or 0)
        day = int(day)

        payments_by_customer[customer_id][day] = amount
        day_totals[day] += amount
        month_collection += amount

    customer_rows = []

    for customer in customers:
        cust_days = payments_by_customer.get(
            customer.customer_id,
            {},
        )

        month_total = float(
            sum(cust_days.values())
        )

        customer_rows.append({
            "customer_id": customer.customer_id,
            "name": customer.name or "",
            "loan_amount": float(
                customer.loan_amount or 0
            ),
            "daily_due": float(
                customer.daily_due or 0
            ),
            "days": {
                str(day): (
                    float(cust_days[day])
                    if day in cust_days
                    else None
                )
                for day in range(1, 32)
            },
            "month_total": month_total,
            "total_paid": float(
                customer.total_paid or 0
            ),
            "remaining_balance": float(
                customer.remaining_balance or 0
            ),
            "status": customer.status or "Active",
        })

    total_paid_all = float(
        sum(
            customer.total_paid or 0
            for customer in customers
        )
    )

    total_balance_all = float(
        sum(
            customer.remaining_balance or 0
            for customer in customers
        )
    )

    return jsonify({
        "success": True,
        "month": selected_month,
        "days": list(range(1, 32)),
        "customers": customer_rows,
        "day_totals": {
            str(day): float(day_totals[day])
            for day in range(1, 32)
        },
        "month_collection": float(month_collection),
        "total_paid_all": total_paid_all,
        "total_balance_all": total_balance_all,
        "customer_count": len(customer_rows),
    }), 200


# ==========================
# MOBILE MONTHLY COLLECTION SHEET PDF API
# ==========================

@app.route("/api/mobile/collection-sheet-pdf", methods=["GET"])
def mobile_collection_sheet_pdf():
    """Generate the monthly collection sheet PDF for the logged-in mobile user."""
    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    selected_month = request.args.get(
        "month",
        datetime.now().strftime("%Y-%m"),
    ).strip()

    try:
        selected_month = datetime.strptime(
            selected_month,
            "%Y-%m",
        ).strftime("%Y-%m")
    except (ValueError, TypeError):
        return jsonify({
            "success": False,
            "message": "Invalid month. Use YYYY-MM format.",
        }), 400

    try:
        from collections import defaultdict
        from sqlalchemy import func, cast, Integer
        from reportlab.platypus import (
            SimpleDocTemplate,
            Paragraph,
            Spacer,
            Table,
            TableStyle,
        )
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A3, landscape
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_CENTER

        customers = Customer.query.filter_by(
            user_id=admin.id
        ).all()
        customers = _sort_customers(customers)

        day_expr = cast(
            func.substr(Payment.payment_date, 9, 2),
            Integer,
        )

        payment_query = (
            db.session.query(
                Payment.customer_id,
                day_expr.label("day"),
                func.sum(Payment.amount).label("day_total"),
            )
            .filter(
                Payment.user_id == admin.id,
                Payment.payment_date.like(f"{selected_month}%"),
            )
            .group_by(
                Payment.customer_id,
                day_expr,
            )
        )

        payments_by_customer = defaultdict(dict)
        day_totals = {
            day: 0.0
            for day in range(1, 32)
        }
        month_collection = 0.0

        for customer_id, day, day_total in payment_query.yield_per(500):
            if day is None or not 1 <= int(day) <= 31:
                continue

            amount = float(day_total or 0)
            day = int(day)

            payments_by_customer[
                customer_id
            ][day] = amount

            day_totals[day] += amount
            month_collection += amount

        _register_pdf_fonts()

        _, latin_font, bold_font, _ = _register_pdf_fonts()

        buffer = io.BytesIO()

        doc = SimpleDocTemplate(
            buffer,
            pagesize=landscape(A3),
            rightMargin=18,
            leftMargin=18,
            topMargin=18,
            bottomMargin=18,
            title=f"Monthly Collection Sheet - {selected_month}",
            author="Finance Collection Management System",
        )

        styles = getSampleStyleSheet()

        normal_style = ParagraphStyle(
            "MobileCollectionNormal",
            parent=styles["Normal"],
            fontName=latin_font,
            fontSize=7,
            leading=8,
            alignment=TA_CENTER,
        )

        header_style = ParagraphStyle(
            "MobileCollectionHeader",
            parent=normal_style,
            fontName=bold_font,
            fontSize=7,
            leading=8,
            alignment=TA_CENTER,
        )

        title_style = ParagraphStyle(
            "MobileCollectionTitle",
            parent=normal_style,
            fontName=bold_font,
            fontSize=15,
            leading=18,
            alignment=TA_CENTER,
        )

        small_style = ParagraphStyle(
            "MobileCollectionSmall",
            parent=normal_style,
            fontSize=7,
            leading=8,
            alignment=TA_CENTER,
        )

        elements = []

        company = {
            "company_name": "",
            "address": "",
            "phone": "",
        }

        try:
            settings = CompanySettings.query.filter_by(
                user_id=admin.id
            ).first()

            if settings:
                company = {
                    "company_name": (
                        settings.company_name or ""
                    ).strip(),
                    "address": (
                        settings.address or ""
                    ).strip(),
                    "phone": (
                        settings.phone or ""
                    ).strip(),
                }
        except Exception:
            logger.exception(
                "Could not load company settings for collection sheet PDF."
            )

        if company["company_name"]:
            company_style = ParagraphStyle(
                "MobileCollectionCompany",
                parent=normal_style,
                fontName=bold_font,
                fontSize=16,
                leading=19,
                alignment=TA_CENTER,
                spaceAfter=3,
            )
            elements.append(
                Paragraph(
                    _pdf_text(company["company_name"]),
                    company_style,
                )
            )

        contact_parts = [
            value
            for value in (
                company["address"],
                company["phone"],
            )
            if value
        ]

        if contact_parts:
            contact_style = ParagraphStyle(
                "MobileCollectionContact",
                parent=normal_style,
                fontSize=8,
                leading=10,
                alignment=TA_CENTER,
                spaceAfter=5,
            )
            elements.append(
                Paragraph(
                    _pdf_text(" | ".join(contact_parts)),
                    contact_style,
                )
            )

        elements.append(
            Paragraph(
                _pdf_text(
                    f"Monthly Collection Sheet - {selected_month}"
                ),
                title_style,
            )
        )
        elements.append(Spacer(1, 8))

        def money(value):
            return f"{float(value or 0):,.2f}"

        headers = [
            "ID",
            "Name",
            "Loan",
        ]

        headers.extend(
            str(day)
            for day in range(1, 32)
        )

        headers.extend([
            "Month Total",
            "Total Paid",
            "Balance",
            "Status",
        ])

        table_data = [
            [
                Paragraph(
                    _pdf_text(header),
                    header_style,
                )
                for header in headers
            ]
        ]

        for customer in customers:
            cust_days = payments_by_customer.get(
                customer.customer_id,
                {},
            )

            month_total = float(
                sum(cust_days.values())
            )

            row = [
                Paragraph(
                    _pdf_text(
                        customer.customer_id or ""
                    ),
                    normal_style,
                ),
                Paragraph(
                    _pdf_text(
                        customer.name or ""
                    ),
                    normal_style,
                ),
                Paragraph(
                    _pdf_text(
                        money(customer.loan_amount)
                    ),
                    normal_style,
                ),
            ]

            for day in range(1, 32):
                value = cust_days.get(day)

                row.append(
                    Paragraph(
                        _pdf_text(
                            money(value)
                            if value is not None
                            else "-"
                        ),
                        small_style,
                    )
                )

            row.extend([
                Paragraph(
                    _pdf_text(
                        money(month_total)
                    ),
                    normal_style,
                ),
                Paragraph(
                    _pdf_text(
                        money(customer.total_paid)
                    ),
                    normal_style,
                ),
                Paragraph(
                    _pdf_text(
                        money(
                            customer.remaining_balance
                        )
                    ),
                    normal_style,
                ),
                Paragraph(
                    _pdf_text(
                        customer.status or "Active"
                    ),
                    normal_style,
                ),
            ])

            table_data.append(row)

        total_paid_all = float(
            sum(
                customer.total_paid or 0
                for customer in customers
            )
        )

        total_balance_all = float(
            sum(
                customer.remaining_balance or 0
                for customer in customers
            )
        )

        total_row = [
            Paragraph(
                _pdf_text(""),
                header_style,
            ),
            Paragraph(
                _pdf_text("DAY TOTAL"),
                header_style,
            ),
            Paragraph(
                _pdf_text(""),
                header_style,
            ),
        ]

        for day in range(1, 32):
            total_row.append(
                Paragraph(
                    _pdf_text(
                        money(day_totals[day])
                    ),
                    header_style,
                )
            )

        total_row.extend([
            Paragraph(
                _pdf_text(
                    money(month_collection)
                ),
                header_style,
            ),
            Paragraph(
                _pdf_text(
                    money(total_paid_all)
                ),
                header_style,
            ),
            Paragraph(
                _pdf_text(
                    money(total_balance_all)
                ),
                header_style,
            ),
            Paragraph(
                _pdf_text(""),
                header_style,
            ),
        ])

        table_data.append(total_row)

        column_widths = [
            42,
            72,
            58,
        ]

        column_widths.extend(
            [25] * 31
        )

        column_widths.extend([
            65,
            65,
            65,
            55,
        ])

        collection_table = Table(
            table_data,
            colWidths=column_widths,
            repeatRows=1,
            repeatCols=3,
            hAlign="CENTER",
        )

        collection_table.setStyle(
            TableStyle([
                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.35,
                    colors.HexColor("#9ca3af"),
                ),
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor("#e5e7eb"),
                ),
                (
                    "BACKGROUND",
                    (0, -1),
                    (-1, -1),
                    colors.HexColor("#f3f4f6"),
                ),
                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    bold_font,
                ),
                (
                    "VALIGN",
                    (0, 0),
                    (-1, -1),
                    "MIDDLE",
                ),
                (
                    "ALIGN",
                    (0, 0),
                    (-1, -1),
                    "CENTER",
                ),
                (
                    "LEFTPADDING",
                    (0, 0),
                    (-1, -1),
                    2,
                ),
                (
                    "RIGHTPADDING",
                    (0, 0),
                    (-1, -1),
                    2,
                ),
                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    3,
                ),
                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    3,
                ),
            ])
        )

        elements.append(collection_table)
        elements.append(Spacer(1, 8))

        elements.append(
            Paragraph(
                _pdf_text(
                    "Month Collection: "
                    f"₹{money(month_collection)}"
                    "  |  Total Paid: "
                    f"₹{money(total_paid_all)}"
                    "  |  Total Balance: "
                    f"₹{money(total_balance_all)}"
                ),
                ParagraphStyle(
                    "MobileCollectionSummary",
                    parent=normal_style,
                    fontName=bold_font,
                    fontSize=9,
                    leading=11,
                    alignment=TA_CENTER,
                ),
            )
        )

        doc.build(elements)

        buffer.seek(0)

        return send_file(
            buffer,
            mimetype="application/pdf",
            as_attachment=False,
            download_name=(
                f"Monthly_Collection_{selected_month}.pdf"
            ),
        )

    except Exception:
        logger.exception(
            "Error generating mobile monthly collection sheet PDF."
        )
        return jsonify({
            "success": False,
            "message": (
                "Could not generate the monthly collection "
                "sheet PDF. Please try again."
            ),
        }), 500


# ==========================
# LOGOUT
# ==========================

@app.route("/logout")
@login_required
def logout():
    logout_user()
    session.clear()
    return redirect(url_for("login"))


# ---------------- Mobile v6: company-scoped collection workers and routes ----------------
from datetime import timedelta, timezone

def _route_today():
    return datetime.now(timezone(timedelta(hours=5, minutes=30))).date().isoformat()

def _route_date(value):
    if not isinstance(value, str) or len(value) != 10 or datetime.strptime(value, "%Y-%m-%d").date().isoformat() != value:
        raise ValueError("Invalid route date.")
    return value

def _route_worker_json(worker):
    return dict(id=worker.id, username=worker.username, name=worker.name, active=worker.active)

def _route_worker_token(worker):
    # Separate signing namespace: a worker token cannot authenticate a company admin.
    return URLSafeTimedSerializer(app.config["SECRET_KEY"], salt="kara-collection-worker-v1").dumps({
        "worker_id": worker.id, "company_id": worker.user_id,
        "pwd": hashlib.sha256(worker.password.encode()).hexdigest(), "version": worker.token_version})

def _route_get_worker(lock=False):
    try:
        header = request.headers.get("Authorization", "")
        if not header.startswith("Bearer "):
            return None
        data = URLSafeTimedSerializer(app.config["SECRET_KEY"], salt="kara-collection-worker-v1").loads(header[7:].strip(), max_age=86400)
        query = MobileCollectionWorker.query.filter_by(id=int(data["worker_id"]), user_id=int(data["company_id"]), active=True)
        if lock:
            query = query.with_for_update()
        worker = query.first()
        if worker and hmac.compare_digest(str(data["pwd"]), hashlib.sha256(worker.password.encode()).hexdigest()) and hmac.compare_digest(str(data["version"]), worker.token_version):
            return worker
    except Exception:
        pass
    return None

def _route_stop_rows(route):
    query = (db.session.query(MobileRouteStop, Customer, MobileCustomerLocation)
        .join(Customer, Customer.id == MobileRouteStop.customer_pk)
        .outerjoin(MobileCustomerLocation, MobileCustomerLocation.customer_pk == Customer.id)
        .filter(MobileRouteStop.route_id == route.id, MobileRouteStop.user_id == route.user_id,
                MobileRouteStop.route_date == route.route_date, Customer.user_id == route.user_id)
        .order_by(MobileRouteStop.position, MobileRouteStop.id))
    return query.all()

def _route_json(route):
    worker = MobileCollectionWorker.query.filter_by(id=route.worker_id, user_id=route.user_id).first()
    rows = _route_stop_rows(route)
    ids = [customer.customer_id for _, customer, _ in rows]
    payments = {}
    if ids:
        for p in (Payment.query.filter(Payment.user_id == route.user_id, Payment.payment_date == route.route_date,
                                       Payment.customer_id.in_(ids)).order_by(Payment.id).all()):
            payments.setdefault(p.customer_id, p)
    stops = []
    for stop, customer, pin in rows:
        payment = payments.get(customer.customer_id)
        recorded = stop.status == "collected" and payment is not None and stop.payment_id == payment.id
        status = ("collected" if recorded else "paid" if payment else "review" if stop.status == "collected"
                  else "closed" if (customer.remaining_balance or 0) <= 0 else stop.status)
        stops.append(dict(id=stop.id, customer_id=customer.customer_id, name=customer.name,
                          position=stop.position, status=status,
                          daily_due=float(customer.daily_due or 0), remaining_balance=float(customer.remaining_balance or 0),
                          collected_amount=float(payment.amount or 0) if recorded else 0,
                          location=_mobile_location_json(pin) if pin is not None else None))
    return dict(id=route.id, worker=_route_worker_json(worker) if worker else None, date=route.route_date,
                cancelled=route.cancelled, stops=stops)

@app.route("/api/mobile/route-workers", methods=["GET", "POST"])
def mobile_route_workers():
    admin, error = _get_mobile_admin()
    if error: return _mobile_error(error, 401)
    if request.method == "GET":
        return jsonify(success=True, workers=[_route_worker_json(w) for w in MobileCollectionWorker.query.filter(MobileCollectionWorker.user_id == admin.id, ~MobileCollectionWorker.id.in_(db.session.query(MobileRetiredWorker.worker_id))).order_by(MobileCollectionWorker.name).all()])
    data = request.get_json(silent=True)
    if not isinstance(data, dict): return _mobile_error("Invalid request.")
    username, name, password = data.get("username"), data.get("name"), data.get("password")
    if not isinstance(username, str) or not re.fullmatch(r"[a-zA-Z0-9_.-]{3,40}", username) or not isinstance(name, str) or not 1 <= len(name.strip()) <= 100 or not _valid_mobile_password(password) or len(password) < 10:
        return _mobile_error("Enter a worker name, a username (3–40 letters, numbers or ._-), and a password of at least 10 characters.")
    try:
        worker = MobileCollectionWorker(user_id=admin.id, username=username.lower(), name=name.strip(), password=generate_password_hash(password), active=True)
        db.session.add(worker); db.session.commit()
        return jsonify(success=True, worker=_route_worker_json(worker)), 201
    except IntegrityError:
        db.session.rollback()
        return _mobile_error("Worker username already exists in this company.", 409)
    except Exception:
        db.session.rollback(); logger.exception("Worker creation failed")
        return _mobile_error("Could not save worker. Please try again.", 500)

@app.route("/api/mobile/route-workers/<int:worker_id>", methods=["PUT"])
def mobile_route_worker_update(worker_id):
    admin, error = _get_mobile_admin()
    if error: return _mobile_error(error, 401)
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or not data or set(data) - {"active","password"}:
        return _mobile_error("Invalid request.")
    if "active" in data and type(data["active"]) is not bool:
        return _mobile_error("Invalid request.")
    if "password" in data and (not _valid_mobile_password(data["password"]) or len(data["password"]) < 10):
        return _mobile_error("Password must contain at least 10 characters.")
    try:
        worker = MobileCollectionWorker.query.filter_by(id=worker_id, user_id=admin.id).with_for_update().first()
        if not worker or _route_retired(worker_id): return _mobile_error("Worker not found.", 404)
        if "active" in data:
            worker.active = data["active"]
        if "password" in data:
            worker.password = generate_password_hash(data["password"])
            worker.failed_attempts, worker.locked_until = 0, None
        if "active" in data and not data["active"]:
            # A separate random token generation is incorporated below; do not change password itself.
            worker.token_version = secrets.token_hex(16)
        db.session.commit()
        return jsonify(success=True, worker=_route_worker_json(worker))
    except Exception:
        db.session.rollback(); logger.exception("Worker update failed")
        return _mobile_error("Could not save worker. Please try again.", 500)

# Use a dummy password hash to avoid a fast user-existence signal.
_ROUTE_DUMMY_PASSWORD = generate_password_hash(secrets.token_hex(24))

@app.route("/api/mobile/worker/login", methods=["POST"])
def mobile_worker_login():
    data = request.get_json(silent=True)
    if not isinstance(data, dict): return _mobile_error("Invalid worker credentials.", 401)
    company, username, password = data.get("company"), data.get("username"), data.get("password")
    if not all(isinstance(v, str) and 1 <= len(v) <= 128 for v in (company, username, password)):
        return _mobile_error("Invalid worker credentials.", 401)
    try:
        worker = (MobileCollectionWorker.query.join(Admin, Admin.id == MobileCollectionWorker.user_id)
                  .filter(Admin.username == company.strip(), MobileCollectionWorker.username == username.strip().lower(),
                          MobileCollectionWorker.active == True).with_for_update(of=MobileCollectionWorker).first())
        now = datetime.now(timezone.utc).replace(tzinfo=None)
        if worker and worker.locked_until and worker.locked_until > now:
            return _mobile_error("Too many attempts. Wait a minute before trying again.", 429)
        valid = check_password_hash(worker.password if worker else _ROUTE_DUMMY_PASSWORD, password)
        if not worker or not valid:
            if worker:
                if worker.locked_until and worker.locked_until <= now:
                    worker.failed_attempts, worker.locked_until = 0, None
                worker.failed_attempts += 1
                if worker.failed_attempts >= 5:
                    worker.locked_until = now + timedelta(minutes=1)
                db.session.commit()
            return _mobile_error("Invalid worker credentials.", 401)
        worker.failed_attempts, worker.locked_until = 0, None
        db.session.commit()
        return jsonify(success=True, accessToken=_route_worker_token(worker), user=_route_worker_json(worker))
    except Exception:
        db.session.rollback(); logger.exception("Worker login failed")
        return _mobile_error("Unable to connect to the server.", 500)

@app.route("/api/mobile/routes/candidates", methods=["GET"])
def mobile_route_candidates():
    admin, error = _get_mobile_admin()
    if error: return _mobile_error(error, 401)
    try: date = _route_date(request.args.get("date"))
    except (ValueError, TypeError): return _mobile_error("Invalid route date.")
    return jsonify(success=True, customers=_route_candidate_rows(admin.id, date))


def _route_candidate_rows(user_id, date):
    assigned = db.session.query(MobileRouteStop.customer_pk).filter_by(user_id=user_id, route_date=date)
    paid = db.session.query(Payment.customer_id).filter_by(user_id=user_id, payment_date=date)
    rows = (db.session.query(Customer, MobileCustomerLocation)
            .join(MobileCustomerLocation, MobileCustomerLocation.customer_pk == Customer.id)
            .filter(Customer.user_id == user_id, Customer.remaining_balance > 0,
                    ~Customer.id.in_(assigned), ~Customer.customer_id.in_(paid))
            .order_by(Customer.name, Customer.customer_id).all())
    return [dict(customer_id=c.customer_id, name=c.name, daily_due=float(c.daily_due or 0),
        remaining_balance=float(c.remaining_balance or 0), location=_mobile_location_json(p)) for c,p in rows]

@app.route("/api/mobile/routes", methods=["GET", "POST"])
def mobile_collection_routes():
    admin, error = _get_mobile_admin()
    if error: return _mobile_error(error, 401)
    if request.method == "GET":
        try: date = _route_date(request.args.get("date"))
        except (ValueError, TypeError): return _mobile_error("Invalid route date.")
        routes = MobileCollectionRoute.query.filter_by(user_id=admin.id, route_date=date).order_by(MobileCollectionRoute.id.desc()).all()
        return jsonify(success=True, routes=[_route_json(r) for r in routes])
    data = request.get_json(silent=True)
    if not isinstance(data, dict): return _mobile_error("Invalid request.")
    try:
        date = _route_date(data.get("date"))
        ids, worker_id = data.get("customer_ids"), data.get("worker_id")
        if date < _route_today() or date > (datetime.fromisoformat(_route_today()) + timedelta(days=90)).date().isoformat():
            raise ValueError("Invalid route date.")
        if type(worker_id) is not int or not isinstance(ids, list) or not 1 <= len(ids) <= 100 or not all(isinstance(i,str) and 1 <= len(i) <= 50 for i in ids) or len(set(ids)) != len(ids) or data.get("share_confirmed") is not True:
            raise ValueError("Invalid route.")
    except (ValueError, TypeError):
        return _mobile_error("Select a worker, 1–100 pinned customers, and confirm permission to share locations.")
    try:
        # Serializes assignments and cancellation within the same tenant.
        Admin.query.filter_by(id=admin.id).with_for_update().one()
        worker = MobileCollectionWorker.query.filter_by(id=worker_id, user_id=admin.id, active=True).with_for_update().first()
        if not worker: return _mobile_error("Worker not found or inactive.", 404)
        if MobileCollectionRoute.query.filter_by(user_id=admin.id, worker_id=worker_id, route_date=date, cancelled=False).first():
            return _mobile_error("This worker already has a route for this date. Cancel it before assigning a new one.", 409)
        customers = Customer.query.filter(Customer.user_id == admin.id, Customer.customer_id.in_(ids)).order_by(Customer.id).with_for_update().all()
        if len(customers) != len(ids): return _mobile_error("Some customers are unavailable. Refresh and try again.", 409)
        cmap = {c.customer_id:c for c in customers}
        for c in customers:
            if ((c.remaining_balance or 0) <= 0 or not db.session.get(MobileCustomerLocation,c.id)
                or MobileRouteStop.query.filter_by(user_id=admin.id, customer_pk=c.id, route_date=date).first()
                or Payment.query.filter_by(user_id=admin.id, customer_id=c.customer_id, payment_date=date).first()):
                return _mobile_error("Some customers are unavailable. Refresh and try again.", 409)
        route = MobileCollectionRoute(user_id=admin.id, worker_id=worker_id, route_date=date)
        db.session.add(route); db.session.flush()
        for position,cid in enumerate(ids,1):
            db.session.add(MobileRouteStop(route_id=route.id, customer_pk=cmap[cid].id, user_id=admin.id, route_date=date, position=position))
        db.session.commit()
        return jsonify(success=True, route=_route_json(route)), 201
    except IntegrityError:
        db.session.rollback()
        return _mobile_error("Some customers are unavailable. Refresh and try again.", 409)
    except Exception:
        db.session.rollback(); logger.exception("Route assignment failed")
        return _mobile_error("Could not assign route. Please try again.", 500)

@app.route("/api/mobile/routes/<int:route_id>/cancel", methods=["POST"])
def mobile_cancel_route(route_id):
    admin,error = _get_mobile_admin()
    if error: return _mobile_error(error,401)
    try:
        Admin.query.filter_by(id=admin.id).with_for_update().one()
        route = MobileCollectionRoute.query.filter_by(id=route_id,user_id=admin.id).first()
        if not route: return _mobile_error("Route not found.",404)
        MobileCollectionWorker.query.filter_by(id=route.worker_id,user_id=admin.id).with_for_update().one()
        route = MobileCollectionRoute.query.filter_by(id=route_id,user_id=admin.id).with_for_update().populate_existing().first()
        if not route: return _mobile_error("Route not found.",404)
        if route.route_date < _route_today(): return _mobile_error("Past routes cannot be changed.",409)
        if not route.cancelled:
            _route_lock_customers(route)
            # Free only uncollected visits; retain paid/closed/review history.
            release = {x["id"] for x in _route_json(route)["stops"] if _route_pending_status(x["status"])}
            if release:
                MobileRouteStop.query.filter(MobileRouteStop.route_id==route.id, MobileRouteStop.user_id==admin.id,
                                             MobileRouteStop.id.in_(release)).delete(synchronize_session=False)
            route.cancelled=True
            db.session.commit()
        return jsonify(success=True)
    except Exception:
        db.session.rollback(); logger.exception("Route cancellation failed")
        return _mobile_error("Could not cancel route. Please try again.",500)

@app.route("/api/mobile/worker/routes", methods=["GET"])
def mobile_worker_routes():
    worker = _route_get_worker()
    if not worker: return _mobile_error("Session expired. Please sign in again.",401)
    routes = MobileCollectionRoute.query.filter_by(user_id=worker.user_id, worker_id=worker.id, route_date=_route_today(), cancelled=False).all()
    return jsonify(success=True, date=_route_today(), routes=[_route_json(r) for r in routes])

def _route_worker_assignment(worker,route_id):
    return MobileCollectionRoute.query.filter_by(id=route_id, user_id=worker.user_id, worker_id=worker.id,
                                                  route_date=_route_today(), cancelled=False).with_for_update().first()

@app.route("/api/mobile/worker/routes/<int:route_id>/order", methods=["PUT"])
def mobile_worker_route_order(route_id):
    worker = _route_get_worker(lock=True)
    if not worker: return _mobile_error("Session expired. Please sign in again.",401)
    route = _route_worker_assignment(worker,route_id)
    if not route: return _mobile_error("Route not found.",404)
    data = request.get_json(silent=True)
    ids = data.get("stop_ids") if isinstance(data,dict) else None
    if not isinstance(ids,list) or not all(type(i) is int for i in ids) or len(set(ids))!=len(ids):
        return _mobile_error("Invalid route order.")
    # User GPS stays on device; only stop IDs are sent.
    effective = {s["id"] for s in _route_json(route)["stops"] if s["status"]=="pending"}
    pending = MobileRouteStop.query.filter_by(route_id=route.id,user_id=worker.user_id,status="pending").order_by(MobileRouteStop.position).all()
    pending = [s for s in pending if s.id in effective]
    if set(ids) != {s.id for s in pending}: return _mobile_error("Route has changed. Refresh and try again.",409)
    slots = [s.position for s in pending]
    byid={s.id:s for s in pending}
    for pos,sid in zip(slots,ids): byid[sid].position=pos
    db.session.commit()
    return jsonify(success=True,route=_route_json(route))

@app.route("/api/mobile/worker/routes/<int:route_id>/stops/<int:stop_id>", methods=["POST"])
def mobile_worker_stop_action(route_id,stop_id):
    worker=_route_get_worker(lock=True)
    if not worker: return _mobile_error("Session expired. Please sign in again.",401)
    route=_route_worker_assignment(worker,route_id)
    if not route: return _mobile_error("Route not found.",404)
    data=request.get_json(silent=True)
    action=data.get("action") if isinstance(data,dict) else None
    if action not in ("collect","skip","reopen"): return _mobile_error("Invalid request.")
    try:
        stop=MobileRouteStop.query.filter_by(id=stop_id,route_id=route.id,user_id=worker.user_id,route_date=route.route_date).with_for_update().first()
        if not stop: return _mobile_error("Stop not found.",404)
        customer=Customer.query.filter_by(id=stop.customer_pk,user_id=worker.user_id).with_for_update().first()
        if not customer: return _mobile_error("Customer not found.",404)
        payment=Payment.query.filter_by(customer_id=customer.customer_id,user_id=worker.user_id,payment_date=route.route_date).first()
        if stop.status=="collected":
            if action=="collect" and payment and payment.id==stop.payment_id:
                # Retry after an uncertain network response: never insert a second payment.
                try: same = Decimal(str(payment.amount)) == _mobile_money(data.get("amount"))
                except ValueError: same=False
                if same: return jsonify(success=True,route=_route_json(route))
            return _mobile_error("This stop is already completed. Contact your admin for changes.",409)
        if payment: return _mobile_error("This customer has already paid for this date. Refresh the route.",409)
        if action=="collect":
            try: amount=_mobile_money(data.get("amount"))
            except (ValueError,InvalidOperation): return _mobile_error("Enter a valid positive amount.")
            total=Decimal(str(customer.total_paid or 0))+amount
            loan=Decimal(str(customer.loan_amount or 0))
            remaining=Decimal(str(customer.remaining_balance or 0))
            if not all(x.is_finite() for x in (total, loan, remaining)) or amount > remaining + Decimal("0.005") or total>loan+Decimal("0.005"):
                return _mobile_error("Amount exceeds the customer remaining balance.")
            if stop.status!="pending": return _mobile_error("Reopen this stop before collecting.",409)
            payment=Payment(customer_id=customer.customer_id,user_id=worker.user_id,payment_date=route.route_date,amount=float(amount))
            db.session.add(payment); db.session.flush()
            customer.total_paid=float(total.quantize(Decimal("0.01")))
            customer.remaining_balance=float(max(Decimal("0"),loan-total).quantize(Decimal("0.01")))
            customer.status="Closed" if customer.remaining_balance==0 else "Active"
            stop.status="collected"; stop.payment_id=payment.id
        elif action=="skip" and stop.status=="pending":
            stop.status="skipped"
        elif action=="reopen" and stop.status=="skipped":
            stop.status="pending"
        else: return _mobile_error("Route has changed. Refresh and try again.",409)
        db.session.commit()
        return jsonify(success=True,route=_route_json(route))
    except Exception:
        db.session.rollback(); logger.exception("Worker stop update failed")
        return _mobile_error("Could not save visit. Refresh before retrying.",500)


# Route editing and worker retirement: preserve payment and route history.
def _route_pending_status(status):
    return status in ("pending", "skipped")


def _route_retired(worker_id):
    return db.session.get(MobileRetiredWorker, worker_id) is not None


def _route_lock_customers(route, extra_ids=()):
    assigned = db.session.query(MobileRouteStop.customer_pk).filter_by(
        route_id=route.id, user_id=route.user_id)
    return (Customer.query.filter(Customer.user_id == route.user_id,
        db.or_(Customer.id.in_(assigned), Customer.customer_id.in_(extra_ids)))
        .order_by(Customer.id).with_for_update().populate_existing().all())


def _route_edit_revision(route_json):
    # Includes visit status, order, current balance and location: stale edits
    # cannot remove or overwrite newly collected/reordered visits.
    return hashlib.sha256(json.dumps(route_json, sort_keys=True,
        ensure_ascii=True, separators=(",", ":")).encode()).hexdigest()


@app.route("/api/mobile/routes/<int:route_id>/edit", methods=["GET", "PUT"])
def mobile_edit_route(route_id):
    admin, error = _get_mobile_admin()
    if error: return _mobile_error(error, 401)
    data = request.get_json(silent=True) if request.method == "PUT" else None
    if request.method == "PUT":
        if not isinstance(data, dict): return _mobile_error("Invalid request.")
        ids, revision = data.get("customer_ids"), data.get("revision")
        if (not isinstance(ids, list) or len(ids) > 100
            or not all(isinstance(i, str) and 1 <= len(i) <= 50 for i in ids)
            or len(set(ids)) != len(ids) or not isinstance(revision, str)
            or not re.fullmatch(r"[0-9a-f]{64}", revision)
            or data.get("share_confirmed") is not True):
            return _mobile_error("Select up to 100 customers and confirm permission to share locations.")
    try:
        if request.method == "PUT":
            # Same tenant -> worker -> route -> customer lock order as assignment.
            Admin.query.filter_by(id=admin.id).with_for_update().one()
        route = MobileCollectionRoute.query.filter_by(id=route_id, user_id=admin.id).first()
        if not route: return _mobile_error("Route not found.", 404)
        if request.method == "PUT":
            worker = MobileCollectionWorker.query.filter_by(id=route.worker_id, user_id=admin.id).with_for_update().populate_existing().first()
            route = MobileCollectionRoute.query.filter_by(id=route_id, user_id=admin.id).with_for_update().populate_existing().first()
            if not route or not worker: return _mobile_error("Route not found.", 404)
        else:
            worker = MobileCollectionWorker.query.filter_by(id=route.worker_id, user_id=admin.id).first()
        if route.cancelled or route.route_date < _route_today():
            return _mobile_error("Cancelled or past routes cannot be edited.", 409)
        if request.method == "PUT":
            customers = _route_lock_customers(route, ids)
        snapshot = _route_json(route)
        editable = [s for s in snapshot["stops"] if _route_pending_status(s["status"])]
        locked = [s for s in snapshot["stops"] if not _route_pending_status(s["status"])]
        current_revision = _route_edit_revision(snapshot)
        if request.method == "GET":
            return jsonify(success=True, route=snapshot, revision=current_revision,
                editable_customer_ids=[s["customer_id"] for s in editable],
                customers=_route_candidate_rows(admin.id, route.route_date) if worker and worker.active else [])
        if not hmac.compare_digest(revision, current_revision):
            return _mobile_error("Route has changed. Refresh and try again.", 409)
        if len(ids) + len(locked) > 100:
            return _mobile_error("Maximum 100 customers per route.", 409)
        current = {s["customer_id"]: s for s in editable}
        locked_ids = {s["customer_id"] for s in locked}
        if locked_ids.intersection(ids):
            return _mobile_error("Completed or recorded visits cannot be edited.", 409)
        new_ids = set(ids) - current.keys()
        if new_ids and not worker.active:
            return _mobile_error("Worker not found or inactive.", 409)
        cmap = {c.customer_id: c for c in customers}
        for cid in new_ids:
            c = cmap.get(cid)
            if (not c or (c.remaining_balance or 0) <= 0 or not db.session.get(MobileCustomerLocation, c.id)
                or MobileRouteStop.query.filter_by(user_id=admin.id, customer_pk=c.id, route_date=route.route_date).first()
                or Payment.query.filter_by(user_id=admin.id, customer_id=cid, payment_date=route.route_date).first()):
                return _mobile_error("Some customers are unavailable. Refresh and try again.", 409)
        rows = _route_stop_rows(route)
        by_customer = {c.customer_id: stop for stop, c, _ in rows}
        selected = []
        for cid in ids:
            if cid in current:
                selected.append(by_customer[cid])
            else:
                stop = MobileRouteStop(route_id=route.id, customer_pk=cmap[cid].id,
                    user_id=admin.id, route_date=route.route_date, position=0)
                db.session.add(stop)
                selected.append(stop)
        for cid in current.keys() - set(ids):
            db.session.delete(by_customer[cid])
        # Keep protected visits in their existing relative order. Fill editable
        # slots with the requested order; append newly added visits as needed.
        ordered = []
        remaining = iter(selected)
        for stop, customer, _ in rows:
            if customer.customer_id in locked_ids:
                ordered.append(stop)
            else:
                next_stop = next(remaining, None)
                if next_stop is not None: ordered.append(next_stop)
        ordered.extend(remaining)
        for position, stop in enumerate(ordered, 1):
            stop.position = position
        if not ordered:
            route.cancelled = True
        db.session.commit()
        return jsonify(success=True, route=_route_json(route))
    except IntegrityError:
        db.session.rollback()
        return _mobile_error("Some customers are unavailable. Refresh and try again.", 409)
    except Exception:
        db.session.rollback(); logger.exception("Route edit failed")
        return _mobile_error("Could not save route changes. Please try again.", 500)


@app.route("/api/mobile/route-workers/<int:worker_id>", methods=["DELETE"])
def mobile_remove_worker(worker_id):
    admin, error = _get_mobile_admin()
    if error: return _mobile_error(error, 401)
    data = request.get_json(silent=True)
    if not isinstance(data, dict) or data.get("confirmed") is not True or not isinstance(data.get("username"), str):
        return _mobile_error("Confirm worker removal.")
    try:
        Admin.query.filter_by(id=admin.id).with_for_update().one()
        worker = MobileCollectionWorker.query.filter_by(id=worker_id, user_id=admin.id).with_for_update().populate_existing().first()
        if not worker or _route_retired(worker_id):
            return _mobile_error("Worker not found.", 404)
        if data["username"] != worker.username:
            return _mobile_error("Worker has changed. Refresh and try again.", 409)
        routes = MobileCollectionRoute.query.filter_by(worker_id=worker_id, user_id=admin.id).order_by(MobileCollectionRoute.id).with_for_update().all()
        for route in routes:
            if not route.cancelled and route.route_date >= _route_today():
                _route_lock_customers(route)
                if any(_route_pending_status(s["status"]) for s in _route_json(route)["stops"]):
                    return _mobile_error("Edit or cancel this worker's active collection routes before deleting the worker.", 409)
        if routes:
            # FK cascades would otherwise erase historical visits. Retire the
            # login irreversibly and retain its identity for historical reports.
            worker.active = False
            worker.token_version = secrets.token_hex(16)
            worker.password = generate_password_hash(secrets.token_hex(32))
            worker.failed_attempts, worker.locked_until = 0, None
            db.session.add(MobileRetiredWorker(worker_id=worker.id))
        else:
            db.session.delete(worker)
        db.session.commit()
        return jsonify(success=True, history_preserved=bool(routes))
    except Exception:
        db.session.rollback(); logger.exception("Worker removal failed")
        return _mobile_error("Could not delete worker. Please try again.", 500)


# ==========================
# DATABASE INIT
# ==========================

with app.app_context():
    # Create additive schema and protect the precise-location table in the same
    # PostgreSQL transaction. No existing customer/payment rows are modified.
    from sqlalchemy import text as _sql_text
    with db.engine.begin() as _schema_connection:
        db.metadata.create_all(bind=_schema_connection)
        if _schema_connection.dialect.name == "postgresql":
            for _private_table in ("mobile_customer_locations", "mobile_collection_workers", "mobile_collection_routes", "mobile_collection_route_stops", "mobile_retired_workers", "mobile_trusted_recovery"):
                _schema_connection.execute(_sql_text("ALTER TABLE " + _private_table + " ENABLE ROW LEVEL SECURITY"))
                for _api_role in ("anon", "authenticated", "PUBLIC"):
                    if _api_role == "PUBLIC" or _schema_connection.execute(
                        _sql_text("SELECT 1 FROM pg_roles WHERE rolname = :role"), {"role": _api_role}
                    ).first():
                        _schema_connection.execute(_sql_text("REVOKE ALL ON TABLE " + _private_table + " FROM " + _api_role))


    # Existing accounts are preserved. New accounts are explicitly registered.


# ==========================
# MOBILE CUSTOMER LEDGER API
# ==========================

@app.route("/api/mobile/customer-ledger", methods=["GET"])
def mobile_customer_ledger():
    """Return customer search results and, when selected, payment history."""
    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    customer_id = request.args.get("customer_id", "").strip()
    search = request.args.get("search", "").strip()

    # ---------------------------------------------------------------
    # Customer search / list
    # ---------------------------------------------------------------
    if not customer_id:
        query = Customer.query.filter_by(user_id=admin.id)
        if request.args.get("completed") == "1":
            query = query.filter(db.func.lower(Customer.status) == "closed", Customer.remaining_balance == 0)

        if search:
            from sqlalchemy import or_

            search_pattern = f"%{search}%"
            query = query.filter(
                or_(
                    Customer.customer_id.ilike(search_pattern),
                    Customer.name.ilike(search_pattern),
                    Customer.mobile.ilike(search_pattern),
                )
            )

        customers = query.order_by(Customer.customer_id.asc()).limit(50).all()

        return jsonify({
            "success": True,
            "customers": [
                {
                    "id": customer.id,
                    "customer_id": customer.customer_id,
                    "name": customer.name or "",
                    "mobile": customer.mobile or "",
                    "loan_amount": float(customer.loan_amount or 0),
                    "daily_due": float(customer.daily_due or 0),
                    "total_paid": float(customer.total_paid or 0),
                    "remaining_balance": float(
                        customer.remaining_balance or 0
                    ),
                    "status": customer.status or "Active",
                    "start_date": customer.start_date or "",
                    "end_date": customer.end_date or "",
                }
                for customer in customers
            ],
        }), 200

    # ---------------------------------------------------------------
    # Selected customer + ledger
    # ---------------------------------------------------------------
    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=admin.id,
    ).first()

    if not customer:
        return jsonify({
            "success": False,
            "message": "Customer not found. Please check the registration number.",
        }), 404

    payments = Payment.query.filter_by(
        customer_id=customer.customer_id,
        user_id=admin.id,
    ).order_by(
        Payment.payment_date.desc(),
        Payment.id.desc(),
    ).all()

    return jsonify({
        "success": True,
        "customer": {
            "id": customer.id,
            "customer_id": customer.customer_id,
            "name": customer.name or "",
            "mobile": customer.mobile or "",
            "address": customer.address or "",
            "loan_amount": float(customer.loan_amount or 0),
            "daily_due": float(customer.daily_due or 0),
            "total_paid": float(customer.total_paid or 0),
            "remaining_balance": float(
                customer.remaining_balance or 0
            ),
            "status": customer.status or "Active",
            "start_date": customer.start_date or "",
            "end_date": customer.end_date or "",
        },
        "payments": [
            {
                "id": payment.id,
                "payment_date": payment.payment_date,
                "amount": float(payment.amount or 0),
            }
            for payment in payments
        ],
        "summary": {
            "payment_count": len(payments),
            "total_paid": float(customer.total_paid or 0),
            "remaining_balance": float(
                customer.remaining_balance or 0
            ),
        },
    }), 200


        # ==========================
        # RUN APP
        # ==========================



# ==========================
# MOBILE CUSTOMER STATEMENT PDF API
# ==========================

@app.route("/api/mobile/customer-statement-pdf/<customer_id>", methods=["GET"])
def mobile_customer_statement_pdf(customer_id):
    """Generate the same customer statement concept as the web ledger PDF."""
    admin, error = _get_mobile_admin()

    if error:
        return jsonify({
            "success": False,
            "message": error,
        }), 401

    customer_id = str(customer_id or "").strip()

    if not customer_id:
        return jsonify({
            "success": False,
            "message": "Customer registration number is required.",
        }), 400

    customer = Customer.query.filter_by(
        customer_id=customer_id,
        user_id=admin.id,
    ).first()

    if not customer:
        return jsonify({
            "success": False,
            "message": "Customer not found. Please check the registration number.",
        }), 404

    payments = Payment.query.filter_by(
        customer_id=customer.customer_id,
        user_id=admin.id,
    ).order_by(
        Payment.payment_date.asc(),
        Payment.id.asc(),
    ).all()

    try:
        from reportlab.platypus import (
            SimpleDocTemplate,
            Paragraph,
            Spacer,
            Table,
            TableStyle,
        )
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_LEFT, TA_CENTER

        _register_pdf_fonts()

        _, latin_font, bold_font, _ = _register_pdf_fonts()

        buffer = io.BytesIO()

        doc = SimpleDocTemplate(
            buffer,
            pagesize=A4,
            rightMargin=28,
            leftMargin=28,
            topMargin=28,
            bottomMargin=28,
            title=f"Customer Statement - {customer.customer_id}",
            author="Finance Collection Management System",
        )

        styles = getSampleStyleSheet()

        normal_style = ParagraphStyle(
            "MobileStatementNormal",
            parent=styles["Normal"],
            fontName=latin_font,
            fontSize=9,
            leading=12,
        )

        label_style = ParagraphStyle(
            "MobileStatementLabel",
            parent=normal_style,
            fontName=bold_font,
            fontSize=9,
            leading=12,
        )

        title_style = ParagraphStyle(
            "MobileStatementTitle",
            parent=normal_style,
            fontName=bold_font,
            fontSize=15,
            leading=18,
            alignment=TA_CENTER,
        )

        small_style = ParagraphStyle(
            "MobileStatementSmall",
            parent=normal_style,
            fontSize=8,
            leading=10,
        )

        elements = []

        # Company header, using the same per-admin company settings as the
        # existing PDF helpers, but without relying on Flask-Login current_user.
        company = {
            "company_name": "",
            "address": "",
            "phone": "",
        }

        try:
            settings = CompanySettings.query.filter_by(
                user_id=admin.id
            ).first()

            if settings:
                company = {
                    "company_name": (settings.company_name or "").strip(),
                    "address": (settings.address or "").strip(),
                    "phone": (settings.phone or "").strip(),
                }
        except Exception:
            logger.exception(
                "Could not load company settings for mobile statement PDF."
            )

        if company["company_name"]:
            company_name_style = ParagraphStyle(
                "MobileStatementCompany",
                parent=normal_style,
                fontName=bold_font,
                fontSize=16,
                leading=19,
                alignment=TA_CENTER,
                spaceAfter=3,
            )
            elements.append(
                Paragraph(
                    _pdf_text(company["company_name"]),
                    company_name_style,
                )
            )

        contact_parts = [
            value for value in (
                company["address"],
                company["phone"],
            )
            if value
        ]

        if contact_parts:
            contact_style = ParagraphStyle(
                "MobileStatementContact",
                parent=normal_style,
                fontSize=9,
                leading=12,
                alignment=TA_CENTER,
                spaceAfter=6,
            )
            elements.append(
                Paragraph(
                    _pdf_text(" | ".join(contact_parts)),
                    contact_style,
                )
            )

        elements.append(
            Paragraph(
                _pdf_text("Customer Statement"),
                title_style,
            )
        )
        elements.append(Spacer(1, 10))

        def money(value):
            return f"{float(value or 0):,.2f}"

        details_data = [
            [
                Paragraph(_pdf_text("Customer ID"), label_style),
                Paragraph(_pdf_text(customer.customer_id), normal_style),
                Paragraph(_pdf_text("Customer Name"), label_style),
                Paragraph(_pdf_text(customer.name or ""), normal_style),
            ],
            [
                Paragraph(_pdf_text("Mobile"), label_style),
                Paragraph(_pdf_text(customer.mobile or "-"), normal_style),
                Paragraph(_pdf_text("Status"), label_style),
                Paragraph(_pdf_text(customer.status or "Active"), normal_style),
            ],
            [
                Paragraph(_pdf_text("Address"), label_style),
                Paragraph(_pdf_text(customer.address or "-"), normal_style),
                Paragraph(_pdf_text("Daily Due"), label_style),
                Paragraph(_pdf_text(money(customer.daily_due)), normal_style),
            ],
            [
                Paragraph(_pdf_text("Loan Amount"), label_style),
                Paragraph(_pdf_text(money(customer.loan_amount)), normal_style),
                Paragraph(_pdf_text("Total Paid"), label_style),
                Paragraph(_pdf_text(money(customer.total_paid)), normal_style),
            ],
            [
                Paragraph(_pdf_text("Remaining Balance"), label_style),
                Paragraph(_pdf_text(money(customer.remaining_balance)), normal_style),
                Paragraph(_pdf_text("Start Date"), label_style),
                Paragraph(_pdf_text(customer.start_date or "-"), normal_style),
            ],
            [
                Paragraph(_pdf_text("End Date"), label_style),
                Paragraph(_pdf_text(customer.end_date or "-"), normal_style),
                Paragraph(_pdf_text("Payment Count"), label_style),
                Paragraph(_pdf_text(str(len(payments))), normal_style),
            ],
        ]

        details_table = Table(
            details_data,
            colWidths=[82, 145, 82, 145],
            repeatRows=0,
        )

        details_table.setStyle(
            TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#9ca3af")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#f3f4f6")),
                ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#f3f4f6")),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ])
        )

        elements.append(details_table)
        elements.append(Spacer(1, 14))

        elements.append(
            Paragraph(
                _pdf_text("Payment History"),
                ParagraphStyle(
                    "MobileStatementSection",
                    parent=normal_style,
                    fontName=bold_font,
                    fontSize=11,
                    leading=14,
                    spaceAfter=6,
                ),
            )
        )

        payment_rows = [
            [
                Paragraph(_pdf_text("S.No"), label_style),
                Paragraph(_pdf_text("Payment Date"), label_style),
                Paragraph(_pdf_text("Amount"), label_style),
            ]
        ]

        for index, payment in enumerate(payments, start=1):
            payment_rows.append([
                Paragraph(_pdf_text(str(index)), normal_style),
                Paragraph(_pdf_text(payment.payment_date or ""), normal_style),
                Paragraph(_pdf_text(money(payment.amount)), normal_style),
            ])

        if not payments:
            payment_rows.append([
                Paragraph(_pdf_text("-"), normal_style),
                Paragraph(_pdf_text("No payments recorded"), normal_style),
                Paragraph(_pdf_text("0.00"), normal_style),
            ])

        payment_table = Table(
            payment_rows,
            colWidths=[55, 250, 149],
            repeatRows=1,
        )

        payment_table.setStyle(
            TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#9ca3af")),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#e5e7eb")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (0, 0), (0, -1), "CENTER"),
                ("ALIGN", (2, 1), (2, -1), "RIGHT"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
            ])
        )

        elements.append(payment_table)
        elements.append(Spacer(1, 12))

        summary_rows = [
            [
                Paragraph(_pdf_text("Total Paid"), label_style),
                Paragraph(_pdf_text(money(customer.total_paid)), normal_style),
                Paragraph(_pdf_text("Remaining Balance"), label_style),
                Paragraph(
                    _pdf_text(money(customer.remaining_balance)),
                    normal_style,
                ),
            ]
        ]

        summary_table = Table(
            summary_rows,
            colWidths=[100, 150, 130, 74],
        )

        summary_table.setStyle(
            TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#9ca3af")),
                ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#f3f4f6")),
                ("BACKGROUND", (2, 0), (2, 0), colors.HexColor("#f3f4f6")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 6),
                ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 6),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
            ])
        )

        elements.append(summary_table)

        doc.build(elements)

        buffer.seek(0)

        safe_customer_id = re.sub(
            r"[^A-Za-z0-9_-]+",
            "_",
            customer.customer_id,
        ).strip("_") or "customer"

        return send_file(
            buffer,
            mimetype="application/pdf",
            as_attachment=False,
            download_name=f"customer_statement_{safe_customer_id}.pdf",
        )

    except Exception:
        logger.exception(
            "Error generating mobile customer statement PDF."
        )
        return jsonify({
            "success": False,
            "message": (
                "Could not generate the customer statement PDF. "
                "Please try again."
            ),
        }), 500

if __name__ == "__main__":
    app.run(
        host="127.0.0.1",
        port=5000,
        debug=False,
        use_reloader=False
    )
