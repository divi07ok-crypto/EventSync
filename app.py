import os
import secrets
import webbrowser
from io import BytesIO
from threading import Timer
from datetime import datetime, timezone, date, time
from zoneinfo import ZoneInfo
from functools import wraps
from xml.sax.saxutils import escape

import qrcode
from dotenv import load_dotenv

from flask import (
    Flask, render_template, request, redirect,
    url_for, session, flash, send_file, abort
)
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import UniqueConstraint, text
from werkzeug.security import generate_password_hash, check_password_hash

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, A4, landscape
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle,
    Paragraph, Spacer
)
from reportlab.pdfgen import canvas


# ---------------- ENVIRONMENT CONFIGURATION ----------------

load_dotenv()

app = Flask(__name__)

secret_key = os.environ.get("SECRET_KEY")

if not secret_key:
    if os.environ.get("FLASK_ENV") == "production":
        raise RuntimeError(
            "SECRET_KEY environment variable is required in production."
        )
    secret_key = secrets.token_hex(32)
    print("WARNING: Using temporary development SECRET_KEY.")

app.config["SECRET_KEY"] = secret_key

app.config["SQLALCHEMY_DATABASE_URI"] = os.environ.get(
    "DATABASE_URL",
    "sqlite:///eventsync.db"
).replace("postgres://", "postgresql://", 1)

app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = (
    os.environ.get("COOKIE_SECURE", "false").lower() == "true"
)

db = SQLAlchemy(app)

IST = ZoneInfo("Asia/Kolkata")

WORKSHOPS = [
    "Python Programming",
    "Web Development",
    "Artificial Intelligence",
    "Data Science",
    "Cyber Security"
]

QR_FOLDER = os.path.join(app.static_folder, "qrcodes")
os.makedirs(QR_FOLDER, exist_ok=True)


# ---------------- TIME CONVERSION ----------------

def convert_to_ist(value):
    if value is None:
        return None

    if value.tzinfo is None:
        value = value.replace(tzinfo=timezone.utc)

    return value.astimezone(IST).replace(tzinfo=None)


@app.template_filter("ist_time")
def ist_time_filter(value):
    converted = convert_to_ist(value)
    return (
        converted.strftime("%d-%m-%Y %I:%M:%S %p")
        if converted else "Not available"
    )


# ---------------- QR CODE GENERATION ----------------

def generate_qr_code(registration_code):
    filename = f"{registration_code}.png"
    filepath = os.path.join(QR_FOLDER, filename)

    if not os.path.exists(filepath):
        qr = qrcode.QRCode(
            version=1,
            error_correction=qrcode.constants.ERROR_CORRECT_M,
            box_size=10,
            border=4
        )

        qr.add_data(registration_code)
        qr.make(fit=True)

        image = qr.make_image(
            fill_color="black",
            back_color="white"
        )

        image.save(filepath)

    return f"qrcodes/{filename}"


# ---------------- DATABASE MODELS ----------------

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password = db.Column(db.String(255), nullable=False)
    role = db.Column(
        db.String(20),
        nullable=False,
        default="participant"
    )
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class WorkshopSession(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    workshop = db.Column(db.String(100), nullable=False)
    session_name = db.Column(db.String(100), nullable=False)
    session_date = db.Column(db.Date, nullable=False)
    start_time = db.Column(db.Time, nullable=False)
    end_time = db.Column(db.Time, nullable=False)
    capacity = db.Column(db.Integer, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    participants = db.relationship(
        "Participant",
        backref="workshop_session",
        lazy=True
    )


class Participant(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(120), nullable=False)
    phone = db.Column(db.String(20), nullable=False)
    workshop = db.Column(db.String(100), nullable=False)

    session_id = db.Column(
        db.Integer,
        db.ForeignKey("workshop_session.id"),
        nullable=True
    )

    registration_code = db.Column(
        db.String(20),
        unique=True,
        nullable=False
    )

    registered_at = db.Column(
        db.DateTime,
        default=datetime.utcnow
    )

    checked_in = db.Column(
        db.Boolean,
        default=False,
        nullable=False
    )

    checked_in_at = db.Column(db.DateTime, nullable=True)

    checked_out = db.Column(
        db.Boolean,
        default=False,
        nullable=False
    )

    checked_out_at = db.Column(db.DateTime, nullable=True)

    __table_args__ = (
        UniqueConstraint(
            "email",
            "session_id",
            name="unique_email_session"
        ),
    )


# ---------------- DATABASE MIGRATION ----------------

def migrate_database():
    if db.engine.dialect.name != "sqlite":
        return

    connection = db.engine.raw_connection()
    conn = connection.driver_connection

    try:
        conn.isolation_level = None
        conn.execute("PRAGMA foreign_keys=OFF")

        tables = {
            row[0] for row in conn.execute(
                "SELECT name FROM sqlite_master WHERE type='table'"
            ).fetchall()
        }

        if "participant" not in tables:
            conn.execute("PRAGMA foreign_keys=ON")
            return

        columns = {
            row[1] for row in conn.execute(
                "PRAGMA table_info(participant)"
            ).fetchall()
        }

        additions = {
            "checked_in": "BOOLEAN NOT NULL DEFAULT 0",
            "checked_in_at": "DATETIME",
            "checked_out": "BOOLEAN NOT NULL DEFAULT 0",
            "checked_out_at": "DATETIME"
        }

        for column, definition in additions.items():
            if column not in columns:
                conn.execute(
                    f"ALTER TABLE participant ADD COLUMN "
                    f"{column} {definition}"
                )

        columns = {
            row[1] for row in conn.execute(
                "PRAGMA table_info(participant)"
            ).fetchall()
        }

        schema_row = conn.execute(
            "SELECT sql FROM sqlite_master "
            "WHERE type='table' AND name='participant'"
        ).fetchone()

        schema = schema_row[0] if schema_row else ""

        needs_rebuild = (
            "session_id" not in columns
            or "unique_email_workshop" in schema
        )

        if not needs_rebuild:
            conn.execute("PRAGMA foreign_keys=ON")
            return

        conn.execute("BEGIN IMMEDIATE")

        conn.execute("""
            CREATE TABLE participant_new (
                id INTEGER NOT NULL PRIMARY KEY,
                name VARCHAR(100) NOT NULL,
                email VARCHAR(120) NOT NULL,
                phone VARCHAR(20) NOT NULL,
                workshop VARCHAR(100) NOT NULL,
                session_id INTEGER,
                registration_code VARCHAR(20) NOT NULL UNIQUE,
                registered_at DATETIME,
                checked_in BOOLEAN NOT NULL DEFAULT 0,
                checked_in_at DATETIME,
                checked_out BOOLEAN NOT NULL DEFAULT 0,
                checked_out_at DATETIME,
                CONSTRAINT unique_email_session
                    UNIQUE (email, session_id),
                FOREIGN KEY(session_id)
                    REFERENCES workshop_session(id)
            )
        """)

        ordered_columns = [
            "id", "name", "email", "phone", "workshop",
            "session_id", "registration_code", "registered_at",
            "checked_in", "checked_in_at",
            "checked_out", "checked_out_at"
        ]

        defaults = {
            "session_id": "NULL",
            "registered_at": "CURRENT_TIMESTAMP",
            "checked_in": "0",
            "checked_in_at": "NULL",
            "checked_out": "0",
            "checked_out_at": "NULL"
        }

        expressions = [
            column if column in columns else defaults[column]
            for column in ordered_columns
        ]

        conn.execute(f"""
            INSERT INTO participant_new ({", ".join(ordered_columns)})
            SELECT {", ".join(expressions)}
            FROM participant
        """)

        conn.execute("DROP TABLE participant")

        conn.execute(
            "ALTER TABLE participant_new RENAME TO participant"
        )

        conn.execute("""
            CREATE INDEX IF NOT EXISTS ix_participant_session_id
            ON participant(session_id)
        """)

        conn.execute("COMMIT")
        conn.execute("PRAGMA foreign_keys=ON")

        print("Database migration completed successfully.")

    except Exception:
        try:
            conn.execute("ROLLBACK")
            conn.execute("PRAGMA foreign_keys=ON")
        except Exception:
            pass

        raise

    finally:
        connection.close()


# ---------------- LOGIN PROTECTION ----------------

def login_required(route_function):
    @wraps(route_function)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            flash("Please login first.", "error")
            return redirect(url_for("login"))

        return route_function(*args, **kwargs)

    return wrapper


def role_required(required_role):
    def decorator(route_function):
        @wraps(route_function)
        def wrapper(*args, **kwargs):
            if "user_id" not in session:
                flash("Please login first.", "error")
                return redirect(url_for("login"))

            if session.get("role") != required_role:
                flash(
                    "You are not authorized to access this page.",
                    "error"
                )
                return redirect(url_for("dashboard"))

            return route_function(*args, **kwargs)

        return wrapper

    return decorator


# ---------------- LOGIN ----------------

@app.route("/")
@app.route("/login", methods=["GET", "POST"])
def login():
    if "user_id" in session:
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        user = User.query.filter_by(email=email).first()

        if user and check_password_hash(user.password, password):
            session.clear()
            session["user_id"] = user.id
            session["user_name"] = user.name
            session["user_email"] = user.email
            session["role"] = user.role

            flash("Login successful!", "success")
            return redirect(url_for("dashboard"))

        flash("Invalid email or password.", "error")

    return render_template("login.html")


# ---------------- SIGNUP ----------------

@app.route("/signup", methods=["GET", "POST"])
def signup():
    if "user_id" in session:
        return redirect(url_for("dashboard"))

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        confirm_password = request.form.get(
            "confirm_password", ""
        )

        if not all([name, email, password, confirm_password]):
            flash("Please fill in all the fields.", "error")

        elif len(password) < 6:
            flash(
                "Password must contain at least 6 characters.",
                "error"
            )

        elif password != confirm_password:
            flash("Passwords do not match.", "error")

        elif User.query.filter_by(email=email).first():
            flash("This email is already registered.", "error")

        else:
            new_user = User(
                name=name,
                email=email,
                password=generate_password_hash(password),
                role="participant"
            )

            db.session.add(new_user)
            db.session.commit()

            flash(
                "Account created successfully. Please login.",
                "success"
            )

            return redirect(url_for("login"))

    return render_template("signup.html")


# ---------------- DASHBOARD REDIRECTION ----------------

@app.route("/dashboard")
@login_required
def dashboard():
    role = session.get("role")

    if role == "participant":
        return redirect(url_for("participant_dashboard"))

    if role == "volunteer":
        return redirect(url_for("volunteer_dashboard"))

    if role == "organizer":
        return redirect(url_for("organizer_dashboard"))

    session.clear()
    return redirect(url_for("login"))


# ---------------- PARTICIPANT DASHBOARD ----------------

@app.route("/participant")
@role_required("participant")
def participant_dashboard():
    registrations = Participant.query.filter_by(
        email=session.get("user_email")
    ).order_by(
        Participant.registered_at.desc()
    ).all()

    available_sessions = WorkshopSession.query.filter(
        WorkshopSession.session_date >= date.today()
    ).order_by(
        WorkshopSession.session_date,
        WorkshopSession.start_time
    ).all()

    for item in registrations:
        generate_qr_code(item.registration_code)

    return render_template(
        "index.html",
        workshops=WORKSHOPS,
        registrations=registrations,
        user_name=session.get("user_name"),
        available_sessions=available_sessions
    )


# ---------------- PROFESSIONAL CERTIFICATE GENERATION ----------------

@app.route("/download-certificate/<int:participant_id>")
@role_required("participant")
def download_certificate(participant_id):
    participant = db.session.get(Participant, participant_id)

    if participant is None:
        abort(404)

    if participant.email.lower() != session.get(
        "user_email", ""
    ).lower():
        abort(403)

    if not participant.checked_in or not participant.checked_out:
        flash(
            "Certificate is available only after completing "
            "both Check-In and Check-Out.",
            "error"
        )

        return redirect(url_for("participant_dashboard"))

    output = BytesIO()
    page_width, page_height = landscape(A4)

    pdf = canvas.Canvas(
        output,
        pagesize=(page_width, page_height)
    )

    navy = colors.HexColor("#172554")
    blue = colors.HexColor("#1F4E78")
    gold = colors.HexColor("#D4AF37")
    grey = colors.HexColor("#64748B")

    center_x = page_width / 2

    pdf.setFillColor(colors.white)
    pdf.rect(
        0, 0, page_width, page_height,
        fill=1, stroke=0
    )

    pdf.setStrokeColor(blue)
    pdf.setLineWidth(5)
    pdf.rect(
        22, 22,
        page_width - 44,
        page_height - 44
    )

    pdf.setStrokeColor(gold)
    pdf.setLineWidth(1.5)
    pdf.rect(
        33, 33,
        page_width - 66,
        page_height - 66
    )

    for x in [48, page_width - 48]:
        for y in [48, page_height - 48]:
            pdf.setFillColor(gold)
            pdf.circle(x, y, 5, fill=1, stroke=0)

    pdf.setFillColor(navy)
    pdf.circle(
        center_x, page_height - 75,
        19, fill=1, stroke=0
    )

    pdf.setFillColor(colors.white)
    pdf.setFont("Helvetica-Bold", 12)
    pdf.drawCentredString(
        center_x, page_height - 79, "ES"
    )

    pdf.setFillColor(blue)
    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawCentredString(
        center_x, page_height - 112, "EVENTSYNC"
    )

    pdf.setFillColor(grey)
    pdf.setFont("Helvetica", 9)
    pdf.drawCentredString(
        center_x, page_height - 128,
        "LIVE WORKSHOP CHECK-IN SYSTEM"
    )

    pdf.setFillColor(navy)
    pdf.setFont("Helvetica-Bold", 29)
    pdf.drawCentredString(
        center_x, page_height - 177,
        "CERTIFICATE OF PARTICIPATION"
    )

    pdf.setStrokeColor(gold)
    pdf.setLineWidth(2)
    pdf.line(
        center_x - 170, page_height - 191,
        center_x + 170, page_height - 191
    )

    pdf.setFillColor(grey)
    pdf.setFont("Helvetica", 14)
    pdf.drawCentredString(
        center_x, page_height - 232,
        "This certificate is proudly presented to"
    )

    pdf.setFillColor(blue)
    pdf.setFont("Helvetica-Bold", 27)
    pdf.drawCentredString(
        center_x, page_height - 278,
        participant.name[:65]
    )

    pdf.setStrokeColor(gold)
    pdf.setLineWidth(1)
    pdf.line(
        center_x - 190, page_height - 290,
        center_x + 190, page_height - 290
    )

    pdf.setFillColor(grey)
    pdf.setFont("Helvetica", 13)
    pdf.drawCentredString(
        center_x, page_height - 322,
        "For successfully participating in the workshop"
    )

    pdf.setFillColor(navy)
    pdf.setFont("Helvetica-Bold", 20)
    pdf.drawCentredString(
        center_x, page_height - 359,
        participant.workshop[:65]
    )

    if participant.workshop_session:
        certificate_date = (
            participant.workshop_session.session_date.strftime(
                "%d-%m-%Y"
            )
        )

    elif participant.checked_out_at:
        certificate_date = convert_to_ist(
            participant.checked_out_at
        ).strftime("%d-%m-%Y")

    else:
        certificate_date = "Not available"

    pdf.setFillColor(grey)
    pdf.setFont("Helvetica", 11)
    pdf.drawCentredString(
        center_x, page_height - 389,
        f"Session Date: {certificate_date}"
    )

    # OFFICIAL SEAL - NO SIGNATURE
    seal_x = page_width - 145
    seal_y = 125

    pdf.setStrokeColor(gold)
    pdf.setLineWidth(2)
    pdf.circle(seal_x, seal_y, 34, fill=0, stroke=1)

    pdf.setStrokeColor(blue)
    pdf.setLineWidth(1)
    pdf.circle(seal_x, seal_y, 28, fill=0, stroke=1)

    pdf.setFillColor(blue)
    pdf.setFont("Helvetica-Bold", 8)
    pdf.drawCentredString(
        seal_x, seal_y + 4, "EVENTSYNC"
    )

    pdf.setFont("Helvetica-Bold", 7)
    pdf.drawCentredString(
        seal_x, seal_y - 8, "CERTIFIED"
    )

    certificate_id = f"ESCERT-{participant.registration_code}"

    pdf.setFillColor(blue)
    pdf.setFont("Helvetica-Bold", 9)
    pdf.drawCentredString(
        center_x, 72,
        f"Certificate ID: {certificate_id}"
    )

    pdf.setFillColor(grey)
    pdf.setFont("Helvetica-Oblique", 8)
    pdf.drawCentredString(
        center_x, 54,
        "EventSync - Live Workshop Check-In System"
    )

    pdf.save()
    output.seek(0)

    filename = (
        f"EventSync_Certificate_"
        f"{participant.registration_code}.pdf"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/pdf"
    )


# ---------------- CREATE WORKSHOP SESSION ----------------

@app.route("/create-session", methods=["POST"])
@role_required("organizer")
def create_session():
    workshop = request.form.get("workshop", "").strip()

    session_name = request.form.get(
        "session_name", ""
    ).strip()

    date_value = request.form.get(
        "session_date", ""
    ).strip()

    start_value = request.form.get(
        "start_time", ""
    ).strip()

    end_value = request.form.get(
        "end_time", ""
    ).strip()

    capacity_value = request.form.get(
        "capacity", ""
    ).strip()

    if not all([
        workshop, session_name, date_value,
        start_value, end_value, capacity_value
    ]):
        flash("Please fill in all session details.", "error")
        return redirect(url_for("organizer_dashboard"))

    if workshop not in WORKSHOPS:
        flash("Invalid workshop selected.", "error")
        return redirect(url_for("organizer_dashboard"))

    if session_name not in [
        "Morning Session (FN)",
        "Afternoon Session (AN)"
    ]:
        flash("Invalid session selected.", "error")
        return redirect(url_for("organizer_dashboard"))

    try:
        session_date = date.fromisoformat(date_value)
        start_time = time.fromisoformat(start_value)
        end_time = time.fromisoformat(end_value)
        capacity = int(capacity_value)

    except ValueError:
        flash("Please enter valid session details.", "error")
        return redirect(url_for("organizer_dashboard"))

    if session_date < date.today():
        flash("Session date cannot be in the past.", "error")
        return redirect(url_for("organizer_dashboard"))

    if end_time <= start_time:
        flash(
            "End time must be later than start time.",
            "error"
        )
        return redirect(url_for("organizer_dashboard"))

    if capacity <= 0 or capacity > 10000:
        flash(
            "Capacity must be between 1 and 10000.",
            "error"
        )
        return redirect(url_for("organizer_dashboard"))

    new_session = WorkshopSession(
        workshop=workshop,
        session_name=session_name,
        session_date=session_date,
        start_time=start_time,
        end_time=end_time,
        capacity=capacity
    )

    db.session.add(new_session)
    db.session.commit()

    flash(
        "Workshop session created successfully!",
        "success"
    )

    return redirect(url_for("organizer_dashboard"))


# ---------------- PARTICIPANT REGISTRATION ----------------

@app.route("/register", methods=["POST"])
@role_required("participant")
def register():
    name = request.form.get("name", "").strip()
    email = request.form.get("email", "").strip().lower()
    phone = request.form.get("phone", "").strip()

    session_value = request.form.get(
        "session_id", ""
    ).strip()

    if not all([name, email, phone, session_value]):
        flash(
            "Please fill in all fields and select a session.",
            "error"
        )

        return redirect(url_for("participant_dashboard"))

    if email != session.get("user_email", "").lower():
        flash(
            "Please use your logged-in email address.",
            "error"
        )

        return redirect(url_for("participant_dashboard"))

    if len(name) > 100 or len(email) > 120 or len(phone) > 20:
        flash("Please check your details.", "error")
        return redirect(url_for("participant_dashboard"))

    if not phone.isdigit() or len(phone) != 10:
        flash(
            "Please enter a valid 10-digit phone number.",
            "error"
        )

        return redirect(url_for("participant_dashboard"))

    try:
        session_id = int(session_value)

    except ValueError:
        flash("Invalid session selected.", "error")
        return redirect(url_for("participant_dashboard"))

    try:
        db.session.rollback()
        db.session.execute(text("BEGIN IMMEDIATE"))

        selected_session = db.session.get(
            WorkshopSession, session_id
        )

        if selected_session is None:
            db.session.rollback()

            flash(
                "Selected session does not exist.",
                "error"
            )

            return redirect(url_for("participant_dashboard"))

        if selected_session.session_date < date.today():
            db.session.rollback()

            flash(
                "Registration for this session is closed.",
                "error"
            )

            return redirect(url_for("participant_dashboard"))

        existing = Participant.query.filter_by(
            email=email,
            session_id=session_id
        ).first()

        if existing:
            db.session.rollback()

            flash(
                "You are already registered for this session.",
                "error"
            )

            return redirect(url_for("participant_dashboard"))

        registered_count = Participant.query.filter_by(
            session_id=session_id
        ).count()

        if registered_count >= selected_session.capacity:
            db.session.rollback()

            flash(
                "Sorry! This session is full.",
                "error"
            )

            return redirect(url_for("participant_dashboard"))

        registration_code = (
            "ES" + secrets.token_hex(4).upper()
        )

        participant = Participant(
            name=name,
            email=email,
            phone=phone,
            workshop=selected_session.workshop,
            session_id=session_id,
            registration_code=registration_code
        )

        db.session.add(participant)
        db.session.commit()

        generate_qr_code(registration_code)

    except Exception:
        db.session.rollback()

        app.logger.exception(
            "Participant registration failed"
        )

        flash(
            "Registration failed. Please try again.",
            "error"
        )

        return redirect(url_for("participant_dashboard"))

    return redirect(
        url_for(
            "registration_success",
            code=registration_code
        )
    )


# ---------------- REGISTRATION SUCCESS ----------------

@app.route("/success/<code>")
@login_required
def registration_success(code):
    participant = Participant.query.filter_by(
        registration_code=code
    ).first_or_404()

    if (
        session.get("role") == "participant"
        and participant.email != session.get("user_email")
    ):
        flash(
            "You cannot view another participant's registration.",
            "error"
        )

        return redirect(url_for("participant_dashboard"))

    qr_path = generate_qr_code(
        participant.registration_code
    )

    return render_template(
        "success.html",
        participant=participant,
        qr_path=qr_path
    )


# ---------------- VOLUNTEER DASHBOARD ----------------

@app.route("/volunteer", methods=["GET", "POST"])
@role_required("volunteer")
def volunteer_dashboard():
    participant = None
    searched_code = ""

    if request.method == "POST":
        searched_code = request.form.get(
            "registration_code", ""
        ).strip().upper()

        if searched_code:
            participant = Participant.query.filter_by(
                registration_code=searched_code
            ).first()

            if participant is None:
                flash("Participant not found.", "error")

        else:
            flash(
                "Please enter a registration code.",
                "error"
            )

    total_checked_in = Participant.query.filter_by(
        checked_in=True
    ).count()

    total_checked_out = Participant.query.filter_by(
        checked_out=True
    ).count()

    return render_template(
        "dashboard.html",
        role="Volunteer",
        user_name=session.get("user_name"),
        participant=participant,
        searched_code=searched_code,
        total_checked_in=total_checked_in,
        total_checked_out=total_checked_out
    )


# ---------------- QR SCAN VALIDATION ----------------

@app.route("/verify-qr/<code>")
@role_required("volunteer")
def verify_qr(code):
    code = code.strip().upper()

    participant = Participant.query.filter_by(
        registration_code=code
    ).first()

    if participant is None:
        return {
            "valid": False,
            "message": "Invalid registration QR code."
        }, 404

    return {
        "valid": True,
        "registration_code": participant.registration_code,
        "name": participant.name
    }


# ---------------- CHECK-IN ----------------

@app.route("/check-in/<int:participant_id>", methods=["POST"])
@role_required("volunteer")
def check_in(participant_id):
    participant = db.session.get(
        Participant, participant_id
    )

    if participant is None:
        flash("Participant not found.", "error")
        return redirect(url_for("volunteer_dashboard"))

    if participant.checked_in:
        flash(
            "Participant has already checked in.",
            "error"
        )

        return redirect(url_for("volunteer_dashboard"))

    participant.checked_in = True
    participant.checked_in_at = datetime.utcnow()

    db.session.commit()

    flash(
        f"{participant.name} checked in successfully!",
        "success"
    )

    return redirect(url_for("volunteer_dashboard"))


# ---------------- CHECK-OUT ----------------

@app.route("/check-out/<int:participant_id>", methods=["POST"])
@role_required("volunteer")
def check_out(participant_id):
    participant = db.session.get(
        Participant, participant_id
    )

    if participant is None:
        flash("Participant not found.", "error")
        return redirect(url_for("volunteer_dashboard"))

    if not participant.checked_in:
        flash(
            "Participant must check in first.",
            "error"
        )

        return redirect(url_for("volunteer_dashboard"))

    if participant.checked_out:
        flash(
            "Participant has already checked out.",
            "error"
        )

        return redirect(url_for("volunteer_dashboard"))

    participant.checked_out = True
    participant.checked_out_at = datetime.utcnow()

    db.session.commit()

    flash(
        f"{participant.name} checked out successfully!",
        "success"
    )

    return redirect(url_for("volunteer_dashboard"))


# ---------------- ORGANIZER DASHBOARD + ANALYTICS + SEARCH ----------------

@app.route("/organizer")
@role_required("organizer")
def organizer_dashboard():
    total_participants = Participant.query.count()

    total_checked_in = Participant.query.filter_by(
        checked_in=True
    ).count()

    total_checked_out = Participant.query.filter_by(
        checked_out=True
    ).count()

    total_pending = total_participants - total_checked_in

    attendance_percentage = (
        round(
            total_checked_in / total_participants * 100,
            2
        )
        if total_participants else 0
    )

    workshop_reports = []
    chart_labels = []
    chart_registrations = []
    chart_checkins = []
    chart_checkouts = []

    for workshop in WORKSHOPS:
        registrations = Participant.query.filter_by(
            workshop=workshop
        ).count()

        checked_in = Participant.query.filter_by(
            workshop=workshop,
            checked_in=True
        ).count()

        checked_out = Participant.query.filter_by(
            workshop=workshop,
            checked_out=True
        ).count()

        percentage = (
            round(checked_in / registrations * 100, 2)
            if registrations else 0
        )

        workshop_reports.append({
            "workshop": workshop,
            "registrations": registrations,
            "checked_in": checked_in,
            "checked_out": checked_out,
            "pending": registrations - checked_in,
            "percentage": percentage
        })

        chart_labels.append(workshop)
        chart_registrations.append(registrations)
        chart_checkins.append(checked_in)
        chart_checkouts.append(checked_out)

    workshop_sessions = WorkshopSession.query.order_by(
        WorkshopSession.session_date.desc(),
        WorkshopSession.start_time
    ).all()

    session_reports = []
    session_chart_data = []

    for item in workshop_sessions:
        registrations = Participant.query.filter_by(
            session_id=item.id
        ).count()

        checked_in = Participant.query.filter_by(
            session_id=item.id,
            checked_in=True
        ).count()

        checked_out = Participant.query.filter_by(
            session_id=item.id,
            checked_out=True
        ).count()

        session_reports.append({
            "session": item,
            "registrations": registrations,
            "checked_in": checked_in,
            "checked_out": checked_out,
            "remaining": max(
                item.capacity - registrations, 0
            )
        })

        session_chart_data.append({
            "label": (
                f"{item.workshop} - {item.session_name} "
                f"({item.session_date.strftime('%d-%m-%Y')})"
            ),
            "workshop": item.workshop,
            "registrations": registrations,
            "checked_in": checked_in,
            "checked_out": checked_out
        })

    # PARTICIPANT SEARCH & FILTER

    search_text = request.args.get(
        "search", ""
    ).strip()

    selected_workshop = request.args.get(
        "workshop_filter", "All"
    ).strip()

    selected_session = request.args.get(
        "session_filter", "All"
    ).strip()

    selected_status = request.args.get(
        "status_filter", "All"
    ).strip()

    participant_query = Participant.query

    if search_text:
        search_pattern = f"%{search_text}%"

        participant_query = participant_query.filter(
            Participant.name.ilike(search_pattern)
            | Participant.email.ilike(search_pattern)
            | Participant.registration_code.ilike(search_pattern)
        )

    if selected_workshop in WORKSHOPS:
        participant_query = participant_query.filter_by(
            workshop=selected_workshop
        )

    else:
        selected_workshop = "All"

    valid_sessions = [
        "Morning Session (FN)",
        "Afternoon Session (AN)"
    ]

    if selected_session in valid_sessions:
        participant_query = participant_query.join(
            WorkshopSession,
            Participant.session_id == WorkshopSession.id
        ).filter(
            WorkshopSession.session_name == selected_session
        )

    elif selected_session == "unassigned":
        participant_query = participant_query.filter(
            Participant.session_id.is_(None)
        )

    else:
        selected_session = "All"

    if selected_status == "checked_in":
        participant_query = participant_query.filter(
            Participant.checked_in.is_(True)
        )

    elif selected_status == "pending":
        participant_query = participant_query.filter(
            Participant.checked_in.is_(False)
        )

    elif selected_status == "checked_out":
        participant_query = participant_query.filter(
            Participant.checked_out.is_(True)
        )

    else:
        selected_status = "All"

    filtered_participants = participant_query.order_by(
        Participant.registered_at.desc()
    ).all()

    return render_template(
        "dashboard.html",
        role="Organizer",
        user_name=session.get("user_name"),

        total_participants=total_participants,
        total_checked_in=total_checked_in,
        total_checked_out=total_checked_out,
        total_pending=total_pending,
        attendance_percentage=attendance_percentage,

        workshop_reports=workshop_reports,
        workshop_sessions=workshop_sessions,
        session_reports=session_reports,
        workshops=WORKSHOPS,
        today=date.today().isoformat(),

        chart_labels=chart_labels,
        chart_registrations=chart_registrations,
        chart_checkins=chart_checkins,
        chart_checkouts=chart_checkouts,
        session_chart_data=session_chart_data,

        filtered_participants=filtered_participants,
        search_text=search_text,
        selected_workshop=selected_workshop,
        selected_session=selected_session,
        selected_status=selected_status
    )


# ---------------- EXCEL EXPORT ----------------

@app.route("/export-attendance")
@role_required("organizer")
def export_attendance():
    participants = Participant.query.order_by(
        Participant.workshop,
        Participant.name
    ).all()

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Attendance Report"

    headers = [
        "Participant Name", "Email", "Phone", "Workshop",
        "Session", "Session Date", "Registration Code",
        "Registration Time (IST)", "Check-In Status",
        "Check-In Time (IST)", "Check-Out Status",
        "Check-Out Time (IST)"
    ]

    sheet.append(headers)

    for cell in sheet[1]:
        cell.fill = PatternFill(
            fill_type="solid",
            fgColor="1F4E78"
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    def format_time(value):
        converted = convert_to_ist(value)

        return (
            converted.strftime("%d-%m-%Y %I:%M:%S %p")
            if converted else ""
        )

    for p in participants:
        item = p.workshop_session

        sheet.append([
            p.name,
            p.email,
            p.phone,
            p.workshop,
            item.session_name if item else "Session Not Assigned",
            item.session_date.strftime("%d-%m-%Y") if item else "",
            p.registration_code,
            format_time(p.registered_at),
            "Checked In" if p.checked_in else "Pending",
            format_time(p.checked_in_at),
            "Checked Out" if p.checked_out else "Not Checked Out",
            format_time(p.checked_out_at)
        ])

    widths = [
        24, 30, 16, 26, 22, 16,
        20, 25, 18, 25, 20, 25
    ]

    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[
            get_column_letter(index)
        ].width = width

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions

    output = BytesIO()
    workbook.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="EventSync_Attendance_Report.xlsx",
        mimetype=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        )
    )


# ---------------- PDF EXPORT ----------------

@app.route("/export-attendance-pdf")
@role_required("organizer")
def export_attendance_pdf():
    participants = Participant.query.order_by(
        Participant.workshop,
        Participant.name
    ).all()

    total = len(participants)

    checked_in = sum(
        1 for p in participants if p.checked_in
    )

    checked_out = sum(
        1 for p in participants if p.checked_out
    )

    pending = total - checked_in

    percentage = (
        round(checked_in / total * 100, 2)
        if total else 0
    )

    output = BytesIO()

    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A3),
        rightMargin=25,
        leftMargin=25,
        topMargin=30,
        bottomMargin=30
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "EventSyncTitle",
        parent=styles["Title"],
        fontSize=23,
        textColor=colors.HexColor("#1F4E78"),
        alignment=TA_CENTER
    )

    heading_style = ParagraphStyle(
        "EventSyncHeading",
        parent=styles["Heading2"],
        textColor=colors.HexColor("#1F4E78"),
        spaceBefore=15,
        spaceAfter=10
    )

    cell_style = ParagraphStyle(
        "EventSyncCell",
        parent=styles["Normal"],
        fontSize=7,
        leading=9
    )

    header_style = ParagraphStyle(
        "EventSyncHeader",
        parent=cell_style,
        fontName="Helvetica-Bold",
        textColor=colors.white,
        alignment=TA_CENTER
    )

    def fmt(value):
        converted = convert_to_ist(value)

        return (
            converted.strftime("%d-%m-%Y %I:%M:%S %p")
            if converted else "-"
        )

    story = [
        Paragraph(
            "EventSync Attendance Report",
            title_style
        ),
        Spacer(1, 15),
        Paragraph(
            "Overall Attendance Summary",
            heading_style
        )
    ]

    summary_data = [
        [
            "Total Registrations", "Check-Ins",
            "Check-Outs", "Pending", "Attendance"
        ],
        [
            str(total), str(checked_in),
            str(checked_out), str(pending),
            f"{percentage}%"
        ]
    ]

    summary_table = Table(
        summary_data,
        colWidths=[180] * 5
    )

    summary_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10)
    ]))

    story.append(summary_table)

    story.append(
        Paragraph(
            "Workshop-wise Attendance Report",
            heading_style
        )
    )

    workshop_data = [[
        "Workshop", "Registrations", "Check-Ins",
        "Check-Outs", "Pending", "Attendance %"
    ]]

    for workshop in WORKSHOPS:
        registrations = Participant.query.filter_by(
            workshop=workshop
        ).count()

        cin = Participant.query.filter_by(
            workshop=workshop,
            checked_in=True
        ).count()

        cout = Participant.query.filter_by(
            workshop=workshop,
            checked_out=True
        ).count()

        percent = (
            round(cin / registrations * 100, 2)
            if registrations else 0
        )

        workshop_data.append([
            workshop,
            str(registrations),
            str(cin),
            str(cout),
            str(registrations - cin),
            f"{percent}%"
        ])

    workshop_table = Table(
        workshop_data,
        colWidths=[300, 150, 150, 150, 150, 150]
    )

    workshop_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ALIGN", (1, 0), (-1, -1), "CENTER")
    ]))

    story.append(workshop_table)

    story.append(
        Paragraph(
            "Participant Attendance Details",
            heading_style
        )
    )

    headers = [
        "Participant", "Email", "Phone", "Workshop",
        "Session", "Session Date", "Code",
        "Registration Time", "Check-In",
        "Check-In Time", "Check-Out", "Check-Out Time"
    ]

    participant_data = [
        [Paragraph(escape(h), header_style) for h in headers]
    ]

    for p in participants:
        item = p.workshop_session

        values = [
            p.name,
            p.email,
            p.phone,
            p.workshop,
            item.session_name if item else "Session Not Assigned",
            item.session_date.strftime("%d-%m-%Y") if item else "-",
            p.registration_code,
            fmt(p.registered_at),
            "Checked In" if p.checked_in else "Pending",
            fmt(p.checked_in_at),
            "Checked Out" if p.checked_out else "Not Checked Out",
            fmt(p.checked_out_at)
        ]

        participant_data.append([
            Paragraph(escape(str(v)), cell_style)
            for v in values
        ])

    participant_table = Table(
        participant_data,
        colWidths=[
            90, 130, 65, 105, 85, 75,
            90, 110, 75, 110, 90, 110
        ],
        repeatRows=1
    )

    participant_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F4E78")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE")
    ]))

    story.append(participant_table)

    document.build(story)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name="EventSync_Attendance_Report.pdf",
        mimetype="application/pdf"
    )


# ---------------- CREATE VOLUNTEER ----------------

@app.route("/create-volunteer", methods=["POST"])
@role_required("organizer")
def create_volunteer():
    name = request.form.get("name", "").strip()
    email = request.form.get("email", "").strip().lower()
    password = request.form.get("password", "")

    if not all([name, email, password]):
        flash(
            "Please fill in all volunteer details.",
            "error"
        )

        return redirect(url_for("organizer_dashboard"))

    if len(password) < 6:
        flash(
            "Password must contain at least 6 characters.",
            "error"
        )

        return redirect(url_for("organizer_dashboard"))

    if User.query.filter_by(email=email).first():
        flash(
            "This email is already registered.",
            "error"
        )

        return redirect(url_for("organizer_dashboard"))

    volunteer = User(
        name=name,
        email=email,
        password=generate_password_hash(password),
        role="volunteer"
    )

    db.session.add(volunteer)
    db.session.commit()

    flash(
        f"Volunteer account created successfully for {name}!",
        "success"
    )

    return redirect(url_for("organizer_dashboard"))


# ---------------- LOGOUT ----------------

@app.route("/logout")
@login_required
def logout():
    session.clear()

    flash(
        "You have logged out successfully.",
        "success"
    )

    return redirect(url_for("login"))


# ---------------- DEFAULT ORGANIZER ----------------

def create_default_organizer():
    organizer = User.query.filter_by(
        email="admin@eventsync.com"
    ).first()

    if organizer:
        print("Existing Organizer Account Found.")
        return

    admin_email = os.environ.get("DEFAULT_ADMIN_EMAIL")
    admin_password = os.environ.get("DEFAULT_ADMIN_PASSWORD")

    if not admin_email or not admin_password:
        print(
            "Default Organizer was not created. "
            "Set DEFAULT_ADMIN_EMAIL and DEFAULT_ADMIN_PASSWORD."
        )

        return

    if len(admin_password) < 12:
        print(
            "Default Organizer was not created. "
            "Admin password must contain at least 12 characters."
        )

        return

    organizer = User(
        name="EventSync Admin",
        email=admin_email.strip().lower(),
        password=generate_password_hash(admin_password),
        role="organizer"
    )

    db.session.add(organizer)
    db.session.commit()

    print("Default Organizer Account Created.")
    print(f"Email: {admin_email}")


# ---------------- DATABASE INITIALIZATION ----------------

def initialize_database():
    with app.app_context():
        db.create_all()

        if db.engine.dialect.name == "sqlite":
            migrate_database()

        create_default_organizer()

    print("Database ready.")


# ---------------- RUN APPLICATION ----------------

if __name__ == "__main__":

    initialize_database()

    if os.environ.get("OPEN_BROWSER", "true").lower() == "true":
        Timer(
            1,
            lambda: webbrowser.open_new(
                "http://127.0.0.1:5000/"
            )
        ).start()

    debug_mode = (
        os.environ.get("FLASK_DEBUG", "true").lower() == "true"
    )

    app.run(
        debug=debug_mode,
        use_reloader=False
    )

else:
    # Render / Gunicorn import pannumbodhu database initialize aagum.
    initialize_database()