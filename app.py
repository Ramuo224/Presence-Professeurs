from __future__ import annotations

import csv
import hashlib
import hmac
import io
import ipaddress
import json
import logging
import os
import secrets
import time
from datetime import datetime, timedelta, timezone
from functools import wraps
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urljoin, urlsplit
from urllib.request import Request, urlopen
from zipfile import BadZipFile

import qrcode
from flask import (
    Flask,
    abort,
    current_app,
    flash,
    jsonify,
    make_response,
    redirect,
    render_template,
    request,
    send_file,
    session,
    url_for,
)
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from sqlalchemy import case, select, update
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename
from xml.sax.saxutils import escape

db = SQLAlchemy()
MIN_STUDENT_VERIFICATION_CODE_LENGTH = 16


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


def as_utc(value: datetime) -> datetime:
    return value.replace(tzinfo=timezone.utc) if value.tzinfo is None else value


def hash_secret(value: str, salt: bytes | None = None) -> str:
    salt = salt or secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", value.encode("utf-8"), salt, 310_000)
    return f"{salt.hex()}:{digest.hex()}"


def check_secret(value: str, encoded: str | None) -> bool:
    if not encoded:
        return False
    try:
        salt_hex, digest_hex = encoded.split(":", 1)
        digest = hashlib.pbkdf2_hmac(
            "sha256", value.encode("utf-8"), bytes.fromhex(salt_hex), 310_000
        )
        return hmac.compare_digest(digest.hex(), digest_hex)
    except (ValueError, TypeError):
        return False


class Teacher(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(254), unique=True, nullable=False, index=True)
    password_hash = db.Column(db.String(256), nullable=False)
    created_at = db.Column(db.DateTime(timezone=True), nullable=False, default=utcnow)
    classrooms = db.relationship(
        "Classroom", back_populates="teacher", cascade="all, delete-orphan"
    )


class Classroom(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(
        db.Integer, db.ForeignKey("teacher.id", ondelete="CASCADE"), nullable=False
    )
    name = db.Column(db.String(120), nullable=False)
    subject = db.Column(db.String(120), nullable=False, default="")
    school_year = db.Column(db.String(20), nullable=False, default="")
    wifi_ip = db.Column(db.String(45))
    created_at = db.Column(db.DateTime(timezone=True), nullable=False, default=utcnow)
    teacher = db.relationship("Teacher", back_populates="classrooms")
    students = db.relationship(
        "Student", back_populates="classroom", cascade="all, delete-orphan"
    )
    calls = db.relationship(
        "AttendanceCall", back_populates="classroom", cascade="all, delete-orphan"
    )


class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    classroom_id = db.Column(
        db.Integer, db.ForeignKey("classroom.id", ondelete="CASCADE"), nullable=False
    )
    student_number = db.Column(db.String(80), nullable=False)
    last_name = db.Column(db.String(100), nullable=False)
    first_name = db.Column(db.String(100), nullable=False)
    verification_hash = db.Column(db.String(256), nullable=False)
    device_hash = db.Column(db.String(64), unique=True)
    device_linked_at = db.Column(db.DateTime(timezone=True))
    classroom = db.relationship("Classroom", back_populates="students")
    attendances = db.relationship(
        "Attendance", back_populates="student", cascade="all, delete-orphan"
    )
    __table_args__ = (
        db.UniqueConstraint("classroom_id", "student_number", name="uq_student_number"),
    )


class AttendanceCall(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    classroom_id = db.Column(
        db.Integer, db.ForeignKey("classroom.id", ondelete="CASCADE"), nullable=False
    )
    started_at = db.Column(db.DateTime(timezone=True), nullable=False, default=utcnow)
    closed_at = db.Column(db.DateTime(timezone=True))
    tolerance_minutes = db.Column(db.Integer, nullable=False, default=10)
    absence_minutes = db.Column(db.Integer, nullable=False, default=30)
    wifi_required = db.Column(db.Boolean, nullable=False, default=False)
    qr_secret = db.Column(db.String(64), nullable=False)
    status = db.Column(db.String(12), nullable=False, default="open")
    classroom = db.relationship("Classroom", back_populates="calls")
    attendances = db.relationship(
        "Attendance", back_populates="call", cascade="all, delete-orphan"
    )


class Attendance(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    call_id = db.Column(
        db.Integer,
        db.ForeignKey("attendance_call.id", ondelete="CASCADE"),
        nullable=False,
    )
    student_id = db.Column(
        db.Integer, db.ForeignKey("student.id", ondelete="CASCADE"), nullable=False
    )
    status = db.Column(db.String(12), nullable=False, default="absent")
    scanned_at = db.Column(db.DateTime(timezone=True))
    late_minutes = db.Column(db.Integer, nullable=False, default=0)
    source = db.Column(db.String(12), nullable=False, default="qr")
    correction_reason = db.Column(db.String(300))
    ip_address = db.Column(db.String(45))
    call = db.relationship("AttendanceCall", back_populates="attendances")
    student = db.relationship("Student", back_populates="attendances")
    __table_args__ = (
        db.UniqueConstraint("call_id", "student_id", name="uq_call_student"),
    )


class AuditLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(
        db.Integer, db.ForeignKey("teacher.id", ondelete="CASCADE"), nullable=False
    )
    action = db.Column(db.String(40), nullable=False)
    target_id = db.Column(db.Integer, nullable=False)
    detail = db.Column(db.String(300), nullable=False, default="")
    created_at = db.Column(db.DateTime(timezone=True), nullable=False, default=utcnow)


class PasswordReset(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(
        db.Integer, db.ForeignKey("teacher.id", ondelete="CASCADE"), nullable=False
    )
    token_hash = db.Column(db.String(64), nullable=False, unique=True)
    expires_at = db.Column(db.DateTime(timezone=True), nullable=False)
    used_at = db.Column(db.DateTime(timezone=True))


class RegistrationRequest(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(120), nullable=False)
    email = db.Column(db.String(254), nullable=False, unique=True, index=True)
    password_hash = db.Column(db.String(256))
    token_hash = db.Column(db.String(64), nullable=False, unique=True)
    expires_at = db.Column(db.DateTime(timezone=True), nullable=False)
    created_at = db.Column(db.DateTime(timezone=True), nullable=False, default=utcnow)
    decided_at = db.Column(db.DateTime(timezone=True))
    approved = db.Column(db.Boolean)


class Attempt(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    key = db.Column(db.String(120), nullable=False, unique=True)
    window_start = db.Column(db.DateTime(timezone=True), nullable=False)
    count = db.Column(db.Integer, nullable=False, default=0)


def create_app(test_config: dict | None = None) -> Flask:
    app = Flask(__name__, instance_relative_config=True)
    Path(app.instance_path).mkdir(parents=True, exist_ok=True)
    database_url = os.environ.get("DATABASE_URL", "sqlite:///presence.db")
    if database_url.startswith("postgres://"):
        database_url = "postgresql+psycopg://" + database_url[len("postgres://") :]
    elif database_url.startswith("postgresql://"):
        database_url = "postgresql+psycopg://" + database_url[len("postgresql://") :]
    app.config.from_mapping(
        SECRET_KEY=os.environ.get("SECRET_KEY") or secrets.token_hex(32),
        SQLALCHEMY_DATABASE_URI=database_url,
        SQLALCHEMY_TRACK_MODIFICATIONS=False,
        MAX_CONTENT_LENGTH=2 * 1024 * 1024,
        SESSION_COOKIE_HTTPONLY=True,
        SESSION_COOKIE_SAMESITE="Lax",
        REMEMBER_COOKIE_HTTPONLY=True,
        QR_PERIOD_SECONDS=20,
        REGISTRATION_APPROVAL_EMAIL=os.environ.get(
            "REGISTRATION_APPROVAL_EMAIL", ""
        ).strip(),
        PUBLIC_BASE_URL=os.environ.get("PUBLIC_BASE_URL", "").strip().rstrip("/"),
        BREVO_API_KEY=os.environ.get("BREVO_API_KEY", "").strip(),
        EMAIL_FROM=os.environ.get("EMAIL_FROM", "").strip(),
    )
    if test_config:
        app.config.update(test_config)
    if os.environ.get("TRUST_PROXY") == "1":
        from werkzeug.middleware.proxy_fix import ProxyFix

        app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1)

    db.init_app(app)

    with app.app_context():
        db.create_all()

    @app.before_request
    def protect_mutations():
        if request.method not in {"POST", "PUT", "PATCH", "DELETE"}:
            return None
        supplied = request.headers.get("X-CSRF-Token")
        if not supplied and request.form:
            supplied = request.form.get("csrf_token")
        expected = session.get("_csrf_token")
        if not supplied or not expected or not hmac.compare_digest(supplied, expected):
            if request.is_json or request.path.startswith("/api/"):
                return jsonify(error="Jeton CSRF invalide. Rechargez la page."), 400
            abort(400, description="Jeton CSRF invalide. Rechargez la page.")
        return None

    @app.after_request
    def security_headers(response):
        response.headers.setdefault("X-Content-Type-Options", "nosniff")
        response.headers.setdefault("X-Frame-Options", "DENY")
        response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
        if request.is_secure:
            response.headers.setdefault("Strict-Transport-Security", "max-age=31536000")
        return response

    @app.context_processor
    def template_context():
        token = session.get("_csrf_token")
        if not token:
            token = secrets.token_urlsafe(32)
            session["_csrf_token"] = token
        return {"csrf_token": token, "current_teacher": current_teacher()}

    register_routes(app)
    return app


def current_teacher() -> Teacher | None:
    teacher_id = session.get("teacher_id")
    if not teacher_id:
        return None
    teacher = db.session.get(Teacher, teacher_id)
    session_version = session.get("_teacher_session_version")
    if (
        teacher is None
        or not isinstance(session_version, str)
        or not hmac.compare_digest(session_version, teacher_session_version(teacher))
    ):
        session.pop("teacher_id", None)
        session.pop("_teacher_session_version", None)
        return None
    return teacher


def teacher_session_version(teacher: Teacher) -> str:
    secret_key = current_app.secret_key
    if secret_key is None:
        raise RuntimeError("SECRET_KEY is not configured.")
    key = secret_key.encode("utf-8") if isinstance(secret_key, str) else secret_key
    return hmac.new(
        key, teacher.password_hash.encode("utf-8"), hashlib.sha256
    ).hexdigest()


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if current_teacher() is None:
            if request.is_json or request.path.startswith("/api/"):
                return jsonify(error="Connexion requise."), 401
            return redirect(url_for("login", next=request.full_path))
        return view(*args, **kwargs)

    return wrapped


def owned_class(class_id: int) -> Classroom:
    classroom = db.session.get(Classroom, class_id)
    if classroom is None or classroom.teacher_id != session.get("teacher_id"):
        abort(404)
    return classroom


def owned_call(call_id: int) -> AttendanceCall:
    call = db.session.get(AttendanceCall, call_id)
    if (
        call is None
        or call.classroom.teacher_id != session.get("teacher_id")
    ):
        abort(404)
    return call


def log_action(action: str, target_id: int, detail: str = "") -> None:
    db.session.add(
        AuditLog(
            teacher_id=session["teacher_id"],
            action=action,
            target_id=target_id,
            detail=detail[:300],
        )
    )


def client_ip() -> str:
    return request.remote_addr or "0.0.0.0"


def consume_attempt(
    scope: str, limit: int, window_seconds: int, identity: str = ""
) -> bool:
    now = utcnow()
    identity_hash = hashlib.sha256(identity.strip().casefold().encode()).hexdigest()[:16]
    key = f"{scope}:{client_ip()}:{identity_hash}"
    dialect = db.engine.dialect.name
    if dialect == "sqlite":
        from sqlalchemy.dialects.sqlite import insert as dialect_insert
    elif dialect == "postgresql":
        from sqlalchemy.dialects.postgresql import insert as dialect_insert
    else:
        raise RuntimeError(f"Rate limiting is not configured for database dialect {dialect}.")
    expired = Attempt.window_start <= now - timedelta(seconds=window_seconds)
    statement = dialect_insert(Attempt).values(
        key=key, window_start=now, count=1
    )
    statement = statement.on_conflict_do_update(
        index_elements=[Attempt.key],
        set_={
            "count": case((expired, 1), else_=Attempt.count + 1),
            "window_start": case((expired, now), else_=Attempt.window_start),
        },
    )
    db.session.execute(statement)
    count = db.session.execute(
        select(Attempt.count).where(Attempt.key == key)
    ).scalar_one()
    db.session.commit()
    return count <= limit


def qr_token(call: AttendanceCall, period: int) -> str:
    message = f"{call.id}:{period}".encode("utf-8")
    return hmac.new(call.qr_secret.encode("ascii"), message, hashlib.sha256).hexdigest()


def valid_qr_token(call: AttendanceCall, token: str, now: datetime | None = None) -> bool:
    period = int((now or utcnow()).timestamp()) // current_app.config["QR_PERIOD_SECONDS"]
    return any(
        hmac.compare_digest(token, qr_token(call, candidate))
        for candidate in (period, period - 1)
    )


def device_tokens() -> dict[str, str]:
    raw = request.cookies.get("presence_devices", "")
    if not raw:
        return {}
    try:
        decoded = json.loads(raw)
    except (ValueError, TypeError):
        return {}
    if not isinstance(decoded, dict):
        return {}
    return {
        str(key): value
        for key, value in decoded.items()
        if isinstance(value, str) and len(value) == 64
    }


def student_for_device(class_id: int) -> tuple[Student | None, str | None]:
    token = device_tokens().get(str(class_id))
    if not token:
        return None, None
    digest = hashlib.sha256(token.encode("ascii")).hexdigest()
    student = db.session.execute(
        select(Student).where(
            Student.classroom_id == class_id, Student.device_hash == digest
        )
    ).scalar_one_or_none()
    return student, token


def attendance_rows(call: AttendanceCall):
    rows = db.session.execute(
        select(Attendance)
        .where(Attendance.call_id == call.id)
        .join(Student)
        .order_by(Student.last_name, Student.first_name, Student.student_number)
    ).scalars()
    return list(rows)


def attendance_payload(call: AttendanceCall) -> dict:
    rows = attendance_rows(call)
    return {
        "call_id": call.id,
        "status": call.status,
        "started_at": as_utc(call.started_at).isoformat(),
        "closed_at": as_utc(call.closed_at).isoformat() if call.closed_at else None,
        "total": len(rows),
        "present": sum(row.status in {"on_time", "late"} for row in rows),
        "on_time": sum(row.status == "on_time" for row in rows),
        "late": sum(row.status == "late" for row in rows),
        "absent": sum(row.status == "absent" for row in rows),
        "students": [
            {
                "attendance_id": row.id,
                "student_id": row.student.id,
                "number": row.student.student_number,
                "name": f"{row.student.first_name} {row.student.last_name}",
                "status": row.status,
                "scanned_at": as_utc(row.scanned_at).strftime("%H:%M:%S")
                if row.scanned_at
                else "",
                "late_minutes": row.late_minutes,
                "reason": row.correction_reason or "",
            }
            for row in rows
        ],
    }


def make_device_cookie(response, class_id: int, token: str) -> None:
    tokens = device_tokens()
    tokens[str(class_id)] = token
    serialized = json.dumps(tokens, separators=(",", ":"))
    response.set_cookie(
        "presence_devices",
        serialized,
        max_age=60 * 60 * 24 * 365,
        secure=request.is_secure or current_app.config.get("FORCE_SECURE_COOKIES", False),
        httponly=True,
        samesite="Lax",
        path="/",
    )


class EmailDeliveryError(RuntimeError):
    pass


def email_delivery_configured() -> bool:
    return bool(
        current_app.config.get("BREVO_API_KEY")
        and current_app.config.get("EMAIL_FROM")
    )


def send_transactional_email(recipient: str, subject: str, content: str) -> bool:
    if not email_delivery_configured():
        return False

    payload = json.dumps(
        {
            "sender": {
                "name": "Présence",
                "email": current_app.config["EMAIL_FROM"],
            },
            "to": [{"email": recipient}],
            "subject": subject,
            "textContent": content,
        }
    )
    api_request = Request(
        "https://api.brevo.com/v3/smtp/email",
        data=payload.encode("utf-8"),
        headers={
            "accept": "application/json",
            "api-key": current_app.config["BREVO_API_KEY"],
            "content-type": "application/json",
        },
        method="POST",
    )
    try:
        with urlopen(api_request, timeout=10) as response:
            if not 200 <= response.status < 300:
                raise EmailDeliveryError(
                    f"Brevo returned unexpected HTTP status {response.status}."
                )
    except HTTPError as exc:
        raise EmailDeliveryError(
            f"Brevo rejected the email request (HTTP {exc.code})."
        ) from None
    except URLError as exc:
        raise EmailDeliveryError("Could not connect to Brevo's email API.") from exc
    return True


def send_password_reset_email(email: str, reset_url: str) -> bool:
    return send_transactional_email(
        email,
        "Réinitialisation de votre mot de passe",
        "Pour choisir un nouveau mot de passe, ouvrez ce lien valable 30 minutes :\n"
        f"{reset_url}\n\nSi vous n'êtes pas à l'origine de cette demande, ignorez cet e-mail.",
    )


def send_registration_approval_email(
    admin_email: str,
    applicant_name: str,
    applicant_email: str,
    review_url: str,
) -> bool:
    return send_transactional_email(
        admin_email,
        "Demande d'inscription à Présence",
        "Une nouvelle inscription attend votre décision.\n\n"
        f"Nom : {applicant_name}\n"
        f"Adresse e-mail : {applicant_email}\n\n"
        "Pour examiner la demande et l'approuver ou la refuser, ouvrez ce lien "
        "dans les 24 heures :\n"
        f"{review_url}\n\n"
        "L'ouverture du lien ne prend aucune décision. Vous devrez confirmer "
        "votre choix sur la page.",
    )


def parse_roster(file_storage):
    filename = secure_filename(file_storage.filename or "")
    if not filename:
        raise ValueError("Choisissez un fichier CSV ou Excel.")
    extension = Path(filename).suffix.lower()
    if extension == ".csv":
        raw_content = file_storage.stream.read()
        try:
            content = raw_content.decode("utf-8-sig")
        except UnicodeDecodeError:
            content = raw_content.decode("cp1252")
        sample = content[:8192]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
            delimiter = dialect.delimiter
        except csv.Error:
            first_line = content.splitlines()[0] if content else ""
            delimiter = max((",", ";", "\t"), key=first_line.count)
        reader = csv.DictReader(io.StringIO(content), delimiter=delimiter)
        rows = list(reader)
    elif extension in {".xlsx", ".xlsm"}:
        try:
            workbook = load_workbook(file_storage.stream, read_only=True, data_only=True)
        except (BadZipFile, InvalidFileException) as exc:
            raise ValueError(
                "Le fichier Excel est illisible. Enregistrez-le au format .xlsx ou .xlsm."
            ) from exc
        sheet = workbook.active
        values = sheet.iter_rows(values_only=True)
        headers = [str(value or "").strip() for value in next(values, ())]
        rows = [dict(zip(headers, row)) for row in values]
        workbook.close()
    else:
        raise ValueError("Format non pris en charge. Utilisez un fichier .csv ou .xlsx.")
    if len(rows) > 2000:
        raise ValueError("Le fichier ne peut pas contenir plus de 2 000 étudiants.")
    cleaned = []
    for row_number, raw in enumerate(rows, start=2):
        row = {str(key or "").strip().lower(): value for key, value in raw.items()}

        def field(*names):
            for name in names:
                if name in row and row[name] is not None:
                    return str(row[name]).strip()
            return ""

        number = field("matricule", "student_number", "numero")
        first = field("prénom", "prenom", "first_name")
        last = field("nom", "last_name")
        verification = field(
            "code de vérification", "code_verification", "code de verification", "code"
        )
        if not any((number, first, last, verification)):
            continue
        if not all((number, first, last, verification)):
            raise ValueError(f"Ligne {row_number} : matricule, nom, prénom et code requis.")
        if len(verification) < MIN_STUDENT_VERIFICATION_CODE_LENGTH:
            raise ValueError(
                f"Ligne {row_number} : le code de vérification doit contenir "
                f"au moins {MIN_STUDENT_VERIFICATION_CODE_LENGTH} caractères."
            )
        if len(verification) > 200:
            raise ValueError(f"Ligne {row_number} : le code de vérification est trop long.")
        cleaned.append((number, last, first, verification))
    if not cleaned:
        raise ValueError("Aucun étudiant valide trouvé dans le fichier.")
    return cleaned


def safe_excel_value(value):
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@", "\t", "\r")):
        return f"'{value}"
    return value


def register_routes(app: Flask) -> None:
    @app.get("/")
    def index():
        if current_teacher() is None:
            return redirect(url_for("login"))
        classes = db.session.execute(
            select(Classroom)
            .where(Classroom.teacher_id == session["teacher_id"])
            .order_by(Classroom.created_at.desc())
        ).scalars()
        cards = []
        for classroom in classes:
            latest = db.session.execute(
                select(AttendanceCall)
                .where(AttendanceCall.classroom_id == classroom.id)
                .order_by(AttendanceCall.started_at.desc())
                .limit(1)
            ).scalar_one_or_none()
            recent = attendance_payload(latest) if latest else None
            cards.append((classroom, recent, latest))
        total_students = sum(len(classroom.students) for classroom, _, _ in cards)
        return render_template(
            "dashboard.html", classes=cards, total_students=total_students
        )

    @app.route("/inscription", methods=["GET", "POST"])
    def register():
        if request.method == "POST":
            name = request.form.get("name", "").strip()
            email = request.form.get("email", "").strip().lower()
            password = request.form.get("password", "")
            if not name or len(name) > 120 or len(email) > 254 or "@" not in email:
                flash("Vérifiez votre nom et votre adresse e-mail.", "error")
            elif len(password) < 10:
                flash("Le mot de passe doit contenir au moins 10 caractères.", "error")
            elif db.session.execute(
                select(Teacher).where(Teacher.email == email)
            ).scalar_one_or_none():
                flash("Un compte existe déjà pour cette adresse e-mail.", "error")
            elif not consume_attempt("registration-ip", 5, 3600) or not consume_attempt(
                "registration-email", 2, 86400, email
            ):
                flash("Trop de demandes d’inscription. Réessayez plus tard.", "error")
            else:
                now = utcnow()
                registration = db.session.execute(
                    select(RegistrationRequest).where(
                        RegistrationRequest.email == email
                    )
                ).scalar_one_or_none()
                if (
                    registration is not None
                    and registration.decided_at is None
                    and as_utc(registration.expires_at) > now
                ):
                    flash("Une demande est déjà en attente pour cette adresse.", "error")
                    return render_template("auth.html", mode="register")

                admin_email = current_app.config["REGISTRATION_APPROVAL_EMAIL"]
                public_base_url = current_app.config["PUBLIC_BASE_URL"]
                parsed_base_url = urlsplit(public_base_url)
                valid_base_url = (
                    parsed_base_url.scheme == "https"
                    and parsed_base_url.netloc
                    and not parsed_base_url.username
                    and not parsed_base_url.password
                    and not parsed_base_url.query
                    and not parsed_base_url.fragment
                )
                if not admin_email or not valid_base_url:
                    current_app.logger.error(
                        "Approbation d'inscription non configurée "
                        "(REGISTRATION_APPROVAL_EMAIL ou PUBLIC_BASE_URL manquant/invalide)"
                    )
                    flash(
                        "Les inscriptions sont temporairement indisponibles. "
                        "L’administrateur doit vérifier la configuration.",
                        "error",
                    )
                else:
                    raw_token = secrets.token_urlsafe(32)
                    token_hash = hashlib.sha256(raw_token.encode()).hexdigest()
                    if registration is None:
                        registration = RegistrationRequest(
                            name=name,
                            email=email,
                            password_hash=generate_password_hash(password),
                            token_hash=token_hash,
                            expires_at=now + timedelta(hours=24),
                        )
                        db.session.add(registration)
                    else:
                        registration.name = name
                        registration.password_hash = generate_password_hash(password)
                        registration.token_hash = token_hash
                        registration.expires_at = now + timedelta(hours=24)
                        registration.created_at = now
                        registration.decided_at = None
                        registration.approved = None

                    review_path = url_for("review_registration", token=raw_token)
                    review_url = urljoin(
                        public_base_url + "/", review_path.lstrip("/")
                    )
                    try:
                        email_sent = send_registration_approval_email(
                            admin_email, name, email, review_url
                        )
                        if not email_sent:
                            db.session.rollback()
                            current_app.logger.error(
                                "BREVO_API_KEY ou EMAIL_FROM non configuré "
                                "pour l'approbation des inscriptions"
                            )
                            flash(
                                "La demande n’a pas été envoyée. "
                                "L’administrateur doit vérifier la configuration e-mail.",
                                "error",
                            )
                        else:
                            db.session.commit()
                            flash(
                                "Votre demande a été envoyée. Vous pourrez vous connecter "
                                "après son approbation.",
                                "success",
                            )
                    except (EmailDeliveryError, OSError, ValueError):
                        db.session.rollback()
                        current_app.logger.exception(
                            "Échec d'envoi de la demande d'approbation d'inscription"
                        )
                        flash(
                            "L’envoi de la demande a échoué. Réessayez plus tard "
                            "ou contactez l’administrateur.",
                            "error",
                        )
        return render_template("auth.html", mode="register")

    @app.route("/inscription/validation/<token>", methods=["GET", "POST"])
    def review_registration(token):
        token_hash = hashlib.sha256(token.encode()).hexdigest()
        registration = db.session.execute(
            select(RegistrationRequest).where(
                RegistrationRequest.token_hash == token_hash
            )
        ).scalar_one_or_none()
        if registration is None:
            return render_template(
                "registration_review.html", status="unavailable", registration=None
            ), 404

        if registration.decided_at is not None:
            status = "approved" if registration.approved else "rejected"
            return render_template(
                "registration_review.html",
                status=status,
                registration=registration,
            )
        if as_utc(registration.expires_at) <= utcnow():
            return render_template(
                "registration_review.html",
                status="expired",
                registration=registration,
            ), 410

        if request.method == "POST":
            decision = request.form.get("decision")
            if decision not in {"approve", "reject"}:
                abort(400, description="Décision d’approbation invalide.")
            if decision == "approve":
                existing_teacher = db.session.execute(
                    select(Teacher).where(Teacher.email == registration.email)
                ).scalar_one_or_none()
                if existing_teacher is not None:
                    return render_template(
                        "registration_review.html",
                        status="already_exists",
                        registration=registration,
                    ), 409
                if registration.password_hash is None:
                    return render_template(
                        "registration_review.html",
                        status="unavailable",
                        registration=None,
                    ), 410
                db.session.add(
                    Teacher(
                        name=registration.name,
                        email=registration.email,
                        password_hash=registration.password_hash,
                    )
                )
                registration.approved = True
            else:
                registration.approved = False
            registration.password_hash = None
            registration.decided_at = utcnow()
            db.session.commit()
            status = "approved" if decision == "approve" else "rejected"
            return render_template(
                "registration_review.html",
                status=status,
                registration=registration,
            )

        return render_template(
            "registration_review.html",
            status="pending",
            registration=registration,
        )

    @app.route("/connexion", methods=["GET", "POST"])
    def login():
        if request.method == "POST":
            email = request.form.get("email", "").strip().lower()
            password = request.form.get("password", "")
            if not consume_attempt("login", 10, 60):
                flash("Trop de tentatives. Réessayez dans une minute.", "error")
            else:
                teacher = db.session.execute(
                    select(Teacher).where(Teacher.email == email)
                ).scalar_one_or_none()
                if teacher is None or not check_password_hash(
                    teacher.password_hash, password
                ):
                    pending = db.session.execute(
                        select(RegistrationRequest).where(
                            RegistrationRequest.email == email,
                            RegistrationRequest.decided_at.is_(None),
                        )
                    ).scalar_one_or_none()
                    if (
                        pending is not None
                        and as_utc(pending.expires_at) > utcnow()
                        and pending.password_hash is not None
                        and check_password_hash(pending.password_hash, password)
                    ):
                        flash(
                            "Votre demande d’inscription attend l’approbation "
                            "de l’administrateur.",
                            "error",
                        )
                    else:
                        flash("Adresse e-mail ou mot de passe incorrect.", "error")
                else:
                    session.clear()
                    session["teacher_id"] = teacher.id
                    session["_teacher_session_version"] = teacher_session_version(teacher)
                    flash("Bienvenue, votre session est ouverte.", "success")
                    return redirect(url_for("index"))
        return render_template("auth.html", mode="login")

    @app.post("/deconnexion")
    @login_required
    def logout():
        session.clear()
        flash("Vous êtes déconnecté.", "success")
        return redirect(url_for("login"))

    @app.route("/mot-de-passe-oublie", methods=["GET", "POST"])
    def forgot_password():
        if request.method == "POST":
            email = request.form.get("email", "").strip().lower()
            teacher = db.session.execute(
                select(Teacher).where(Teacher.email == email)
            ).scalar_one_or_none()
            if teacher and email_delivery_configured():
                raw_token = secrets.token_urlsafe(32)
                db.session.add(
                    PasswordReset(
                        teacher_id=teacher.id,
                        token_hash=hashlib.sha256(raw_token.encode()).hexdigest(),
                        expires_at=utcnow() + timedelta(minutes=30),
                    )
                )
                db.session.commit()
                public_base_url = (
                    current_app.config.get("PUBLIC_BASE_URL") or request.url_root
                ).rstrip("/")
                reset_url = urljoin(
                    public_base_url + "/",
                    url_for("reset_password", token=raw_token).lstrip("/"),
                )
                try:
                    email_sent = send_password_reset_email(email, reset_url)
                    if not email_sent:
                        current_app.logger.error(
                            "BREVO_API_KEY ou EMAIL_FROM non configuré pour le reset de mot de passe"
                        )
                except (EmailDeliveryError, OSError, ValueError):
                    current_app.logger.exception("Échec d'envoi du courriel de réinitialisation")
                    flash(
                        "L'envoi du courriel a échoué. Vérifiez la configuration "
                        "de l’envoi e-mail.",
                        "error",
                    )
                    return render_template("auth.html", mode="forgot")
            elif teacher:
                current_app.logger.warning(
                    "BREVO_API_KEY ou EMAIL_FROM non configuré pour le reset de mot de passe"
                )
            flash(
                "Si cette adresse est associée à un compte et que le courriel est configuré, "
                "un lien de réinitialisation a été envoyé.",
                "success",
            )
            return redirect(url_for("login"))
        return render_template("auth.html", mode="forgot")

    @app.route("/mot-de-passe/<token>", methods=["GET", "POST"])
    def reset_password(token):
        token_hash = hashlib.sha256(token.encode()).hexdigest()
        reset = db.session.execute(
            select(PasswordReset).where(PasswordReset.token_hash == token_hash)
        ).scalar_one_or_none()
        if (
            reset is None
            or reset.used_at is not None
            or as_utc(reset.expires_at) < utcnow()
        ):
            abort(400, description="Ce lien est invalide ou expiré.")
        if request.method == "POST":
            password = request.form.get("password", "")
            if len(password) < 10:
                flash("Le mot de passe doit contenir au moins 10 caractères.", "error")
            else:
                teacher = db.session.get(Teacher, reset.teacher_id)
                teacher.password_hash = generate_password_hash(password)
                reset.used_at = utcnow()
                db.session.commit()
                session.clear()
                flash("Votre mot de passe a été modifié. Connectez-vous.", "success")
                return redirect(url_for("login"))
        return render_template("auth.html", mode="reset")

    @app.post("/classes")
    @login_required
    def create_class():
        name = request.form.get("name", "").strip()
        subject = request.form.get("subject", "").strip()
        school_year = request.form.get("school_year", "").strip()
        if not name or len(name) > 120 or len(subject) > 120 or len(school_year) > 20:
            flash("Le nom de la classe est requis (120 caractères maximum).", "error")
            return redirect(url_for("index"))
        classroom = Classroom(
            teacher_id=session["teacher_id"],
            name=name,
            subject=subject,
            school_year=school_year,
        )
        db.session.add(classroom)
        db.session.commit()
        flash("La classe a été créée.", "success")
        return redirect(url_for("class_detail", class_id=classroom.id))

    @app.get("/classes/<int:class_id>")
    @login_required
    def class_detail(class_id):
        classroom = owned_class(class_id)
        students = db.session.execute(
            select(Student)
            .where(Student.classroom_id == classroom.id)
            .order_by(Student.last_name, Student.first_name)
        ).scalars()
        calls = db.session.execute(
            select(AttendanceCall)
            .where(AttendanceCall.classroom_id == classroom.id)
            .order_by(AttendanceCall.started_at.desc())
        ).scalars()
        statistics = {}
        for student in students:
            rows = db.session.execute(
                select(Attendance).join(AttendanceCall).where(
                    Attendance.student_id == student.id,
                    AttendanceCall.status == "closed",
                )
            ).scalars()
            rows = list(rows)
            statistics[student.id] = {
                "rate": round(
                    100
                    * sum(row.status in {"on_time", "late"} for row in rows)
                    / len(rows),
                    1,
                )
                if rows
                else None,
                "late": sum(row.status == "late" for row in rows),
                "absent": sum(row.status == "absent" for row in rows),
            }
        return render_template(
            "class_detail.html",
            classroom=classroom,
            students=list(students),
            calls=list(calls),
            statistics=statistics,
        )

    @app.post("/classes/<int:class_id>/edit")
    @login_required
    def edit_class(class_id):
        classroom = owned_class(class_id)
        name = request.form.get("name", "").strip()
        subject = request.form.get("subject", "").strip()
        school_year = request.form.get("school_year", "").strip()
        if not name or len(name) > 120 or len(subject) > 120 or len(school_year) > 20:
            flash("Le nom est obligatoire ; vérifiez aussi la longueur des champs.", "error")
        else:
            classroom.name = name
            classroom.subject = subject
            classroom.school_year = school_year
            db.session.commit()
            flash("Les informations de la classe ont été mises à jour.", "success")
        return redirect(url_for("class_detail", class_id=class_id))

    @app.post("/classes/<int:class_id>/students")
    @login_required
    def add_student(class_id):
        classroom = owned_class(class_id)
        number = request.form.get("student_number", "").strip()
        last = request.form.get("last_name", "").strip()
        first = request.form.get("first_name", "").strip()
        verification = request.form.get("verification_code", "").strip()
        if not all((number, last, first, verification)):
            flash("Tous les champs étudiant sont obligatoires.", "error")
        elif len(verification) < MIN_STUDENT_VERIFICATION_CODE_LENGTH:
            flash(
                f"Le code de vérification doit contenir au moins "
                f"{MIN_STUDENT_VERIFICATION_CODE_LENGTH} caractères.",
                "error",
            )
        elif any(len(value) > max_len for value, max_len in (
            (number, 80), (last, 100), (first, 100), (verification, 200)
        )):
            flash("Un champ étudiant dépasse la longueur autorisée.", "error")
        elif db.session.execute(
            select(Student).where(
                Student.classroom_id == classroom.id,
                Student.student_number == number,
            )
        ).scalar_one_or_none():
            flash("Ce matricule existe déjà dans cette classe.", "error")
        else:
            db.session.add(
                Student(
                    classroom_id=classroom.id,
                    student_number=number,
                    last_name=last,
                    first_name=first,
                    verification_hash=hash_secret(verification),
                )
            )
            db.session.commit()
            flash("Étudiant ajouté. Conservez le code de vérification pour le lui transmettre.", "success")
        return redirect(url_for("class_detail", class_id=class_id))

    @app.post("/classes/<int:class_id>/import")
    @login_required
    def import_students(class_id):
        classroom = owned_class(class_id)
        upload = request.files.get("file")
        if upload is None:
            flash("Choisissez un fichier CSV ou Excel.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        try:
            rows = parse_roster(upload)
            existing = {
                number
                for (number,) in db.session.execute(
                    select(Student.student_number).where(
                        Student.classroom_id == classroom.id
                    )
                )
            }
            new_students = []
            seen = set()
            for number, last, first, verification in rows:
                if number in seen or number in existing:
                    raise ValueError(f"Matricule en doublon : {number}")
                seen.add(number)
                new_students.append(
                    Student(
                        classroom_id=classroom.id,
                        student_number=number,
                        last_name=last,
                        first_name=first,
                        verification_hash=hash_secret(verification),
                    )
                )
            db.session.add_all(new_students)
            db.session.commit()
            flash(f"{len(new_students)} étudiant(s) importé(s).", "success")
        except (ValueError, UnicodeDecodeError, csv.Error, OSError) as exc:
            db.session.rollback()
            flash(str(exc), "error")
        return redirect(url_for("class_detail", class_id=class_id))

    @app.post("/classes/<int:class_id>/students/<int:student_id>/edit")
    @login_required
    def edit_student(class_id, student_id):
        classroom = owned_class(class_id)
        student = db.session.get(Student, student_id)
        if student is None or student.classroom_id != classroom.id:
            abort(404)
        number = request.form.get("student_number", "").strip()
        last = request.form.get("last_name", "").strip()
        first = request.form.get("first_name", "").strip()
        verification = request.form.get("verification_code", "").strip()
        if not number or not last or not first:
            flash("Matricule, nom et prénom sont requis.", "error")
        elif len(verification) > 200 or (
            verification and len(verification) < MIN_STUDENT_VERIFICATION_CODE_LENGTH
        ):
            flash(
                f"Le nouveau code doit contenir entre "
                f"{MIN_STUDENT_VERIFICATION_CODE_LENGTH} et 200 caractères.",
                "error",
            )
        else:
            duplicate = db.session.execute(
                select(Student).where(
                    Student.classroom_id == classroom.id,
                    Student.student_number == number,
                    Student.id != student.id,
                )
            ).scalar_one_or_none()
            if duplicate:
                flash("Ce matricule existe déjà dans cette classe.", "error")
            else:
                student.student_number = number
                student.last_name = last
                student.first_name = first
                if verification:
                    student.verification_hash = hash_secret(verification)
                db.session.commit()
                flash("Les informations de l'étudiant ont été mises à jour.", "success")
        return redirect(url_for("class_detail", class_id=class_id))

    @app.post("/classes/<int:class_id>/students/<int:student_id>/device")
    @login_required
    def unlock_device(class_id, student_id):
        classroom = owned_class(class_id)
        student = db.session.get(Student, student_id)
        if student is None or student.classroom_id != classroom.id:
            abort(404)
        student.device_hash = None
        student.device_linked_at = None
        log_action("device_unlinked", student.id, student.student_number)
        db.session.commit()
        flash("L'appareil est délié. L'étudiant pourra refaire sa liaison.", "success")
        return redirect(url_for("class_detail", class_id=class_id))

    @app.post("/classes/<int:class_id>/wifi")
    @login_required
    def save_wifi(class_id):
        classroom = owned_class(class_id)
        raw_ip = request.form.get("wifi_ip", "").strip()
        if not raw_ip:
            classroom.wifi_ip = None
            flash("Le contrôle Wi-Fi a été désactivé pour cette classe.", "success")
        else:
            try:
                classroom.wifi_ip = str(ipaddress.ip_address(raw_ip))
                flash("L’adresse IP autorisée a été enregistrée.", "success")
            except ValueError:
                flash("L’adresse IP n’est pas valide.", "error")
        db.session.commit()
        return redirect(url_for("class_detail", class_id=class_id))

    @app.post("/classes/<int:class_id>/delete")
    @login_required
    def delete_class(class_id):
        classroom = owned_class(class_id)
        if request.form.get("confirm") != classroom.name:
            flash("Saisissez le nom exact de la classe pour confirmer sa suppression.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        log_action("class_deleted", classroom.id, classroom.name)
        db.session.delete(classroom)
        db.session.commit()
        flash("La classe, ses séances et ses étudiants ont été supprimés.", "success")
        return redirect(url_for("index"))

    @app.post("/classes/<int:class_id>/calls")
    @login_required
    def start_call(class_id):
        classroom = owned_class(class_id)
        if not classroom.students:
            flash("Ajoutez au moins un étudiant avant de démarrer l’appel.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        active = db.session.execute(
            select(AttendanceCall).where(
                AttendanceCall.classroom_id == classroom.id,
                AttendanceCall.status == "open",
            )
        ).scalar_one_or_none()
        if active:
            flash("Un appel est déjà en cours pour cette classe.", "error")
            return redirect(url_for("live_call", call_id=active.id))
        try:
            tolerance = int(request.form.get("tolerance_minutes", "10"))
            absence = int(request.form.get("absence_minutes", "30"))
        except ValueError:
            flash("Les délais doivent être des nombres entiers.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        if not (0 <= tolerance <= 240 and 1 <= absence <= 600 and absence > tolerance):
            flash("Le délai d’absence doit être supérieur à la tolérance.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        wifi_required = request.form.get("wifi_required") == "on"
        if wifi_required and not classroom.wifi_ip:
            flash("Enregistrez d’abord l’adresse IP Wi-Fi autorisée.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        call = AttendanceCall(
            classroom_id=classroom.id,
            tolerance_minutes=tolerance,
            absence_minutes=absence,
            wifi_required=wifi_required,
            qr_secret=secrets.token_hex(32),
        )
        db.session.add(call)
        db.session.flush()
        db.session.add_all(
            Attendance(call_id=call.id, student_id=student.id)
            for student in classroom.students
        )
        db.session.commit()
        return redirect(url_for("live_call", call_id=call.id))

    @app.get("/appels/<int:call_id>")
    @login_required
    def live_call(call_id):
        call = owned_call(call_id)
        return render_template(
            "live_call.html", call=call, classroom=call.classroom
        )

    @app.get("/api/appels/<int:call_id>/presences")
    @login_required
    def live_summary(call_id):
        call = owned_call(call_id)
        return jsonify(attendance_payload(call))

    @app.get("/api/appels/<int:call_id>/qr")
    @login_required
    def qr_details(call_id):
        call = owned_call(call_id)
        if call.status != "open":
            return jsonify(error="Cet appel est clôturé."), 409
        period = int(time.time()) // current_app.config["QR_PERIOD_SECONDS"]
        token = qr_token(call, period)
        scan_url = urljoin(request.url_root, url_for("student_scan", call_id=call.id, token=token))
        return jsonify(
            url=scan_url,
            expires_in=current_app.config["QR_PERIOD_SECONDS"]
            - int(time.time()) % current_app.config["QR_PERIOD_SECONDS"],
        )

    @app.get("/api/appels/<int:call_id>/qr.png")
    @login_required
    def qr_image(call_id):
        details = qr_details(call_id)
        if isinstance(details, tuple):
            return details
        qr_url = details.get_json()["url"]
        image = qrcode.make(qr_url)
        output = io.BytesIO()
        image.save(output, format="PNG")
        output.seek(0)
        response = make_response(send_file(output, mimetype="image/png"))
        response.headers["Cache-Control"] = "no-store"
        return response

    @app.post("/appels/<int:call_id>/cloturer")
    @login_required
    def close_call(call_id):
        call = owned_call(call_id)
        if call.status == "open":
            call.status = "closed"
            call.closed_at = utcnow()
            log_action("call_closed", call.id, call.classroom.name)
            db.session.commit()
            flash("L’appel est clôturé. Les étudiants non marqués sont absents.", "success")
        return redirect(url_for("live_call", call_id=call.id))

    @app.patch("/api/presences/<int:attendance_id>")
    @login_required
    def correct_attendance(attendance_id):
        attendance = db.session.get(Attendance, attendance_id)
        if (
            attendance is None
            or attendance.call.classroom.teacher_id != session["teacher_id"]
        ):
            abort(404)
        if attendance.call.status != "closed":
            return jsonify(error="Clôturez l’appel avant de corriger les présences."), 409
        data = request.get_json(silent=True) or {}
        status = data.get("status")
        reason = str(data.get("reason", "")).strip()
        if status not in {"on_time", "late", "absent"} or not reason or len(reason) > 300:
            return jsonify(error="Choisissez un statut et indiquez un motif (300 caractères max)."), 400
        attendance.status = status
        attendance.source = "manual"
        attendance.correction_reason = reason
        if status != "late":
            attendance.late_minutes = 0
        log_action(
            "attendance_corrected",
            attendance.id,
            f"{attendance.student.student_number}: {status}; {reason}",
        )
        db.session.commit()
        return jsonify(ok=True, attendance=attendance_payload(attendance.call))

    @app.post("/api/public/lier")
    def link_student():
        data = request.get_json(silent=True) or {}
        student_number = str(data.get("student_number", "")).strip()
        if not consume_attempt("link", 5, 60, student_number):
            return jsonify(error="Trop de tentatives. Réessayez dans une minute."), 429
        try:
            call = db.session.get(AttendanceCall, int(data.get("call_id", 0)))
        except (TypeError, ValueError):
            call = None
        if call is None or call.status != "open":
            return jsonify(error="Appel introuvable ou clôturé."), 404
        verification = str(data.get("verification_code", "")).strip()
        if (
            not student_number
            or len(student_number) > 80
            or len(verification) < MIN_STUDENT_VERIFICATION_CODE_LENGTH
            or len(verification) > 200
        ):
            return jsonify(
                error=(
                    "Saisissez votre matricule et un code de vérification "
                    f"d'au moins {MIN_STUDENT_VERIFICATION_CODE_LENGTH} caractères."
                )
            ), 400
        student = db.session.execute(
            select(Student).where(
                Student.classroom_id == call.classroom_id,
                Student.student_number == student_number,
            )
        ).scalar_one_or_none()
        if student is None or not check_secret(verification, student.verification_hash):
            return jsonify(error="Matricule ou code de vérification incorrect."), 403
        current_device = device_tokens().get(str(call.classroom_id))
        if student.device_hash:
            same_device = current_device and hmac.compare_digest(
                student.device_hash,
                hashlib.sha256(current_device.encode("ascii")).hexdigest(),
            )
            if not same_device:
                return jsonify(error="Appareil déjà lié. Demandez un déblocage au professeur."), 409
            return jsonify(ok=True, linked=True)
        token = secrets.token_hex(32)
        linked_at = utcnow()
        linked = db.session.execute(
            update(Student)
            .where(Student.id == student.id, Student.device_hash.is_(None))
            .values(
                device_hash=hashlib.sha256(token.encode("ascii")).hexdigest(),
                device_linked_at=linked_at,
            )
        )
        if linked.rowcount != 1:
            db.session.rollback()
            return jsonify(
                error="Appareil déjà lié. Demandez un déblocage au professeur."
            ), 409
        db.session.commit()
        response = jsonify(ok=True, linked=True)
        make_device_cookie(response, call.classroom_id, token)
        return response

    @app.post("/api/public/marquer")
    def mark_attendance():
        if not consume_attempt("mark", 240, 60):
            return jsonify(error="Trop de scans depuis ce réseau. Réessayez dans une minute."), 429
        data = request.get_json(silent=True) or {}
        try:
            call = db.session.get(AttendanceCall, int(data.get("call_id", 0)))
        except (TypeError, ValueError):
            call = None
        token = str(data.get("qr_token", ""))
        if call is None:
            return jsonify(error="Appel introuvable.", result="refuse_call_closed"), 404
        if not valid_qr_token(call, token):
            return jsonify(error="Code expiré, rescannez le QR.", result="refuse_code_expired"), 410
        if call.status != "open":
            return jsonify(error="L’appel est clôturé.", result="refuse_call_closed"), 409
        elapsed = (utcnow() - as_utc(call.started_at)).total_seconds() / 60
        if elapsed >= call.absence_minutes:
            return jsonify(error="Le délai de présence est dépassé.", result="refuse_absent"), 403
        classroom = call.classroom
        if call.wifi_required and (
            not classroom.wifi_ip or client_ip() != classroom.wifi_ip
        ):
            return jsonify(error="Connectez-vous au Wi-Fi de l’école.", result="refuse_wifi"), 403
        student, _device_token = student_for_device(classroom.id)
        if student is None:
            return jsonify(error="Appareil non reconnu. Faites d’abord la liaison.", result="refuse_device"), 401
        attendance = db.session.execute(
            select(Attendance).where(
                Attendance.call_id == call.id, Attendance.student_id == student.id
            )
        ).scalar_one_or_none()
        if attendance is None:
            return jsonify(error="Étudiant non inscrit à cet appel.", result="refuse_device"), 404
        if attendance.scanned_at is not None:
            return jsonify(error="Présence déjà enregistrée.", result="refuse_duplicate"), 409
        scanned_at = utcnow()
        elapsed_minutes = max(
            0, int((scanned_at - as_utc(call.started_at)).total_seconds() // 60)
        )
        if elapsed_minutes >= call.absence_minutes:
            marked = db.session.execute(
                update(Attendance)
                .where(
                    Attendance.id == attendance.id,
                    Attendance.scanned_at.is_(None),
                )
                .values(status="absent", scanned_at=scanned_at)
            )
            db.session.commit()
            if marked.rowcount != 1:
                return jsonify(error="Présence déjà enregistrée.", result="refuse_duplicate"), 409
            return jsonify(error="Le délai de présence est dépassé.", result="refuse_absent"), 403
        if elapsed_minutes < call.tolerance_minutes:
            attendance.status = "on_time"
            attendance.late_minutes = 0
            result = "ok_on_time"
            message = "Présent, à l’heure"
        else:
            attendance.status = "late"
            attendance.late_minutes = elapsed_minutes
            result = "ok_late"
            message = f"En retard de {elapsed_minutes} minute(s)"
        marked = db.session.execute(
            update(Attendance)
            .where(
                Attendance.id == attendance.id,
                Attendance.scanned_at.is_(None),
                Attendance.call_id == call.id,
            )
            .values(
                status=attendance.status,
                late_minutes=attendance.late_minutes,
                scanned_at=scanned_at,
                ip_address=client_ip(),
                source="qr",
            )
        )
        db.session.commit()
        if marked.rowcount != 1:
            return jsonify(error="Présence déjà enregistrée.", result="refuse_duplicate"), 409
        return jsonify(
            ok=True,
            result=result,
            message=message,
            scanned_at=scanned_at.strftime("%H:%M:%S"),
            status=attendance.status,
            name=f"{student.first_name} {student.last_name}",
        )

    @app.get("/p/<int:call_id>/<token>")
    def student_scan(call_id, token):
        call = db.session.get(AttendanceCall, call_id)
        if call is None:
            abort(404)
        return render_template(
            "student_scan.html",
            call=call,
            token=token,
            student=student_for_device(call.classroom_id)[0],
        )

    @app.get("/api/reseau")
    @login_required
    def network_ip():
        return jsonify(ip=client_ip())

    @app.get("/classes/<int:class_id>/export")
    @login_required
    def export_class(class_id):
        classroom = owned_class(class_id)
        format_name = request.args.get("format", "").lower()
        call_id = request.args.get("call_id", type=int)
        query = select(Attendance).join(AttendanceCall).join(Student).where(
            AttendanceCall.classroom_id == classroom.id
        )
        if call_id is not None:
            call = db.session.get(AttendanceCall, call_id)
            if call is None or call.classroom_id != classroom.id:
                abort(404)
            query = query.where(Attendance.call_id == call.id)
        query = query.order_by(Student.last_name, Student.first_name, Student.student_number)
        rows = list(db.session.execute(query).scalars())
        if not rows:
            flash("Aucune présence à exporter pour cette sélection.", "error")
            return redirect(url_for("class_detail", class_id=class_id))
        title = f"{classroom.name} - présence"
        data = [
            [
                row.student.student_number,
                row.student.last_name,
                row.student.first_name,
                {
                    "on_time": "À l’heure",
                    "late": "En retard",
                    "absent": "Absent",
                }[row.status],
                as_utc(row.scanned_at).strftime("%Y-%m-%d %H:%M:%S")
                if row.scanned_at
                else "",
                row.late_minutes,
            ]
            for row in rows
        ]
        headers = ["Matricule", "Nom", "Prénom", "Statut", "Heure", "Minutes de retard"]
        safe_name = secure_filename(classroom.name) or "classe"
        if format_name in {"xlsx", "excel"}:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Présences"
            sheet.append(headers)
            for row in data:
                sheet.append([safe_excel_value(value) for value in row])
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for column in sheet.columns:
                width = max(len(str(cell.value or "")) for cell in column)
                sheet.column_dimensions[column[0].column_letter].width = min(width + 2, 36)
            output = io.BytesIO()
            workbook.save(output)
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name=f"{safe_name}-presences.xlsx",
                mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
        if format_name == "pdf":
            output = io.BytesIO()
            document = SimpleDocTemplate(output, pagesize=landscape(A4))
            styles = getSampleStyleSheet()
            table = Table([headers] + data, repeatRows=1)
            table.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#183b56")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#cbd5e1")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f1f5f9")]),
                        ("FONTSIZE", (0, 0), (-1, -1), 8),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                        ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ]
                )
            )
            document.build(
                [Paragraph(escape(title), styles["Title"]), Spacer(1, 12), table]
            )
            output.seek(0)
            return send_file(
                output,
                as_attachment=True,
                download_name=f"{safe_name}-presences.pdf",
                mimetype="application/pdf",
            )
        return jsonify(error="Format d’export invalide. Choisissez pdf ou xlsx."), 400


app = create_app()


if __name__ == "__main__":
    app.run(
        host=os.environ.get("HOST", "127.0.0.1"),
        port=int(os.environ.get("PORT", "5000")),
        debug=os.environ.get("FLASK_DEBUG") == "1",
    )
