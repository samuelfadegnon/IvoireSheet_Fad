from flask import Flask, Response, flash, redirect, render_template, request, send_file, session, url_for
import ssl
import csv
import io
import os
import re
import smtplib
import sqlite3
from datetime import datetime, timedelta
from email.message import EmailMessage
from functools import wraps
from pathlib import Path
from random import SystemRandom
from secrets import token_hex
from uuid import uuid4

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table as PdfTable, TableStyle
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename
from dotenv import load_dotenv
load_dotenv()
MAIL_SERVER = os.getenv("MAIL_SERVER", "smtp.gmail.com")
MAIL_PORT = int(os.getenv("MAIL_PORT", 587))
MAIL_USERNAME = os.getenv("MAIL_USERNAME")
MAIL_PASSWORD = os.getenv("MAIL_PASSWORD")
MAIL_SENDER = os.getenv("MAIL_SENDER", MAIL_USERNAME)
MAIL_USE_TLS = os.getenv("MAIL_USE_TLS", "1") == "1"

BASE_DIR = Path(__file__).resolve().parent
DATABASE_PATH = BASE_DIR / "data.db"
UPLOAD_FOLDER = BASE_DIR / "static" / "uploads"
ALLOWED_EXTENSIONS = {"png", "jpg", "jpeg"}
MAX_FILE_SIZE = 2 * 1024 * 1024  # 2 MB
LOW_STOCK_THRESHOLD = 3
EMAIL_REGEX = re.compile(r"^[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}$", re.IGNORECASE)
RESET_CODE_LENGTH = int(os.getenv("RESET_CODE_LENGTH", "6"))
RESET_CODE_EXPIRY_MINUTES = int(os.getenv("RESET_CODE_EXPIRY_MINUTES", "15"))
MAX_RESET_ATTEMPTS = int(os.getenv("MAX_RESET_ATTEMPTS", "5"))
DEV_MAILBOX_PATH = BASE_DIR / "dev_mailbox.log"

app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", token_hex(32))
app.config["UPLOAD_FOLDER"] = str(UPLOAD_FOLDER)
app.config["MAX_CONTENT_LENGTH"] = MAX_FILE_SIZE
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = os.getenv("RENDER") is not None
app.config["PERMANENT_SESSION_LIFETIME"] = timedelta(days=7)


# -----------------------------
# Database & formatting helpers
# -----------------------------
def get_db():
    conn = sqlite3.connect(DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def clean_text(value, max_length=120):
    cleaned = re.sub(r"\s+", " ", (value or "").strip())
    return cleaned[:max_length]


def normalize_email(value):
    return clean_text(value, 120).lower()


def is_valid_email(value):
    return bool(EMAIL_REGEX.fullmatch(normalize_email(value)))


def validate_password_strength(password):
    password = password or ""
    if len(password) < 8:
        return "Le mot de passe doit contenir au moins 8 caractères."
    if not re.search(r"[A-Za-z]", password) or not re.search(r"\d", password):
        return "Le mot de passe doit contenir au moins une lettre et un chiffre."
    return None


def normalize_date_input(value):
    raw_value = (value or "").strip()
    if not raw_value:
        return None

    for fmt in ("%d-%m-%Y", "%Y-%m-%d"):
        try:
            parsed = datetime.strptime(raw_value, fmt)
            return parsed.strftime("%d-%m-%Y")
        except ValueError:
            continue
    return None


def to_date_input_value(value):
    normalized = normalize_date_input(value)
    if not normalized:
        return ""
    return datetime.strptime(normalized, "%d-%m-%Y").strftime("%Y-%m-%d")


def parse_created_at(value):
    if not value:
        return None
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    return None


def format_datetime_label(value):
    parsed = parse_created_at(value)
    if not parsed:
        return value or "-"
    return parsed.strftime("%d/%m/%Y à %H:%M")


def format_date_only(value):
    parsed = parse_created_at(value)
    if not parsed:
        return value or "-"
    return parsed.strftime("%d/%m/%Y")


def parse_quantity(value):
    try:
        quantity = int(value)
        if quantity < 0:
            raise ValueError
        return quantity
    except (TypeError, ValueError):
        return None


def save_uploaded_photo(file, username):
    if not file or not file.filename:
        return None

    if not allowed_file(file.filename):
        raise ValueError("Format d'image non supporté. Utilise PNG, JPG ou JPEG.")

    ext = file.filename.rsplit(".", 1)[1].lower()
    filename = secure_filename(f"{username}-{uuid4().hex[:8]}.{ext}")
    os.makedirs(app.config["UPLOAD_FOLDER"], exist_ok=True)
    file_path = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    file.save(file_path)
    return filename


def photo_url(filename):
    if filename and filename != "default.png":
        potential_file = UPLOAD_FOLDER / filename
        if potential_file.exists():
            return url_for("static", filename=f"uploads/{filename}")
    return url_for("static", filename="default-avatar.svg")


def generate_csrf_token():
    token = session.get("_csrf_token")
    if not token:
        token = token_hex(24)
        session["_csrf_token"] = token
    return token


@app.context_processor
def inject_template_helpers():
    return {
        "csrf_token": generate_csrf_token,
        "photo_url": photo_url,
        "date_input_value": to_date_input_value,
        "format_datetime_label": format_datetime_label,
        "low_stock_threshold": LOW_STOCK_THRESHOLD,
    }


@app.before_request
def protect_post_requests():
    if request.method == "POST":
        submitted_token = request.form.get("csrf_token", "")
        session_token = session.get("_csrf_token", "")
        if not session_token or submitted_token != session_token:
            flash("Session expirée ou formulaire invalide. Merci de réessayer.", "error")
            return redirect(request.referrer or url_for("login"))


@app.errorhandler(413)
def file_too_large(_error):
    flash("Le fichier est trop volumineux. Taille maximale : 2 Mo.", "error")
    return redirect(request.referrer or url_for("edit_profile"))


@app.errorhandler(404)
def not_found(_error):
    if "user" in session:
        flash("La page demandée est introuvable.", "error")
        return redirect(url_for("index"))
    return redirect(url_for("login"))


def login_required(view_func):
    @wraps(view_func)
    def wrapped_view(*args, **kwargs):
        if "user" not in session:
            flash("Veuillez vous connecter pour continuer.", "error")
            return redirect(url_for("login"))
        return view_func(*args, **kwargs)

    return wrapped_view


def generate_numeric_code(length=RESET_CODE_LENGTH):
    generator = SystemRandom()
    return "".join(str(generator.randrange(10)) for _ in range(max(4, length)))


def reset_context_keys():
    return ("reset_username", "reset_email")


def clear_reset_session():
    for key in reset_context_keys():
        session.pop(key, None)


def send_reset_code_email(recipient_email, username, code):
    subject = "Code de réinitialisation IvoireSheet_Fad"
    body = (
        f"Bonjour {username},\n\n"
        f"Votre code de réinitialisation est : {code}\n"
        f"Ce code expire dans {RESET_CODE_EXPIRY_MINUTES} minute(s).\n\n"
        "Si vous n'êtes pas à l'origine de cette demande, ignorez simplement cet email."
    )

    if app.config.get("TESTING") or os.getenv("MAIL_SUPPRESS_SEND", "0") == "1" or os.getenv("FLASK_DEBUG", "0") == "1":
        with DEV_MAILBOX_PATH.open("a", encoding="utf-8") as mailbox:
            mailbox.write(f"{datetime.utcnow().isoformat()}|{recipient_email}|{username}|{code}\n")
        return True

    mail_server = os.getenv("MAIL_SERVER")
    mail_port = int(os.getenv("MAIL_PORT", "587"))
    mail_username = os.getenv("MAIL_USERNAME")
    mail_password = os.getenv("MAIL_PASSWORD")
    mail_sender = os.getenv("MAIL_SENDER") or mail_username
    mail_use_tls = os.getenv("MAIL_USE_TLS", "1") == "1"

    if not all([mail_server, mail_port, mail_sender]):
        raise RuntimeError("La configuration email n'est pas prête. Renseigne les variables SMTP avant la mise en ligne.")

    message = EmailMessage()
    message["Subject"] = subject
    message["From"] = mail_sender
    message["To"] = recipient_email
    message.set_content(body)

    with smtplib.SMTP(mail_server, mail_port, timeout=20) as smtp:
        smtp.ehlo()
        if mail_use_tls:
            smtp.starttls()
            smtp.ehlo()
        if mail_username and mail_password:
            smtp.login(mail_username, mail_password)
        smtp.send_message(message)

    return True


def create_password_reset_request(username, email):
    code = generate_numeric_code()
    code_hash = generate_password_hash(code)
    expires_at = (datetime.utcnow() + timedelta(minutes=RESET_CODE_EXPIRY_MINUTES)).strftime("%Y-%m-%d %H:%M:%S")

    with get_db() as conn:
        conn.execute("UPDATE password_reset_codes SET used=1 WHERE username=? OR email=?", (username, email))
        conn.execute(
            """
            INSERT INTO password_reset_codes (username, email, code_hash, expires_at, attempts, used, created_at)
            VALUES (?, ?, ?, ?, 0, 0, CURRENT_TIMESTAMP)
            """,
            (username, email, code_hash, expires_at),
        )

    send_reset_code_email(email, username, code)


def get_active_password_reset_request(username, email):
    with get_db() as conn:
        row = conn.execute(
            """
            SELECT *
            FROM password_reset_codes
            WHERE username=? AND email=? AND used=0
            ORDER BY id DESC
            LIMIT 1
            """,
            (username, email),
        ).fetchone()

    if not row:
        return None

    expires_at = parse_created_at(row["expires_at"])
    if not expires_at or expires_at < datetime.utcnow():
        with get_db() as conn:
            conn.execute("UPDATE password_reset_codes SET used=1 WHERE id=?", (row["id"],))
        return None

    return row


def mark_password_reset_attempt(reset_id):
    with get_db() as conn:
        conn.execute("UPDATE password_reset_codes SET attempts = attempts + 1 WHERE id=?", (reset_id,))


def mark_password_reset_used(reset_id):
    with get_db() as conn:
        conn.execute("UPDATE password_reset_codes SET used=1 WHERE id=?", (reset_id,))


@app.after_request
def apply_security_headers(response):
    response.headers.setdefault("X-Frame-Options", "DENY")
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    response.headers.setdefault("Permissions-Policy", "camera=(), microphone=(), geolocation=()")
    return response


# -----------------------------
# Data helpers
# -----------------------------
def init_db():
    with get_db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                email TEXT UNIQUE,
                password TEXT NOT NULL,
                nom TEXT NOT NULL,
                prenom TEXT NOT NULL,
                date_naissance TEXT NOT NULL,
                genre TEXT NOT NULL,
                photo TEXT DEFAULT 'default.png',
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
                last_login TEXT
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                description TEXT NOT NULL,
                quantity INTEGER NOT NULL DEFAULT 0,
                user TEXT NOT NULL,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS password_reset_codes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT NOT NULL,
                email TEXT NOT NULL,
                code_hash TEXT NOT NULL,
                expires_at TEXT NOT NULL,
                attempts INTEGER NOT NULL DEFAULT 0,
                used INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        item_columns = {row[1] for row in conn.execute("PRAGMA table_info(items)").fetchall()}
        if "created_at" not in item_columns:
            conn.execute("ALTER TABLE items ADD COLUMN created_at TEXT")
            conn.execute("UPDATE items SET created_at = COALESCE(created_at, CURRENT_TIMESTAMP)")

        user_columns = {row[1] for row in conn.execute("PRAGMA table_info(users)").fetchall()}
        if "email" not in user_columns:
            conn.execute("ALTER TABLE users ADD COLUMN email TEXT")
        if "created_at" not in user_columns:
            conn.execute("ALTER TABLE users ADD COLUMN created_at TEXT")
            conn.execute("UPDATE users SET created_at = COALESCE(created_at, CURRENT_TIMESTAMP)")
        if "last_login" not in user_columns:
            conn.execute("ALTER TABLE users ADD COLUMN last_login TEXT")

        conn.execute("CREATE INDEX IF NOT EXISTS idx_items_user_created_at ON items(user, created_at DESC)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_users_username ON users(username)")
        conn.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_users_email_unique ON users(email) WHERE email IS NOT NULL AND email != ''")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_password_reset_lookup ON password_reset_codes(username, email, used, created_at DESC)")
        conn.execute("UPDATE password_reset_codes SET used=1 WHERE expires_at < CURRENT_TIMESTAMP AND used=0")


init_db()


def fetch_user_items(username):
    with get_db() as conn:
        return conn.execute(
            """
            SELECT id, name, description, quantity, user, created_at
            FROM items
            WHERE user=?
            ORDER BY datetime(created_at) DESC, id DESC
            """,
            (username,),
        ).fetchall()


def compute_inventory_metrics(items):
    total_items = len(items)
    total_quantity = sum(int(row["quantity"]) for row in items)
    low_stock_count = sum(1 for row in items if int(row["quantity"]) <= LOW_STOCK_THRESHOLD)
    out_of_stock_count = sum(1 for row in items if int(row["quantity"]) == 0)
    average_quantity = round(total_quantity / total_items, 1) if total_items else 0
    stock_health = round(((total_items - low_stock_count) / total_items) * 100) if total_items else 100
    last_item = items[0] if items else None
    latest_item_label = "Aucune donnée"
    if last_item:
        latest_item_label = f"{last_item['name']} · {format_datetime_label(last_item['created_at'])}"

    low_stock_items = [row for row in items if int(row["quantity"]) <= LOW_STOCK_THRESHOLD][:5]

    return {
        "total_items": total_items,
        "total_quantity": total_quantity,
        "low_stock_count": low_stock_count,
        "out_of_stock_count": out_of_stock_count,
        "average_quantity": average_quantity,
        "stock_health": stock_health,
        "latest_item_label": latest_item_label,
        "low_stock_items": low_stock_items,
    }


def fetch_user_profile_summary(username):
    with get_db() as conn:
        return conn.execute(
            """
            SELECT username, email, nom, prenom, date_naissance, genre, photo, created_at, last_login
            FROM users
            WHERE username=?
            """,
            (username,),
        ).fetchone()


# -----------------------------
# Export helpers
# -----------------------------
def build_export_rows(items):
    rows = []
    for row in items:
        quantity = int(row["quantity"])
        rows.append(
            {
                "id": row["id"],
                "name": row["name"],
                "description": row["description"],
                "quantity": quantity,
                "status": "Stock faible" if quantity <= LOW_STOCK_THRESHOLD else "Disponible",
                "created_at": row["created_at"],
                "created_label": format_datetime_label(row["created_at"]),
                "created_date": format_date_only(row["created_at"]),
            }
        )
    return rows


def autosize_worksheet_columns(worksheet, min_width=12, max_width=40):
    for column_cells in worksheet.columns:
        letter = get_column_letter(column_cells[0].column)
        max_length = 0
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(value))
        worksheet.column_dimensions[letter].width = min(max(max_length + 2, min_width), max_width)


def build_excel_export(username, rows, metrics):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Inventaire"
    sheet.sheet_view.showGridLines = False

    title_fill = PatternFill("solid", fgColor="1D4ED8")
    section_fill = PatternFill("solid", fgColor="EFF6FF")
    header_fill = PatternFill("solid", fgColor="DBEAFE")
    warning_fill = PatternFill("solid", fgColor="FEF3C7")
    danger_fill = PatternFill("solid", fgColor="FEE2E2")
    border = Border(
        left=Side(style="thin", color="D7DFEA"),
        right=Side(style="thin", color="D7DFEA"),
        top=Side(style="thin", color="D7DFEA"),
        bottom=Side(style="thin", color="D7DFEA"),
    )

    sheet.merge_cells("A1:F1")
    sheet["A1"] = "IvoireSheet_Fad · Export Excel professionnel"
    sheet["A1"].font = Font(size=16, bold=True, color="FFFFFF")
    sheet["A1"].fill = title_fill
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 28

    sheet.merge_cells("A2:F2")
    sheet["A2"] = f"Utilisateur : {username} · Export généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')}"
    sheet["A2"].alignment = Alignment(horizontal="center")
    sheet["A2"].font = Font(italic=True, color="475569")

    summary_rows = [
        ("Total des lignes", metrics["total_items"], "Quantité totale", metrics["total_quantity"]),
        ("Stock faible", metrics["low_stock_count"], "Ruptures", metrics["out_of_stock_count"]),
        ("Quantité moyenne", metrics["average_quantity"], "Santé du stock", f"{metrics['stock_health']} %"),
    ]

    start_summary = 4
    for offset, values in enumerate(summary_rows):
        row_number = start_summary + offset
        labels = ("A", "C")
        values_cols = ("B", "D")
        for label_col, value_col, text, value in zip(labels, values_cols, values[::2], values[1::2]):
            sheet[f"{label_col}{row_number}"] = text
            sheet[f"{label_col}{row_number}"].font = Font(bold=True, color="1E3A8A")
            sheet[f"{label_col}{row_number}"].fill = section_fill
            sheet[f"{label_col}{row_number}"].border = border
            sheet[f"{value_col}{row_number}"] = value
            sheet[f"{value_col}{row_number}"].border = border

    table_start_row = 9
    headers = ["ID", "Nom", "Description", "Quantité", "Statut", "Ajouté le"]
    for col_index, header in enumerate(headers, start=1):
        cell = sheet.cell(row=table_start_row, column=col_index, value=header)
        cell.font = Font(bold=True, color="1E3A8A")
        cell.fill = header_fill
        cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center")

    data_start_row = table_start_row + 1
    for row_index, row in enumerate(rows, start=data_start_row):
        values = [
            row["id"],
            row["name"],
            row["description"],
            row["quantity"],
            row["status"],
            row["created_label"],
        ]
        for col_index, value in enumerate(values, start=1):
            cell = sheet.cell(row=row_index, column=col_index, value=value)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if col_index in (1, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center")
        if row["quantity"] == 0:
            fill = danger_fill
        elif row["quantity"] <= LOW_STOCK_THRESHOLD:
            fill = warning_fill
        else:
            fill = None
        if fill:
            for col_index in range(1, 7):
                sheet.cell(row=row_index, column=col_index).fill = fill

    if rows:
        last_data_row = data_start_row + len(rows) - 1
        table = Table(displayName="InventaireTable", ref=f"A{table_start_row}:F{last_data_row}")
        style = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        table.tableStyleInfo = style
        sheet.add_table(table)
        total_row = last_data_row + 2
    else:
        sheet.cell(row=data_start_row, column=1, value="Aucune donnée disponible")
        sheet.merge_cells(start_row=data_start_row, start_column=1, end_row=data_start_row, end_column=6)
        sheet[f"A{data_start_row}"].alignment = Alignment(horizontal="center")
        total_row = data_start_row + 2

    sheet[f"A{total_row}"] = "Résumé visible"
    sheet[f"A{total_row}"].font = Font(bold=True)
    sheet[f"D{total_row}"] = "Total quantité"
    sheet[f"D{total_row}"].font = Font(bold=True)
    sheet[f"E{total_row}"] = metrics["total_quantity"]

    sheet.freeze_panes = f"A{data_start_row}"
    autosize_worksheet_columns(sheet)
    sheet.column_dimensions["B"].width = 24
    sheet.column_dimensions["C"].width = 38
    sheet.column_dimensions["F"].width = 22

    recap = workbook.create_sheet("Résumé")
    recap.sheet_view.showGridLines = False
    recap.merge_cells("A1:B1")
    recap["A1"] = "Tableau de bord exporté"
    recap["A1"].font = Font(size=15, bold=True, color="FFFFFF")
    recap["A1"].fill = title_fill
    recap["A1"].alignment = Alignment(horizontal="center")

    recap_rows = [
        ("Utilisateur", username),
        ("Date export", datetime.now().strftime("%d/%m/%Y à %H:%M")),
        ("Total des lignes", metrics["total_items"]),
        ("Quantité totale", metrics["total_quantity"]),
        ("Stock faible", metrics["low_stock_count"]),
        ("Ruptures", metrics["out_of_stock_count"]),
        ("Quantité moyenne", metrics["average_quantity"]),
        ("Santé du stock", f"{metrics['stock_health']} %"),
    ]
    for idx, (label, value) in enumerate(recap_rows, start=3):
        recap[f"A{idx}"] = label
        recap[f"A{idx}"].font = Font(bold=True, color="1E3A8A")
        recap[f"A{idx}"].fill = section_fill
        recap[f"A{idx}"].border = border
        recap[f"B{idx}"] = value
        recap[f"B{idx}"].border = border
    recap.column_dimensions["A"].width = 24
    recap.column_dimensions["B"].width = 22

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def build_pdf_export(username, rows, metrics):
    buffer = io.BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=landscape(A4),
        leftMargin=1.2 * cm,
        rightMargin=1.2 * cm,
        topMargin=1.0 * cm,
        bottomMargin=1.0 * cm,
        title="IvoireSheet_Fad - Export PDF",
    )

    styles = getSampleStyleSheet()
    title_style = styles["Heading1"]
    title_style.textColor = colors.HexColor("#1D4ED8")
    title_style.spaceAfter = 8
    subtitle_style = ParagraphStyle(
        "Subtitle",
        parent=styles["BodyText"],
        textColor=colors.HexColor("#475569"),
        fontSize=10,
        spaceAfter=10,
    )
    section_style = ParagraphStyle(
        "Section",
        parent=styles["Heading2"],
        textColor=colors.HexColor("#1E3A8A"),
        fontSize=12,
        spaceAfter=8,
        spaceBefore=6,
    )

    story = [
        Paragraph("IvoireSheet_Fad · Export PDF", title_style),
        Paragraph(
            f"Utilisateur : <b>{username}</b> · Document généré le {datetime.now().strftime('%d/%m/%Y à %H:%M')}",
            subtitle_style,
        ),
    ]

    summary_data = [
        ["Total des lignes", metrics["total_items"], "Quantité totale", metrics["total_quantity"]],
        ["Stock faible", metrics["low_stock_count"], "Ruptures", metrics["out_of_stock_count"]],
        ["Quantité moyenne", metrics["average_quantity"], "Santé du stock", f"{metrics['stock_health']} %"],
    ]
    summary_table = PdfTable(summary_data, colWidths=[4.2 * cm, 2.3 * cm, 4.2 * cm, 2.8 * cm])
    summary_table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EFF6FF")),
                ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#1E3A8A")),
                ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.6, colors.HexColor("#CBD5E1")),
                ("ALIGN", (1, 0), (1, -1), "CENTER"),
                ("ALIGN", (3, 0), (3, -1), "CENTER"),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("PADDING", (0, 0), (-1, -1), 7),
            ]
        )
    )
    story.extend([summary_table, Spacer(1, 0.35 * cm), Paragraph("Données détaillées", section_style)])

    table_rows = [["ID", "Nom", "Description", "Qté", "Statut", "Ajouté le"]]
    if rows:
        for row in rows:
            table_rows.append(
                [
                    str(row["id"]),
                    row["name"],
                    row["description"],
                    str(row["quantity"]),
                    row["status"],
                    row["created_label"],
                ]
            )
    else:
        table_rows.append(["-", "Aucune donnée", "Aucune donnée enregistrée", "0", "-", "-"])

    data_table = PdfTable(
        table_rows,
        repeatRows=1,
        colWidths=[1.5 * cm, 4.1 * cm, 9.3 * cm, 1.8 * cm, 3.2 * cm, 4.0 * cm],
    )

    table_style = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DBEAFE")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#1E3A8A")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("PADDING", (0, 0), (-1, -1), 6),
        ("ALIGN", (0, 1), (0, -1), "CENTER"),
        ("ALIGN", (3, 1), (3, -1), "CENTER"),
    ]

    for idx, row in enumerate(rows, start=1):
        if row["quantity"] == 0:
            table_style.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor("#FEE2E2")))
        elif row["quantity"] <= LOW_STOCK_THRESHOLD:
            table_style.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor("#FEF3C7")))
        elif idx % 2 == 0:
            table_style.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor("#F8FAFC")))

    data_table.setStyle(TableStyle(table_style))
    story.append(data_table)

    if metrics["low_stock_items"]:
        story.extend([
            Spacer(1, 0.35 * cm),
            Paragraph("Points d'attention", section_style),
        ])
        alert_lines = []
        for row in metrics["low_stock_items"]:
            alert_lines.append(f"• {row['name']} — quantité {row['quantity']}")
        story.append(Paragraph("<br/>".join(alert_lines), subtitle_style))

    document.build(story)
    buffer.seek(0)
    return buffer


# -----------------------------
# Routes
# -----------------------------
@app.route("/")
@login_required
def index():
    items = fetch_user_items(session["user"])
    metrics = compute_inventory_metrics(items)
    user_row = fetch_user_profile_summary(session["user"])

    display_name = user_row["prenom"] if user_row and user_row["prenom"] else session["user"]
    photo = user_row["photo"] if user_row else None

    return render_template(
        "index.html",
        data=items,
        user=session["user"],
        display_name=display_name,
        photo=photo,
        **metrics,
    )


@app.route("/add", methods=["GET", "POST"])
@login_required
def add():
    if request.method == "POST":
        name = clean_text(request.form.get("nom"), 80)
        description = clean_text(request.form.get("description"), 255)
        quantity = parse_quantity(request.form.get("quantite"))

        if not name or not description or quantity is None:
            flash("Merci de remplir correctement tous les champs.", "error")
            return redirect(url_for("add"))

        with get_db() as conn:
            conn.execute(
                """
                INSERT INTO items (name, description, quantity, user, created_at)
                VALUES (?, ?, ?, ?, CURRENT_TIMESTAMP)
                """,
                (name, description, quantity, session["user"]),
            )

        flash("✅ Donnée ajoutée avec succès.", "success")
        return redirect(url_for("index"))

    return render_template("add.html")


@app.route("/delete/<int:item_id>", methods=["POST"])
@login_required
def delete(item_id):
    with get_db() as conn:
        cursor = conn.execute(
            "DELETE FROM items WHERE id=? AND user=?",
            (item_id, session["user"]),
        )

    if cursor.rowcount:
        flash("🗑️ Donnée supprimée.", "success")
    else:
        flash("Élément introuvable ou déjà supprimé.", "error")
    return redirect(url_for("index"))


@app.route("/edit/<int:item_id>", methods=["GET", "POST"])
@login_required
def edit(item_id):
    with get_db() as conn:
        item = conn.execute(
            "SELECT * FROM items WHERE id=? AND user=?",
            (item_id, session["user"]),
        ).fetchone()

    if not item:
        flash("Élément introuvable.", "error")
        return redirect(url_for("index"))

    if request.method == "POST":
        name = clean_text(request.form.get("nom"), 80)
        description = clean_text(request.form.get("description"), 255)
        quantity = parse_quantity(request.form.get("quantite"))

        if not name or not description or quantity is None:
            flash("Merci de corriger les champs du formulaire.", "error")
            return redirect(url_for("edit", item_id=item_id))

        with get_db() as conn:
            conn.execute(
                """
                UPDATE items
                SET name=?, description=?, quantity=?
                WHERE id=? AND user=?
                """,
                (name, description, quantity, item_id, session["user"]),
            )

        flash("✏️ Donnée modifiée avec succès.", "success")
        return redirect(url_for("index"))

    return render_template("edit.html", row=item)


@app.route("/export")
@login_required
def export_csv():
    items = fetch_user_items(session["user"])
    rows = build_export_rows(items)

    output = io.StringIO()
    output.write("\ufeff")
    output.write("sep=;\n")
    writer = csv.writer(output, delimiter=";", quoting=csv.QUOTE_MINIMAL)
    writer.writerow(["ID", "Nom", "Description", "Quantité", "Statut", "Ajouté le"])
    for row in rows:
        writer.writerow(
            [
                row["id"],
                row["name"],
                row["description"],
                row["quantity"],
                row["status"],
                row["created_label"],
            ]
        )

    filename = f"ivoiresheet-export-{session['user']}.csv"
    return Response(
        output.getvalue(),
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


@app.route("/export/excel")
@login_required
def export_excel():
    items = fetch_user_items(session["user"])
    rows = build_export_rows(items)
    metrics = compute_inventory_metrics(items)
    workbook_stream = build_excel_export(session["user"], rows, metrics)
    return send_file(
        workbook_stream,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"ivoiresheet-export-{session['user']}.xlsx",
    )


@app.route("/export/pdf")
@login_required
def export_pdf():
    items = fetch_user_items(session["user"])
    rows = build_export_rows(items)
    metrics = compute_inventory_metrics(items)
    pdf_stream = build_pdf_export(session["user"], rows, metrics)
    return send_file(
        pdf_stream,
        mimetype="application/pdf",
        as_attachment=True,
        download_name=f"ivoiresheet-export-{session['user']}.pdf",
    )


@app.route("/register", methods=["GET", "POST"])
def register():
    if "user" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        nom = clean_text(request.form.get("nom"), 80)
        prenom = clean_text(request.form.get("prenom"), 80)
        email = normalize_email(request.form.get("email"))
        date_naissance = normalize_date_input(request.form.get("date_naissance", ""))
        genre = clean_text(request.form.get("genre"), 20)
        username = clean_text(request.form.get("username"), 30)
        raw_password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not all([nom, prenom, email, date_naissance, genre, username, raw_password, confirm_password]):
            flash("Tous les champs sont obligatoires.", "error")
            return redirect(url_for("register"))

        if not is_valid_email(email):
            flash("Merci de renseigner une adresse email valide.", "error")
            return redirect(url_for("register"))

        if not re.fullmatch(r"[A-Za-z0-9_\-]{3,30}", username):
            flash("Le nom d'utilisateur doit contenir 3 à 30 caractères alphanumériques.", "error")
            return redirect(url_for("register"))

        password_error = validate_password_strength(raw_password)
        if password_error:
            flash(password_error, "error")
            return redirect(url_for("register"))

        if raw_password != confirm_password:
            flash("La confirmation du mot de passe ne correspond pas.", "error")
            return redirect(url_for("register"))

        password = generate_password_hash(raw_password)

        try:
            with get_db() as conn:
                conn.execute(
                    """
                    INSERT INTO users (username, email, password, nom, prenom, date_naissance, genre, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, CURRENT_TIMESTAMP)
                    """,
                    (username, email, password, nom, prenom, date_naissance, genre),
                )
        except sqlite3.IntegrityError as exc:
            message = "⚠️ Ce nom d'utilisateur existe déjà."
            if "email" in str(exc).lower():
                message = "⚠️ Cette adresse email est déjà utilisée."
            flash(message, "error")
            return redirect(url_for("register"))

        flash("🎉 Inscription réussie. Tu peux maintenant te connecter.", "success")
        return redirect(url_for("login"))

    return render_template("register.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if "user" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        identifier = clean_text(request.form.get("username"), 120)
        password = request.form.get("password", "")

        with get_db() as conn:
            user = conn.execute(
                "SELECT * FROM users WHERE username=? OR lower(email)=lower(?)",
                (identifier, identifier),
            ).fetchone()

        if user and check_password_hash(user["password"], password):
            session.clear()
            session["user"] = user["username"]
            session.permanent = True
            with get_db() as conn:
                conn.execute("UPDATE users SET last_login=CURRENT_TIMESTAMP WHERE username=?", (user["username"],))
            flash("✅ Connexion réussie.", "success")
            return redirect(url_for("index"))

        flash("❌ Identifiants incorrects.", "error")
        return redirect(url_for("login"))

    return render_template("login.html")


@app.route("/forgot-password", methods=["GET", "POST"])
def forgot_password():
    if "user" in session:
        return redirect(url_for("index"))

    if request.method == "POST":
        username = clean_text(request.form.get("username"), 30)
        email = normalize_email(request.form.get("email"))

        if not username or not email:
            flash("Merci de renseigner le nom d'utilisateur et l'email du compte.", "error")
            return redirect(url_for("forgot_password"))

        if not is_valid_email(email):
            flash("Adresse email invalide.", "error")
            return redirect(url_for("forgot_password"))

        with get_db() as conn:
            user = conn.execute(
                "SELECT username, email FROM users WHERE username=? AND lower(email)=lower(?)",
                (username, email),
            ).fetchone()

        if not user:
            flash("Aucun compte ne correspond à ces informations.", "error")
            return redirect(url_for("forgot_password"))

        try:
            create_password_reset_request(user["username"], normalize_email(user["email"]))
        except RuntimeError as exc:
            flash(str(exc), "error")
            return redirect(url_for("forgot_password"))

        session["reset_username"] = user["username"]
        session["reset_email"] = normalize_email(user["email"])
        flash("✅ Code envoyé. Vérifie ta boîte mail puis saisis le code reçu.", "success")
        return redirect(url_for("reset_password"))

    return render_template("forgot_password.html")


@app.route("/forgot-password/resend", methods=["POST"])
def resend_forgot_password_code():
    if "user" in session:
        return redirect(url_for("index"))

    username = session.get("reset_username")
    email = session.get("reset_email")
    if not username or not email:
        flash("La session de réinitialisation a expiré. Recommence la procédure.", "error")
        return redirect(url_for("forgot_password"))

    try:
        create_password_reset_request(username, email)
    except RuntimeError as exc:
        flash(str(exc), "error")
        return redirect(url_for("forgot_password"))

    flash("📨 Un nouveau code a été envoyé.", "success")
    return redirect(url_for("reset_password"))


@app.route("/reset-password", methods=["GET", "POST"])
def reset_password():
    if "user" in session:
        return redirect(url_for("index"))

    username = session.get("reset_username")
    email = session.get("reset_email")
    if not username or not email:
        flash("Commence d'abord par demander un code de réinitialisation.", "error")
        return redirect(url_for("forgot_password"))

    active_request = get_active_password_reset_request(username, email)
    if not active_request:
        clear_reset_session()
        flash("Le code a expiré ou n'est plus valide. Demande-en un nouveau.", "error")
        return redirect(url_for("forgot_password"))

    if request.method == "POST":
        code = clean_text(request.form.get("code"), 12).replace(" ", "")
        new_password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not code or not new_password or not confirm_password:
            flash("Merci de renseigner le code et le nouveau mot de passe.", "error")
            return redirect(url_for("reset_password"))

        if active_request["attempts"] >= MAX_RESET_ATTEMPTS:
            mark_password_reset_used(active_request["id"])
            clear_reset_session()
            flash("Trop de tentatives. Demande un nouveau code.", "error")
            return redirect(url_for("forgot_password"))

        password_error = validate_password_strength(new_password)
        if password_error:
            flash(password_error, "error")
            return redirect(url_for("reset_password"))

        if new_password != confirm_password:
            flash("La confirmation du mot de passe ne correspond pas.", "error")
            return redirect(url_for("reset_password"))

        if not check_password_hash(active_request["code_hash"], code):
            mark_password_reset_attempt(active_request["id"])
            remaining = max(0, MAX_RESET_ATTEMPTS - (active_request["attempts"] + 1))
            flash(f"Code incorrect. Tentatives restantes : {remaining}.", "error")
            return redirect(url_for("reset_password"))

        with get_db() as conn:
            conn.execute("UPDATE users SET password=? WHERE username=? AND lower(email)=lower(?)", (generate_password_hash(new_password), username, email))
        mark_password_reset_used(active_request["id"])
        clear_reset_session()
        flash("🔐 Mot de passe réinitialisé avec succès. Connecte-toi avec ton nouveau mot de passe.", "success")
        return redirect(url_for("login"))

    return render_template("reset_password.html", reset_email=email, reset_username=username, remaining_attempts=max(0, MAX_RESET_ATTEMPTS - int(active_request["attempts"])))


@app.route("/profile")
@login_required
def profile():
    user = fetch_user_profile_summary(session["user"])
    items = fetch_user_items(session["user"])
    metrics = compute_inventory_metrics(items)

    return render_template(
        "profile.html",
        user=user,
        item_count=metrics["total_items"],
        quantity_total=metrics["total_quantity"],
        low_stock_count=metrics["low_stock_count"],
        out_of_stock_count=metrics["out_of_stock_count"],
    )


@app.route("/edit_profile", methods=["GET", "POST"])
@login_required
def edit_profile():
    if request.method == "POST":
        nom = clean_text(request.form.get("nom"), 80)
        prenom = clean_text(request.form.get("prenom"), 80)
        email = normalize_email(request.form.get("email"))
        date_naissance = normalize_date_input(request.form.get("date_naissance", ""))
        genre = clean_text(request.form.get("genre"), 20)
        password = request.form.get("password", "").strip()
        confirm_password = request.form.get("confirm_password", "").strip()
        photo_file = request.files.get("photo")

        if not all([nom, prenom, email, date_naissance, genre]):
            flash("Les informations du profil sont incomplètes.", "error")
            return redirect(url_for("edit_profile"))

        if not is_valid_email(email):
            flash("Adresse email invalide.", "error")
            return redirect(url_for("edit_profile"))

        if password and password != confirm_password:
            flash("La confirmation du mot de passe ne correspond pas.", "error")
            return redirect(url_for("edit_profile"))

        if password:
            password_error = validate_password_strength(password)
            if password_error:
                flash(password_error, "error")
                return redirect(url_for("edit_profile"))

        try:
            with get_db() as conn:
                conn.execute(
                    """
                    UPDATE users
                    SET nom=?, prenom=?, email=?, date_naissance=?, genre=?
                    WHERE username=?
                    """,
                    (nom, prenom, email, date_naissance, genre, session["user"]),
                )

                if photo_file and photo_file.filename:
                    filename = save_uploaded_photo(photo_file, session["user"])
                    conn.execute("UPDATE users SET photo=? WHERE username=?", (filename, session["user"]),)

                if password:
                    conn.execute("UPDATE users SET password=? WHERE username=?", (generate_password_hash(password), session["user"]),)
        except ValueError as exc:
            flash(str(exc), "error")
            return redirect(url_for("edit_profile"))
        except sqlite3.IntegrityError:
            flash("Cette adresse email est déjà utilisée par un autre compte.", "error")
            return redirect(url_for("edit_profile"))

        flash("✅ Profil mis à jour.", "success")
        return redirect(url_for("profile"))

    with get_db() as conn:
        user = conn.execute("SELECT * FROM users WHERE username=?", (session["user"],)).fetchone()

    return render_template("edit_profile.html", user=user)


@app.route("/logout", methods=["POST"])
@login_required
def logout():
    session.clear()
    flash("👋 Déconnecté avec succès.", "success")
    return redirect(url_for("login"))

def envoyer_email(destinataire, sujet, contenu):
    msg = EmailMessage()
    msg["Subject"] = sujet
    msg["From"] = MAIL_SENDER
    msg["To"] = destinataire
    msg.set_content(contenu)

    try:
        with smtplib.SMTP(MAIL_SERVER, MAIL_PORT, timeout=20) as server:
            server.ehlo()

            if MAIL_USE_TLS:
                server.starttls()
                server.ehlo()

            if MAIL_USERNAME and MAIL_PASSWORD:
                server.login(MAIL_USERNAME, MAIL_PASSWORD)

            server.send_message(msg)

        print("Email envoyé avec succès")

    except Exception as e:
        print("Erreur envoi email:", e)

if __name__ == "__main__":
    debug_mode = os.getenv("FLASK_DEBUG", "0") == "1"
    app.run(host="0.0.0.0", port=5001, debug=debug_mode)
