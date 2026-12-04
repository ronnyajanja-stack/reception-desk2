from flask import (
    Flask, render_template, request, redirect, url_for,
    flash, send_file, session, jsonify
)
import sqlite3
import pandas as pd
from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from functools import wraps
import smtplib
import socket
import threading
import imaplib
import email
from email import policy
from email.message import EmailMessage
import secrets
import hashlib
import re
import io
import os
import sys

from openpyxl.chart import BarChart, Reference

try:
    from weasyprint import HTML
    HAS_WEASYPRINT = True
except Exception:
    HAS_WEASYPRINT = False

try:
    from xhtml2pdf import pisa
    HAS_XHTML2PDF = True
except Exception:
    HAS_XHTML2PDF = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
_ENV_PATH = os.path.join(BASE_DIR, ".env")
if os.path.exists(_ENV_PATH):
    with open(_ENV_PATH, encoding="utf-8") as _f:
        for _line in _f:
            _line = _line.strip()
            if _line and not _line.startswith("#") and "=" in _line:
                _k, _v = _line.split("=", 1)
                os.environ[_k.strip()] = _v.strip().strip('"').strip("'")

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "kmlttb-reception-secret-2026")
ADMIN_RESET_KEY = os.environ.get("ADMIN_RESET_KEY", "").strip()

SMTP_HOST = os.environ.get("SMTP_HOST", "smtp.gmail.com").strip()
SMTP_PORT = int(os.environ.get("SMTP_PORT", "587").strip() or "587")
SMTP_USER = os.environ.get("SMTP_USER", "kmlttbfeedback@gmail.com").strip()
SMTP_APP_PASSWORD = os.environ.get("SMTP_APP_PASSWORD", "xiwhubdymkyhizgc").replace(" ", "").strip()
FEEDBACK_INBOX_EMAIL = os.environ.get("FEEDBACK_INBOX_EMAIL", SMTP_USER or "kmlttbfeedback@gmail.com").strip()

IMAP_HOST = os.environ.get("IMAP_HOST", "imap.gmail.com").strip()
IMAP_PORT = int(os.environ.get("IMAP_PORT", "993").strip() or "993")
IMAP_SYNC_ENABLED = os.environ.get("IMAP_SYNC_ENABLED", "true").strip().lower() in ("1", "true", "yes")

IGNORED_SENDER_PATTERNS = (
    "no-reply",
    "noreply",
    "mailer-daemon",
    "postmaster",
    "@accounts.google.com",
    "@google.com",
)

EAT = ZoneInfo("Africa/Nairobi")
SLA_MINUTES = 30
DB_NAME = os.path.join(BASE_DIR, "reception.db")

EXECUTIVE_ROLES = ("registrar", "chairlady", "planning")

ROLES = {
    "reception_3rd": {
        "label": "3rd Floor Reception Desk",
        "short_label": "3rd Floor Desk",
        "floor": "3rd Floor",
        "type": "desk",
        "db_role": "receptionist_3rd",
        "default_user": "desk3",
        "pin": os.environ.get("PIN_3RD", "3333"),
        "icon": "bi-building-fill"
    },
    "reception_4th": {
        "label": "4th Floor Reception Desk",
        "short_label": "4th Floor Desk",
        "floor": "4th Floor",
        "type": "desk",
        "db_role": "receptionist_4th",
        "default_user": "desk4",
        "pin": os.environ.get("PIN_4TH", "4444"),
        "icon": "bi-layers-fill"
    },
    "registrar": {
        "label": "Registrar Executive Command",
        "short_label": "Registrar",
        "floor": "Executive",
        "type": "executive",
        "db_role": "registrar",
        "default_user": "registrar",
        "pin": os.environ.get("PIN_REGISTRAR", "1111"),
        "icon": "bi-award-fill"
    },
    "chairlady": {
        "label": "Chairlady Executive Command",
        "short_label": "Chairlady",
        "floor": "Executive",
        "type": "executive",
        "db_role": "chairlady",
        "default_user": "chairlady",
        "pin": os.environ.get("PIN_CHAIRLADY", "2222"),
        "icon": "bi-shield-check"
    },
    "planning": {
        "label": "Planning Committee Executive Command",
        "short_label": "Planning Committee",
        "floor": "Executive",
        "type": "executive",
        "db_role": "planning",
        "default_user": "planning",
        "pin": os.environ.get("PIN_PLANNING", "5555"),
        "icon": "bi-kanban-fill"
    }
}

DB_ROLE_TO_SESSION_ROLE = {
    cfg["db_role"]: role_key for role_key, cfg in ROLES.items()
}

VISITOR_CATEGORIES = [
    "Practitioner / Applicant",
    "Lab Representative",
    "Student / Intern",
    "Supplier / Vendor",
    "Official / Stakeholder",
    "Other"
]

DEPARTMENTS = [
    "Registry",
    "Laboratory",
    "Validation",
    "Administration",
    "Human Resource",
    "Indexing",
    "IT",
    "DCI",
    "Examination",
    "Procurement",
    "Inspectors",
    "Finance / Accounts",
    "Quality Assurance",
    "Legal & Compliance",
    "Public Relations / Customer Care",
    "Registrar's Office",
    "Chairlady's Office",
    "Planning Committee"
]


def is_email_dispatch_enabled() -> bool:
    flag = os.environ.get("FEEDBACK_DISPATCH_ENABLED", "true").strip().lower()
    if flag not in ("1", "true", "yes"):
        return False
    channels_raw = os.environ.get("FEEDBACK_DISPATCH_CHANNELS", "email").strip().lower()
    channels = [c.strip() for c in channels_raw.split(",") if c.strip()]
    return "email" in channels or channels_raw == "email"


def now_eat() -> datetime:
    return datetime.now(EAT)


def hash_secret(raw: str) -> str:
    salt = secrets.token_hex(8)
    digest = hashlib.scrypt(raw.encode("utf-8"), salt=salt.encode("utf-8"), n=16384, r=8, p=1).hex()
    return f"scrypt${salt}${digest}"


def verify_secret(raw: str, stored: str) -> bool:
    if not raw or not stored:
        return False
    if stored.startswith("scrypt:"):
        try:
            header, salt, digest = stored.split("$", 2)
            _, n_str, r_str, p_str = header.split(":")
            check = hashlib.scrypt(
                raw.encode("utf-8"),
                salt=salt.encode("utf-8"),
                n=int(n_str),
                r=int(r_str),
                p=int(p_str),
                dklen=len(bytes.fromhex(digest))
            ).hex()
            return secrets.compare_digest(check, digest)
        except Exception:
            return False
    if stored.startswith("scrypt$"):
        try:
            _, salt, digest = stored.split("$", 2)
            check = hashlib.scrypt(raw.encode("utf-8"), salt=salt.encode("utf-8"), n=16384, r=8, p=1).hex()
            return secrets.compare_digest(check, digest)
        except Exception:
            return False
    return secrets.compare_digest(raw, stored)


def is_valid_email(addr: str) -> bool:
    if not addr:
        return False
    return bool(re.match(r"^[^@\s]+@[^@\s]+\.[^@\s]+$", addr.strip()))


def is_ignored_feedback_sender(sender_email: str, smtp_user: str) -> bool:
    addr = (sender_email or "").strip().lower()
    if not addr or addr == (smtp_user or "").strip().lower():
        return True
    return any(pat in addr for pat in IGNORED_SENDER_PATTERNS)


def build_feedback_email_body(visitor_name: str, department: str, floor_name: str) -> str:
    first_name = (visitor_name or "Visitor").split()[0]
    return (
        f"Hello {first_name},\n\n"
        f"Thank you for visiting KMLTTB ({floor_name}, {department}).\n\n"
        f"We value your feedback. Please reply directly to this email or write to "
        f"{FEEDBACK_INBOX_EMAIL} and include:\n"
        f"  - Your Service Rating (1 to 5)\n"
        f"  - Any Suggestion or Recommendation for improvement\n"
        f"  - Any Complaint or service concern\n"
        f"  - Any Compliment / Commendation to staff\n"
        f"  - Any Follow-up or Clarification request regarding your visit\n\n"
        f"Regards,\n"
        f"Kenya Medical Laboratory Technicians & Technologists Board (KMLTTB)"
    )


def _resolve_ipv4_host(host: str, port: int) -> str:
    """Resolve IPv4 address explicitly so cloud containers don't fail on unreachable IPv6 routes."""
    try:
        infos = socket.getaddrinfo(host, port, socket.AF_INET, socket.SOCK_STREAM)
        if infos:
            return infos[0][4][0]
    except Exception:
        pass
    return host


def send_feedback_email_gmail(to_email: str, visitor_name: str, department: str, floor_name: str) -> tuple[bool, str]:
    smtp_user = (os.environ.get("SMTP_USER") or SMTP_USER).strip()
    smtp_pass = (os.environ.get("SMTP_APP_PASSWORD") or SMTP_APP_PASSWORD).replace(" ", "").strip()
    smtp_host = (os.environ.get("SMTP_HOST") or SMTP_HOST).strip()
    preferred_port = int((os.environ.get("SMTP_PORT") or str(SMTP_PORT)).strip() or "587")

    if not smtp_user or not smtp_pass:
        return False, "skipped:missing_smtp_creds"

    msg = EmailMessage()
    msg["Subject"] = f"KMLTTB Email Feedback: Suggestions, Complaints, Recommendations & Ratings ({department})"
    msg["From"] = smtp_user
    msg["To"] = to_email
    msg["Reply-To"] = FEEDBACK_INBOX_EMAIL
    msg.set_content(build_feedback_email_body(visitor_name, department, floor_name))

    ports_to_try = [preferred_port] + ([587, 465] if preferred_port not in (587, 465) else [p for p in (587, 465) if p != preferred_port])
    last_err = "error:smtp_unknown"

    for port in ports_to_try:
        try:
            if port == 465:
                with smtplib.SMTP_SSL(smtp_host, 465, timeout=15) as server:
                    server.login(smtp_user, smtp_pass)
                    server.send_message(msg)
                return True, "sent:gmail_ssl"
            else:
                with smtplib.SMTP(smtp_host, port, timeout=15) as server:
                    server.ehlo()
                    server.starttls()
                    server.ehlo()
                    server.login(smtp_user, smtp_pass)
                    server.send_message(msg)
                return True, "sent:gmail_tls"
        except Exception as exc:
            detail = str(exc).replace("\n", " ").strip()[:80]
            last_err = f"error:smtp_{type(exc).__name__} ({detail})" if detail else f"error:smtp_{type(exc).__name__}"

    return False, last_err


def _run_feedback_dispatch_worker(
    entry_id: int,
    visitor_name: str,
    clean_email: str,
    department: str,
    floor_name: str
):
    _, email_status = send_feedback_email_gmail(
        to_email=clean_email,
        visitor_name=visitor_name,
        department=department,
        floor_name=floor_name
    )
    sent_stamp = now_eat().strftime("%d/%m/%Y %I:%M %p EAT")

    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        """UPDATE reception_log
           SET sms_status = ?, whatsapp_status = ?, feedback_sent_at = ?
           WHERE id = ?""",
        (email_status, FEEDBACK_INBOX_EMAIL, sent_stamp, entry_id)
    )
    conn.commit()
    conn.close()


def dispatch_feedback_prompt(
    entry_id: int,
    visitor_name: str,
    client_email: str,
    department: str,
    floor_name: str,
    background: bool = True
) -> dict:
    enabled = is_email_dispatch_enabled()
    clean_email = (client_email or "").strip()
    sent_stamp = now_eat().strftime("%d/%m/%Y %I:%M %p EAT")

    if not enabled:
        email_status = "disabled"
    elif not clean_email:
        email_status = "no_email"
    elif not is_valid_email(clean_email):
        email_status = "invalid_email"
    elif background:
        email_status = "sending:queued"
    else:
        _, email_status = send_feedback_email_gmail(
            to_email=clean_email,
            visitor_name=visitor_name,
            department=department,
            floor_name=floor_name
        )

    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        """UPDATE reception_log
           SET sms_status = ?, whatsapp_status = ?, feedback_sent_at = ?
           WHERE id = ?""",
        (email_status, FEEDBACK_INBOX_EMAIL, sent_stamp, entry_id)
    )
    conn.commit()
    conn.close()

    if background and email_status == "sending:queued":
        worker = threading.Thread(
            target=_run_feedback_dispatch_worker,
            args=(entry_id, visitor_name, clean_email, department, floor_name),
            daemon=True
        )
        worker.start()

    return {
        "email_status": email_status,
        "inbox_email": FEEDBACK_INBOX_EMAIL,
        "feedback_sent_at": sent_stamp
    }


def extract_email_text(msg) -> str:
    body = ""
    if msg.is_multipart():
        for part in msg.walk():
            ctype = part.get_content_type()
            disp = str(part.get("Content-Disposition") or "").lower()
            if ctype == "text/plain" and "attachment" not in disp:
                try:
                    body = part.get_content()
                    break
                except Exception:
                    payload = part.get_payload(decode=True) or b""
                    body = payload.decode("utf-8", errors="replace")
                    break
        if not body:
            for part in msg.walk():
                if part.get_content_type() == "text/html":
                    try:
                        raw_html = part.get_content()
                    except Exception:
                        payload = part.get_payload(decode=True) or b""
                        raw_html = payload.decode("utf-8", errors="replace")
                    body = re.sub(r"<[^>]+>", " ", raw_html)
                    break
    else:
        try:
            body = msg.get_content()
        except Exception:
            payload = msg.get_payload(decode=True) or b""
            body = payload.decode("utf-8", errors="replace")

    raw_text = str(body)
    raw_text = re.split(r"\n?On\s.+?wrote:\s*", raw_text, maxsplit=1, flags=re.DOTALL)[0]
    lines = [ln.rstrip() for ln in raw_text.splitlines() if not ln.strip().startswith(">")]
    cleaned = re.sub(r"\s+", " ", "\n".join(lines)).strip()
    return cleaned[:1000]


def prune_ignored_inbox_rows(cur):
    cur.execute("""
        DELETE FROM email_feedback_inbox
        WHERE LOWER(TRIM(sender_email)) = LOWER(TRIM(?))
           OR LOWER(sender_email) LIKE '%no-reply%'
           OR LOWER(sender_email) LIKE '%noreply%'
           OR LOWER(sender_email) LIKE '%mailer-daemon%'
           OR LOWER(sender_email) LIKE '%postmaster%'
           OR LOWER(sender_email) LIKE '%@accounts.google.com%'
           OR LOWER(sender_email) LIKE '%@google.com%'
    """, (FEEDBACK_INBOX_EMAIL,))


def sync_gmail_feedback_imap(max_messages: int = 25) -> int:
    imap_enabled = os.environ.get("IMAP_SYNC_ENABLED", "true" if IMAP_SYNC_ENABLED else "false").strip().lower() in ("1", "true", "yes")
    if not imap_enabled:
        return 0

    smtp_user = (os.environ.get("SMTP_USER") or SMTP_USER).strip()
    smtp_pass = (os.environ.get("SMTP_APP_PASSWORD") or SMTP_APP_PASSWORD).replace(" ", "").strip()
    imap_host = (os.environ.get("IMAP_HOST") or IMAP_HOST).strip()
    imap_port = int((os.environ.get("IMAP_PORT") or str(IMAP_PORT)).strip() or "993")

    if not smtp_user or not smtp_pass:
        return 0

    synced_count = 0
    conn = get_db()
    cur = conn.cursor()

    try:
        with imaplib.IMAP4_SSL(imap_host, imap_port, timeout=12) as mail:
            mail.login(smtp_user, smtp_pass)
            mail.select("INBOX")

            status, data = mail.search(None, "UNSEEN")
            if status != "OK" or not data or not data[0]:
                return 0

            msg_ids = data[0].split()[-max_messages:]
            now_dt = now_eat()
            received_stamp = now_dt.strftime("%d/%m/%Y %I:%M %p EAT")
            today_iso = now_dt.strftime("%Y-%m-%d")

            for uid in msg_ids:
                res, msg_data = mail.fetch(uid, "(RFC822)")
                if res != "OK" or not msg_data or not msg_data[0]:
                    continue

                raw_bytes = msg_data[0][1]
                msg = email.message_from_bytes(raw_bytes, policy=policy.default)

                msg_id = (msg.get("Message-ID") or uid.decode("utf-8", errors="ignore")).strip()
                from_addr_obj = msg.get("From")
                sender_email = (from_addr_obj.addresses[0].addr_spec if from_addr_obj and from_addr_obj.addresses else "").strip().lower()
                sender_name = (from_addr_obj.addresses[0].display_name if from_addr_obj and from_addr_obj.addresses else "").strip()
                subject = (msg.get("Subject") or "(No Subject)").strip()
                body_text = extract_email_text(msg)

                if is_ignored_feedback_sender(sender_email, smtp_user) or not body_text:
                    mail.store(uid, "+FLAGS", "\\Seen")
                    continue

                already = cur.execute(
                    "SELECT id FROM email_feedback_inbox WHERE message_id = ?",
                    (msg_id,)
                ).fetchone()
                if already:
                    mail.store(uid, "+FLAGS", "\\Seen")
                    continue

                matched_visitor = cur.execute(
                    """SELECT id, client_suggestion, feedback_submitted_at
                       FROM reception_log
                       WHERE LOWER(TRIM(client_email)) = ?
                       ORDER BY id DESC LIMIT 1""",
                    (sender_email,)
                ).fetchone()

                email_note = f"[Email] {body_text}"
                if matched_visitor:
                    existing_sugg = (matched_visitor["client_suggestion"] or "").strip()
                    if body_text not in existing_sugg:
                        updated_sugg = f"{existing_sugg} | {email_note}" if existing_sugg else email_note
                        cur.execute(
                            """UPDATE reception_log
                               SET client_suggestion = ?,
                                   feedback_submitted_at = COALESCE(feedback_submitted_at, ?)
                               WHERE id = ?""",
                            (updated_sugg, received_stamp, matched_visitor["id"])
                        )
                    cur.execute(
                        """INSERT OR IGNORE INTO email_feedback_inbox
                           (message_id, sender_email, sender_name, subject, body_text, received_at, iso_date, matched_entry_id)
                           VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                        (msg_id, sender_email, sender_name, subject, body_text, received_stamp, today_iso, matched_visitor["id"])
                    )
                else:
                    cur.execute(
                        """INSERT OR IGNORE INTO email_feedback_inbox
                           (message_id, sender_email, sender_name, subject, body_text, received_at, iso_date, matched_entry_id)
                           VALUES (?, ?, ?, ?, ?, ?, ?, NULL)""",
                        (msg_id, sender_email, sender_name, subject, body_text, received_stamp, today_iso)
                    )

                conn.commit()
                mail.store(uid, "+FLAGS", "\\Seen")
                synced_count += 1
    except Exception as exc:
        print(f"IMAP sync skipped/failed: {exc}")
    finally:
        conn.close()

    return synced_count


def parse_time_eat(date_str: str, time_str: str):
    if not time_str:
        return None
    cleaned = time_str.replace("EAT", "").strip()
    for fmt in ("%Y-%m-%d %I:%M %p", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
        try:
            dt = datetime.strptime(f"{date_str} {cleaned}", fmt)
            return dt.replace(tzinfo=EAT)
        except ValueError:
            continue
    return None


def compute_turnaround(iso_date: str, time_in: str, time_out: str | None, ref_now: datetime):
    start_dt = parse_time_eat(iso_date or ref_now.strftime("%Y-%m-%d"), time_in)
    if not start_dt:
        return 0, SLA_MINUTES, f"+{SLA_MINUTES}m early"
    end_dt = parse_time_eat(iso_date or ref_now.strftime("%Y-%m-%d"), time_out) if time_out else ref_now
    if not end_dt:
        end_dt = ref_now
    minutes_served = max(0, int(round((end_dt - start_dt).total_seconds() / 60.0)))
    deviation = SLA_MINUTES - minutes_served
    if deviation > 0:
        dev_label = f"+{deviation}m early"
    elif deviation < 0:
        dev_label = f"{deviation}m late"
    else:
        dev_label = "0m on time"
    return minutes_served, deviation, dev_label


def build_fallback_pdf(
    period_label: str,
    floor_filter: str,
    dept_filter: str,
    generated_by: str,
    generated_at: str,
    analytics: dict,
    is_executive: bool
) -> bytes:
    lines = [
        "KENYA MEDICAL LABORATORY TECHNICIANS & TECHNOLOGISTS BOARD",
        f"Reception & 30-Min Turnaround Report - {period_label}",
        f"Floor: {floor_filter} | Dept: {dept_filter} | By: {generated_by} | On: {generated_at}",
        f"Total: {analytics['total_visitors']} (3rd: {analytics['third_floor_count']}, 4th: {analytics['fourth_floor_count']}) | Active: {analytics['visitors_in']} | Departed: {analytics['visitors_out']}",
        "--------------------------------------------------------------------------------"
    ]
    if is_executive and analytics.get("suggestions"):
        lines.append("CLIENT RECOMMENDATIONS & RATINGS:")
        for s in analytics["suggestions"][:15]:
            served_by = s.get("staff_visited") or s.get("receptionist_name") or "Not specified"
            lines.append(
                f"- {s['date_logged']} | {s['visitor_name']} ({s['department_visited']} - Served by: {served_by}) | "
                f"{s['satisfaction_rating']} | {s['client_suggestion'][:50]}"
            )
        lines.append("--------------------------------------------------------------------------------")

    lines.append("VISITOR TURNAROUND LOG:")
    for r in analytics.get("records", [])[:30]:
        lines.append(
            f"{r['date_logged']} | {r['floor_location']} | {r['visitor_name']} | {r['department_visited']} | "
            f"Served: {r['time_served_min']}m ({r['turnaround_label']}) | {r['status']}"
        )

    def pdf_escape(text: str) -> str:
        safe = "".join(ch if 32 <= ord(ch) <= 126 else " " for ch in str(text))
        return safe.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")

    content_ops = ["BT", "/F1 9 Tf", "40 800 Td", "13 TL"]
    for idx, line in enumerate(lines[:56]):
        escaped = pdf_escape(line[:110])
        if idx == 0:
            content_ops.append(f"({escaped}) Tj")
        else:
            content_ops.append(f"T* ({escaped}) Tj")
    content_ops.append("ET")
    stream_data = "\n".join(content_ops).encode("latin-1", errors="replace")

    objects = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >> endobj\n",
        f"4 0 obj << /Length {len(stream_data)} >> stream\n".encode("latin-1") + stream_data + b"\nendstream endobj\n",
        b"5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n"
    ]

    pdf = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(pdf))
        pdf.extend(obj)

    xref_pos = len(pdf)
    pdf.extend(f"xref\n0 {len(objects) + 1}\n".encode("latin-1"))
    pdf.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        pdf.extend(f"{off:010d} 00000 n \n".encode("latin-1"))
    pdf.extend(
        f"trailer << /Size {len(objects) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("latin-1")
    )
    return bytes(pdf)


def get_db():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn


def _ensure_users_role_constraint(cur):
    row = cur.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name='users'"
    ).fetchone()
    if not row or not row["sql"] or "'planning'" in row["sql"]:
        return
    cur.executescript("""
        ALTER TABLE users RENAME TO users_old;
        CREATE TABLE users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK (
                role IN ('registrar', 'chairlady', 'planning', 'receptionist_3rd', 'receptionist_4th')
            ),
            updated_at TEXT NOT NULL
        );
        INSERT INTO users (id, username, password_hash, role, updated_at)
        SELECT id, username, password_hash, role, updated_at FROM users_old;
        DROP TABLE users_old;
    """)


def init_db():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK (
                role IN ('registrar', 'chairlady', 'planning', 'receptionist_3rd', 'receptionist_4th')
            ),
            updated_at TEXT NOT NULL
        )
    """)
    _ensure_users_role_constraint(cur)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS reception_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            iso_date TEXT,
            date_logged TEXT NOT NULL,
            time_in TEXT NOT NULL,
            time_out TEXT,
            visitor_name TEXT NOT NULL,
            phone_no TEXT NOT NULL,
            client_email TEXT,
            national_id TEXT,
            visitor_category TEXT DEFAULT 'Practitioner / Applicant',
            category_other_detail TEXT,
            purpose TEXT NOT NULL,
            file_or_doc_no TEXT,
            floor_location TEXT NOT NULL DEFAULT '3rd Floor',
            return_floor TEXT,
            department_visited TEXT NOT NULL,
            staff_visited TEXT,
            receptionist_name TEXT NOT NULL,
            serving_officer_remarks TEXT,
            remarks TEXT,
            client_suggestion TEXT,
            satisfaction_rating TEXT,
            is_anonymous INTEGER NOT NULL DEFAULT 0,
            feedback_token TEXT,
            feedback_submitted_at TEXT,
            feedback_reviewed INTEGER NOT NULL DEFAULT 0,
            feedback_reviewed_at TEXT,
            sms_status TEXT,
            whatsapp_status TEXT,
            feedback_sent_at TEXT,
            status TEXT DEFAULT 'Active Inside'
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS email_feedback_inbox (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            message_id TEXT UNIQUE NOT NULL,
            sender_email TEXT NOT NULL,
            sender_name TEXT,
            subject TEXT,
            body_text TEXT NOT NULL,
            received_at TEXT NOT NULL,
            iso_date TEXT NOT NULL,
            matched_entry_id INTEGER,
            reviewed INTEGER NOT NULL DEFAULT 0
        )
    """)

    existing_cols = {row["name"] for row in cur.execute("PRAGMA table_info(reception_log)").fetchall()}
    migrations = {
        "iso_date": "ALTER TABLE reception_log ADD COLUMN iso_date TEXT",
        "client_email": "ALTER TABLE reception_log ADD COLUMN client_email TEXT",
        "visitor_category": "ALTER TABLE reception_log ADD COLUMN visitor_category TEXT DEFAULT 'Practitioner / Applicant'",
        "category_other_detail": "ALTER TABLE reception_log ADD COLUMN category_other_detail TEXT",
        "floor_location": "ALTER TABLE reception_log ADD COLUMN floor_location TEXT NOT NULL DEFAULT '3rd Floor'",
        "return_floor": "ALTER TABLE reception_log ADD COLUMN return_floor TEXT",
        "serving_officer_remarks": "ALTER TABLE reception_log ADD COLUMN serving_officer_remarks TEXT",
        "remarks": "ALTER TABLE reception_log ADD COLUMN remarks TEXT",
        "client_suggestion": "ALTER TABLE reception_log ADD COLUMN client_suggestion TEXT",
        "satisfaction_rating": "ALTER TABLE reception_log ADD COLUMN satisfaction_rating TEXT",
        "is_anonymous": "ALTER TABLE reception_log ADD COLUMN is_anonymous INTEGER NOT NULL DEFAULT 0",
        "feedback_token": "ALTER TABLE reception_log ADD COLUMN feedback_token TEXT",
        "feedback_submitted_at": "ALTER TABLE reception_log ADD COLUMN feedback_submitted_at TEXT",
        "feedback_reviewed": "ALTER TABLE reception_log ADD COLUMN feedback_reviewed INTEGER NOT NULL DEFAULT 0",
        "feedback_reviewed_at": "ALTER TABLE reception_log ADD COLUMN feedback_reviewed_at TEXT",
        "sms_status": "ALTER TABLE reception_log ADD COLUMN sms_status TEXT",
        "whatsapp_status": "ALTER TABLE reception_log ADD COLUMN whatsapp_status TEXT",
        "feedback_sent_at": "ALTER TABLE reception_log ADD COLUMN feedback_sent_at TEXT"
    }
    for col, stmt in migrations.items():
        if col not in existing_cols:
            try:
                cur.execute(stmt)
            except Exception:
                pass

    cur.execute("""
        UPDATE reception_log
        SET serving_officer_remarks = remarks
        WHERE (serving_officer_remarks IS NULL OR TRIM(serving_officer_remarks) = '')
          AND remarks IS NOT NULL AND TRIM(remarks) != ''
    """)

    cur.execute("""
        UPDATE reception_log
        SET department_visited = 'Laboratory'
        WHERE department_visited = 'Laboratories'
    """)

    cur.execute("""
        UPDATE reception_log
        SET visitor_category = 'Other',
            category_other_detail = COALESCE(NULLIF(category_other_detail, ''), 'General Inquiry')
        WHERE visitor_category = 'General Inquiry'
    """)

    prune_ignored_inbox_rows(cur)

    rows_no_iso = cur.execute("SELECT id, date_logged, feedback_token FROM reception_log").fetchall()
    today_str = now_eat().strftime("%Y-%m-%d")
    for r in rows_no_iso:
        try:
            dt = datetime.strptime(r["date_logged"], "%d/%m/%Y")
            iso_val = dt.strftime("%Y-%m-%d")
        except Exception:
            iso_val = today_str
        token_val = r["feedback_token"] or secrets.token_urlsafe(12)
        cur.execute(
            "UPDATE reception_log SET iso_date = COALESCE(NULLIF(iso_date, ''), ?), feedback_token = ? WHERE id = ?",
            (iso_val, token_val, r["id"])
        )

    ts = now_eat().isoformat()
    for role_key, info in ROLES.items():
        cur.execute(
            "INSERT OR IGNORE INTO users (username, password_hash, role, updated_at) VALUES (?, ?, ?, ?)",
            (info["default_user"], hash_secret(info["pin"]), info["db_role"], ts)
        )

    conn.commit()
    conn.close()


def reset_db():
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DROP TABLE IF EXISTS reception_log")
    cur.execute("DROP TABLE IF EXISTS email_feedback_inbox")
    conn.commit()
    conn.close()
    init_db()


init_db()


def login_required(allowed_roles=None):
    def decorator(f):
        @wraps(f)
        def wrapped(*args, **kwargs):
            role = session.get("role")
            if not role or role not in ROLES:
                flash("Please sign in with your username and password or PIN to continue.", "warning")
                return redirect(url_for("login"))
            if allowed_roles and role not in allowed_roles:
                flash("Your account does not have access to that view.", "danger")
                return redirect(url_for("dashboard_router"))
            return f(*args, **kwargs)
        return wrapped
    return decorator


@app.context_processor
def inject_globals():
    role_key = session.get("role")
    has_logo = os.path.exists(os.path.join(app.root_path, "static", "kmlttb_logo.png"))
    return {
        "current_role": role_key,
        "role_info": ROLES.get(role_key),
        "all_roles": ROLES,
        "departments": DEPARTMENTS,
        "visitor_categories": VISITOR_CATEGORIES,
        "sla_minutes": SLA_MINUTES,
        "has_logo": has_logo,
        "feedback_inbox_email": FEEDBACK_INBOX_EMAIL
    }


def authenticate_user_credentials(username_input: str, secret: str):
    uname_clean = (username_input or "").strip().lower()
    if not uname_clean or not secret:
        return None, None

    conn = get_db()
    user_row = conn.execute(
        "SELECT id, username, password_hash, role FROM users WHERE LOWER(username) = ? LIMIT 1",
        (uname_clean,)
    ).fetchone()
    conn.close()

    if user_row:
        session_role = DB_ROLE_TO_SESSION_ROLE.get(user_row["role"])
        if session_role:
            role_cfg = ROLES[session_role]
            if secret == role_cfg["pin"] or verify_secret(secret, user_row["password_hash"]):
                return session_role, user_row["username"]

    for role_key, cfg in ROLES.items():
        if uname_clean == cfg["default_user"].lower() and secret == cfg["pin"]:
            return role_key, cfg["default_user"]

    return None, None


@app.route("/", methods=["GET"])
def index():
    if session.get("role") in ROLES:
        return redirect(url_for("dashboard_router"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username_input = request.form.get("username", "").strip()
        secret = request.form.get("pin", "").strip()

        matched_role, matched_username = authenticate_user_credentials(username_input, secret)
        if not matched_role:
            flash("Invalid username or password / PIN.", "danger")
            return redirect(url_for("login"))

        session["role"] = matched_role
        session["username"] = matched_username
        flash(f"Signed in as {matched_username}.", "success")
        return redirect(url_for("dashboard_router"))

    return render_template("login.html")


@app.route("/reset-credentials", methods=["GET", "POST"])
def reset_credentials():
    if not ADMIN_RESET_KEY:
        flash("Admin PIN reset is not configured. Set ADMIN_RESET_KEY in .env to enable.", "warning")
        return redirect(url_for("login"))

    if request.method == "GET":
        return render_template("admin_reset.html")

    admin_key_input = request.form.get("admin_key", "").strip()
    if not secrets.compare_digest(admin_key_input, ADMIN_RESET_KEY):
        flash("Invalid admin reset key. Access denied.", "danger")
        return redirect(url_for("reset_credentials"))

    target_username = request.form.get("target_username", "").strip()
    new_username = request.form.get("new_username", "").strip()
    new_password = request.form.get("new_password", "").strip()
    confirm_password = request.form.get("confirm_password", "").strip()

    if not target_username:
        flash("Enter the account username to reset.", "warning")
        return redirect(url_for("reset_credentials"))

    if not new_username and not new_password:
        flash("Provide a new username and/or new password/PIN.", "warning")
        return redirect(url_for("reset_credentials"))

    if new_password and new_password != confirm_password:
        flash("New password and confirmation do not match.", "danger")
        return redirect(url_for("reset_credentials"))

    conn = get_db()
    cur = conn.cursor()
    user_row = cur.execute(
        "SELECT id, username, password_hash, role FROM users WHERE LOWER(username) = ? LIMIT 1",
        (target_username.lower(),)
    ).fetchone()

    if not user_row:
        conn.close()
        flash(f"No user found with username '{target_username}'.", "danger")
        return redirect(url_for("reset_credentials"))

    updated_username = new_username if new_username else user_row["username"]
    updated_hash = hash_secret(new_password) if new_password else user_row["password_hash"]
    ts = now_eat().isoformat()

    try:
        cur.execute(
            "UPDATE users SET username = ?, password_hash = ?, updated_at = ? WHERE id = ?",
            (updated_username, updated_hash, ts, user_row["id"])
        )
        conn.commit()
        flash(f"Admin reset complete for '{updated_username}'.", "success")
        return redirect(url_for("login"))
    except sqlite3.IntegrityError:
        flash(f"Username '{updated_username}' is already taken.", "danger")
        return redirect(url_for("reset_credentials"))
    finally:
        conn.close()


@app.route("/logout")
def logout():
    session.clear()
    flash("Signed out safely.", "info")
    return redirect(url_for("login"))


@app.route("/dashboard")
@login_required()
def dashboard_router():
    role = session.get("role")
    if role in ("reception_3rd", "reception_4th"):
        return redirect(url_for("desk_dashboard", floor_key=role))
    return redirect(url_for("executive_dashboard", exec_role=role))


@app.route("/api/visitor-lookup")
@login_required(["reception_3rd", "reception_4th"])
def visitor_lookup():
    q = request.args.get("q", "").strip()
    if len(q) < 2:
        return jsonify({"matches": []})

    conn = get_db()
    cur = conn.cursor()
    wildcard = f"%{q}%"
    rows = cur.execute("""
        SELECT
            id, visitor_name, phone_no, client_email, national_id, visitor_category,
            category_other_detail, file_or_doc_no, department_visited,
            staff_visited, purpose, date_logged, floor_location
        FROM reception_log
        WHERE national_id LIKE ?
           OR file_or_doc_no LIKE ?
           OR phone_no LIKE ?
           OR client_email LIKE ?
           OR visitor_name LIKE ?
        ORDER BY id DESC
        LIMIT 30
    """, (wildcard, wildcard, wildcard, wildcard, wildcard)).fetchall()

    seen = set()
    matches = []
    for r in rows:
        key = (
            (r["national_id"] or "").strip().lower(),
            (r["file_or_doc_no"] or "").strip().lower(),
            r["phone_no"].strip(),
            r["visitor_name"].strip().lower()
        )
        if key in seen:
            continue
        seen.add(key)
        visit_count = cur.execute(
            "SELECT COUNT(*) FROM reception_log WHERE phone_no = ? AND LOWER(visitor_name) = ?",
            (r["phone_no"], r["visitor_name"].lower())
        ).fetchone()[0]

        matches.append({
            "visitor_name": r["visitor_name"] or "",
            "phone_no": r["phone_no"] or "",
            "client_email": r["client_email"] or "",
            "national_id": r["national_id"] or "",
            "file_or_doc_no": r["file_or_doc_no"] or "",
            "visitor_category": r["visitor_category"] if r["visitor_category"] in VISITOR_CATEGORIES else "Other",
            "category_other_detail": r["category_other_detail"] or "",
            "department_visited": "Laboratory" if r["department_visited"] == "Laboratories" else (r["department_visited"] or ""),
            "staff_visited": r["staff_visited"] or "",
            "last_purpose": r["purpose"] or "",
            "last_visit_date": r["date_logged"] or "",
            "last_floor": r["floor_location"] or "",
            "visit_count": visit_count
        })
        if len(matches) >= 8:
            break

    conn.close()
    return jsonify({"matches": matches})


@app.route("/api/feedback/<int:entry_id>/review", methods=["POST"])
@login_required(list(EXECUTIVE_ROLES))
def toggle_feedback_review(entry_id):
    reviewed_at = now_eat().strftime("%d/%m/%Y %I:%M %p EAT")
    conn = get_db()
    cur = conn.cursor()
    row = cur.execute("SELECT feedback_reviewed FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
    if not row:
        conn.close()
        return jsonify({"error": "Entry not found"}), 404

    new_state = 0 if row["feedback_reviewed"] else 1
    cur.execute(
        "UPDATE reception_log SET feedback_reviewed = ?, feedback_reviewed_at = ? WHERE id = ?",
        (new_state, reviewed_at if new_state else None, entry_id)
    )
    conn.commit()
    conn.close()
    return jsonify({
        "id": entry_id,
        "feedback_reviewed": bool(new_state),
        "feedback_reviewed_at": reviewed_at if new_state else ""
    })


@app.route("/api/email-inbox/<int:inbox_id>/review", methods=["POST"])
@login_required(list(EXECUTIVE_ROLES))
def toggle_email_inbox_review(inbox_id):
    conn = get_db()
    cur = conn.cursor()
    row = cur.execute("SELECT reviewed FROM email_feedback_inbox WHERE id = ?", (inbox_id,)).fetchone()
    if not row:
        conn.close()
        return jsonify({"error": "Inbox message not found"}), 404

    new_state = 0 if row["reviewed"] else 1
    cur.execute("UPDATE email_feedback_inbox SET reviewed = ? WHERE id = ?", (new_state, inbox_id))
    conn.commit()
    conn.close()
    return jsonify({"id": inbox_id, "reviewed": bool(new_state)})


@app.route("/api/executive-recommendations")
@login_required(list(EXECUTIVE_ROLES))
def api_executive_recommendations():
    sync_gmail_feedback_imap(max_messages=15)
    period = request.args.get("period", "today")
    start_date = request.args.get("start_date", "")
    end_date = request.args.get("end_date", "")
    floor_filter = request.args.get("floor", "ALL")
    dept_filter = request.args.get("department", "ALL")

    start_iso, end_iso, _ = resolve_date_range(period, start_date, end_date)
    analytics = fetch_executive_analytics(start_iso, end_iso, floor_filter, dept_filter)
    return jsonify({
        "suggestions_count": analytics["suggestions_count"],
        "suggestions": analytics["suggestions"],
        "unmatched_emails": analytics["unmatched_emails"]
    })


@app.route("/desk/<floor_key>", methods=["GET", "POST"])
@login_required(["reception_3rd", "reception_4th"])
def desk_dashboard(floor_key):
    if floor_key not in ("reception_3rd", "reception_4th"):
        return redirect(url_for("dashboard_router"))

    if session.get("role") != floor_key:
        flash("Access restricted to your signed-in reception floor.", "warning")
        return redirect(url_for("desk_dashboard", floor_key=session.get("role")))

    floor_name = ROLES[floor_key]["floor"]
    other_floor = "4th Floor" if floor_name == "3rd Floor" else "3rd Floor"

    if request.method == "POST":
        action = request.form.get("action", "log_entry").strip()
        conn = get_db()
        cur = conn.cursor()
        ref_now = now_eat()

        if action == "log_entry":
            visitor_name = request.form.get("visitor_name", "").strip()
            phone_no = request.form.get("phone_no", "").strip()
            client_email = request.form.get("client_email", "").strip()
            national_id = request.form.get("national_id", "").strip()
            visitor_category = request.form.get("visitor_category", "Practitioner / Applicant").strip()
            category_other_detail = request.form.get("category_other_detail", "").strip()
            purpose = request.form.get("purpose", "").strip()
            file_or_doc_no = request.form.get("file_or_doc_no", "").strip()
            department_visited = request.form.get("department_visited", "").strip()
            custom_department = request.form.get("custom_department", "").strip()
            if department_visited == "Other" and custom_department:
                department_visited = custom_department
            staff_visited = request.form.get("staff_visited", "").strip()
            serving_officer_remarks = request.form.get("serving_officer_remarks", "").strip()
            receptionist_input = request.form.get("receptionist_name", "").strip()

            if not visitor_name or not phone_no or not purpose or not department_visited:
                conn.close()
                flash("Visitor Name, Phone Number, Purpose, and Department are required.", "danger")
                return redirect(url_for("desk_dashboard", floor_key=floor_key))

            if visitor_category not in VISITOR_CATEGORIES:
                visitor_category = "Other"
            if visitor_category != "Other":
                category_other_detail = ""

            iso_date = ref_now.strftime("%Y-%m-%d")
            date_logged = ref_now.strftime("%d/%m/%Y")
            time_in = ref_now.strftime("%I:%M %p EAT")
            token = secrets.token_urlsafe(12)
            receptionist_name = receptionist_input or session.get("username") or ROLES[floor_key]["short_label"]
            session["duty_officer"] = receptionist_name

            cur.execute("""
                INSERT INTO reception_log (
                    iso_date, date_logged, time_in, visitor_name, phone_no, client_email,
                    national_id, visitor_category, category_other_detail, purpose,
                    file_or_doc_no, floor_location, department_visited, staff_visited,
                    receptionist_name, serving_officer_remarks, remarks, feedback_token, status
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Active Inside')
            """, (
                iso_date, date_logged, time_in, visitor_name, phone_no, client_email,
                national_id, visitor_category, category_other_detail, purpose,
                file_or_doc_no, floor_name, department_visited, staff_visited,
                receptionist_name, serving_officer_remarks, serving_officer_remarks, token
            ))
            conn.commit()
            conn.close()
            flash(f"Logged {visitor_name} at {floor_name} ({time_in}).", "success")
            return redirect(url_for("desk_dashboard", floor_key=floor_key))

        elif action == "transfer_floor":
            entry_id = request.form.get("entry_id", type=int)
            target_floor = request.form.get("target_floor", other_floor).strip()
            target_dept = request.form.get("target_department", "").strip()
            transfer_note = request.form.get("transfer_note", "").strip()
            return_back = request.form.get("return_to_origin", "1") == "1"

            row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
            if row and row["status"] != "Departed":
                stamp = ref_now.strftime("%I:%M %p EAT")
                origin_floor = row["floor_location"]
                return_floor_val = origin_floor if return_back else None
                new_dept = target_dept if target_dept else row["department_visited"]
                temp_status = f"Temporarily on {target_floor} (Returning to {origin_floor})" if return_back else "Active Inside"
                note_prefix = f"[Transferred {origin_floor} -> {target_floor} at {stamp}"
                if return_back:
                    note_prefix += f"; Return to {origin_floor}"
                note_prefix += "]"
                if transfer_note:
                    note_prefix += f" {transfer_note}"

                existing_rem = (row["serving_officer_remarks"] or "").strip()
                updated_rem = f"{existing_rem} | {note_prefix}" if existing_rem else note_prefix

                cur.execute("""
                    UPDATE reception_log
                    SET floor_location = ?,
                        return_floor = ?,
                        department_visited = ?,
                        serving_officer_remarks = ?,
                        remarks = ?,
                        status = ?
                    WHERE id = ?
                """, (target_floor, return_floor_val, new_dept, updated_rem, updated_rem, temp_status, entry_id))
                conn.commit()
                flash(
                    f"Transferred {row['visitor_name']} to {target_floor}"
                    + (f" (will return to {origin_floor})." if return_back else "."),
                    "info"
                )
            conn.close()
            return redirect(url_for("desk_dashboard", floor_key=floor_key))

        elif action == "return_origin":
            entry_id = request.form.get("entry_id", type=int)
            row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
            if row and row["return_floor"]:
                stamp = ref_now.strftime("%I:%M %p EAT")
                dest_floor = row["return_floor"]
                note = f"[Returned to {dest_floor} at {stamp}]"
                existing_rem = (row["serving_officer_remarks"] or "").strip()
                updated_rem = f"{existing_rem} | {note}" if existing_rem else note

                cur.execute("""
                    UPDATE reception_log
                    SET floor_location = ?,
                        return_floor = NULL,
                        serving_officer_remarks = ?,
                        remarks = ?,
                        status = 'Active Inside'
                    WHERE id = ?
                """, (dest_floor, updated_rem, updated_rem, entry_id))
                conn.commit()
                flash(f"Returned {row['visitor_name']} back to {dest_floor}.", "success")
            conn.close()
            return redirect(url_for("desk_dashboard", floor_key=floor_key))

        elif action == "checkout":
            entry_id = request.form.get("entry_id", type=int)
            checkout_remarks = request.form.get("serving_officer_remarks", "").strip()
            checkout_email = request.form.get("client_email", "").strip()
            row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
            if row and row["status"] != "Departed":
                time_out = ref_now.strftime("%I:%M %p EAT")
                existing_rem = (row["serving_officer_remarks"] or "").strip()
                if checkout_remarks and checkout_remarks != existing_rem:
                    exit_note = f"Exit Note: {checkout_remarks}" if not checkout_remarks.startswith("Exit Note:") else checkout_remarks
                    final_rem = f"{existing_rem} | {exit_note}" if existing_rem else exit_note
                else:
                    final_rem = existing_rem

                effective_email = checkout_email or (row["client_email"] or "").strip()

                cur.execute("""
                    UPDATE reception_log
                    SET time_out = ?,
                        client_email = COALESCE(NULLIF(?, ''), client_email),
                        return_floor = NULL,
                        status = 'Departed',
                        serving_officer_remarks = ?,
                        remarks = ?
                    WHERE id = ?
                """, (time_out, checkout_email, final_rem, final_rem, entry_id))
                conn.commit()
                conn.close()

                dispatch_res = dispatch_feedback_prompt(
                    entry_id=entry_id,
                    visitor_name=row["visitor_name"],
                    client_email=effective_email,
                    department=row["department_visited"],
                    floor_name=row["floor_location"],
                    background=True
                )

                em_status = dispatch_res["email_status"]
                if em_status == "sending:queued":
                    flash(f"Checked out {row['visitor_name']} at {time_out} & queued feedback email to {effective_email}.", "success")
                elif em_status in ("no_email", "invalid_email"):
                    flash(f"Checked out {row['visitor_name']} at {time_out} (no valid email on file for email feedback).", "info")
                else:
                    flash(f"Checked out {row['visitor_name']} at {time_out} (Email status: {em_status}).", "warning")
                return redirect(url_for("desk_dashboard", floor_key=floor_key))

            conn.close()
            return redirect(url_for("desk_dashboard", floor_key=floor_key))

        elif action == "resend_feedback":
            entry_id = request.form.get("entry_id", type=int)
            row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
            conn.close()
            if row:
                dispatch_res = dispatch_feedback_prompt(
                    entry_id=entry_id,
                    visitor_name=row["visitor_name"],
                    client_email=row["client_email"] or "",
                    department=row["department_visited"],
                    floor_name=row["floor_location"],
                    background=True
                )
                flash(f"Feedback email dispatch for {row['visitor_name']}: {dispatch_res['email_status']}", "info")
            return redirect(url_for("desk_dashboard", floor_key=floor_key))

        conn.close()
        return redirect(url_for("desk_dashboard", floor_key=floor_key))

    ref_now = now_eat()
    today_iso = ref_now.strftime("%Y-%m-%d")
    search_q = request.args.get("search", "").strip()
    status_filter = request.args.get("status", "").strip()

    conn = get_db()
    cur = conn.cursor()

    all_today_rows = cur.execute(
        "SELECT * FROM reception_log WHERE iso_date = ?",
        (today_iso,)
    ).fetchall()
    building_active = sum(1 for r in all_today_rows if r["status"] != "Departed")

    floor_all_rows = [r for r in all_today_rows if r["floor_location"] == floor_name or r["return_floor"] == floor_name]
    floor_today = len(floor_all_rows)
    floor_active = sum(1 for r in floor_all_rows if r["status"] != "Departed")
    floor_departed_today = sum(1 for r in floor_all_rows if r["status"] == "Departed")

    query = """
        SELECT * FROM reception_log
        WHERE iso_date = ?
          AND (floor_location = ? OR return_floor = ?)
    """
    params = [today_iso, floor_name, floor_name]

    if status_filter == "Active Inside":
        query += " AND status = 'Active Inside'"
    elif status_filter == "Departed":
        query += " AND status = 'Departed'"
    elif status_filter:
        query += " AND status = ?"
        params.append(status_filter)

    if search_q:
        wc = f"%{search_q}%"
        query += """ AND (
            visitor_name LIKE ? OR phone_no LIKE ? OR national_id LIKE ?
            OR file_or_doc_no LIKE ? OR department_visited LIKE ? OR purpose LIKE ?
        )"""
        params.extend([wc, wc, wc, wc, wc, wc])

    query += " ORDER BY CASE WHEN status != 'Departed' THEN 0 ELSE 1 END, id DESC"
    raw_rows = cur.execute(query, params).fetchall()
    conn.close()

    entries = []
    overdue_count = 0

    for r in raw_rows:
        mins, dev, dev_label = compute_turnaround(r["iso_date"], r["time_in"], r["time_out"], ref_now)
        is_overdue = mins > SLA_MINUTES
        if is_overdue:
            overdue_count += 1

        rec = dict(r)
        rec["time_served_min"] = mins
        rec["turnaround_deviation"] = dev
        rec["turnaround_label"] = dev_label
        rec["is_overdue"] = is_overdue
        entries.append(rec)

    saved_officer = session.get("duty_officer") or session.get("username") or ROLES[floor_key]["short_label"]

    return render_template(
        "desk_dashboard.html",
        floor_key=floor_key,
        floor_name=floor_name,
        other_floor=other_floor,
        entries=entries,
        total_today=len(entries),
        floor_active=floor_active,
        floor_today=floor_today,
        floor_departed_today=floor_departed_today,
        building_active=building_active,
        overdue_count=overdue_count,
        saved_officer=saved_officer,
        search_query=search_q,
        status_filter=status_filter,
        today_display=ref_now.strftime("%A, %d %b %Y")
    )


@app.route("/transfer-floor/<int:entry_id>", methods=["POST"])
@login_required(["reception_3rd", "reception_4th"])
def transfer_floor_route(entry_id):
    floor_key = session.get("role")
    floor_name = ROLES[floor_key]["floor"]
    other_floor = "4th Floor" if floor_name == "3rd Floor" else "3rd Floor"
    target_floor = request.form.get("target_floor", other_floor).strip()
    target_dept = request.form.get("target_department", "").strip()
    transfer_note = request.form.get("transfer_note", "").strip()
    return_back = request.form.get("return_to_origin", "1") == "1"

    conn = get_db()
    cur = conn.cursor()
    ref_now = now_eat()
    row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
    if row and row["status"] != "Departed":
        stamp = ref_now.strftime("%I:%M %p EAT")
        origin_floor = row["floor_location"]
        return_floor_val = origin_floor if return_back else None
        new_dept = target_dept if target_dept else row["department_visited"]
        temp_status = f"Temporarily on {target_floor} (Returning to {origin_floor})" if return_back else "Active Inside"
        note_prefix = f"[Transferred {origin_floor} -> {target_floor} at {stamp}"
        if return_back:
            note_prefix += f"; Return to {origin_floor}"
        note_prefix += "]"
        if transfer_note:
            note_prefix += f" {transfer_note}"

        existing_rem = (row["serving_officer_remarks"] or "").strip()
        updated_rem = f"{existing_rem} | {note_prefix}" if existing_rem else note_prefix

        cur.execute("""
            UPDATE reception_log
            SET floor_location = ?,
                return_floor = ?,
                department_visited = ?,
                serving_officer_remarks = ?,
                remarks = ?,
                status = ?
            WHERE id = ?
        """, (target_floor, return_floor_val, new_dept, updated_rem, updated_rem, temp_status, entry_id))
        conn.commit()
        flash(
            f"Transferred {row['visitor_name']} to {target_floor}"
            + (f" (will return to {origin_floor})." if return_back else "."),
            "info"
        )
    conn.close()
    return redirect(url_for("desk_dashboard", floor_key=floor_key))


@app.route("/return-floor/<int:entry_id>", methods=["POST"])
@login_required(["reception_3rd", "reception_4th"])
def return_floor_route(entry_id):
    floor_key = session.get("role")
    conn = get_db()
    cur = conn.cursor()
    ref_now = now_eat()
    row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
    if row and row["return_floor"]:
        stamp = ref_now.strftime("%I:%M %p EAT")
        dest_floor = row["return_floor"]
        note = f"[Returned to {dest_floor} at {stamp}]"
        existing_rem = (row["serving_officer_remarks"] or "").strip()
        updated_rem = f"{existing_rem} | {note}" if existing_rem else note

        cur.execute("""
            UPDATE reception_log
            SET floor_location = ?,
                return_floor = NULL,
                serving_officer_remarks = ?,
                remarks = ?,
                status = 'Active Inside'
            WHERE id = ?
        """, (dest_floor, updated_rem, updated_rem, entry_id))
        conn.commit()
        flash(f"Returned {row['visitor_name']} back to {dest_floor}.", "success")
    conn.close()
    return redirect(url_for("desk_dashboard", floor_key=floor_key))


@app.route("/checkout/<int:entry_id>", methods=["POST"])
@login_required(["reception_3rd", "reception_4th"])
def checkout_route(entry_id):
    floor_key = session.get("role")
    checkout_remarks = request.form.get("serving_officer_remarks", "").strip()
    checkout_email = request.form.get("client_email", "").strip()

    conn = get_db()
    cur = conn.cursor()
    ref_now = now_eat()
    row = cur.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
    if row and row["status"] != "Departed":
        time_out = ref_now.strftime("%I:%M %p EAT")
        existing_rem = (row["serving_officer_remarks"] or "").strip()
        if checkout_remarks and checkout_remarks != existing_rem:
            exit_note = f"Exit Note: {checkout_remarks}" if not checkout_remarks.startswith("Exit Note:") else checkout_remarks
            final_rem = f"{existing_rem} | {exit_note}" if existing_rem else exit_note
        else:
            final_rem = existing_rem

        effective_email = checkout_email or (row["client_email"] or "").strip()

        cur.execute("""
            UPDATE reception_log
            SET time_out = ?,
                client_email = COALESCE(NULLIF(?, ''), client_email),
                return_floor = NULL,
                status = 'Departed',
                serving_officer_remarks = ?,
                remarks = ?
            WHERE id = ?
        """, (time_out, checkout_email, final_rem, final_rem, entry_id))
        conn.commit()
        conn.close()

        dispatch_res = dispatch_feedback_prompt(
            entry_id=entry_id,
            visitor_name=row["visitor_name"],
            client_email=effective_email,
            department=row["department_visited"],
            floor_name=row["floor_location"],
            background=True
        )

        em_status = dispatch_res["email_status"]
        if em_status == "sending:queued":
            flash(f"Checked out {row['visitor_name']} at {time_out} & queued feedback email to {effective_email}.", "success")
        elif em_status in ("no_email", "invalid_email"):
            flash(f"Checked out {row['visitor_name']} at {time_out} (no valid email on file for email feedback).", "info")
        else:
            flash(f"Checked out {row['visitor_name']} at {time_out} (Email status: {em_status}).", "warning")
        return redirect(url_for("desk_dashboard", floor_key=floor_key))

    conn.close()
    return redirect(url_for("desk_dashboard", floor_key=floor_key))


@app.route("/resend-feedback/<int:entry_id>", methods=["POST"])
@login_required(["reception_3rd", "reception_4th"])
def resend_feedback_route(entry_id):
    floor_key = session.get("role")
    conn = get_db()
    row = conn.execute("SELECT * FROM reception_log WHERE id = ?", (entry_id,)).fetchone()
    conn.close()
    if row:
        dispatch_res = dispatch_feedback_prompt(
            entry_id=entry_id,
            visitor_name=row["visitor_name"],
            client_email=row["client_email"] or "",
            department=row["department_visited"],
            floor_name=row["floor_location"],
            background=True
        )
        flash(f"Feedback email dispatch for {row['visitor_name']}: {dispatch_res['email_status']}", "info")
    return redirect(url_for("desk_dashboard", floor_key=floor_key))


def resolve_date_range(period: str, start_date: str = "", end_date: str = ""):
    ref_now = now_eat()
    today_iso = ref_now.strftime("%Y-%m-%d")
    period = (period or "today").strip().lower()

    if period in ("week", "weekly"):
        start_dt = ref_now - timedelta(days=ref_now.weekday())
        return start_dt.strftime("%Y-%m-%d"), today_iso, f"This Week ({start_dt.strftime('%d %b')} - {ref_now.strftime('%d %b %Y')})"
    elif period in ("month", "monthly"):
        start_dt = ref_now.replace(day=1)
        return start_dt.strftime("%Y-%m-%d"), today_iso, f"This Month ({ref_now.strftime('%B %Y')})"
    elif period in ("year", "yearly"):
        start_dt = ref_now.replace(month=1, day=1)
        return start_dt.strftime("%Y-%m-%d"), today_iso, f"This Year ({ref_now.year})"
    elif period == "custom" and start_date and end_date:
        s_iso = start_date if start_date <= end_date else end_date
        e_iso = end_date if start_date <= end_date else start_date
        return s_iso, e_iso, f"Custom Range ({s_iso} to {e_iso})"
    elif period == "all":
        return "2000-01-01", "2099-12-31", "All Recorded History"
    else:
        return today_iso, today_iso, f"Today ({ref_now.strftime('%d %b %Y')})"


def fetch_executive_analytics(start_iso: str, end_iso: str, floor_filter: str = "ALL", dept_filter: str = "ALL") -> dict:
    ref_now = now_eat()
    conn = get_db()
    cur = conn.cursor()

    query = "SELECT * FROM reception_log WHERE iso_date >= ? AND iso_date <= ?"
    params = [start_iso, end_iso]

    if floor_filter and floor_filter != "ALL":
        query += " AND floor_location = ?"
        params.append(floor_filter)

    if dept_filter and dept_filter != "ALL":
        query += " AND department_visited = ?"
        params.append(dept_filter)

    query += " ORDER BY iso_date DESC, id DESC"
    rows = cur.execute(query, params).fetchall()

    inbox_rows = cur.execute("""
        SELECT * FROM email_feedback_inbox
        WHERE iso_date >= ? AND iso_date <= ?
        ORDER BY id DESC
    """, (start_iso, end_iso)).fetchall()
    conn.close()

    records = []
    suggestions = []
    third_floor_count = 0
    fourth_floor_count = 0
    visitors_in = 0
    visitors_out = 0
    within_sla_count = 0
    overdue_count = 0
    total_minutes = 0

    dept_breakdown = {}
    rec_by_dept = {}
    category_breakdown = {}
    rating_breakdown = {
        "5 - Excellent": 0,
        "4 - Good": 0,
        "3 - Fair": 0,
        "2 - Poor": 0,
        "1 - Very Poor": 0
    }

    for r in rows:
        mins, dev, dev_label = compute_turnaround(r["iso_date"], r["time_in"], r["time_out"], ref_now)
        total_minutes += mins
        is_overdue = mins > SLA_MINUTES
        if is_overdue:
            overdue_count += 1
        else:
            within_sla_count += 1

        if r["floor_location"] == "3rd Floor":
            third_floor_count += 1
        elif r["floor_location"] == "4th Floor":
            fourth_floor_count += 1

        if r["status"] == "Departed":
            visitors_out += 1
        else:
            visitors_in += 1

        dept = r["department_visited"] or "Unassigned"
        dept_breakdown[dept] = dept_breakdown.get(dept, 0) + 1

        cat = r["visitor_category"] or "Other"
        category_breakdown[cat] = category_breakdown.get(cat, 0) + 1

        rating = (r["satisfaction_rating"] or "").strip()
        if rating in rating_breakdown:
            rating_breakdown[rating] += 1

        served_by_officer = (r["staff_visited"] or "").strip() or (r["receptionist_name"] or "").strip() or "Not specified"

        rec = dict(r)
        rec["time_served_min"] = mins
        rec["turnaround_deviation"] = dev
        rec["turnaround_label"] = dev_label
        rec["is_overdue"] = is_overdue
        rec["served_by"] = served_by_officer
        records.append(rec)

        sugg_text = (r["client_suggestion"] or "").strip()
        if sugg_text or rating:
            rec_by_dept[dept] = rec_by_dept.get(dept, 0) + 1
            suggestions.append({
                "id": r["id"],
                "source": "visitor_log",
                "date_logged": r["date_logged"],
                "floor_location": r["floor_location"],
                "visitor_name": r["visitor_name"],
                "phone_no": r["phone_no"],
                "client_email": r["client_email"] or "",
                "department_visited": dept,
                "staff_visited": (r["staff_visited"] or "").strip(),
                "served_by": served_by_officer,
                "receptionist_name": r["receptionist_name"] or "",
                "time_in": r["time_in"] or "",
                "time_out": r["time_out"] or "Active",
                "turnaround_deviation": dev,
                "turnaround_label": dev_label,
                "satisfaction_rating": rating or "Unrated",
                "client_suggestion": sugg_text or "(Rating submitted without comment)",
                "feedback_submitted_at": r["feedback_submitted_at"] or "",
                "feedback_reviewed": bool(r["feedback_reviewed"]),
                "feedback_reviewed_at": r["feedback_reviewed_at"] or ""
            })

    unmatched_emails = []
    for em in inbox_rows:
        if is_ignored_feedback_sender(em["sender_email"], FEEDBACK_INBOX_EMAIL):
            continue
        em_dict = dict(em)
        em_dict["reviewed"] = bool(em["reviewed"])
        if not em["matched_entry_id"]:
            unmatched_emails.append(em_dict)

    total_visitors = len(records)
    avg_turnaround = round(total_minutes / total_visitors, 1) if total_visitors else 0.0
    sla_compliance = round((within_sla_count / total_visitors) * 100, 1) if total_visitors else 100.0

    sorted_depts = sorted(dept_breakdown.items(), key=lambda x: x[1], reverse=True)
    sorted_cats = sorted(category_breakdown.items(), key=lambda x: x[1], reverse=True)
    dept_rows = [{"department_visited": k, "cnt": v} for k, v in sorted_depts]
    rec_by_dept_rows = [
        {"department_visited": k, "cnt": v}
        for k, v in sorted(rec_by_dept.items(), key=lambda x: x[1], reverse=True)
    ]
    rating_rows = [{"satisfaction_rating": k, "cnt": v} for k, v in rating_breakdown.items()]

    return {
        "records": records,
        "total_visitors": total_visitors,
        "third_floor_count": third_floor_count,
        "fourth_floor_count": fourth_floor_count,
        "visitors_in": visitors_in,
        "visitors_out": visitors_out,
        "within_sla_count": within_sla_count,
        "overdue_count": overdue_count,
        "breaches_count": overdue_count,
        "avg_turnaround": avg_turnaround,
        "sla_compliance": sla_compliance,
        "dept_breakdown": sorted_depts,
        "dept_rows": dept_rows,
        "rec_by_dept_rows": rec_by_dept_rows,
        "category_breakdown": sorted_cats,
        "rating_breakdown": rating_breakdown,
        "rating_rows": rating_rows,
        "suggestions": suggestions,
        "suggestions_count": len(suggestions),
        "unmatched_emails": unmatched_emails,
        "unmatched_emails_count": len(unmatched_emails)
    }


@app.route("/executive/<exec_role>")
@login_required(list(EXECUTIVE_ROLES))
def executive_dashboard(exec_role):
    if exec_role not in EXECUTIVE_ROLES:
        return redirect(url_for("dashboard_router"))

    if session.get("role") != exec_role:
        return redirect(url_for("executive_dashboard", exec_role=session.get("role")))

    newly_synced = sync_gmail_feedback_imap(max_messages=25)
    if newly_synced > 0:
        flash(f"Synced {newly_synced} new client feedback email(s) from {FEEDBACK_INBOX_EMAIL}.", "info")

    period = request.args.get("period", "today").strip()
    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()
    floor_filter = request.args.get("floor", "ALL").strip()
    dept_filter = request.args.get("department", "ALL").strip()

    start_iso, end_iso, period_label = resolve_date_range(period, start_date, end_date)
    analytics = fetch_executive_analytics(start_iso, end_iso, floor_filter, dept_filter)

    return render_template(
        "executive_dashboard.html",
        exec_role=exec_role,
        exec_title=ROLES[exec_role]["label"],
        period=period,
        start_date=start_date or start_iso,
        end_date=end_date or end_iso,
        period_label=period_label,
        floor_filter=floor_filter,
        dept_filter=dept_filter,
        analytics=analytics
    )


@app.route("/export/excel")
@login_required()
def export_excel():
    role = session.get("role")
    is_executive = role in EXECUTIVE_ROLES

    period = request.args.get("period", "today").strip()
    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()
    floor_filter = request.args.get("floor", "ALL").strip()
    dept_filter = request.args.get("department", "ALL").strip()

    if not is_executive:
        floor_filter = ROLES[role]["floor"]

    start_iso, end_iso, period_label = resolve_date_range(period, start_date, end_date)
    analytics = fetch_executive_analytics(start_iso, end_iso, floor_filter, dept_filter)

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_rows = [
            {"Metric": "Report Period", "Value": period_label},
            {"Metric": "Floor Filter", "Value": floor_filter},
            {"Metric": "Department Filter", "Value": dept_filter},
            {"Metric": "Total Visitors", "Value": analytics["total_visitors"]},
            {"Metric": "3rd Floor Visitors", "Value": analytics["third_floor_count"]},
            {"Metric": "4th Floor Visitors", "Value": analytics["fourth_floor_count"]},
            {"Metric": "Active Inside", "Value": analytics["visitors_in"]},
            {"Metric": "Departed", "Value": analytics["visitors_out"]},
            {"Metric": "Within 30-Min SLA", "Value": analytics["within_sla_count"]},
            {"Metric": "Overdue (>30 Min)", "Value": analytics["overdue_count"]},
            {"Metric": "SLA Compliance (%)", "Value": analytics["sla_compliance"]},
            {"Metric": "Average Turnaround (Min)", "Value": analytics["avg_turnaround"]},
        ]
        pd.DataFrame(summary_rows).to_excel(writer, sheet_name="Summary", index=False)

        log_rows = []
        for r in analytics["records"]:
            log_rows.append({
                "Date": r["date_logged"],
                "Floor": r["floor_location"],
                "Time In": r["time_in"],
                "Time Out": r["time_out"] or "Active",
                "Served (Min)": r["time_served_min"],
                "SLA Status": r["turnaround_label"],
                "Visitor Name": r["visitor_name"],
                "Phone": r["phone_no"],
                "Email": r["client_email"] or "",
                "ID / Passport": r["national_id"] or "",
                "Category": r["visitor_category"],
                "Department": r["department_visited"],
                "Served By": r["served_by"],
                "Purpose": r["purpose"],
                "File / Doc No": r["file_or_doc_no"] or "",
                "Officer Remarks": r["serving_officer_remarks"] or "",
                "Client Rating": r["satisfaction_rating"] or "",
                "Client Feedback": r["client_suggestion"] or "",
                "Status": r["status"]
            })
        pd.DataFrame(log_rows).to_excel(writer, sheet_name="Visitor Log", index=False)

        if analytics["dept_breakdown"]:
            dept_df = pd.DataFrame(analytics["dept_breakdown"], columns=["Department", "Visitors"])
            dept_df.to_excel(writer, sheet_name="Departments", index=False)
            ws_dept = writer.sheets["Departments"]
            chart = BarChart()
            chart.title = "Visitors by Department"
            chart.y_axis.title = "Visitors"
            chart.x_axis.title = "Department"
            data_ref = Reference(ws_dept, min_col=2, min_row=1, max_row=len(dept_df) + 1)
            cats_ref = Reference(ws_dept, min_col=1, min_row=2, max_row=len(dept_df) + 1)
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats_ref)
            chart.legend = None
            ws_dept.add_chart(chart, "D2")

        if is_executive and (analytics["suggestions"] or analytics["unmatched_emails"]):
            fb_rows = []
            for s in analytics["suggestions"]:
                fb_rows.append({
                    "Source": "Visitor Email / Log",
                    "Date": s["date_logged"],
                    "Floor": s["floor_location"],
                    "Client Name": s["visitor_name"],
                    "Email / Phone": s["client_email"] or s["phone_no"],
                    "Department": s["department_visited"],
                    "Served By": s["served_by"],
                    "Rating": s["satisfaction_rating"],
                    "Feedback": s["client_suggestion"],
                    "Reviewed": "Yes" if s["feedback_reviewed"] else "Pending"
                })
            for em in analytics["unmatched_emails"]:
                fb_rows.append({
                    "Source": "Direct Email Inbox",
                    "Date": em["received_at"],
                    "Floor": "N/A",
                    "Client Name": em["sender_name"] or em["sender_email"],
                    "Email / Phone": em["sender_email"],
                    "Department": "Direct Inbox",
                    "Served By": "Not specified",
                    "Rating": "Email",
                    "Feedback": f"{em['subject']}: {em['body_text']}",
                    "Reviewed": "Yes" if em["reviewed"] else "Pending"
                })
            pd.DataFrame(fb_rows).to_excel(writer, sheet_name="Client Feedback", index=False)

    output.seek(0)
    filename = f"KMLTTB_Reception_Report_{now_eat().strftime('%Y%m%d_%H%M')}.xlsx"
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/export/pdf")
@app.route("/reports/pdf")
@login_required()
def export_pdf():
    role = session.get("role")
    is_executive = role in EXECUTIVE_ROLES

    period = request.args.get("period", "today").strip()
    start_date = request.args.get("start_date", "").strip()
    end_date = request.args.get("end_date", "").strip()
    floor_filter = request.args.get("floor", "ALL").strip()
    dept_filter = request.args.get("department", "ALL").strip()

    if not is_executive:
        floor_filter = ROLES[role]["floor"]

    start_iso, end_iso, period_label = resolve_date_range(period, start_date, end_date)
    analytics = fetch_executive_analytics(start_iso, end_iso, floor_filter, dept_filter)
    generated_by = session.get("username") or ROLES[role]["label"]
    generated_at = now_eat().strftime("%d/%m/%Y %I:%M %p EAT")

    html_doc = render_template(
        "report_pdf.html",
        period_label=period_label,
        floor_filter=floor_filter,
        dept_filter=dept_filter,
        generated_by=generated_by,
        generated_at=generated_at,
        analytics=analytics,
        is_executive=is_executive
    )

    pdf_bytes = None
    if HAS_WEASYPRINT:
        try:
            pdf_bytes = HTML(string=html_doc).write_pdf()
        except Exception:
            pdf_bytes = None

    if pdf_bytes is None and HAS_XHTML2PDF:
        try:
            pdf_buf = io.BytesIO()
            pisa_status = pisa.CreatePDF(io.StringIO(html_doc), dest=pdf_buf)
            if not pisa_status.err:
                pdf_bytes = pdf_buf.getvalue()
        except Exception:
            pdf_bytes = None

    if pdf_bytes is None:
        pdf_bytes = build_fallback_pdf(
            period_label=period_label,
            floor_filter=floor_filter,
            dept_filter=dept_filter,
            generated_by=generated_by,
            generated_at=generated_at,
            analytics=analytics,
            is_executive=is_executive
        )

    filename = f"KMLTTB_Reception_Report_{now_eat().strftime('%Y%m%d_%H%M')}.pdf"
    return send_file(
        io.BytesIO(pdf_bytes),
        as_attachment=True,
        download_name=filename,
        mimetype="application/pdf"
    )


if __name__ == "__main__":
    if "--reset-db" in sys.argv:
        reset_db()
        print("Database reset completed.")
    else:
        port = int(os.environ.get("PORT", "5001"))
        app.run(host="0.0.0.0", port=port, debug=True)