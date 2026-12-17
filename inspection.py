#!/usr/bin/env python3
"""
Inspect a daily attendance report for missing punches, incomplete hours, and lateness.

Also maintains a persistent late-tracking file (emp_late.json) and can:
  - count lates in the current month
  - count lates in the last N days (--days)
  - raise a reminder when an employee reaches 2 lates in the month
  - raise a formal warning when an employee reaches 3 lates in the month
  - optionally send Gmail alerts (--send-emails) with dry-run support (--dry-run)

Usage:
    python inspection.py --date 2026-12-03
    python inspection.py --date 2026-12-03 --days 60
    python inspection.py --date 2026-12-03 --tolerance 0.75 --grace 5
    python inspection.py --date 2026-12-03 --dry-run
    python inspection.py --date 2026-12-03 --send-emails
"""

from __future__ import annotations

import argparse
import base64
import json
import logging
import re
import sys
from datetime import datetime, time, timedelta, date
from email.message import EmailMessage
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from config.config import ATTENDANCE_DIR, LOG_DIR, PROJECT_ROOT
from scripts.audit_trail import (
    log_action, log_inspection, log_late_event, log_reminder,
    log_missing_punches, log_email_notification, log_error,
)

# ---------------------------------------------------------------------------
# Optional Gmail imports (only required when --send-emails is used)
# ---------------------------------------------------------------------------
try:
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
    from googleapiclient.errors import HttpError
    GMAIL_AVAILABLE = True
except ImportError:
    GMAIL_AVAILABLE = False


# ---------------------------------------------------------------------------
# Shift definitions (nominal times)
# ---------------------------------------------------------------------------
# Shift 1: 19:00 – 04:00  (expected 9 hours)
# Shift 2: 21:00 – 06:00  (expected 9 hours)

SHIFT_1 = {
    "name": "7pm–4am",
    "start": time(19, 0),
    "end": time(4, 0),
    "expected_hours": 9.0,
    "checkin_window": (time(18, 0), time(20, 30)),
}

SHIFT_2 = {
    "name": "9pm–6am",
    "start": time(21, 0),
    "end": time(6, 0),
    "expected_hours": 9.0,
    "checkin_window": (time(20, 30), time(23, 0)),
}

DEFAULT_TOLERANCE_HOURS = 0.25   # hours short still considered complete
DEFAULT_GRACE_MINUTES = 15      # count as late at 15 or more minutes after shift start
SOFT_REMINDER_THRESHOLD = 2
FORMAL_WARNING_THRESHOLD = 3

EMP_LATE_FILE = ATTENDANCE_DIR / "emp_late.json"
NOTIFICATION_HISTORY_FILE = ATTENDANCE_DIR / "notification_history.json"
EMPLOYEE_EMAILS_FILE = PROJECT_ROOT / "config" / "employee_emails.json"
CREDENTIALS_FILE = PROJECT_ROOT / "credentials.json"
TOKEN_FILE = PROJECT_ROOT / "token.json"

GMAIL_SCOPES = ["https://www.googleapis.com/auth/gmail.send"]

# Simple email format check (not full RFC validation)
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
ALLOWED_EMAIL_DOMAINS = frozenset({
    "gmail.com",
    "googlemail.com",
    "yahoo.com",
    "yahoo.co.uk",
    "yahoo.ca",
    "ymail.com",
    "hotmail.com",
    "hotmail.co.uk",
    "outlook.com",
    "outlook.co.uk",
    "live.com",
    "live.co.uk",
    "msn.com",
    "icloud.com",
    "me.com",
    "mac.com",
    "aol.com",
    "protonmail.com",
    "proton.me",
    "zoho.com",
    "yandex.com",
    "fastmail.com",
})


# ---------------------------------------------------------------------------
# Logging setup
# ---------------------------------------------------------------------------

def setup_logging(target_date: date) -> logging.Logger:
    """Configure console + file logging under LOG_DIR."""
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_file = LOG_DIR / f"inspection-{target_date.isoformat()}.log"

    logger = logging.getLogger("inspection")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.INFO)
    fh.setFormatter(fmt)
    logger.addHandler(fh)

    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)
    logger.addHandler(ch)

    return logger


# ---------------------------------------------------------------------------
# Path helpers
# ---------------------------------------------------------------------------

def month_folder_name(year: int, month: int) -> str:
    return f"{month:02d}-{year}-daily-reports"


def daily_report_path(target_date: date) -> Path:
    folder = ATTENDANCE_DIR / month_folder_name(target_date.year, target_date.month)
    return folder / f"{target_date.isoformat()}.xlsx"


def inspection_output_path(target_date: date) -> Path:
    folder = ATTENDANCE_DIR / f"{target_date.month:02d}-{target_date.year}-inspections"
    return folder / f"{target_date.isoformat()}-inspection.txt"


def reminders_output_path(target_date: date) -> Path:
    folder = ATTENDANCE_DIR / f"{target_date.month:02d}-{target_date.year}-inspections"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / f"{target_date.isoformat()}-late-reminders.txt"


def formal_warning_output_path(target_date: date) -> Path:
    folder = ATTENDANCE_DIR / f"{target_date.month:02d}-{target_date.year}-inspections"
    folder.mkdir(parents=True, exist_ok=True)
    return folder / f"{target_date.isoformat()}-formal-warning.txt"


# ---------------------------------------------------------------------------
# Late-tracking store (emp_late.json)
# ---------------------------------------------------------------------------

def load_emp_late() -> dict:
    """Load the persistent late log.

    Structure:
    {
      "employees": {
        "<emp_id>": {
          "name": "...",
          "lates": [
            {"date": "2026-12-01", "minutes_late": 28, "shift": "7pm–4am",
             "check_in": "19:28:00"}
          ]
        }
      }
    }
    """
    if not EMP_LATE_FILE.exists():
        return {"employees": {}}
    try:
        data = json.loads(EMP_LATE_FILE.read_text(encoding="utf-8"))
        if "employees" not in data:
            data = {"employees": {}}
        return data
    except (json.JSONDecodeError, OSError):
        return {"employees": {}}


def save_emp_late(data: dict) -> None:
    EMP_LATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    EMP_LATE_FILE.write_text(
        json.dumps(data, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )


def record_late(
    store: dict,
    emp_id: str,
    name: str,
    work_date: date,
    minutes_late: int,
    shift_name: str,
    check_in: datetime,
) -> None:
    """Add or update a late entry for one employee on one date (idempotent)."""
    employees = store.setdefault("employees", {})
    emp = employees.setdefault(emp_id, {"name": name, "lates": []})
    emp["name"] = name  # keep name fresh

    date_str = work_date.isoformat()
    # Replace existing entry for the same date so re-runs stay clean
    emp["lates"] = [e for e in emp["lates"] if e.get("date") != date_str]
    emp["lates"].append({
        "date": date_str,
        "minutes_late": minutes_late,
        "shift": shift_name,
        "check_in": check_in.strftime("%H:%M:%S"),
    })
    emp["lates"].sort(key=lambda e: e["date"])


def remove_late_for_date(store: dict, emp_id: str, work_date: date) -> None:
    """Remove a previously recorded late if the source marks clock-in missing."""
    employee = store.get("employees", {}).get(emp_id)
    if employee is None:
        return
    date_str = work_date.isoformat()
    employee["lates"] = [
        entry for entry in employee.get("lates", [])
        if entry.get("date") != date_str
    ]


def count_lates_in_month(store: dict, emp_id: str, year: int, month: int) -> list[dict]:
    emp = store.get("employees", {}).get(emp_id, {})
    prefix = f"{year:04d}-{month:02d}-"
    return [e for e in emp.get("lates", []) if str(e.get("date", "")).startswith(prefix)]


def count_lates_in_window(store: dict, emp_id: str, end_date: date, days: int) -> list[dict]:
    emp = store.get("employees", {}).get(emp_id, {})
    start = end_date - timedelta(days=days - 1)
    results = []
    for e in emp.get("lates", []):
        try:
            d = datetime.strptime(e["date"], "%Y-%m-%d").date()
        except (KeyError, ValueError):
            continue
        if start <= d <= end_date:
            results.append(e)
    return results


# ---------------------------------------------------------------------------
# Notification history (notification_history.json)
# ---------------------------------------------------------------------------

def load_notification_history() -> dict:
    """Load notification history. Never silently reset a corrupted file."""
    if not NOTIFICATION_HISTORY_FILE.exists():
        return {"notifications": {}}
    try:
        data = json.loads(NOTIFICATION_HISTORY_FILE.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError("Root is not a dict")
        if "notifications" not in data or not isinstance(data["notifications"], dict):
            # Preserve any other keys; ensure notifications key exists
            data = dict(data)
            data["notifications"] = data.get("notifications") if isinstance(
                data.get("notifications"), dict
            ) else {}
        return data
    except (json.JSONDecodeError, OSError, ValueError) as exc:
        # Move aside rather than wipe history (avoids accidental re-sends)
        backup = NOTIFICATION_HISTORY_FILE.with_suffix(
            f".corrupt-{datetime.now().strftime('%Y%m%d%H%M%S')}.json"
        )
        try:
            NOTIFICATION_HISTORY_FILE.rename(backup)
            print(
                f"WARNING: notification_history.json is invalid ({exc}). "
                f"Moved to {backup.name}. Starting a fresh history file."
            )
        except OSError:
            print(
                f"WARNING: notification_history.json is invalid ({exc}) "
                "and could not be moved. Using in-memory empty history."
            )
        return {"notifications": {}}


def save_notification_history(data: dict) -> None:
    NOTIFICATION_HISTORY_FILE.parent.mkdir(parents=True, exist_ok=True)
    NOTIFICATION_HISTORY_FILE.write_text(
        json.dumps(data, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )


def notification_key(emp_id: str, year: int, month: int, ntype: str) -> str:
    """Duplicate-prevention key: EmployeeID|YYYY-MM|type."""
    return f"{emp_id}|{year:04d}-{month:02d}|{ntype}"


def was_notification_sent(history: dict, key: str) -> bool:
    """Return True only if a previous attempt has status == 'sent'."""
    entry = history.get("notifications", {}).get(key)
    if not entry:
        return False
    return entry.get("status") == "sent"


def record_notification_attempt(
    history: dict,
    key: str,
    *,
    emp_id: str,
    employee_name: str,
    month: str,
    ntype: str,
    recipient: str,
    status: str,
    gmail_message_id: str | None = None,
    error: str | None = None,
) -> None:
    """Record one attempt. Never overwrite a previous successful 'sent' record."""
    notifications = history.setdefault("notifications", {})
    existing = notifications.get(key)
    if existing and existing.get("status") == "sent":
        # Keep the successful record; do not replace with a later failure
        return

    now = datetime.now().isoformat(timespec="seconds")
    entry = {
        "employee_id": emp_id,
        "employee_name": employee_name,
        "month": month,
        "type": ntype,
        "recipient": recipient,
        "attempted_at": now,
        "sent_at": now if status == "sent" else None,
        "status": status,
        "gmail_message_id": gmail_message_id,
        "error": error,
    }
    notifications[key] = entry
    save_notification_history(history)


# ---------------------------------------------------------------------------
# Employee email directory
# ---------------------------------------------------------------------------

def load_employee_emails() -> dict[str, dict[str, str]]:
    """Load config/employee_emails.json.

    Supports both formats:
      {"1001": {"name": "...", "email": "..."}}
      {"1001": "email@example.com"}
    Returns a normalised dict: emp_id -> {"name": str|None, "email": str}
    """
    if not EMPLOYEE_EMAILS_FILE.exists():
        print(f"WARNING: Employee email directory not found: {EMPLOYEE_EMAILS_FILE}")
        return {}
    try:
        raw = json.loads(EMPLOYEE_EMAILS_FILE.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError) as exc:
        print(f"WARNING: Could not read employee_emails.json: {exc}")
        return {}

    if not isinstance(raw, dict):
        print("WARNING: employee_emails.json root must be an object")
        return {}

    result: dict[str, dict[str, str]] = {}
    for key, value in raw.items():
        emp_id = str(key).strip()
        if not emp_id:
            continue
        if isinstance(value, str):
            email = value.strip()
            result[emp_id] = {"name": None, "email": email}
        elif isinstance(value, dict):
            email = str(value.get("email") or "").strip()
            name = value.get("name")
            result[emp_id] = {
                "name": str(name).strip() if name else None,
                "email": email,
            }
        else:
            continue
    return result


def resolve_recipient(
    emp_id: str,
    emp_name: str,
    email_map: dict[str, dict[str, str]],
) -> str | None:
    """Return a validated email address only when the configured identity matches."""
    info = email_map.get(str(emp_id).strip())
    if not info:
        return None

    configured_name = (info.get("name") or "").strip()
    if configured_name:
        normalized_configured_name = " ".join(configured_name.split()).casefold()
        normalized_employee_name = " ".join(emp_name.split()).casefold()
        if normalized_configured_name != normalized_employee_name:
            return None

    email = (info.get("email") or "").strip()
    if not email or not EMAIL_RE.match(email):
        return None
    domain = email.rsplit("@", 1)[1].casefold()
    if domain not in ALLOWED_EMAIL_DOMAINS:
        return None
    return email


# ---------------------------------------------------------------------------
# Gmail authentication & sending
# ---------------------------------------------------------------------------

def get_gmail_service():
    """Build an authenticated Gmail API service using OAuth 2.0.

    Loads token.json when present, refreshes if possible, otherwise runs
    the desktop authorization flow. Requires credentials.json.
    """
    if not GMAIL_AVAILABLE:
        raise RuntimeError(
            "Gmail libraries are not installed. Install with:\n"
            "  pip install google-api-python-client google-auth-httplib2 google-auth-oauthlib"
        )

    if not CREDENTIALS_FILE.exists():
        raise FileNotFoundError(
            f"credentials.json not found at {CREDENTIALS_FILE}. "
            "Download OAuth client credentials from Google Cloud Console."
        )

    creds = None
    if TOKEN_FILE.exists():
        try:
            creds = Credentials.from_authorized_user_file(str(TOKEN_FILE), GMAIL_SCOPES)
        except Exception as exc:
            print(f"WARNING: Could not load token.json: {exc}")
            creds = None

    if creds and creds.valid:
        pass
    elif creds and creds.expired and creds.refresh_token:
        try:
            creds.refresh(Request())
            TOKEN_FILE.write_text(creds.to_json(), encoding="utf-8")
        except Exception as exc:
            raise RuntimeError(f"Failed to refresh Gmail token: {exc}") from exc
    else:
        flow = InstalledAppFlow.from_client_secrets_file(
            str(CREDENTIALS_FILE), GMAIL_SCOPES
        )
        creds = flow.run_local_server(port=0)
        TOKEN_FILE.write_text(creds.to_json(), encoding="utf-8")

    service = build("gmail", "v1", credentials=creds)
    return service


def send_gmail(service, recipient: str, subject: str, body: str) -> str:
    """Send a plain-text email via Gmail API. Returns the message ID."""
    message = EmailMessage()
    message["To"] = recipient
    message["Subject"] = subject
    message.set_content(body)

    encoded_message = base64.urlsafe_b64encode(message.as_bytes()).decode()

    try:
        response = (
            service.users()
            .messages()
            .send(userId="me", body={"raw": encoded_message})
            .execute()
        )
        return response.get("id", "")
    except HttpError as exc:
        raise RuntimeError(f"Gmail API error: {exc}") from exc


# ---------------------------------------------------------------------------
# Email templates
# ---------------------------------------------------------------------------

def build_soft_reminder_email(
    employee_name: str,
    month_label: str,
    lates: list[dict],
) -> tuple[str, str]:
    """Return (subject, body) for a soft late reminder."""
    subject = f"Attendance Reminder - {month_label}"

    lines = [
        f"Dear {employee_name},",
        "",
        f"This is a friendly reminder regarding your attendance for {month_label}.",
        "",
        f"You currently have {len(lates)} late arrival(s) recorded this month:",
        "",
    ]
    for e in lates:
        lines.append(
            f"  • {e.get('date', '?')}: {e.get('minutes_late', '?')} minutes late "
            f"(check-in {e.get('check_in', '?')}, shift {e.get('shift', '?')})"
        )
    lines.extend([
        "",
        "Please make every effort to arrive on time for your scheduled shift.",
        "Punctuality helps the team operate smoothly and ensures fair attendance records.",
        "",
        "If you believe any of the late arrivals listed above are incorrect, "
        "please contact HR as soon as possible so the record can be reviewed.",
        "",
        "Thank you for your attention to this matter.",
        "",
        "Best regards,",
        "Attendance System",
    ])
    return subject, "\n".join(lines)


def build_formal_warning_email(
    employee_name: str,
    month_label: str,
    lates: list[dict],
) -> tuple[str, str]:
    """Return (subject, body) for a formal late warning."""
    subject = f"Formal Attendance Warning - {month_label}"

    lines = [
        f"Dear {employee_name},",
        "",
        f"This is a formal attendance notice regarding your late arrivals in {month_label}.",
        "",
        f"You currently have {len(lates)} late arrival(s) recorded this month:",
        "",
    ]
    for e in lates:
        lines.append(
            f"  • {e.get('date', '?')}: {e.get('minutes_late', '?')} minutes late "
            f"(check-in {e.get('check_in', '?')}, shift {e.get('shift', '?')})"
        )
    lines.extend([
        "",
        "Repeated late arrivals affect team operations and attendance compliance. "
        "You are requested to improve punctuality going forward.",
        "",
        "This notice is for documentation purposes. It is not a disciplinary action "
        "in itself; however, continued lateness may lead to further review according "
        "to company attendance policy.",
        "",
        "If you believe any of the late arrivals listed above are incorrect, "
        "please contact HR promptly so the record can be verified and corrected if needed.",
        "",
        "Thank you for your cooperation.",
        "",
        "Respectfully,",
        "Attendance System",
    ])
    return subject, "\n".join(lines)


# ---------------------------------------------------------------------------
# Shift / duration helpers
# ---------------------------------------------------------------------------

def detect_shift(check_in: datetime) -> dict:
    t = check_in.time()
    start2, end2 = SHIFT_2["checkin_window"]
    if start2 <= t <= end2:
        return SHIFT_2
    start1, end1 = SHIFT_1["checkin_window"]
    if start1 <= t <= end1:
        return SHIFT_1
    # Fallback: closer to which nominal start?
    t_dt = datetime.combine(check_in.date(), t)
    d19 = abs((t_dt - datetime.combine(check_in.date(), time(19, 0))).total_seconds())
    d21 = abs((t_dt - datetime.combine(check_in.date(), time(21, 0))).total_seconds())
    return SHIFT_2 if d21 < d19 else SHIFT_1


def duration_hours(check_in: datetime, check_out: datetime) -> float:
    return (check_out - check_in).total_seconds() / 3600.0


def minutes_late_for_shift(check_in: datetime, shift: dict, grace_minutes: int) -> int:
    """Return minutes late once the grace threshold is reached; 0 means not late."""
    start_t = shift["start"]
    expected = datetime.combine(check_in.date(), start_t)
    delta = check_in - expected
    minutes = int(delta.total_seconds() // 60)
    if minutes <= 0 or minutes < grace_minutes:
        return 0
    return minutes


def format_time(dt: datetime | None) -> str:
    if dt is None:
        return "—"
    return dt.strftime("%H:%M:%S")


# ---------------------------------------------------------------------------
# Core inspection of one employee
# ---------------------------------------------------------------------------

def inspect_employee(
    name: str,
    emp_id: str,
    department: str,
    check_in,
    check_out,
    status_type: str | None,
    tolerance: float,
    grace_minutes: int,
) -> dict:
    issues = []
    notes = []

    has_in = check_in is not None
    has_out = check_out is not None

    if not has_in:
        issues.append("Forgot to check in")
    if not has_out:
        issues.append("Forgot to check out")

    hours = None
    shift_name = None
    expected = None
    hours_ok = None
    is_late = False
    minutes_late = 0
    shift = None

    if has_in:
        shift = detect_shift(check_in)
        shift_name = shift["name"]
        expected = shift["expected_hours"]
        minutes_late = minutes_late_for_shift(check_in, shift, grace_minutes)
        if minutes_late > 0:
            is_late = True
            issues.append(f"Late by {minutes_late} min (shift {shift_name})")
        else:
            notes.append(f"On time for {shift_name}")

    if has_in and has_out:
        hours = duration_hours(check_in, check_out)
        if hours >= expected - tolerance:
            hours_ok = True
            notes.append(f"Completed {hours:.2f}h of expected {expected:.1f}h ({shift_name})")
        else:
            hours_ok = False
            short_by = expected - hours
            issues.append(
                f"Incomplete hours: worked {hours:.2f}h, expected ~{expected:.1f}h "
                f"({shift_name}), short by {short_by:.2f}h"
            )
    elif has_in and not has_out:
        notes.append(f"Appears to be on {shift_name} shift")
    elif not has_in and has_out:
        notes.append("Check-out present but no check-in")

    if status_type and str(status_type).strip() not in ("", "-"):
        notes.append(f"Source status: {status_type}")

    overall = "ALL GOOD" if not issues else "NOT FULFILLED"

    return {
        "name": name,
        "emp_id": emp_id,
        "department": department or "",
        "check_in": check_in,
        "check_out": check_out,
        "hours": hours,
        "shift": shift_name,
        "expected_hours": expected,
        "hours_ok": hours_ok,
        "is_late": is_late,
        "minutes_late": minutes_late,
        "issues": issues,
        "notes": notes,
        "overall": overall,
    }


# ---------------------------------------------------------------------------
# Load daily workbook rows
# ---------------------------------------------------------------------------

def load_daily_rows(path: Path) -> list[dict]:
    wb = load_workbook(path, data_only=False)
    ws = wb.active

    rows = []
    for r in range(2, ws.max_row + 1):
        name = ws.cell(r, 2).value
        emp_id = ws.cell(r, 3).value
        if not name and not emp_id:
            continue
        department = ws.cell(r, 1).value
        check_in = ws.cell(r, 4).value
        check_out = ws.cell(r, 5).value
        clock_in_note = str(ws.cell(r, 9).value or "").strip().casefold()
        clock_out_note = str(ws.cell(r, 10).value or "").strip().casefold()
        status_type = ws.cell(r, 8).value

        if clock_in_note == "clock-in missing":
            check_in = None
        if clock_out_note == "clock-out missing":
            check_out = None

        if check_in is not None and not isinstance(check_in, datetime):
            check_in = None
        if check_out is not None and not isinstance(check_out, datetime):
            check_out = None

        rows.append({
            "department": department,
            "name": str(name).strip() if name else "",
            "emp_id": str(emp_id).strip() if emp_id else "",
            "check_in": check_in,
            "check_out": check_out,
            "status_type": status_type,
            "clock_in_missing": clock_in_note == "clock-in missing",
        })
    wb.close()
    return rows


# ---------------------------------------------------------------------------
# Report builders
# ---------------------------------------------------------------------------

def build_report_text(
    target_date: date,
    results: list[dict],
    source_file: Path,
    store: dict,
    days_window: int | None,
) -> str:
    lines = []
    lines.append("=" * 72)
    lines.append("DAILY ATTENDANCE INSPECTION REPORT")
    lines.append("=" * 72)
    lines.append(f"Date inspected : {target_date.isoformat()} ({target_date.strftime('%A')})")
    lines.append(f"Source file    : {source_file}")
    lines.append(f"Generated at   : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append(f"Employees      : {len(results)}")
    lines.append(f"Late log       : {EMP_LATE_FILE}")
    lines.append("")

    good = sum(1 for r in results if r["overall"] == "ALL GOOD")
    bad = len(results) - good
    late_today = sum(1 for r in results if r["is_late"])
    lines.append(f"Summary        : {good} ALL GOOD  |  {bad} NOT FULFILLED  |  {late_today} late today")
    lines.append("")
    lines.append("-" * 72)

    for i, r in enumerate(results, 1):
        lines.append("")
        lines.append(f"{i}. {r['name']}  ({r['emp_id']})")
        if r["department"]:
            lines.append(f"   Department   : {r['department']}")
        lines.append(f"   Check-in     : {format_time(r['check_in'])}")
        lines.append(f"   Check-out    : {format_time(r['check_out'])}")

        if r["hours"] is not None:
            lines.append(f"   Duration     : {r['hours']:.2f} hours")
        if r["shift"]:
            lines.append(f"   Detected shift: {r['shift']} (expected ~{r['expected_hours']:.1f}h)")

        if r["is_late"]:
            lines.append(f"   Late         : YES — {r['minutes_late']} minutes")
        elif r["check_in"] is not None:
            lines.append(f"   Late         : No")

        # Monthly late count
        month_lates = count_lates_in_month(store, r["emp_id"], target_date.year, target_date.month)
        lines.append(f"   Lates this month : {len(month_lates)}")
        if month_lates:
            day_list = ", ".join(
                f"{e['date']} ({e['minutes_late']}m)" for e in month_lates
            )
            lines.append(f"   Late dates       : {day_list}")

        # Optional rolling window
        if days_window:
            window_lates = count_lates_in_window(store, r["emp_id"], target_date, days_window)
            lines.append(f"   Lates last {days_window} days : {len(window_lates)}")
            if window_lates:
                day_list = ", ".join(
                    f"{e['date']} ({e['minutes_late']}m)" for e in window_lates
                )
                lines.append(f"   Window dates     : {day_list}")

        lines.append(f"   Result       : {r['overall']}")

        if r["issues"]:
            lines.append("   Issues")
            for issue in r["issues"]:
                lines.append(f"      • {issue}")
        if r["notes"]:
            lines.append("   Notes")
            for note in r["notes"]:
                lines.append(f"      • {note}")

    lines.append("")
    lines.append("-" * 72)
    lines.append("End of report")
    lines.append("=" * 72)
    return "\n".join(lines)


def build_late_notice_text(
    target_date: date,
    flagged: list[dict],
    formal_warning: bool,
) -> str:
    threshold = FORMAL_WARNING_THRESHOLD if formal_warning else SOFT_REMINDER_THRESHOLD
    title = "FORMAL LATE WARNING" if formal_warning else "SOFT LATE REMINDER"
    lines = []
    lines.append("=" * 72)
    lines.append(title)
    lines.append("=" * 72)
    lines.append(f"Date          : {target_date.isoformat()}")
    lines.append(f"Threshold     : {threshold} lates in the current month")
    lines.append(f"Generated at  : {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    lines.append("")
    lines.append(
        f"The following employee(s) have reached {threshold} or more "
        f"lates since the 1st of {target_date.strftime('%B %Y')}:"
    )
    lines.append("")

    for item in flagged:
        lines.append(f"• {item['name']} ({item['emp_id']})")
        lines.append(f"  Lates this month : {item['count']}")
        for e in item["lates"]:
            lines.append(
                f"    - {e['date']}: {e['minutes_late']} min late "
                f"(check-in {e.get('check_in', '?')}, shift {e.get('shift', '?')})"
            )
        lines.append("")

    if formal_warning:
        lines.append("This formal warning documents the late arrivals listed above.")
    else:
        lines.append("This is a soft reminder to arrive on time.")
    lines.append("=" * 72)
    return "\n".join(lines)


def write_missing_punches_report(
    target_date: date,
    results: list[dict],
) -> Path | None:
    """Write a grouped text report for employees with missing punches."""
    exceptions = {
        "Missing Check-In and Check-Out": [],
        "Missing Check-In": [],
        "Missing Check-Out": [],
    }
    for result in results:
        has_check_in = result["check_in"] is not None
        has_check_out = result["check_out"] is not None
        if has_check_in and has_check_out:
            continue

        if not has_check_in and not has_check_out:
            message = "Missing Check-In and Check-Out"
        elif not has_check_in:
            message = "Missing Check-In"
        else:
            message = "Missing Check-Out"

        exceptions[message].append(result)

    total_exceptions = sum(len(employees) for employees in exceptions.values())
    if not total_exceptions:
        return None

    output_dir = ATTENDANCE_DIR / f"{target_date.month:02d}-{target_date.year}-inspections"
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{target_date.isoformat()}-missing-punches.txt"

    date_label = f"{target_date.strftime('%B')} {target_date.day}, {target_date.year}"
    lines = [
        "ATTENDANCE EXCEPTION REPORT",
        f"Date: {date_label} | Total Exceptions: {total_exceptions}",
        "=======================================================",
        "",
    ]
    section_titles = {
        "Missing Check-In and Check-Out": "MISSING CHECK-IN & CHECK-OUT",
        "Missing Check-In": "MISSING CHECK-IN",
        "Missing Check-Out": "MISSING CHECK-OUT",
    }
    for message, employees in exceptions.items():
        if not employees:
            continue
        lines.append(f"[{section_titles[message]}] ({len(employees)})")
        lines.extend(
            f"- {employee['name']} ({employee['emp_id']})"
            for employee in employees
        )
        lines.append("")

    output_path.write_text("\n".join(lines), encoding="utf-8")
    return output_path


# ---------------------------------------------------------------------------
# Notification orchestration
# ---------------------------------------------------------------------------

def collect_eligible_notifications(
    results: list[dict],
    store: dict,
    target_date: date,
    history: dict,
) -> list[dict]:
    """Build the list of soft_reminder / formal_warning notifications that
    are due for this month and have not already been successfully sent.

    Soft reminder and formal warning are independent: an employee with
    3+ lates qualifies for both (subject to history).
    """
    month_label = target_date.strftime("%B %Y")
    month_key = f"{target_date.year:04d}-{target_date.month:02d}"
    eligible: list[dict] = []

    for r in results:
        emp_id = r["emp_id"]
        if not emp_id:
            continue
        month_lates = count_lates_in_month(
            store, emp_id, target_date.year, target_date.month
        )
        count = len(month_lates)
        if count < SOFT_REMINDER_THRESHOLD:
            continue

        # Soft reminder (independent)
        if count >= SOFT_REMINDER_THRESHOLD:
            key = notification_key(emp_id, target_date.year, target_date.month, "soft_reminder")
            if not was_notification_sent(history, key):
                eligible.append({
                    "type": "soft_reminder",
                    "key": key,
                    "emp_id": emp_id,
                    "name": r["name"],
                    "count": count,
                    "lates": month_lates,
                    "month_label": month_label,
                    "month_key": month_key,
                })

        # Formal warning (independent — not elif)
        if count >= FORMAL_WARNING_THRESHOLD:
            key = notification_key(emp_id, target_date.year, target_date.month, "formal_warning")
            if not was_notification_sent(history, key):
                eligible.append({
                    "type": "formal_warning",
                    "key": key,
                    "emp_id": emp_id,
                    "name": r["name"],
                    "count": count,
                    "lates": month_lates,
                    "month_label": month_label,
                    "month_key": month_key,
                })

    return eligible


def process_notifications(
    eligible: list[dict],
    email_map: dict[str, dict[str, str]],
    history: dict,
    *,
    dry_run: bool,
    send_emails: bool,
    logger: logging.Logger,
) -> None:
    """Preview or send eligible notifications according to CLI flags."""
    if not eligible:
        print("No pending late notifications to process.")
        logger.info("No pending late notifications.")
        return

    service = None
    if send_emails and not dry_run:
        try:
            print("Authenticating with Gmail API...")
            service = get_gmail_service()
            print("Gmail authentication successful.")
            logger.info("Gmail authentication successful.")
        except Exception as exc:
            print(f"ERROR: Gmail authentication failed: {exc}")
            logger.error("Gmail authentication failed: %s", exc)
            print("Inspection reports were still generated. Emails were not sent.")
            return

    sent_count = 0
    skipped_count = 0
    failed_count = 0
    previewed_count = 0

    for item in eligible:
        emp_id = item["emp_id"]
        name = item["name"]
        ntype = item["type"]
        key = item["key"]
        lates = item["lates"]
        month_label = item["month_label"]
        month_key = item["month_key"]

        recipient = resolve_recipient(emp_id, name, email_map)
        if not recipient:
            msg = (
                f"SKIPPED ({ntype}): {name} ({emp_id}) — "
                "no valid matching employee email in employee_emails.json"
            )
            print(msg)
            logger.warning(msg)
            log_email_notification(
                date=month_key,
                employee_id=emp_id,
                employee_name=name,
                notification_type=ntype,
                status="skipped",
                recipient=recipient or "unknown",
                error="no valid matching employee email in employee_emails.json",
            )
            skipped_count += 1
            # Do not record a permanent "sent" — remains eligible for retry
            # after the email directory is fixed.
            continue

        if ntype == "soft_reminder":
            subject, body = build_soft_reminder_email(name, month_label, lates)
        else:
            subject, body = build_formal_warning_email(name, month_label, lates)

        if dry_run or not send_emails:
            # Preview only
            print("-" * 72)
            print(f"PREVIEW [{ntype}]  {name} ({emp_id})")
            print(f"  To     : {recipient}")
            print(f"  Subject: {subject}")
            print("  Body   :")
            for line in body.splitlines():
                print(f"    {line}")
            print("-" * 72)
            logger.info(
                "PREVIEWED %s for %s (%s) -> %s", ntype, name, emp_id, recipient
            )
            log_email_notification(
                date=month_key,
                employee_id=emp_id,
                employee_name=name,
                notification_type=ntype,
                status="previewed",
                recipient=recipient,
            )
            previewed_count += 1
            continue

        # Actual send
        try:
            msg_id = send_gmail(service, recipient, subject, body)
            record_notification_attempt(
                history,
                key,
                emp_id=emp_id,
                employee_name=name,
                month=month_key,
                ntype=ntype,
                recipient=recipient,
                status="sent",
                gmail_message_id=msg_id,
                error=None,
            )
            print(f"SENT [{ntype}]: {name} ({emp_id}) -> {recipient}  (id={msg_id})")
            logger.info(
                "SENT %s for %s (%s) -> %s  message_id=%s",
                ntype, name, emp_id, recipient, msg_id,
            )
            log_email_notification(
                date=month_key,
                employee_id=emp_id,
                employee_name=name,
                notification_type=ntype,
                status="sent",
                recipient=recipient,
                message_id=msg_id,
            )
            sent_count += 1
        except Exception as exc:
            record_notification_attempt(
                history,
                key,
                emp_id=emp_id,
                employee_name=name,
                month=month_key,
                ntype=ntype,
                recipient=recipient,
                status="failed",
                gmail_message_id=None,
                error=str(exc),
            )
            print(f"FAILED [{ntype}]: {name} ({emp_id}) -> {recipient}  error={exc}")
            logger.error(
                "FAILED %s for %s (%s) -> %s  error=%s",
                ntype, name, emp_id, recipient, exc,
            )
            log_email_notification(
                date=month_key,
                employee_id=emp_id,
                employee_name=name,
                notification_type=ntype,
                status="failed",
                recipient=recipient,
                error=str(exc),
            )
            failed_count += 1

    print()
    print(
        f"Notification summary: "
        f"{sent_count} sent | {previewed_count} previewed | "
        f"{skipped_count} skipped | {failed_count} failed"
    )
    logger.info(
        "Notification summary: sent=%s previewed=%s skipped=%s failed=%s",
        sent_count, previewed_count, skipped_count, failed_count,
    )


# ---------------------------------------------------------------------------
# Main run
# ---------------------------------------------------------------------------

def run_inspection(
    date_str: str,
    tolerance: float = DEFAULT_TOLERANCE_HOURS,
    grace_minutes: int = DEFAULT_GRACE_MINUTES,
    days_window: int | None = None,
    dry_run: bool = False,
    send_emails: bool = False,
) -> Path | None:
    try:
        target_date = datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        raise SystemExit(f"Invalid date '{date_str}'. Use YYYY-MM-DD.")

    logger = setup_logging(target_date)
    logger.info(
        "Starting inspection for %s  dry_run=%s  send_emails=%s",
        target_date.isoformat(), dry_run, send_emails,
    )

    # --- Conflict resolution note ---
    # Previous behaviour exited early when the inspection .txt already existed.
    # That blocked re-runs needed for pending email notifications.
    # New behaviour: always re-inspect (late tracking remains idempotent),
    # overwrite the report files, and process notifications according to flags.
    out_path = inspection_output_path(target_date)
    if out_path.exists():
        print(f"Note: existing report will be overwritten: {out_path}")
        logger.info("Overwriting existing inspection report: %s", out_path)

    source = daily_report_path(target_date)
    if not source.exists():
        msg = f"File not found: {source}"
        print(msg)
        logger.error(msg)
        return None

    rows = load_daily_rows(source)
    if not rows:
        raise SystemExit(f"No employee rows found in {source}")

    store = load_emp_late()
    results = []

    for row in rows:
        result = inspect_employee(
            name=row["name"],
            emp_id=row["emp_id"],
            department=row["department"],
            check_in=row["check_in"],
            check_out=row["check_out"],
            status_type=row["status_type"],
            tolerance=tolerance,
            grace_minutes=grace_minutes,
        )
        results.append(result)

        # Persist late events for this date (idempotent)
        if result["is_late"] and result["check_in"] is not None:
            record_late(
                store,
                emp_id=result["emp_id"],
                name=result["name"],
                work_date=target_date,
                minutes_late=result["minutes_late"],
                shift_name=result["shift"] or "",
                check_in=result["check_in"],
            )
            log_late_event(
                date=target_date.isoformat(),
                employee_id=result["emp_id"],
                employee_name=result["name"],
                minutes_late=result["minutes_late"],
                shift=result["shift"] or "",
                action_type="recorded",
            )
        elif row["clock_in_missing"]:
            remove_late_for_date(store, result["emp_id"], target_date)
            log_late_event(
                date=target_date.isoformat(),
                employee_id=result["emp_id"],
                employee_name=result["name"],
                minutes_late=0,
                shift=result["shift"] or "",
                action_type="removed",
            )

    save_emp_late(store)
    logger.info("Late log updated: %s", EMP_LATE_FILE)

    # Build and write the main inspection report (always regenerate)
    report_text = build_report_text(
        target_date, results, source, store, days_window
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(report_text, encoding="utf-8")

    late_today = sum(1 for r in results if r["is_late"])
    log_inspection(
        date=target_date.isoformat(),
        employees_count=len(results),
        late_count=late_today,
        source_file=str(source),
        target_file=str(out_path),
    )

    print(report_text)
    print()
    print(f"Report written to : {out_path}")
    print(f"Late log updated  : {EMP_LATE_FILE}")
    logger.info("Inspection report written: %s", out_path)

    missing_punches_path = write_missing_punches_report(target_date, results)
    if missing_punches_path:
        # Count total exceptions
        total_exceptions = sum(1 for r in results if r["check_in"] is None or r["check_out"] is None)
        log_missing_punches(
            date=target_date.isoformat(),
            target_file=str(missing_punches_path),
            exceptions_count=total_exceptions,
        )
        print(f"Missing punches written to: {missing_punches_path}")
        logger.info("Missing punches report: %s", missing_punches_path)
    else:
        print("No employees have missing check-in/check-out punches.")

    # Monthly late notices for text reports (independent thresholds)
    soft_reminder = []
    formal_warning = []
    for r in results:
        month_lates = count_lates_in_month(
            store, r["emp_id"], target_date.year, target_date.month
        )
        count = len(month_lates)
        if count >= FORMAL_WARNING_THRESHOLD:
            formal_warning.append({
                "name": r["name"],
                "emp_id": r["emp_id"],
                "count": count,
                "lates": month_lates,
            })
        # Soft reminder is independent — also include employees who hit formal threshold
        if count >= SOFT_REMINDER_THRESHOLD:
            soft_reminder.append({
                "name": r["name"],
                "emp_id": r["emp_id"],
                "count": count,
                "lates": month_lates,
            })

    if soft_reminder:
        reminder_text = build_late_notice_text(target_date, soft_reminder, formal_warning=False)
        rem_path = reminders_output_path(target_date)
        rem_path.write_text(reminder_text, encoding="utf-8")
        print()
        print(reminder_text)
        print(f"Soft reminder written to: {rem_path}")
        logger.info(
            "Soft reminder text report: %s (%d employees)",
            rem_path, len(soft_reminder),
        )
        for emp in soft_reminder:
            log_reminder(
                date=target_date.isoformat(),
                employee_id=emp["emp_id"],
                employee_name=emp["name"],
                reminder_type="soft",
                count=emp["count"],
                target_file=str(rem_path),
            )

    if formal_warning:
        warning_text = build_late_notice_text(target_date, formal_warning, formal_warning=True)
        warning_path = formal_warning_output_path(target_date)
        warning_path.write_text(warning_text, encoding="utf-8")
        print()
        print(warning_text)
        print(f"Formal warning written to: {warning_path}")
        logger.info(
            "Formal warning text report: %s (%d employees)",
            warning_path, len(formal_warning),
        )
        for emp in formal_warning:
            log_reminder(
                date=target_date.isoformat(),
                employee_id=emp["emp_id"],
                employee_name=emp["name"],
                reminder_type="formal",
                count=emp["count"],
                target_file=str(warning_path),
            )

    if not soft_reminder and not formal_warning:
        print()
        print("No employees reached the 2-late monthly reminder threshold.")
        logger.info("No employees reached soft-reminder threshold.")

    # ------------------------------------------------------------------
    # Email notification processing
    # ------------------------------------------------------------------
    # Only engage the notification pipeline when the user asked for a
    # dry-run preview or an actual send. A plain inspection run never
    # sends mail and never starts OAuth.
    if dry_run or send_emails:
        history = load_notification_history()
        email_map = load_employee_emails()
        eligible = collect_eligible_notifications(
            results, store, target_date, history
        )
        logger.info("Eligible notifications: %d", len(eligible))
        process_notifications(
            eligible,
            email_map,
            history,
            dry_run=dry_run,
            send_emails=send_emails,
            logger=logger,
        )
    else:
        print()
        print(
            "Email notifications were not requested. "
            "Use --dry-run to preview or --send-emails to send."
        )

    logger.info("Inspection finished for %s", target_date.isoformat())
    return out_path


def main():
    parser = argparse.ArgumentParser(
        description=(
            "Inspect a daily attendance report for missing punches, "
            "incomplete hours, and lateness. Maintains emp_late.json and "
            "can send soft reminders (2 lates) and formal warnings (3 lates) "
            "via Gmail."
        )
    )
    parser.add_argument(
        "--date",
        required=True,
        help="Date to inspect (YYYY-MM-DD), e.g. 2026-12-08",
    )
    parser.add_argument(
        "--days",
        type=int,
        default=None,
        metavar="N",
        help="Also show how many times each employee was late in the last N days",
    )
    parser.add_argument(
        "--tolerance",
        type=float,
        default=DEFAULT_TOLERANCE_HOURS,
        help=f"Hours short still considered complete (default: {DEFAULT_TOLERANCE_HOURS})",
    )
    parser.add_argument(
        "--grace",
        type=int,
        default=DEFAULT_GRACE_MINUTES,
        help=f"Minimum minutes after shift start to count as late (default: {DEFAULT_GRACE_MINUTES})",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help=(
            "Preview eligible email notifications (recipients, subject, body) "
            "without sending or recording successful deliveries. "
            "Does not initiate Gmail OAuth."
        ),
    )
    parser.add_argument(
        "--send-emails",
        action="store_true",
        help=(
            "Authenticate with Gmail and send eligible soft reminders / formal "
            "warnings. Skips notifications already marked 'sent' in history."
        ),
    )
    args = parser.parse_args()

    if args.dry_run and args.send_emails:
        print(
            "Note: both --dry-run and --send-emails were given. "
            "Dry-run takes precedence; no emails will be sent."
        )

    run_inspection(
        args.date,
        tolerance=args.tolerance,
        grace_minutes=args.grace,
        days_window=args.days,
        dry_run=args.dry_run,
        send_emails=args.send_emails and not args.dry_run,
    )


if __name__ == "__main__":
    main()
