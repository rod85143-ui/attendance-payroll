#!/usr/bin/env python3
"""
Inspect a daily attendance report for missing punches, incomplete hours, and lateness.

Also maintains a persistent late-tracking file (emp_late.json) and can:
  - count lates in the current month
  - count lates in the last N days (--days)
  - raise a reminder when an employee reaches 3 lates in the month

Usage:
    python inspection.py --date 2026-12-03
    python inspection.py --date 2026-12-03 --days 60
    python inspection.py --date 2026-12-03 --tolerance 0.75 --grace 5
"""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime, time, timedelta, date
from pathlib import Path

from openpyxl import load_workbook

from config.config import ATTENDANCE_DIR, LOG_DIR, PROJECT_ROOT


# ---------------------------------------------------------------------------
# Shift definitions (nominal times)
# ---------------------------------------------------------------------------
# Shift 1: 19:00 – 03:00  (8 hours)
# Shift 2: 21:00 – 06:00  (9 hours)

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
    """Load the persistent late log. Structure:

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
        status_type = ws.cell(r, 8).value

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
# Main run
# ---------------------------------------------------------------------------

def run_inspection(
    date_str: str,
    tolerance: float = DEFAULT_TOLERANCE_HOURS,
    grace_minutes: int = DEFAULT_GRACE_MINUTES,
    days_window: int | None = None,
) -> Path | None:
    try:
        target_date = datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        raise SystemExit(f"Invalid date '{date_str}'. Use YYYY-MM-DD.")

    out_path = inspection_output_path(target_date)
    if out_path.exists():
        print(f"File already exists: {out_path}")
        return out_path

    source = daily_report_path(target_date)
    if not source.exists():
        print(f"File not found: {source}")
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

        # Persist late events for this date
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

    save_emp_late(store)

    # Build and write the main inspection report
    report_text = build_report_text(
        target_date, results, source, store, days_window
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(report_text, encoding="utf-8")

    print(report_text)
    print()
    print(f"Report written to : {out_path}")
    print(f"Late log updated  : {EMP_LATE_FILE}")

    missing_punches_path = write_missing_punches_report(target_date, results)
    if missing_punches_path:
        print(f"Missing punches written to: {missing_punches_path}")
    else:
        print("No employees have missing check-in/check-out punches.")

    # Monthly late notices escalate from a soft reminder to a formal warning.
    soft_reminder = []
    formal_warning = []
    for r in results:
        month_lates = count_lates_in_month(
            store, r["emp_id"], target_date.year, target_date.month
        )
        if len(month_lates) >= FORMAL_WARNING_THRESHOLD:
            formal_warning.append({
                "name": r["name"],
                "emp_id": r["emp_id"],
                "count": len(month_lates),
                "lates": month_lates,
            })
        elif len(month_lates) >= SOFT_REMINDER_THRESHOLD:
            soft_reminder.append({
                "name": r["name"],
                "emp_id": r["emp_id"],
                "count": len(month_lates),
                "lates": month_lates,
            })

    if soft_reminder:
        reminder_text = build_late_notice_text(target_date, soft_reminder, formal_warning=False)
        rem_path = reminders_output_path(target_date)
        rem_path.write_text(reminder_text, encoding="utf-8")
        print()
        print(reminder_text)
        print(f"Soft reminder written to: {rem_path}")

    if formal_warning:
        warning_text = build_late_notice_text(target_date, formal_warning, formal_warning=True)
        warning_path = formal_warning_output_path(target_date)
        warning_path.write_text(warning_text, encoding="utf-8")
        print()
        print(warning_text)
        print(f"Formal warning written to: {warning_path}")

    if not soft_reminder and not formal_warning:
        print()
        print("No employees reached the 2-late monthly reminder threshold.")

    return out_path


import base64
from email.message import EmailMessage


def send_gmail(service, recipient, subject, body):

    message = EmailMessage()

    message["To"] = recipient
    message["Subject"] = subject

    message.set_content(body)

    encoded_message = base64.urlsafe_b64encode(
        message.as_bytes()
    ).decode()

    response = service.users().messages().send(
        userId="me",
        body={"raw": encoded_message}
    ).execute()

    return response.get("id")



def main():
    parser = argparse.ArgumentParser(
        description=(
            "Inspect a daily attendance report for missing punches, "
            "incomplete hours, and lateness. Maintains emp_late.json and "
            "sends a soft reminder at 2 monthly lates and a formal warning at 3."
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
    args = parser.parse_args()
    run_inspection(
        args.date,
        tolerance=args.tolerance,
        grace_minutes=args.grace,
        days_window=args.days,
    )


if __name__ == "__main__":
    main()