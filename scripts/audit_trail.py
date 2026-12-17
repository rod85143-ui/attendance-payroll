from __future__ import annotations

import logging
import threading
from datetime import datetime
from pathlib import Path
from typing import Any

from config.config import LOG_DIR, PROJECT_ROOT

AUDIT_LOG_FILE = LOG_DIR / "audit_trail.log"

_audit_logger: logging.Logger | None = None
_init_lock = threading.Lock()


def _get_audit_logger() -> logging.Logger:
    global _audit_logger
    if _audit_logger is not None:
        return _audit_logger

    with _init_lock:
        if _audit_logger is not None:
            return _audit_logger

        LOG_DIR.mkdir(parents=True, exist_ok=True)

        logger = logging.getLogger("audit_trail")
        logger.setLevel(logging.INFO)
        logger.handlers.clear()
        logger.propagate = False

        fmt = logging.Formatter(
            "%(asctime)s | %(levelname)s | %(message)s",
            datefmt="%Y-%m-%d %H:%M:%S",
        )

        fh = logging.FileHandler(AUDIT_LOG_FILE, encoding="utf-8")
        fh.setLevel(logging.INFO)
        fh.setFormatter(fmt)
        logger.addHandler(fh)

        _audit_logger = logger
        return logger


AUDIT_ACTION_TYPES = {
    "DAILY_REPORT_GENERATED",
    "DAILY_REPORT_SKIPPED",
    "EMPLOYEE_REPORT_GENERATED",
    "EMPLOYEE_REPORT_SKIPPED",
    "EMPLOYEE_CONSOLIDATED_GENERATED",
    "EMPLOYEE_CONSOLIDATED_SKIPPED",
    "MONTHLY_PAYROLL_GENERATED",
    "MONTHLY_PAYROLL_SKIPPED",
    "WEEKLY_REPORT_GENERATED",
    "WEEKLY_REPORT_SKIPPED",
    "INSPECTION_RUN",
    "INSPECTION_LATE_RECORDED",
    "INSPECTION_LATE_REMOVED",
    "SOFT_REMINDER_GENERATED",
    "FORMAL_WARNING_GENERATED",
    "MISSING_PUNCHES_REPORT_GENERATED",
    "EMAIL_NOTIFICATION_PREVIEWED",
    "EMAIL_NOTIFICATION_SENT",
    "EMAIL_NOTIFICATION_SKIPPED",
    "EMAIL_NOTIFICATION_FAILED",
    "PDF_REPORT_GENERATED",
    "SOURCE_FILE_PARSED",
    "SOURCE_FILE_ERROR",
    "CONFIG_CHANGED",
    "OVERRIDE_ACTION",
    "ERROR_OCCURRED",
}


def log_action(
    action: str,
    details: dict[str, Any] | None = None,
    level: str = "INFO",
    user: str | None = None,
    source_file: str | None = None,
    target_file: str | None = None,
    employee_id: str | None = None,
    employee_name: str | None = None,
    date: str | None = None,
    month: str | None = None,
    week: str | None = None,
    records_count: int | None = None,
    issues: list[str] | None = None,
) -> None:
    """Log an audit trail entry.

    Args:
        action: Action type from AUDIT_ACTION_TYPES
        details: Additional context as key-value pairs
        level: Log level (INFO, WARNING, ERROR)
        user: Username or identifier who triggered the action
        source_file: Source file path involved
        target_file: Output/target file path
        employee_id: Employee ID if action is employee-specific
        employee_name: Employee name if action is employee-specific
        date: Date in YYYY-MM-DD format
        month: Month in YYYY-MM format
        week: Week identifier (e.g., 2026-W49)
        records_count: Number of records processed
        issues: List of issues/warnings encountered
    """
    logger = _get_audit_logger()

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    parts = [f"[{timestamp}]", f"ACTION={action}"]

    if user:
        parts.append(f"USER={user}")
    if source_file:
        parts.append(f"SOURCE={source_file}")
    if target_file:
        parts.append(f"TARGET={target_file}")
    if employee_id:
        parts.append(f"EMP_ID={employee_id}")
    if employee_name:
        parts.append(f"EMP_NAME={employee_name}")
    if date:
        parts.append(f"DATE={date}")
    if month:
        parts.append(f"MONTH={month}")
    if week:
        parts.append(f"WEEK={week}")
    if records_count is not None:
        parts.append(f"RECORDS={records_count}")

    if details:
        for key, value in details.items():
            parts.append(f"{key.upper()}={value}")

    if issues:
        parts.append(f"ISSUES={'; '.join(issues)}")

    message = " | ".join(parts)

    log_level = getattr(logging, level.upper(), logging.INFO)
    logger.log(log_level, message)


def log_daily_report(
    date: str,
    status: str,
    records_count: int,
    source_file: str,
    target_file: str | None = None,
    issues: list[str] | None = None,
    user: str | None = None,
) -> None:
    action = "DAILY_REPORT_GENERATED" if status == "written" else "DAILY_REPORT_SKIPPED"
    log_action(
        action=action,
        date=date,
        records_count=records_count,
        source_file=source_file,
        target_file=target_file,
        issues=issues,
        user=user,
    )


def log_daily_auto_fill(
    date: str,
    source_file: str,
    target_file: str | None,
    auto_filled_count: int,
    filled_details: list[dict] | None = None,
    user: str | None = None,
) -> None:
    """Log auto-fill actions for daily reports."""
    log_action(
        action="DAILY_AUTO_FILL",
        date=date,
        source_file=source_file,
        target_file=target_file,
        records_count=auto_filled_count,
        details={"auto_filled": auto_filled_count, "filled_details": filled_details or []},
        user=user,
    )


def log_employee_report(
    date: str,
    employee_id: str,
    employee_name: str,
    status: str,
    target_file: str,
    source_file: str | None = None,
    user: str | None = None,
) -> None:
    action = "EMPLOYEE_REPORT_GENERATED" if status == "written" else "EMPLOYEE_REPORT_SKIPPED"
    log_action(
        action=action,
        date=date,
        employee_id=employee_id,
        employee_name=employee_name,
        target_file=target_file,
        source_file=source_file,
        user=user,
    )


def log_employee_consolidated(
    employee_id: str,
    employee_name: str,
    month: str | None,
    status: str,
    target_file: str,
    records_count: int,
    user: str | None = None,
) -> None:
    action = "EMPLOYEE_CONSOLIDATED_GENERATED" if status == "written" else "EMPLOYEE_CONSOLIDATED_SKIPPED"
    log_action(
        action=action,
        employee_id=employee_id,
        employee_name=employee_name,
        month=month,
        target_file=target_file,
        records_count=records_count,
        user=user,
    )


def log_monthly_payroll(
    month: str,
    status: str,
    target_file: str | None,
    records_count: int,
    employees_count: int,
    source_files: int,
    issues: list[str] | None = None,
    user: str | None = None,
) -> None:
    action = "MONTHLY_PAYROLL_GENERATED" if status == "written" else "MONTHLY_PAYROLL_SKIPPED"
    log_action(
        action=action,
        month=month,
        target_file=target_file,
        records_count=records_count,
        details={"employees": employees_count, "source_files": source_files},
        issues=issues,
        user=user,
    )


def log_weekly_report(
    week: str,
    status: str,
    target_file: str | None,
    records_count: int,
    employees_count: int,
    source_files: int,
    issues: list[str] | None = None,
    user: str | None = None,
    report_type: str = "all",
) -> None:
    action = "WEEKLY_REPORT_GENERATED" if status == "written" else "WEEKLY_REPORT_SKIPPED"
    log_action(
        action=action,
        week=week,
        target_file=target_file,
        records_count=records_count,
        details={
            "employees": employees_count,
            "source_files": source_files,
            "report_type": report_type,
        },
        issues=issues,
        user=user,
    )


def log_inspection(
    date: str,
    employees_count: int,
    late_count: int,
    source_file: str,
    target_file: str,
    user: str | None = None,
) -> None:
    log_action(
        action="INSPECTION_RUN",
        date=date,
        records_count=employees_count,
        details={"late_today": late_count},
        source_file=source_file,
        target_file=target_file,
        user=user,
    )


def log_late_event(
    date: str,
    employee_id: str,
    employee_name: str,
    minutes_late: int,
    shift: str,
    action_type: str = "recorded",
    user: str | None = None,
) -> None:
    action = "INSPECTION_LATE_RECORDED" if action_type == "recorded" else "INSPECTION_LATE_REMOVED"
    log_action(
        action=action,
        date=date,
        employee_id=employee_id,
        employee_name=employee_name,
        details={"minutes_late": minutes_late, "shift": shift},
        user=user,
    )


def log_reminder(
    date: str,
    employee_id: str,
    employee_name: str,
    reminder_type: str,
    count: int,
    target_file: str,
    user: str | None = None,
) -> None:
    action = "SOFT_REMINDER_GENERATED" if reminder_type == "soft" else "FORMAL_WARNING_GENERATED"
    log_action(
        action=action,
        date=date,
        employee_id=employee_id,
        employee_name=employee_name,
        details={"late_count": count, "type": reminder_type},
        target_file=target_file,
        user=user,
    )


def log_missing_punches(
    date: str,
    target_file: str,
    exceptions_count: int,
    user: str | None = None,
) -> None:
    log_action(
        action="MISSING_PUNCHES_REPORT_GENERATED",
        date=date,
        target_file=target_file,
        records_count=exceptions_count,
        user=user,
    )


def log_email_notification(
    date: str,
    employee_id: str,
    employee_name: str,
    notification_type: str,
    status: str,
    recipient: str,
    message_id: str | None = None,
    error: str | None = None,
    user: str | None = None,
) -> None:
    if status == "previewed":
        action = "EMAIL_NOTIFICATION_PREVIEWED"
    elif status == "sent":
        action = "EMAIL_NOTIFICATION_SENT"
    elif status == "skipped":
        action = "EMAIL_NOTIFICATION_SKIPPED"
    else:
        action = "EMAIL_NOTIFICATION_FAILED"

    details = {"notification_type": notification_type, "recipient": recipient}
    if message_id:
        details["message_id"] = message_id
    if error:
        details["error"] = error

    log_action(
        action=action,
        date=date,
        employee_id=employee_id,
        employee_name=employee_name,
        details=details,
        user=user,
    )


def log_pdf_report(
    source_file: str,
    target_file: str,
    status: str = "written",
    user: str | None = None,
) -> None:
    action = "PDF_REPORT_GENERATED" if status == "written" else "PDF_REPORT_SKIPPED"
    log_action(
        action=action,
        source_file=source_file,
        target_file=target_file,
        user=user,
    )


def log_source_parsed(
    source_file: str,
    records_count: int,
    issues: list[str] | None = None,
    user: str | None = None,
) -> None:
    log_action(
        action="SOURCE_FILE_PARSED",
        source_file=source_file,
        records_count=records_count,
        issues=issues,
        user=user,
    )


def log_error(
    error_message: str,
    context: dict[str, Any] | None = None,
    user: str | None = None,
) -> None:
    log_action(
        action="ERROR_OCCURRED",
        details={"error": error_message, **(context or {})},
        level="ERROR",
        user=user,
    )


def get_audit_log_path() -> Path:
    return AUDIT_LOG_FILE