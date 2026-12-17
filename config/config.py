from pathlib import Path

# Project root is the parent directory of config/
PROJECT_ROOT = Path(__file__).resolve().parents[1]

INPUT_DIR = PROJECT_ROOT / "input"
TEMPLATE_DIR = PROJECT_ROOT / "templates"
ATTENDANCE_DIR = PROJECT_ROOT / "attendance"
PAYROLL_DIR = PROJECT_ROOT / "payroll"
LOG_DIR = PROJECT_ROOT / "logs"

SOURCE_FILE = INPUT_DIR / "dec-month-hor.xlsx"
DAILY_EXPORT_SOURCE_FILE = INPUT_DIR / "dec-month-ver.xlsx"
MONTHLY_TEMPLATE_FILE = TEMPLATE_DIR / "hours_payroll_2026-11.xlsx"
WEEKLY_TEMPLATE_FILE = TEMPLATE_DIR / "hours_payroll_2026-11.xlsx"
WEEKLY_DIR = ATTENDANCE_DIR / "weekly"

# Select the layout used by `python main.py daily`: "vertical" uses
# SOURCE_FILE, while "horizontal" uses DAILY_EXPORT_SOURCE_FILE.
DAILY_REPORT_FORMAT = "vertical"

# If None, daily processing generates a daily workbook for every date in
# the reporting month found in the source workbook.
# Otherwise set a date string such as "2026-12-03".
DAILY_TARGET_DATE = None

# Duplicate daily report behavior: "skip", "update", or "replace".
# "update" and "replace" both regenerate the file from the current source.
DAILY_DUPLICATE_POLICY = "skip"

# Monthly output is not overwritten unless this is True.
ALLOW_MONTHLY_OVERWRITE = False

# Weekly output is not overwritten unless this is True.
ALLOW_WEEKLY_OVERWRITE = False

# Optional company/login defaults. Leave blank if unavailable in the source.
DEFAULT_COMPANY = ""
DEFAULT_USER_LOGIN = ""

# Grace minutes for late detection (used by inspection and weekly late reports)
DEFAULT_GRACE_MINUTES = 15

# Employee shift configuration file (emp_id -> shift details)
EMPLOYEE_SHIFTS_FILE = PROJECT_ROOT / "config" / "employee_shifts.json"

# The source's Status values are copied unchanged into the Type field.
# Do not add a mapping until the meanings of codes such as L-W, L-A, A and #
# have been confirmed by the attendance-system administrator.

# Payroll columns C/D/E/J/K are carried forward only when an employee name
# matches exactly in the prior template. No pay rates or tax values are invented.
PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME = True
