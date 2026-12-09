from __future__ import annotations

import argparse
import logging
from pathlib import Path
import sys

from config.config import (
    SOURCE_FILE, MONTHLY_TEMPLATE_FILE, ATTENDANCE_DIR, PAYROLL_DIR, LOG_DIR,
    DAILY_TARGET_DATE, DAILY_DUPLICATE_POLICY, ALLOW_MONTHLY_OVERWRITE,
    DAILY_EXPORT_SOURCE_FILE, DAILY_REPORT_FORMAT,
    PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME, DEFAULT_COMPANY, DEFAULT_USER_LOGIN,
)
from scripts.daily_report import generate_daily_reports
from scripts.daily_export_report import generate_daily_export_reports
from scripts.monthly_report import generate_monthly_report
from scripts.employee_report import generate_employee_reports
from scripts.excel_utils import parse_month_from_header
from openpyxl import load_workbook


def setup_logging():
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=LOG_DIR / "automation.log",
        level=logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        encoding="utf-8",
    )
    console = logging.StreamHandler()
    console.setLevel(logging.INFO)
    logging.getLogger().addHandler(console)


def source_month():
    wb = load_workbook(SOURCE_FILE, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    year, month, _, _ = parse_month_from_header(ws["A4"].value)
    wb.close()
    return year, month


def run_daily(target_date=None):
    selected_date = target_date if target_date is not None else DAILY_TARGET_DATE
    if DAILY_REPORT_FORMAT == "horizontal":
        result = generate_daily_reports(
            SOURCE_FILE, ATTENDANCE_DIR, MONTHLY_TEMPLATE_FILE,
            target_date=selected_date,
            duplicate_policy=DAILY_DUPLICATE_POLICY,
        )
    elif DAILY_REPORT_FORMAT == "vertical":
        result = generate_daily_export_reports(
            DAILY_EXPORT_SOURCE_FILE, ATTENDANCE_DIR, MONTHLY_TEMPLATE_FILE,
            target_date=selected_date,
            duplicate_policy=DAILY_DUPLICATE_POLICY,
        )
    else:
        raise ValueError(
            "DAILY_REPORT_FORMAT must be 'horizontal' or 'vertical'."
        )

    logging.info("Daily report result: %s", result)
    output_folders = result.get("folders", [result.get("folder")])
    for output_folder in output_folders:
        if output_folder is not None:
            print(f"Daily output folder: {output_folder}")
    print(f"Source attendance records parsed: {result['source_records']}")
    generated = sum(1 for _, status, _ in result["results"] if status == "written")
    existing = sum(1 for _, status, _ in result["results"] if status == "skipped-existing")
    print(f"Daily files generated: {generated}")
    if existing:
        print(f"Existing daily files retained: {existing}")
    for day, status, count in result["results"]:
        if status == "skipped-existing":
            output_folder = result.get("folder")
            if output_folder is None:
                year, month = day[:4], day[5:7]
                folder_name = f"{month}-{year}-daily-reports"
                output_folder = next(
                    folder for folder in result["folders"]
                    if folder.name == folder_name
                )
            print(f"File already exists: {output_folder / f'{day}.xlsx'}")
        print(f"  {day}: {status} ({count} rows)")
    if result["issues"]:
        print("Warnings:")
        for issue in result["issues"]:
            print(f"  - {issue}")
    return result


def run_monthly(year=None, month=None):
    if year is None or month is None:
        year, month = source_month()
    output_path = PAYROLL_DIR / f"{year}-{month:02d}-monthly-payroll.xlsx"
    if output_path.exists() and not ALLOW_MONTHLY_OVERWRITE:
        print(f"File already exists: {output_path}")
        return None
    result = generate_monthly_report(
        year, month, ATTENDANCE_DIR, MONTHLY_TEMPLATE_FILE, PAYROLL_DIR,
        allow_overwrite=ALLOW_MONTHLY_OVERWRITE,
        preserve_payroll_inputs=PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME,
        company_default=DEFAULT_COMPANY,
        user_login_default=DEFAULT_USER_LOGIN,
    )
    logging.info("Monthly report result: %s", result)
    print(f"Monthly workbook: {result['output']}")
    print(f"Daily files found: {result['daily_files_found']}")
    print(f"Consolidated records: {result['records']}")
    print(f"Employees: {result['employees']}")
    if result["issues"]:
        print("Warnings:")
        for issue in result["issues"]:
            print(f"  - {issue}")
    return result


def main():
    setup_logging()
    parser = argparse.ArgumentParser(description="Daily attendance and monthly payroll automation")
    sub = parser.add_subparsers(dest="command", required=True)

    daily = sub.add_parser("daily", help="Generate daily reports from the calendar-style source workbook")
    daily.add_argument("--date", help="Optional date YYYY-MM-DD; omit to generate all dates in source month")
    employee = sub.add_parser("employee", help="Split one daily report into separate employee workbooks")
    employee.add_argument("--date", required=True, help="Daily report date YYYY-MM-DD")
    employee_overwrite = employee.add_mutually_exclusive_group()
    employee_overwrite.add_argument(
        "--overwrite",
        dest="overwrite",
        action="store_true",
        help="Regenerate employee files that already exist.",
    )
    employee_overwrite.add_argument(
        "--no-overwrite",
        dest="overwrite",
        action="store_false",
        help="Skip employee files that already exist (default).",
    )
    employee.set_defaults(overwrite=False)

    monthly = sub.add_parser("monthly", help="Consolidate daily workbooks and generate payroll")
    monthly.add_argument("--month", help="Reporting month as YYYY-MM, e.g. 2026-12")

    args = parser.parse_args()
    try:
        if args.command == "daily":
            run_daily(args.date)
        elif args.command == "employee":
            year, month = map(int, args.date.split("-")[:2])
            daily_folder = ATTENDANCE_DIR / f"{month:02d}-{year}-daily-reports"
            daily_file = daily_folder / f"{args.date}.xlsx"
            result = generate_employee_reports(daily_file, ATTENDANCE_DIR, overwrite=args.overwrite)
            print(f"Employee reports folder: {result['output_folder']}")
            print(f"Employees: {result['employee_count']}")
            for item in result["results"]:
                if item["status"] == "skipped-existing":
                    print(f"File already exists: {item['output']}")
                else:
                    print(f"  {item['status']}: {item['output']}")
        elif args.command == "monthly":
            year = month = None
            if args.month:
                year, month = map(int, args.month.split("-"))
            run_monthly(year, month)
    except FileExistsError as exc:
        logging.warning("Report already exists: %s", exc)
        print(f"File already exists: {exc}", file=sys.stderr)
    except FileNotFoundError as exc:
        logging.warning("Required file not found: %s", exc)
        print(f"File not found: {exc}", file=sys.stderr)
    except Exception:
        logging.exception("Automation failed")
        print("Automation failed. See logs/automation.log for details.", file=sys.stderr)
        raise


if __name__ == "__main__":
    main()
