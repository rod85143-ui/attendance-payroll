from __future__ import annotations

import argparse
import getpass
import logging
from pathlib import Path
import sys
from datetime import datetime

from config.config import (
    SOURCE_FILE, MONTHLY_TEMPLATE_FILE, ATTENDANCE_DIR, PAYROLL_DIR, LOG_DIR,
    DAILY_TARGET_DATE, DAILY_DUPLICATE_POLICY, ALLOW_MONTHLY_OVERWRITE,
    DAILY_EXPORT_SOURCE_FILE, DAILY_REPORT_FORMAT,
    PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME, DEFAULT_COMPANY, DEFAULT_USER_LOGIN,
    WEEKLY_TEMPLATE_FILE, WEEKLY_DIR, ALLOW_WEEKLY_OVERWRITE,
)
from scripts.daily_report import generate_daily_reports
from scripts.daily_export_report import generate_daily_export_reports
from scripts.monthly_report import generate_monthly_report
from scripts.weekly_report import generate_weekly_report
from scripts.employee_report import (
    generate_consolidated_employee_report,
    generate_employee_reports,
)
from scripts.excel_utils import parse_month_from_header
from scripts.audit_trail import (
    log_action, log_daily_report, log_daily_auto_fill, log_employee_report, log_employee_consolidated,
    log_monthly_payroll, log_weekly_report, log_source_parsed, log_error,
)
from openpyxl import load_workbook


def get_current_user() -> str:
    try:
        return getpass.getuser()
    except Exception:
        return "unknown"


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


def run_daily(target_date=None, auto_fill=False):
    user = get_current_user()
    selected_date = target_date if target_date is not None else DAILY_TARGET_DATE
    if DAILY_REPORT_FORMAT == "horizontal":
        result = generate_daily_reports(
            SOURCE_FILE, ATTENDANCE_DIR, MONTHLY_TEMPLATE_FILE,
            target_date=selected_date,
            duplicate_policy=DAILY_DUPLICATE_POLICY,
            auto_fill=auto_fill,
        )
    elif DAILY_REPORT_FORMAT == "vertical":
        result = generate_daily_export_reports(
            DAILY_EXPORT_SOURCE_FILE, ATTENDANCE_DIR, MONTHLY_TEMPLATE_FILE,
            target_date=selected_date,
            duplicate_policy=DAILY_DUPLICATE_POLICY,
            auto_fill=auto_fill,
        )
    else:
        raise ValueError(
            "DAILY_REPORT_FORMAT must be 'horizontal' or 'vertical'."
        )

    logging.info("Daily report result: %s", result)
    log_source_parsed(
        source_file=str(SOURCE_FILE if DAILY_REPORT_FORMAT == "horizontal" else DAILY_EXPORT_SOURCE_FILE),
        records_count=result["source_records"],
        issues=result.get("issues"),
        user=user,
    )
    if auto_fill:
        auto_filled_count = result.get("auto_filled_count", 0)
        source_file = str(SOURCE_FILE if DAILY_REPORT_FORMAT == "horizontal" else DAILY_EXPORT_SOURCE_FILE)
        target_folder = result.get("folder")
        if target_folder is None:
            target_folder = result.get("folders", [None])[0]
        log_daily_auto_fill(
            date=selected_date or "all",
            source_file=source_file,
            target_file=str(target_folder) if target_folder else None,
            auto_filled_count=auto_filled_count,
            user=user,
        )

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
            target_path = output_folder / f"{day}.xlsx"
            print(f"File already exists: {target_path}")
            log_daily_report(
                date=day,
                status=status,
                records_count=count,
                source_file=str(SOURCE_FILE if DAILY_REPORT_FORMAT == "horizontal" else DAILY_EXPORT_SOURCE_FILE),
                target_file=str(target_path),
                user=user,
            )
        elif status == "written":
            output_folder = result.get("folder")
            if output_folder is None:
                year, month = day[:4], day[5:7]
                folder_name = f"{month}-{year}-daily-reports"
                output_folder = next(
                    folder for folder in result["folders"]
                    if folder.name == folder_name
                )
            target_path = output_folder / f"{day}.xlsx"
            log_daily_report(
                date=day,
                status=status,
                records_count=count,
                source_file=str(SOURCE_FILE if DAILY_REPORT_FORMAT == "horizontal" else DAILY_EXPORT_SOURCE_FILE),
                target_file=str(target_path),
                user=user,
            )
        print(f"  {day}: {status} ({count} rows)")
    if result["issues"]:
        print("Warnings:")
        for issue in result["issues"]:
            print(f"  - {issue}")
    return result


def run_monthly(year=None, month=None):
    user = get_current_user()
    if year is None or month is None:
        year, month = source_month()
    output_path = PAYROLL_DIR / f"{year}-{month:02d}-monthly-payroll.xlsx"
    if output_path.exists() and not ALLOW_MONTHLY_OVERWRITE:
        print(f"File already exists: {output_path}")
        log_monthly_payroll(
            month=f"{year}-{month:02d}",
            status="skipped-existing",
            target_file=str(output_path),
            records_count=0,
            employees_count=0,
            source_files=0,
            user=user,
        )
        return None
    result = generate_monthly_report(
        year, month, ATTENDANCE_DIR, MONTHLY_TEMPLATE_FILE, PAYROLL_DIR,
        allow_overwrite=ALLOW_MONTHLY_OVERWRITE,
        preserve_payroll_inputs=PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME,
        company_default=DEFAULT_COMPANY,
        user_login_default=DEFAULT_USER_LOGIN,
    )
    logging.info("Monthly report result: %s", result)
    log_monthly_payroll(
        month=f"{year}-{month:02d}",
        status="written",
        target_file=result["output"],
        records_count=result["records"],
        employees_count=result["employees"],
        source_files=result["daily_files_found"],
        issues=result.get("issues"),
        user=user,
    )
    print(f"Monthly workbook: {result['output']}")
    print(f"Daily files found: {result['daily_files_found']}")
    print(f"Consolidated records: {result['records']}")
    print(f"Employees: {result['employees']}")
    if result["issues"]:
        print("Warnings:")
        for issue in result["issues"]:
            print(f"  - {issue}")
    return result


def run_weekly(target_date=None, force=False, report_type="all"):
    user = get_current_user()
    if target_date is None:
        raise ValueError("Weekly report requires --date (any day in the target week).")
    try:
        selected_date = datetime.strptime(target_date, "%Y-%m-%d").date()
    except ValueError:
        raise ValueError("--date must use YYYY-MM-DD format.")
    result = generate_weekly_report(
        selected_date, ATTENDANCE_DIR, WEEKLY_TEMPLATE_FILE, WEEKLY_DIR,
        allow_overwrite=force,
        company_default=DEFAULT_COMPANY,
        user_login_default=DEFAULT_USER_LOGIN,
        force=force,
        report_type=report_type,
    )
    logging.info("Weekly report result: %s", result)
    log_weekly_report(
        week=f"{result['week_start']} to {result['week_end']}",
        status="written",
        target_file=result["output"],
        records_count=result["records"],
        employees_count=result["employees"],
        source_files=result["daily_files_found"],
        issues=result.get("issues"),
        user=user,
        report_type=report_type,
    )
    print(f"Weekly workbook: {result['output']}")
    print(f"Week: {result['week_start']} to {result['week_end']}")
    print(f"Daily files found: {result['daily_files_found']}")
    print(f"Consolidated records: {result['records']} (of {result['total_records']} total)")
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
    daily.add_argument("--auto-fill", action="store_true", help="Auto-fill missing punches based on expected shift times")
    employee = sub.add_parser(
        "employee",
        help="Split one day's report or consolidate one employee's daily reports",
    )
    employee.add_argument("--date", help="Split a daily report (YYYY-MM-DD)")
    employee.add_argument("--month", help="Optional month filter for consolidation (YYYY-MM)")
    employee.add_argument(
        "--employee-id",
        "--id",
        dest="employee_id",
        help="Employee ID to consolidate across daily reports",
    )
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

    weekly = sub.add_parser("weekly", help="Consolidate Mon-Fri daily workbooks into a weekly report")
    weekly.add_argument("--date", required=True, help="Any date in the target week (YYYY-MM-DD)")
    weekly.add_argument("--force", action="store_true", help="Generate report even if some daily files are missing")
    weekly_report_type = weekly.add_mutually_exclusive_group()
    weekly_report_type.add_argument(
        "--late-report",
        action="store_true",
        help="Generate report for late comers only",
    )
    weekly_report_type.add_argument(
        "--absent-report",
        action="store_true",
        help="Generate report for absentees only",
    )

    args = parser.parse_args()
    try:
        if args.command == "daily":
            run_daily(args.date, auto_fill=args.auto_fill)
        elif args.command == "employee":
            user = get_current_user()
            if args.date:
                if args.month or args.employee_id:
                    parser.error("Use --date alone, or use --employee-id with optional --month.")
                try:
                    report_date = datetime.strptime(args.date, "%Y-%m-%d").date()
                except ValueError:
                    parser.error("--date must use YYYY-MM-DD format.")
                daily_folder = ATTENDANCE_DIR / (
                    f"{report_date.month:02d}-{report_date.year}-daily-reports"
                )
                daily_file = daily_folder / f"{args.date}.xlsx"
                result = generate_employee_reports(
                    daily_file, ATTENDANCE_DIR, overwrite=args.overwrite
                )
                print(f"Employee reports folder: {result['output_folder']}")
                print(f"Employees: {result['employee_count']}")
                for item in result["results"]:
                    if item["status"] == "skipped-existing":
                        print(f"File already exists: {item['output']}")
                        log_employee_report(
                            date=args.date,
                            employee_id=item.get("employee_id", ""),
                            employee_name=item.get("employee_name", ""),
                            status="skipped-existing",
                            target_file=item["output"],
                            source_file=str(daily_file),
                            user=user,
                        )
                    else:
                        print(f"  {item['status']}: {item['output']}")
                        log_employee_report(
                            date=args.date,
                            employee_id=item.get("employee_id", ""),
                            employee_name=item.get("employee_name", ""),
                            status="written",
                            target_file=item["output"],
                            source_file=str(daily_file),
                            user=user,
                        )
            elif args.employee_id:
                report_year = report_month = None
                if args.month:
                    try:
                        selected_month = datetime.strptime(args.month, "%Y-%m")
                    except ValueError:
                        parser.error("--month must use YYYY-MM format.")
                    report_year = selected_month.year
                    report_month = selected_month.month
                result = generate_consolidated_employee_report(
                    ATTENDANCE_DIR,
                    args.employee_id,
                    report_year,
                    report_month,
                    overwrite=args.overwrite,
                )
                print(
                    f"Employee: {result['employee_name']} "
                    f"({result['employee_id']})"
                )
                print(f"Reporting period: {result['report_month']}")
                print(f"Daily reports checked: {result['daily_files_found']}")
                print(f"Consolidated records: {result['record_count']}")
                if result["status"] == "skipped-existing":
                    print(f"File already exists: {result['output']}")
                    log_employee_consolidated(
                        employee_id=result["employee_id"],
                        employee_name=result["employee_name"],
                        month=result["report_month"] if result["report_month"] != "all-dates" else None,
                        status="skipped-existing",
                        target_file=result["output"],
                        records_count=result["record_count"],
                        user=user,
                    )
                else:
                    print(f"Consolidated report: {result['output']}")
                    log_employee_consolidated(
                        employee_id=result["employee_id"],
                        employee_name=result["employee_name"],
                        month=result["report_month"] if result["report_month"] != "all-dates" else None,
                        status="written",
                        target_file=result["output"],
                        records_count=result["record_count"],
                        user=user,
                    )
            else:
                parser.error(
                    "Provide --date, or provide --employee-id (optionally with --month)."
                )
        elif args.command == "monthly":
            year = month = None
            if args.month:
                year, month = map(int, args.month.split("-"))
            run_monthly(year, month)
        elif args.command == "weekly":
            if args.late_report:
                report_type = "late"
            elif args.absent_report:
                report_type = "absent"
            else:
                report_type = "all"
            run_weekly(args.date, args.force, report_type=report_type)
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
