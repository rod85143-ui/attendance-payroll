from __future__ import annotations

import argparse
from collections import defaultdict
from datetime import date, datetime, time, timedelta
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

from config.config import (
    ATTENDANCE_DIR,
    DAILY_DUPLICATE_POLICY,
    DAILY_EXPORT_SOURCE_FILE,
    DAILY_TARGET_DATE,
    MONTHLY_TEMPLATE_FILE,
)
from scripts.daily_report import copy_missing_punches, write_daily_workbook
from scripts.excel_utils import parse_time_value
from scripts.audit_trail import log_source_parsed, log_error


def _header_key(value) -> str:
    return "".join(character for character in str(value or "").casefold() if character.isalnum())


def _clean_text(value) -> str:
    return " ".join(str(value).split()) if value is not None else ""


def _employee_id(value, number_format: str = "General") -> str:
    if value is None:
        return ""
    if isinstance(value, int) and not isinstance(value, bool):
        if number_format and set(number_format) == {"0"}:
            return str(value).zfill(len(number_format))
    return "".join(str(value).split())


def _parse_work_date(value) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        parsed = from_excel(value)
        if isinstance(parsed, datetime):
            return parsed.date()
        if isinstance(parsed, date):
            return parsed
    if isinstance(value, str):
        text = value.strip()
        try:
            return datetime.fromisoformat(text).date()
        except ValueError:
            for date_format in ("%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y", "%Y/%m/%d"):
                try:
                    return datetime.strptime(text, date_format).date()
                except ValueError:
                    continue
    raise ValueError(f"Unsupported attendance date: {value!r}")


def _parse_export_time(value) -> time | None:
    if isinstance(value, str):
        value = value.strip()
        if value not in ("", "-"):
            try:
                return datetime.strptime(value, "%H:%M:%S.%f").time()
            except ValueError:
                pass
    return parse_time_value(value)


def parse_daily_export(source_path: Path) -> tuple[list[dict], list[str]]:
    """Parse a daily attendance export workbook into daily report records."""
    wb = load_workbook(source_path, data_only=True, read_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        if ws.max_row is None or ws.max_column is None:
            ws.reset_dimensions()

        header_found = False
        columns = {}
        required = {"personid", "name", "department", "date", "checkin", "checkout", "status"}
        records = []
        issues = []
        for row_idx, row in enumerate(ws.iter_rows(), start=1):
            if not header_found:
                candidate = {
                    _header_key(cell.value): col_idx
                    for col_idx, cell in enumerate(row, start=1)
                    if cell.value not in (None, "")
                }
                if required.issubset(candidate):
                    columns = candidate
                    header_found = True
                continue

            def cell(column_name):
                column_index = columns[column_name] - 1
                return row[column_index] if column_index < len(row) else None

            def value(column_name):
                source_cell = cell(column_name)
                return source_cell.value if source_cell is not None else None

            employee_name = _clean_text(value("name"))
            id_cell = cell("personid")
            employee_id = _employee_id(
                id_cell.value if id_cell is not None else None,
                id_cell.number_format if id_cell is not None else "General",
            )
            if not employee_name and not employee_id:
                continue
            if not employee_name or not employee_id:
                issues.append(
                    f"Row {row_idx}: skipped because employee name or ID is missing."
                )
                continue

            try:
                work_date = _parse_work_date(value("date"))
                checkin_time = _parse_export_time(value("checkin"))
                checkout_time = _parse_export_time(value("checkout"))
            except ValueError as exc:
                issues.append(f"{employee_name} (row {row_idx}): {exc}")
                continue

            status = _clean_text(value("status"))
            if checkin_time is None and checkout_time is None and status in ("", "-"):
                continue

            clock_in = datetime.combine(work_date, checkin_time) if checkin_time else None
            clock_out = datetime.combine(work_date, checkout_time) if checkout_time else None
            if clock_in and clock_out and clock_out <= clock_in:
                clock_out += timedelta(days=1)

            records.append({
                "department": _clean_text(value("department")),
                "employee_name": employee_name,
                "employee_id": employee_id,
                "clock_in": clock_in,
                "clock_out": clock_out,
                "type": "Work", # Type is hard-coded to "Work" for daily export reports
                "clock_in_note": "",
                "clock_out_note": "",
                "work_date": work_date,
            })

        if not header_found:
            raise ValueError(
                "Could not find the daily export header row with Person ID, Name, "
                "Department, Date, Check-in, Check-out, and Status columns."
            )
        log_source_parsed(
            source_file=str(source_path),
            records_count=len(records),
            issues=issues if issues else None,
        )
        return records, issues
    finally:
        wb.close()


def generate_daily_export_reports(
    source_path: Path,
    attendance_root: Path = ATTENDANCE_DIR,
    monthly_template_path: Path | None = MONTHLY_TEMPLATE_FILE,
    target_date: str | None = DAILY_TARGET_DATE,
    duplicate_policy: str = DAILY_DUPLICATE_POLICY,
    auto_fill: bool = False,
) -> dict:
    records, issues = parse_daily_export(Path(source_path))
    if duplicate_policy not in {"skip", "update", "replace"}:
        raise ValueError("duplicate_policy must be skip, update, or replace.")

    auto_filled_count = copy_missing_punches(records, auto_fill=auto_fill)

    if target_date:
        selected_date = datetime.strptime(target_date, "%Y-%m-%d").date()
        records = [record for record in records if record["work_date"] == selected_date]
    records_by_date = defaultdict(list)
    for record in records:
        records_by_date[record["work_date"]].append(record)

    results = []
    output_folders = set()
    work_dates = (
        [selected_date]
        if target_date
        else sorted(records_by_date)
    )
    for work_date in work_dates:
        daily_records = records_by_date.get(work_date, [])
        output_dir = Path(attendance_root) / (
            f"{work_date.month:02d}-{work_date.year}-daily-reports"
        )
        output_dir.mkdir(parents=True, exist_ok=True)
        output_folders.add(output_dir)
        output_path = output_dir / f"{work_date.isoformat()}.xlsx"
        if work_date.weekday() >= 5:
            results.append((work_date.isoformat(), "skipped-weekend", len(daily_records)))
        elif not daily_records:
            results.append((work_date.isoformat(), "skipped-no-records", 0))
        elif output_path.exists() and duplicate_policy == "skip":
            results.append((work_date.isoformat(), "skipped-existing", len(daily_records)))
        else:
            write_daily_workbook(daily_records, output_path, monthly_template_path)
            results.append((work_date.isoformat(), "written", len(daily_records)))

    return {
        "folders": sorted(output_folders),
        "source_records": len(records),
        "results": results,
        "issues": issues,
        "auto_filled_count": auto_filled_count,
    }


def main() -> None:
    parser = argparse.ArgumentParser(
        description=(
            "Convert a daily attendance export workbook into the standard "
            "Time Clock Report format."
        )
    )
    parser.add_argument(
        "source",
        nargs="?",
        type=Path,
        default=DAILY_EXPORT_SOURCE_FILE,
        help=f"Path to the daily export .xlsx file (default: {DAILY_EXPORT_SOURCE_FILE})",
    )
    parser.add_argument(
        "--output-root",
        type=Path,
        default=ATTENDANCE_DIR,
        help=f"Attendance output directory (default: {ATTENDANCE_DIR})",
    )
    parser.add_argument(
        "--monthly-template",
        type=Path,
        default=MONTHLY_TEMPLATE_FILE,
        help="Monthly workbook used for output styling",
    )
    parser.add_argument(
        "--date",
        default=DAILY_TARGET_DATE,
        help="Only generate the selected date (YYYY-MM-DD)",
    )
    parser.add_argument(
        "--duplicate-policy",
        choices=("skip", "update", "replace"),
        default=DAILY_DUPLICATE_POLICY,
        help=f"How to handle existing daily reports (default: {DAILY_DUPLICATE_POLICY})",
    )
    args = parser.parse_args()

    if not args.source.exists():
        parser.error(f"Source workbook not found: {args.source}")

    result = generate_daily_export_reports(
        args.source,
        args.output_root,
        args.monthly_template,
        target_date=args.date,
        duplicate_policy=args.duplicate_policy,
    )
    print(f"Source attendance records parsed: {result['source_records']}")
    for work_date, status, count in result["results"]:
        output_dir = next(
            folder for folder in result["folders"]
            if folder.name == f"{int(work_date[5:7]):02d}-{work_date[:4]}-daily-reports"
        )
        print(f"  {work_date}: {status} ({count} rows) -> {output_dir / f'{work_date}.xlsx'}")
    for issue in result["issues"]:
        print(f"WARNING: {issue}")


if __name__ == "__main__":
    main()
