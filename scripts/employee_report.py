from __future__ import annotations

from collections import OrderedDict
from copy import copy
from datetime import datetime, date
from pathlib import Path
import argparse
import re
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from scripts.excel_utils import atomic_save, set_auto_recalc

EXPECTED_HEADERS = [
    "Department", "Employee Name", "Employee ID", "Clock In", "Clock Out",
    "Duration", "Duration Decimal", "Type", "Clock In Note", "Clock Out Note",
]


def _safe_filename(value: str) -> str:
    """Convert an employee name/ID into a Windows-safe filename component."""
    value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(value or "").strip())
    value = re.sub(r"\s+", " ", value).strip(" ._")
    return value[:100] or "Unknown Employee"


def _report_date(source_path: Path, ws) -> date:
    # Daily files are named YYYY-MM-DD.xlsx; use that as the authoritative date.
    try:
        return datetime.strptime(source_path.stem, "%Y-%m-%d").date()
    except ValueError:
        # Fallback for a renamed file: use the first available Clock In date.
        for row in range(2, ws.max_row + 1):
            value = ws.cell(row, 4).value
            if isinstance(value, datetime):
                return value.date()
            if isinstance(value, date):
                return value
        raise ValueError(
            f"Cannot determine report date from filename '{source_path.name}' "
            "or from the Clock In column. Name the file YYYY-MM-DD.xlsx."
        )


def _copy_cell(source, target):
    target.value = source.value
    if source.has_style:
        target._style = copy(source._style)
    if source.number_format:
        target.number_format = source.number_format
    if source.alignment:
        target.alignment = copy(source.alignment)
    if source.protection:
        target.protection = copy(source.protection)
    if source.hyperlink:
        target._hyperlink = copy(source.hyperlink)
    if source.comment:
        target.comment = copy(source.comment)


def _create_employee_workbook(source_ws, records, output_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Time Clock Report"

    # Copy the header exactly, including formatting.
    for col in range(1, len(EXPECTED_HEADERS) + 1):
        _copy_cell(source_ws.cell(1, col), ws.cell(1, col))
        letter = get_column_letter(col)
        source_width = source_ws.column_dimensions[letter].width
        if source_width:
            ws.column_dimensions[letter].width = source_width
    ws.row_dimensions[1].height = source_ws.row_dimensions[1].height

    # Keep the same row appearance as the daily report, while writing fresh
    # formulas for row 2 (and subsequent rows if an employee has multiple rows).
    for new_row, source_row in enumerate(records, start=2):
        for col in range(1, len(EXPECTED_HEADERS) + 1):
            _copy_cell(source_ws.cell(source_row, col), ws.cell(new_row, col))
        if source_ws.row_dimensions[source_row].height:
            ws.row_dimensions[new_row].height = source_ws.row_dimensions[source_row].height

        ws.cell(new_row, 6, f'=IF(OR(D{new_row}="",E{new_row}=""),"",E{new_row}-D{new_row})')
        ws.cell(new_row, 7, f'=IF(F{new_row}="","",F{new_row}*24)')
        ws.cell(new_row, 4).number_format = source_ws.cell(source_row, 4).number_format or "yyyy-mm-dd hh:mm:ss"
        ws.cell(new_row, 5).number_format = source_ws.cell(source_row, 5).number_format or "yyyy-mm-dd hh:mm:ss"
        ws.cell(new_row, 6).number_format = source_ws.cell(source_row, 6).number_format or "[h]:mm:ss"
        ws.cell(new_row, 7).number_format = source_ws.cell(source_row, 7).number_format or "0.00"

    ws.freeze_panes = source_ws.freeze_panes or "A2"
    ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
    ws.auto_filter.ref = f"A1:J{max(1, len(records) + 1)}"
    ws.page_setup.orientation = source_ws.page_setup.orientation
    ws.page_setup.fitToWidth = source_ws.page_setup.fitToWidth
    ws.page_setup.fitToHeight = source_ws.page_setup.fitToHeight
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    set_auto_recalc(wb)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    atomic_save(wb, output_path)
    wb.close()


def generate_employee_reports(daily_file: Path, attendance_root: Path | None = None,
                              overwrite: bool = False):
    """Split one generated daily report into one styled workbook per employee."""
    daily_file = Path(daily_file).resolve()
    if not daily_file.exists():
        raise FileNotFoundError(f"Daily report not found: {daily_file}")

    source_wb = load_workbook(daily_file, data_only=False)
    if "Time Clock Report" not in source_wb.sheetnames:
        source_wb.close()
        raise ValueError("Input workbook must contain a 'Time Clock Report' worksheet.")
    source_ws = source_wb["Time Clock Report"]

    actual_headers = [source_ws.cell(1, col).value for col in range(1, 11)]
    if actual_headers != EXPECTED_HEADERS:
        source_wb.close()
        raise ValueError(
            "Daily report columns do not match the expected 10-column layout. "
            f"Found: {actual_headers}"
        )

    report_day = _report_date(daily_file, source_ws)
    month_folder = f"{report_day.month:02d}-{report_day.year}-employee-reports"
    root = Path(attendance_root) if attendance_root else daily_file.parent.parent
    output_dir = root / month_folder / report_day.isoformat()

    grouped = OrderedDict()
    for row in range(2, source_ws.max_row + 1):
        employee_name = str(source_ws.cell(row, 2).value or "").strip()
        employee_id = str(source_ws.cell(row, 3).value or "").strip()
        # Ignore empty rows and the explanatory placeholder used for no-record days.
        if not employee_name and not employee_id:
            continue
        if employee_name.startswith("No attendance records"):
            continue
        if not employee_name or not employee_id:
            raise ValueError(f"Row {row} has a missing Employee Name or Employee ID.")
        key = (employee_id, employee_name)
        grouped.setdefault(key, []).append(row)

    results = []
    for (employee_id, employee_name), source_rows in grouped.items():
        filename = (
            f"{_safe_filename(employee_name)}_{_safe_filename(employee_id)}_"
            f"{report_day.isoformat()}.xlsx"
        )
        output_path = output_dir / filename
        if output_path.exists() and not overwrite:
            results.append({"employee": employee_name, "status": "skipped-existing", "output": output_path})
            continue
        _create_employee_workbook(source_ws, source_rows, output_path)
        results.append({"employee": employee_name, "status": "written", "output": output_path,
                        "records": len(source_rows)})

    source_wb.close()
    return {
        "source": daily_file,
        "report_date": report_day.isoformat(),
        "employee_count": len(grouped),
        "record_count": sum(len(rows) for rows in grouped.values()),
        "output_folder": output_dir,
        "results": results,
    }


def _employee_id_from_cell(cell) -> str:
    value = cell.value
    if value is None:
        return ""
    if isinstance(value, int) and not isinstance(value, bool):
        number_format = cell.number_format or ""
        if number_format and set(number_format) == {"0"}:
            return str(value).zfill(len(number_format))
    return str(value).strip()


def _create_consolidated_employee_workbook(records, output_path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Time Clock Report"

    source_ws = records[0][0]
    for col in range(1, len(EXPECTED_HEADERS) + 1):
        _copy_cell(source_ws.cell(1, col), ws.cell(1, col))
        letter = get_column_letter(col)
        source_width = source_ws.column_dimensions[letter].width
        if source_width:
            ws.column_dimensions[letter].width = source_width
    ws.row_dimensions[1].height = source_ws.row_dimensions[1].height

    for new_row, (record_ws, source_row) in enumerate(records, start=2):
        for col in range(1, len(EXPECTED_HEADERS) + 1):
            _copy_cell(record_ws.cell(source_row, col), ws.cell(new_row, col))
        if record_ws.row_dimensions[source_row].height:
            ws.row_dimensions[new_row].height = record_ws.row_dimensions[source_row].height

        ws.cell(new_row, 6, f'=IF(OR(D{new_row}="",E{new_row}=""),"",E{new_row}-D{new_row})')
        ws.cell(new_row, 7, f'=IF(F{new_row}="","",F{new_row}*24)')
        ws.cell(new_row, 4).number_format = record_ws.cell(source_row, 4).number_format or "yyyy-mm-dd hh:mm:ss"
        ws.cell(new_row, 5).number_format = record_ws.cell(source_row, 5).number_format or "yyyy-mm-dd hh:mm:ss"
        ws.cell(new_row, 6).number_format = record_ws.cell(source_row, 6).number_format or "[h]:mm:ss"
        ws.cell(new_row, 7).number_format = record_ws.cell(source_row, 7).number_format or "0.00"

    ws.freeze_panes = source_ws.freeze_panes or "A2"
    ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
    ws.auto_filter.ref = f"A1:J{max(1, len(records) + 1)}"
    ws.page_setup.orientation = source_ws.page_setup.orientation
    ws.page_setup.fitToWidth = source_ws.page_setup.fitToWidth
    ws.page_setup.fitToHeight = source_ws.page_setup.fitToHeight
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    set_auto_recalc(wb)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    atomic_save(wb, output_path)
    wb.close()


def generate_consolidated_employee_report(
    attendance_root: Path,
    employee_id: str,
    year: int | None = None,
    month: int | None = None,
    overwrite: bool = False,
):
    """Consolidate one employee's rows from daily workbooks, optionally by month."""
    employee_id = str(employee_id).strip()
    if not employee_id:
        raise ValueError("Employee ID cannot be empty.")
    if (year is None) != (month is None):
        raise ValueError("Both year and month are required when filtering by month.")
    if month is not None and not 1 <= month <= 12:
        raise ValueError(f"Invalid reporting month: {month}.")

    attendance_root = Path(attendance_root)
    daily_folders = []
    for folder in attendance_root.glob("??-????-daily-reports"):
        match = re.fullmatch(r"(\d{2})-(\d{4})-daily-reports", folder.name)
        if not match:
            continue
        folder_month, folder_year = map(int, match.groups())
        if not 1 <= folder_month <= 12:
            continue
        if year is None or (folder_year == year and folder_month == month):
            daily_folders.append(folder)
    daily_folders.sort()

    if not daily_folders:
        scope = f"{year}-{month:02d}" if year is not None else "any month"
        raise FileNotFoundError(
            f"No daily report folders found for {scope} under: {attendance_root}"
        )
    daily_files = sorted(
        (path for folder in daily_folders for path in folder.glob("????-??-??.xlsx")),
        key=lambda path: path.stem,
    )
    if not daily_files:
        raise FileNotFoundError(
            f"No daily report workbooks found under: {attendance_root}"
        )

    employee_records = []
    source_workbooks = []
    try:
        for daily_file in daily_files:
            try:
                report_date = datetime.strptime(daily_file.stem, "%Y-%m-%d").date()
            except ValueError as exc:
                raise ValueError(
                    f"Daily report filename must use YYYY-MM-DD format: {daily_file.name}"
                ) from exc
            folder_match = re.fullmatch(
                r"(\d{2})-(\d{4})-daily-reports", daily_file.parent.name
            )
            folder_month, folder_year = map(int, folder_match.groups())
            if (
                report_date.year != folder_year
                or report_date.month != folder_month
                or (year is not None and (
                    report_date.year != year or report_date.month != month
                ))
            ):
                raise ValueError(
                    f"Daily report {daily_file.name} does not match its month folder."
                )

            source_wb = load_workbook(daily_file, data_only=False)
            source_workbooks.append(source_wb)
            if "Time Clock Report" not in source_wb.sheetnames:
                raise ValueError(
                    f"{daily_file.name}: worksheet 'Time Clock Report' is missing."
                )
            source_ws = source_wb["Time Clock Report"]
            actual_headers = [
                source_ws.cell(1, col).value
                for col in range(1, len(EXPECTED_HEADERS) + 1)
            ]
            if actual_headers != EXPECTED_HEADERS:
                raise ValueError(
                    f"{daily_file.name}: unexpected daily report headers: {actual_headers}"
                )

            for row in range(2, source_ws.max_row + 1):
                if _employee_id_from_cell(source_ws.cell(row, 3)) == employee_id:
                    employee_records.append((source_ws, row))

        if not employee_records:
            scope = f"{year}-{month:02d}" if year is not None else "any month"
            raise ValueError(
                f"No daily attendance records found for employee ID '{employee_id}' "
                f"in {scope}."
            )

        employee_name = str(employee_records[0][0].cell(employee_records[0][1], 2).value or "").strip()
        report_period = f"{year}-{month:02d}" if year is not None else "all-dates"
        if year is not None:
            output_dir = attendance_root / f"{month:02d}-{year}-employee-reports" / "consolidated"
        else:
            output_dir = attendance_root / "employee-reports" / "consolidated"
        filename = (
            f"{_safe_filename(employee_name)}_{_safe_filename(employee_id)}_"
            f"{report_period}.xlsx"
        )
        output_path = output_dir / filename
        if output_path.exists() and not overwrite:
            status = "skipped-existing"
        else:
            _create_consolidated_employee_workbook(employee_records, output_path)
            status = "written"

        return {
            "employee_id": employee_id,
            "employee_name": employee_name,
            "report_month": report_period,
            "daily_files_found": len(daily_files),
            "record_count": len(employee_records),
            "output": output_path,
            "status": status,
        }
    finally:
        for source_wb in source_workbooks:
            source_wb.close()


def main():
    parser = argparse.ArgumentParser(
        description="Split a generated daily attendance report into individual employee workbooks."
    )
    parser.add_argument("daily_file", help="Path to a daily report, e.g. attendance/12-2026-daily-reports/2026-12-03.xlsx")
    parser.add_argument("--output-root", help="Optional attendance root folder; defaults to the daily report's attendance folder.")
    overwrite_group = parser.add_mutually_exclusive_group()
    overwrite_group.add_argument(
        "--overwrite",
        dest="overwrite",
        action="store_true",
        help="Regenerate employee files that already exist.",
    )
    overwrite_group.add_argument(
        "--no-overwrite",
        dest="overwrite",
        action="store_false",
        help="Skip employee files that already exist (default).",
    )
    parser.set_defaults(overwrite=False)
    args = parser.parse_args()
    try:
        result = generate_employee_reports(
            Path(args.daily_file),
            Path(args.output_root) if args.output_root else None,
            overwrite=args.overwrite,
        )
    except FileNotFoundError as exc:
        print(f"File not found: {exc}", file=sys.stderr)
        return
    print(f"Source daily report: {result['source']}")
    print(f"Employees: {result['employee_count']}")
    print(f"Records: {result['record_count']}")
    print(f"Output folder: {result['output_folder']}")
    for item in result["results"]:
        if item["status"] == "skipped-existing":
            print(f"File already exists: {item['output']}")
        else:
            print(f"  {item['status']}: {item['output']}")


if __name__ == "__main__":
    main()
