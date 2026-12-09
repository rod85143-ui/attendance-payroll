from __future__ import annotations

from collections import Counter
from datetime import datetime, timedelta
from pathlib import Path
import calendar
import logging
import re

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Border, Alignment
from openpyxl.utils import get_column_letter

from scripts.excel_utils import (
    atomic_save, copy_cell_style, copy_row_style, parse_month_from_header,
    parse_time_value, set_auto_recalc,
)

DAILY_HEADERS = [
    "Department", "Employee Name", "Employee ID", "Clock In", "Clock Out",
    "Duration", "Duration Decimal", "Type", "Clock In Note", "Clock Out Note",
]


def _first_value_after_label(ws, row: int, label: str, max_col: int = 32):
    for col in range(1, max_col + 1):
        if str(ws.cell(row, col).value or "").strip().casefold() == label.casefold():
            for next_col in range(col + 1, min(max_col, col + 7) + 1):
                value = ws.cell(row, next_col).value
                if value not in (None, ""):
                    return str(value).strip()
    return ""


def parse_source_workbook(source_path: Path):
    """Parse the monthly calendar-style input into one record per employee/date."""
    wb = load_workbook(source_path, data_only=True, read_only=False)
    ws = wb[wb.sheetnames[0]]

    year, month, start_date, end_date = parse_month_from_header(ws["A4"].value)
    all_records = []
    issues = []
    employee_sections = []

    for row in range(1, ws.max_row + 1):
        if str(ws.cell(row, 1).value or "").strip().casefold() != "person id":
            continue

        employee_id = _first_value_after_label(ws, row, "Person ID", ws.max_column)
        employee_name = _first_value_after_label(ws, row, "Employee Name", ws.max_column)
        department = _first_value_after_label(ws, row, "Department", ws.max_column)

        labels = {}
        date_header_row = None
        # Employee blocks are adjacent. Stop at the next "Person ID" row so
        # this employee can never inherit another employee's Check-in/Check-out
        # rows. A fixed row look-ahead (such as row + 15) can cross the block
        # boundary and silently assign the next person's shift to this person.
        for rr in range(row + 1, ws.max_row + 1):
            label = str(ws.cell(rr, 1).value or "").strip().casefold()
            if label == "person id":
                break
            if label == "date":
                date_header_row = rr
            elif label:
                labels[label] = rr

        if not employee_id or not employee_name:
            issues.append(f"Employee section at row {row}: missing employee ID or name.")
            continue
        if date_header_row is None:
            issues.append(f"{employee_name}: missing Date header row.")
            continue

        employee_sections.append((employee_id, employee_name, department, row))
        checkin_row = labels.get("check-in1")
        checkout_row = labels.get("check-out1")
        status_row = labels.get("status")

        if checkin_row is None or checkout_row is None:
            issues.append(f"{employee_name}: missing Check-in1 or Check-out1 row.")
            continue

        day_to_col = {}
        for col in range(2, ws.max_column + 1):
            day_value = ws.cell(date_header_row, col).value
            try:
                day_num = int(str(day_value).strip())
            except (TypeError, ValueError):
                continue
            if 1 <= day_num <= calendar.monthrange(year, month)[1]:
                day_to_col[day_num] = col

        for day_num in range(1, calendar.monthrange(year, month)[1] + 1):
            col = day_to_col.get(day_num)
            if col is None:
                continue
            work_date = datetime(year, month, day_num).date()
            checkin_raw = ws.cell(checkin_row, col).value
            checkout_raw = ws.cell(checkout_row, col).value
            status_raw = ws.cell(status_row, col).value if status_row else None

            try:
                checkin_time = parse_time_value(checkin_raw)
                checkout_time = parse_time_value(checkout_raw)
            except ValueError as exc:
                issues.append(f"{employee_name} {work_date}: {exc}")
                checkin_time = checkout_time = None

            status = "" if status_raw is None else str(status_raw).strip()
            # Keep meaningful attendance/status-only days (e.g. absence/leave).
            # A dash with no time is treated as no record.
            if checkin_time is None and checkout_time is None and status in ("", "-"):
                continue

            clock_in = datetime.combine(work_date, checkin_time) if checkin_time else None
            clock_out = datetime.combine(work_date, checkout_time) if checkout_time else None
            if clock_in and clock_out and clock_out <= clock_in:
                clock_out += timedelta(days=1)

            all_records.append({
                "department": department,
                "employee_name": employee_name,
                "employee_id": employee_id,
                "clock_in": clock_in,
                "clock_out": clock_out,
                "type": status,  # preserve raw source status; meanings not supplied
                "clock_in_note": "",
                "clock_out_note": "",
                "work_date": work_date,
            })

    wb.close()
    return (year, month, start_date, end_date), all_records, issues, employee_sections


def _style_daily_sheet(ws, monthly_template_path: Path | None):
    """Use monthly Time Clock Report's visual styling as the daily style reference."""
    if monthly_template_path and Path(monthly_template_path).exists():
        twb = load_workbook(monthly_template_path)
        if "Time Clock Report" in twb.sheetnames:
            src = twb["Time Clock Report"]
            # Header row and first data row styles; map A:J directly.
            for col in range(1, 11):
                copy_cell_style(src.cell(1, col), ws.cell(1, col))
                copy_cell_style(src.cell(3, col), ws.cell(2, col))
                letter = get_column_letter(col)
                if src.column_dimensions[letter].width:
                    ws.column_dimensions[letter].width = src.column_dimensions[letter].width
            ws.row_dimensions[1].height = src.row_dimensions[1].height
            ws.row_dimensions[2].height = src.row_dimensions[3].height
        twb.close()

    # Daily schema uses 10 columns. Keep readable widths where the template
    # does not define a matching width.
    defaults = [18, 27, 15, 22, 22, 14, 17, 16, 22, 22]
    for col, width in enumerate(defaults, 1):
        letter = get_column_letter(col)
        if not ws.column_dimensions[letter].width:
            ws.column_dimensions[letter].width = width
    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def write_daily_workbook(records, output_path: Path, monthly_template_path=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Time Clock Report"
    _style_daily_sheet(ws, monthly_template_path)

    for col, header in enumerate(DAILY_HEADERS, 1):
        cell = ws.cell(1, col, header)
        if not cell.has_style:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9EAF7")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, rec in enumerate(records, start=2):
        values = [
            rec["department"], rec["employee_name"], rec["employee_id"],
            rec["clock_in"], rec["clock_out"], None, None, rec["type"],
            rec["clock_in_note"], rec["clock_out_note"],
        ]
        for col, value in enumerate(values, 1):
            ws.cell(idx, col, value)
        ws.cell(idx, 6, f'=IF(OR(D{idx}="",E{idx}=""),"",E{idx}-D{idx})')
        ws.cell(idx, 7, f'=IF(F{idx}="","",F{idx}*24)')
        ws.cell(idx, 4).number_format = "yyyy-mm-dd hh:mm:ss"
        ws.cell(idx, 5).number_format = "yyyy-mm-dd hh:mm:ss"
        ws.cell(idx, 6).number_format = "[h]:mm:ss"
        ws.cell(idx, 7).number_format = "0.00"

    if not records:
        ws.cell(2, 1, "No attendance records for this date.")
    ws.auto_filter.ref = f"A1:J{max(1, len(records) + 1)}"
    set_auto_recalc(wb)
    atomic_save(wb, output_path)
    wb.close()


def generate_daily_reports(source_path: Path, attendance_root: Path,
                           monthly_template_path: Path | None = None,
                           target_date: str | None = None,
                           duplicate_policy: str = "skip"):
    period, records, issues, employees = parse_source_workbook(source_path)
    year, month, start_date, end_date = period
    folder_name = f"{start_date.strftime('%b').lower()}-{year}-daily-reports"
    output_dir = Path(attendance_root) / folder_name
    output_dir.mkdir(parents=True, exist_ok=True)

    if duplicate_policy not in {"skip", "update", "replace"}:
        raise ValueError("DAILY_DUPLICATE_POLICY must be skip, update, or replace.")

    if target_date:
        selected = datetime.strptime(target_date, "%Y-%m-%d").date()
        if selected.year != year or selected.month != month:
            raise ValueError(f"Target date {target_date} is outside source month {year}-{month:02d}.")
        dates = [selected]
    else:
        dates = [start_date + timedelta(days=i) for i in range((end_date - start_date).days + 1)]

    results = []
    for work_date in dates:
        daily_records = [r for r in records if r["work_date"] == work_date]
        output_path = output_dir / f"{work_date.isoformat()}.xlsx"
        if output_path.exists() and duplicate_policy == "skip":
            results.append((work_date.isoformat(), "skipped-existing", len(daily_records)))
            continue
        write_daily_workbook(daily_records, output_path, monthly_template_path)
        results.append((work_date.isoformat(), "written", len(daily_records)))

    return {
        "folder": output_dir,
        "period": f"{year}-{month:02d}",
        "employees": len(employees),
        "source_records": len(records),
        "results": results,
        "issues": issues,
    }
