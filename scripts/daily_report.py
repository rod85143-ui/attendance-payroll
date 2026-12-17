from __future__ import annotations

from collections import Counter
from datetime import datetime, timedelta, time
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
from scripts.audit_trail import log_source_parsed, log_error

DAILY_HEADERS = [
    "Department", "Employee Name", "Employee ID", "Clock In", "Clock Out",
    "Duration", "Duration Decimal", "Type", "Clock In Note", "Clock Out Note",
]

REMARKS_HEADERS = ["Employee Name", "Employee ID", "Remarks"]

# Shift definitions for auto-fill (matches inspection.py defaults)
SHIFT_1_START = time(19, 0)   # 7pm shift start
SHIFT_1_END = time(4, 0)      # 4am shift end (next day)
SHIFT_2_START = time(21, 0)   # 9pm shift start
SHIFT_2_END = time(6, 0)      # 6am shift end (next day)

SHIFT_1_NAME = "7pm–4am"
SHIFT_2_NAME = "9pm–6am"

DEFAULT_GRACE_MINUTES = 20


def _detect_shift_start(check_in: datetime) -> time | None:
    """Detect which shift start applies based on check-in time."""
    if not isinstance(check_in, datetime):
        return None
    t = check_in.time()
    # Shift 2 window: 20:00–23:00
    if time(20, 00) <= t <= time(23, 0):
        return SHIFT_2_START
    # Shift 1 window: 18:00–21:00
    if time(18, 0) <= t <= time(21, 00):
        return SHIFT_1_START
    # Fallback: closer to which nominal start?
    t_dt = datetime.combine(check_in.date(), t)
    d19 = abs((t_dt - datetime.combine(check_in.date(), SHIFT_1_START)).total_seconds())
    d21 = abs((t_dt - datetime.combine(check_in.date(), SHIFT_2_START)).total_seconds())
    return SHIFT_2_START if d21 < d19 else SHIFT_1_START


def _detect_shift_from_checkout(check_out: datetime) -> time | None:
    """Detect which shift applies based on check-out time (for auto-fill when check-in is missing)."""
    if not isinstance(check_out, datetime):
        return None
    t = check_out.time()
    # If checkout is early morning (before noon), it's likely a night shift
    if t < time(12, 0):
        # Checkout around 4am → Shift 1 (7pm-4am)
        # Checkout around 6am → Shift 2 (9pm-6am)
        if t <= time(5, 0):
            return SHIFT_1_START  # 7pm start → 4am end
        else:
            return SHIFT_2_START  # 9pm start → 6am end
    return None


def _auto_fill_missing_punch(record: dict) -> bool:
    """Auto-fill missing punch based on detected shift. Returns True if a punch was filled."""
    check_in = record.get("clock_in")
    check_out = record.get("clock_out")

    if check_in is None and check_out is not None:
        # Missing clock-in, detect shift from check-out
        shift_start = _detect_shift_from_checkout(check_out)
        if shift_start is not None:
            work_date = record.get("work_date")
            if work_date is None and isinstance(check_out, datetime):
                work_date = check_out.date()
            # Clock-in is the day BEFORE check-out (night shift spans midnight)
            clock_in_date = work_date - timedelta(days=1)
            record["clock_in"] = datetime.combine(clock_in_date, shift_start)
            record["clock_in_note"] = "Clock-in Missing - Adjusted by System"
            return True

    elif check_out is None and check_in is not None:
        # Missing clock-out, detect shift from check-in
        shift_start = _detect_shift_start(check_in)
        if shift_start is not None:
            work_date = record.get("work_date")
            if work_date is None and isinstance(check_in, datetime):
                work_date = check_in.date()
            # Determine shift end time based on shift start
            if shift_start == SHIFT_1_START:
                shift_end = SHIFT_1_END  # 4am
            else:
                shift_end = SHIFT_2_END  # 6am
            # Clock-out is next day
            checkout_date = work_date + timedelta(days=1)
            record["clock_out"] = datetime.combine(checkout_date, shift_end)
            record["clock_out_note"] = "Clock-out Missing - Adjusted by System"
            return True

    return False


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
                "type": "Work",  # type is hard-coded to "Work" for daily reports
                "clock_in_note": "",
                "clock_out_note": "",
                "work_date": work_date,
            })

    wb.close()
    log_source_parsed(
        source_file=str(source_path),
        records_count=len(all_records),
        issues=issues if issues else None,
    )
    return (year, month, start_date, end_date), all_records, issues, employee_sections


def copy_missing_punches(records, auto_fill=False):
    """Fill missing punches. If auto_fill=True, set missing side to expected shift time.
    Returns the count of punches that were filled."""
    filled_count = 0
    for record in records:
        check_in = record.get("clock_in")
        check_out = record.get("clock_out")

        if auto_fill:
            filled = _auto_fill_missing_punch(record)
            if filled:
                filled_count += 1
            else:
                # Fallback to original copy behavior if shift can't be detected
                if check_in is None and check_out is not None:
                    record["clock_in"] = check_out
                    record["clock_in_note"] = "Clock-in Missing"
                    filled_count += 1
                elif check_out is None and check_in is not None:
                    record["clock_out"] = check_in
                    record["clock_out_note"] = "Clock-out Missing"
                    filled_count += 1
        else:
            if check_in is None and check_out is not None:
                record["clock_in"] = check_out
                record["clock_in_note"] = "Clock-in Missing"
                filled_count += 1
            elif check_out is None and check_in is not None:
                record["clock_out"] = check_in
                record["clock_out_note"] = "Clock-out Missing"
                filled_count += 1
    return filled_count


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
    remarks_ws = wb.create_sheet("Remarks")

    for col, header in enumerate(DAILY_HEADERS, 1):
        cell = ws.cell(1, col, header)
        if not cell.has_style:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="D9EAF7")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, rec in enumerate(records, start=2):
        # Write Department (col A), Employee Name (col B), Employee ID (col C) - actual values from source
        ws.cell(idx, 1, rec["department"])
        ws.cell(idx, 2, rec["employee_name"])
        ws.cell(idx, 3, rec["employee_id"])
        
        # Clock In, Clock Out, Duration, Duration Decimal, Type, Notes
        ws.cell(idx, 4, rec["clock_in"])
        ws.cell(idx, 5, rec["clock_out"])
        ws.cell(idx, 6, f'=IF(OR(D{idx}="",E{idx}=""),"",E{idx}-D{idx})')
        ws.cell(idx, 7, f'=IF(F{idx}="","",F{idx}*24)')
        ws.cell(idx, 8, rec["type"])
        ws.cell(idx, 9, rec["clock_in_note"])
        ws.cell(idx, 10, rec["clock_out_note"])
        
        ws.cell(idx, 4).number_format = "yyyy-mm-dd hh:mm:ss"
        ws.cell(idx, 5).number_format = "yyyy-mm-dd hh:mm:ss"
        ws.cell(idx, 6).number_format = "[h]:mm:ss"
        ws.cell(idx, 7).number_format = "0.00"

    if not records:
        ws.cell(2, 1, "No attendance records for this date.")
    ws.auto_filter.ref = f"A1:J{max(1, len(records) + 1)}"

    for col, header in enumerate(REMARKS_HEADERS, 1):
        cell = remarks_ws.cell(1, col, header)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="D9EAF7")
        cell.alignment = Alignment(horizontal="center", vertical="center")

    remark_row = 2
    for record in records:
        remarks = record["clock_in_note"] or record["clock_out_note"]
        if not remarks or "Missing" not in remarks:
            continue
        # Employee Name in Remarks col A
        remarks_ws.cell(remark_row, 1, record["employee_name"])
        # Employee ID lookup formula in Remarks col B
        remarks_ws.cell(remark_row, 2, 
            f'=IFERROR(INDEX(\'Time Clock Report\'!$C$2:$C${len(records)+1}, '
            f'MATCH(TRIM(A{remark_row}), INDEX(TRIM(\'Time Clock Report\'!$B$2:$B${len(records)+1}), 0), 0)), "")')
        # Remarks in col C - show the adjusted note with system adjustment info
        remarks_ws.cell(remark_row, 3, remarks)
        remark_row += 1

    for col, width in enumerate((28, 18, 24), 1):
        remarks_ws.column_dimensions[get_column_letter(col)].width = width
    remarks_ws.freeze_panes = "A2"
    remarks_ws.sheet_view.showGridLines = False
    remarks_ws.auto_filter.ref = f"A1:C{max(1, remark_row - 1)}"
    set_auto_recalc(wb)
    atomic_save(wb, output_path)
    wb.close()


def _is_matching_generated_daily_file(path: Path, expected_records) -> bool:
    """Return True only when a workbook still matches this generator's output."""
    try:
        wb = load_workbook(path, data_only=False, read_only=True)
        if wb.sheetnames not in (
            ["Time Clock Report"],
            ["Time Clock Report", "Remarks"],
        ):
            wb.close()
            return False
        ws = wb["Time Clock Report"]
        headers = [ws.cell(1, col).value for col in range(1, len(DAILY_HEADERS) + 1)]
        if headers != DAILY_HEADERS:
            wb.close()
            return False

        if not expected_records:
            matches = ws.max_row == 2 and ws.cell(2, 1).value == "No attendance records for this date."
            if matches and "Remarks" in wb.sheetnames:
                remarks_ws = wb["Remarks"]
                matches = (
                    remarks_ws.max_row == 1
                    and [
                        remarks_ws.cell(1, col).value
                        for col in range(1, len(REMARKS_HEADERS) + 1)
                    ] == REMARKS_HEADERS
                )
            wb.close()
            return matches

        if ws.max_row != len(expected_records) + 1:
            wb.close()
            return False

        for row_idx, rec in enumerate(expected_records, start=2):
            expected = [
                rec["department"], rec["employee_name"], rec["employee_id"],
                rec["clock_in"], rec["clock_out"],
            ]
            actual = [ws.cell(row_idx, col).value for col in range(1, 6)]
            actual.extend(ws.cell(row_idx, col).value for col in range(8, 11))
            expected.extend([rec["type"], rec["clock_in_note"], rec["clock_out_note"]])
            # Excel/openpyxl may round-trip blank strings as None.
            actual = [None if value == "" else value for value in actual]
            expected = [None if value == "" else value for value in expected]
            if actual != expected:
                wb.close()
                return False
        if "Remarks" in wb.sheetnames:
            remarks_ws = wb["Remarks"]
            expected_remarks = [
                [
                    record["employee_name"],
                    record["employee_id"],
                    record["clock_in_note"] or record["clock_out_note"],
                ]
                for record in expected_records
                if record["clock_in_note"] and "Missing" in record["clock_in_note"]
                or record["clock_out_note"] and "Missing" in record["clock_out_note"]
            ]
            if remarks_ws.max_row != len(expected_remarks) + 1:
                wb.close()
                return False
            actual_remarks = [
                [remarks_ws.cell(row_idx, col).value for col in range(1, 4)]
                for row_idx in range(2, remarks_ws.max_row + 1)
            ]
            if actual_remarks != expected_remarks:
                wb.close()
                return False
        wb.close()
        return True
    except Exception:
        return False


def generate_daily_reports(source_path: Path, attendance_root: Path,
                           monthly_template_path: Path | None = None,
                           target_date: str | None = None,
                           duplicate_policy: str = "skip",
                           auto_fill: bool = False):
    period, records, issues, employees = parse_source_workbook(source_path)
    auto_filled_count = copy_missing_punches(records, auto_fill=auto_fill)
    year, month, start_date, end_date = period
    folder_name = f"{start_date.month:02d}-{year}-daily-reports"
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

    # Only dates with actual parsed attendance/status records are eligible.
    # Saturday and Sunday are non-working days and are always excluded.
    records_by_date = {}
    for record in records:
        records_by_date.setdefault(record["work_date"], []).append(record)

    results = []
    eligible_dates = set()
    for work_date in dates:
        daily_records = records_by_date.get(work_date, [])
        output_path = output_dir / f"{work_date.isoformat()}.xlsx"

        if work_date.weekday() >= 5:
            status = "skipped-weekend"
        elif not daily_records:
            status = "skipped-no-records"
        else:
            eligible_dates.add(work_date)
            if output_path.exists() and duplicate_policy == "skip":
                results.append((work_date.isoformat(), "skipped-existing", len(daily_records)))
                continue
            write_daily_workbook(daily_records, output_path, monthly_template_path)
            results.append((work_date.isoformat(), "written", len(daily_records)))
            continue

        # Remove only stale files that can be positively identified as outputs
        # of this generator. This cleans up prior empty placeholder reports and
        # reports created for weekends, without touching unrelated workbooks.
        if output_path.exists() and _is_matching_generated_daily_file(output_path, daily_records):
            output_path.unlink()
        results.append((work_date.isoformat(), status, len(daily_records)))

    return {
        "folder": output_dir,
        "period": f"{year}-{month:02d}",
        "employees": len(employees),
        "source_records": len(records),
        "results": results,
        "issues": issues,
        "auto_filled_count": auto_filled_count,
    }
