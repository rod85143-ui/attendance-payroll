from __future__ import annotations

from collections import defaultdict
from copy import copy
from datetime import datetime, date, time, timedelta
from pathlib import Path
import logging
import re

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from scripts.excel_utils import atomic_save, copy_row_style, set_auto_recalc
from config.config import ATTENDANCE_DIR, DEFAULT_GRACE_MINUTES, EMPLOYEE_SHIFTS_FILE
from scripts.audit_trail import log_action

DAILY_HEADERS = [
    "Department", "Employee Name", "Employee ID", "Clock In", "Clock Out",
    "Duration", "Duration Decimal", "Type", "Clock In Note", "Clock Out Note",
]

logger = logging.getLogger(__name__)

# Shift definitions for late detection (matches inspection.py defaults)
SHIFT_1_START = time(19, 0)   # 7pm shift
SHIFT_1_END = time(4, 0)      # 4am shift end (next day)
SHIFT_2_START = time(21, 0)   # 9pm shift
SHIFT_2_END = time(6, 0)      # 6am shift end (next day)
SHIFT_1_NAME = "7pm–4am"
SHIFT_2_NAME = "9pm–6am"
DEFAULT_GRACE_MINUTES = 15

REPORT_TYPE_ALL = "all"
REPORT_TYPE_LATE = "late"
REPORT_TYPE_ABSENT = "absent"

VALID_REPORT_TYPES = {REPORT_TYPE_ALL, REPORT_TYPE_LATE, REPORT_TYPE_ABSENT}


def _read_daily_file(path: Path, file_date: date, expected_year: int, expected_month: int):
    """Read a single daily report file, same logic as monthly_report."""
    wb = load_workbook(path, data_only=True, read_only=False)
    if "Time Clock Report" not in wb.sheetnames:
        wb.close()
        raise ValueError(f"{path.name}: worksheet 'Time Clock Report' is missing.")
    ws = wb["Time Clock Report"]
    headers = [ws.cell(1, c).value for c in range(1, 11)]
    if headers != DAILY_HEADERS:
        wb.close()
        raise ValueError(f"{path.name}: unexpected daily report headers: {headers}")

    # Formula evaluators for Department and Employee ID (match write_daily_workbook)
    def compute_department(emp_name: str) -> str:
        if not emp_name:
            return ""
        if emp_name in ("Muhammad Ameen Iqbal", "Wajahat Nadeem"):
            return "Dispatching"
        if emp_name in ("Muhammad Abdullah Qureshi", "Noor Hassan"):
            return "AI & Revenue Operations"
        return "Sales"

    def compute_employee_id(dept: str, emp_name: str) -> str:
        if not dept or not emp_name:
            return ""
        dept = dept.strip()
        emp_name = emp_name.strip()
        if dept == "Dispatching" and emp_name == "Muhammad Ameen Iqbal":
            return "PBS-DSP-001"
        if dept == "AI & Revenue Operations" and emp_name == "Muhammad Abdullah Qureshi":
            return "PBS-OPS-001"
        if dept == "Dispatching" and emp_name == "Wajahat Nadeem":
            return "PBS-DSP-002"
        if dept == "Sales" and emp_name == "Rafay Sheikh":
            return "PBS-SLS-008"
        if dept == "Sales" and emp_name == "Sheryar":
            return "PBS-SLS-010"
        if dept == "Sales" and emp_name == "Noman":
            return "PBS-SLS-011"
        if dept == "Sales" and emp_name == "Nabeel Tariq":
            return "PBS-SLS-012"
        if dept == "AI & Revenue Operations" and emp_name == "Noor Hassan":
            return "PBS-OPS-013"
        if dept == "Sales" and emp_name == "Syed Muhammad Khizer Rizvi":
            return "PBS-SLS-014"
        return "NOT FOUND"

    records = []
    for row in range(2, ws.max_row + 1):
        name = ws.cell(row, 2).value
        emp_id = ws.cell(row, 3).value
        clock_in = ws.cell(row, 4).value
        clock_out = ws.cell(row, 5).value
        typ = ws.cell(row, 8).value
        if not any(ws.cell(row, c).value not in (None, "") for c in range(1, 11)):
            continue
        if not name and not emp_id:
            continue

        # If formula cells return None (uncalculated), compute from employee name
        if emp_id is None and name:
            dept = compute_department(name)
            emp_id = compute_employee_id(dept, name)
        dept_val = ws.cell(row, 1).value
        if dept_val is None and name:
            dept_val = compute_department(name)

        # Use the file's date as work_date (not derived from clock_in/clock_out),
        # because night shifts span midnight — clock-in may be on the previous day.
        work_date = file_date

        if work_date.year != expected_year or work_date.month != expected_month:
            raise ValueError(f"{path.name}: contains a record outside {expected_year}-{expected_month:02d}.")

        if work_date.weekday() >= 5 and not (clock_in or clock_out):
            continue

        records.append({
            "department": dept_val,
            "employee_name": name,
            "employee_id": emp_id,
            "clock_in": clock_in,
            "clock_out": clock_out,
            "type": typ,
            "clock_in_note": ws.cell(row, 9).value,
            "clock_out_note": ws.cell(row, 10).value,
            "work_date": work_date,
        })
    wb.close()
    return records


def get_week_dates(target_date: date) -> tuple[date, date]:
    """Return (monday, friday) for the week containing target_date."""
    monday = target_date - timedelta(days=target_date.weekday())
    friday = monday + timedelta(days=4)
    return monday, friday


def _detect_shift_start(check_in: datetime) -> time | None:
    """Detect which shift start applies based on check-in time, matching inspection.py logic."""
    if not isinstance(check_in, datetime):
        return None
    t = check_in.time()
    # Shift 2 window: 20:30–23:00
    if time(20, 30) <= t <= time(23, 0):
        return SHIFT_2_START
    # Shift 1 window: 18:00–20:30
    if time(18, 0) <= t <= time(20, 30):
        return SHIFT_1_START
    # Fallback: closer to which nominal start?
    t_dt = datetime.combine(check_in.date(), t)
    d19 = abs((t_dt - datetime.combine(check_in.date(), SHIFT_1_START)).total_seconds())
    d21 = abs((t_dt - datetime.combine(check_in.date(), SHIFT_2_START)).total_seconds())
    return SHIFT_2_START if d21 < d19 else SHIFT_1_START


def _is_late(rec: dict, grace_minutes: int = DEFAULT_GRACE_MINUTES) -> bool:
    """Return True if the employee clocked in after shift start + grace period."""
    clock_in = rec.get("clock_in")
    if not isinstance(clock_in, datetime):
        return False
    shift_start = _detect_shift_start(clock_in)
    if shift_start is None:
        return False
    expected = datetime.combine(clock_in.date(), shift_start)
    delta = clock_in - expected
    minutes = int(delta.total_seconds() // 60)
    return minutes > grace_minutes


def _is_absent(rec: dict) -> bool:
    """Return True if the employee is missing clock-in or clock-out."""
    return rec.get("clock_in") is None or rec.get("clock_out") is None


def _filter_records_by_type(
    records: list[dict], report_type: str, grace_minutes: int = DEFAULT_GRACE_MINUTES
) -> list[dict]:
    """Filter records based on report type."""
    if report_type == REPORT_TYPE_ALL:
        return records
    if report_type == REPORT_TYPE_LATE:
        return [r for r in records if _is_late(r, grace_minutes)]
    if report_type == REPORT_TYPE_ABSENT:
        return [r for r in records if _is_absent(r)]
    raise ValueError(f"Invalid report_type: {report_type}. Must be one of {VALID_REPORT_TYPES}")


def collect_weekly_records(attendance_root: Path, monday: date, friday: date, force=False):
    """Collect records from daily files for Mon-Fri of the given week.
    
    Handles weeks that span two months by checking both month folders.
    If force=True, missing daily files/folder won't raise an error - just skip them.
    """
    records, issues = [], []
    daily_files_used = []

    # Determine which months are involved in this week
    months_to_check = set()
    current = monday
    while current <= friday:
        months_to_check.add((current.year, current.month))
        current += timedelta(days=1)

    # Collect files from all relevant month folders
    all_files = []
    for year, month in months_to_check:
        folder = attendance_root / f"{month:02d}-{year}-daily-reports"
        if folder.exists():
            all_files.extend(sorted(folder.glob("????-??-??.xlsx")))

    if not all_files:
        if force:
            issues.append(f"No daily files found in any month folder for week {monday} to {friday}")
        else:
            raise FileNotFoundError(f"No daily files found for week {monday} to {friday}")

    for path in all_files:
        try:
            match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", path.stem)
            if not match:
                continue
            file_date = date(*map(int, match.groups()))

            if file_date < monday or file_date > friday:
                continue
            if file_date.weekday() >= 5:
                continue

            daily_files_used.append(path)
            # Use the file's actual date as work_date for all records in the file
            file_records = _read_daily_file(path, file_date, file_date.year, file_date.month)
            records.extend(file_records)
        except Exception as exc:
            issues.append(f"{path.name}: {exc}")

    # Check for missing weekdays (Mon-Fri)
    expected_dates = [monday + timedelta(days=i) for i in range(5)]
    found_dates = {date(*map(int, re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", p.stem).groups())) for p in daily_files_used}
    missing_dates = [d for d in expected_dates if d not in found_dates]
    if missing_dates:
        missing_str = ", ".join(d.isoformat() for d in missing_dates)
        if force:
            issues.append(f"Missing daily files for: {missing_str} (skipped)")
        else:
            issues.append(f"Missing daily files for: {missing_str}")

    seen = set()
    unique = []
    for rec in records:
        key = (
            str(rec["employee_id"] or "").strip(),
            rec["work_date"],
            rec["clock_in"],
            rec["clock_out"],
            str(rec["type"] or "").strip(),
        )
        if key in seen:
            issues.append(
                f"Duplicate skipped: {rec['employee_name']} ({rec['employee_id']}) on {rec['work_date']}"
            )
            continue
        seen.add(key)
        unique.append(rec)

    unique.sort(key=lambda r: (
        r["work_date"],
        str(r["employee_name"] or "").casefold(),
        r["clock_in"] or datetime.combine(r["work_date"], datetime.min.time()),
    ))
    return unique, issues, daily_files_used


def _copy_payroll_input_values(old_ws):
    preserved = {}
    if not old_ws:
        return preserved
    for row in range(3, old_ws.max_row + 1):
        name = old_ws.cell(row, 1).value
        if name and str(name).strip().casefold() != "total":
            preserved[str(name).strip()] = {
                "C": old_ws.cell(row, 3).value,
                "D": old_ws.cell(row, 4).value,
                "E": old_ws.cell(row, 5).value,
                "J": old_ws.cell(row, 10).value,
                "K": old_ws.cell(row, 11).value,
            }
    return preserved


def _copy_template_record_style(ws, row: int, template_row: int = 3):
    copy_row_style(ws, template_row, row, 12)


def _populate_payroll(ws, records, attendance_last_row):
    preserved = _copy_payroll_input_values(ws)
    if ws.max_column > 11:
        ws.delete_cols(12, ws.max_column - 11)
    for merged in list(ws.merged_cells.ranges):
        if str(merged) != "A1:K1":
            ws.unmerge_cells(str(merged))
    if "A1:K1" not in {str(x) for x in ws.merged_cells.ranges}:
        ws.merge_cells("A1:K1")

    employees = {str(rec["employee_name"]).strip() for rec in records if rec["employee_name"]}
    for row in range(3, ws.max_row + 1):
        for col in range(1, 12):
            ws.cell(row, col).value = None

    names = sorted(employees, key=str.casefold)
    first_emp_row = 3
    for index, name in enumerate(names):
        row = first_emp_row + index
        copy_row_style(ws, 3, row, 11)
        ws.cell(row, 1, name)
        ws.cell(row, 2, f"=SUMIF('Time Clock Report'!$B$2:$B${attendance_last_row},'Payroll Summary'!A{row},'Time Clock Report'!$G$2:$G${attendance_last_row})")
        old = preserved.get(name, {})
        ws.cell(row, 3, old.get("C"))
        ws.cell(row, 4, old.get("D"))
        ws.cell(row, 5, old.get("E"))
        ws.cell(row, 6, f"=B{row}*C{row}-D{row}+E{row}")
        ws.cell(row, 7, f"=SUM(F{row})")
        ws.cell(row, 8, "=0")
        ws.cell(row, 9, f"=SUM(G{row}:H{row})")
        ws.cell(row, 10, old.get("J", "Direct"))
        ws.cell(row, 11, old.get("K", "-"))

    total_row = first_emp_row + len(names)
    copy_row_style(ws, min(10, ws.max_row), total_row, 11)
    for col in (1, 2, 10, 11):
        ws.cell(total_row, col).fill = copy(ws["A2"].fill)
    ws.cell(total_row, 1, "Total")
    for col in (2, 4, 5, 6, 7, 8, 9):
        letter = get_column_letter(col)
        ws.cell(total_row, col, f"=SUM({letter}{first_emp_row}:{letter}{total_row-1})" if names else "=0")
    ws.auto_filter.ref = f"A2:K{max(total_row-1, 2)}"
    ws.freeze_panes = "B3"

    if ws.max_row > total_row:
        ws.delete_rows(total_row + 1, ws.max_row - total_row)
    return total_row


def _populate_time_clock(ws, records, company_default="", user_login_default=""):
    """Write one contiguous section per employee, followed by that employee's subtotals.
    Identical to monthly_report._populate_time_clock."""
    for row in range(2, ws.max_row + 1):
        for col in range(1, 13):
            ws.cell(row, col).value = None

    grouped = defaultdict(list)
    employee_meta = {}
    for rec in records:
        name = str(rec["employee_name"] or "").strip()
        if not name:
            continue
        key = str(rec["employee_id"] or "").strip() or name.casefold()
        grouped[key].append(rec)
        employee_meta[key] = name

    ordered_keys = sorted(grouped, key=lambda k: employee_meta[k].casefold())
    current_row = 2
    all_data_rows = []

    for key in ordered_keys:
        employee_records = sorted(
            grouped[key],
            key=lambda r: (r["work_date"], r["clock_in"] or datetime.combine(r["work_date"], datetime.min.time())),
        )
        employee_name = employee_meta[key]
        copy_row_style(ws, 2, current_row, 12)
        ws.cell(current_row, 1, f"Sales Person: {employee_name}")
        current_row += 1

        first_data_row = current_row
        for rec in employee_records:
            _copy_template_record_style(ws, current_row, 3)
            vals = [
                rec["department"], rec["employee_name"], rec["employee_id"],
                rec["clock_in"], rec["clock_out"], None, None,
                rec["work_date"].strftime("%A"), rec["type"],
                rec["clock_in_note"], rec["clock_out_note"], user_login_default or None,
            ]
            for col, value in enumerate(vals, 1):
                ws.cell(current_row, col, value)
            ws.cell(current_row, 6, f'=IF(OR(D{current_row}="",E{current_row}=""),"",E{current_row}-D{current_row})')
            ws.cell(current_row, 7, f'=IF(F{current_row}="","",F{current_row}*24)')
            ws.cell(current_row, 4).number_format = "yyyy-mm-dd hh:mm:ss"
            ws.cell(current_row, 5).number_format = "yyyy-mm-dd hh:mm:ss"
            ws.cell(current_row, 6).number_format = "[h]:mm:ss"
            ws.cell(current_row, 7).number_format = "0.00"
            all_data_rows.append(current_row)
            current_row += 1

        last_data_row = current_row - 1
        subtotal_template_row = 93 if ws.max_row >= 93 else 3
        copy_row_style(ws, subtotal_template_row, current_row, 12)
        ws.cell(current_row, 6, f"=SUBTOTAL(9,F{first_data_row}:F{last_data_row})")
        ws.cell(current_row, 7, f"=SUBTOTAL(9,G{first_data_row}:G{last_data_row})")
        ws.cell(current_row, 6).number_format = "[h]:mm:ss"
        ws.cell(current_row, 7).number_format = "0.00"
        current_row += 1

    grand_total_row = current_row
    grand_total_template_row = 163 if ws.max_row >= 163 else 3
    copy_row_style(ws, grand_total_template_row, grand_total_row, 12)
    if all_data_rows:
        ws.cell(grand_total_row, 6, f"=SUBTOTAL(9,F2:F{grand_total_row-1})")
        ws.cell(grand_total_row, 7, f"=SUBTOTAL(9,G2:G{grand_total_row-1})")
    else:
        ws.cell(grand_total_row, 6, "=0")
        ws.cell(grand_total_row, 7, "=0")
    ws.cell(grand_total_row, 6).number_format = "[h]:mm:ss"
    ws.cell(grand_total_row, 7).number_format = "0.00"
    ws.cell(1, 1, "Department")
    ws.auto_filter.ref = f"A1:L{grand_total_row}"
    ws.freeze_panes = "A2"

    trailing_rows = ws.max_row - grand_total_row
    if trailing_rows > 0:
        ws.delete_rows(grand_total_row + 1, trailing_rows)
    for row_idx in list(ws.row_dimensions):
        if row_idx > grand_total_row:
            del ws.row_dimensions[row_idx]

    return grand_total_row, all_data_rows


def generate_weekly_report(target_date: date, attendance_root: Path,
                            template_path: Path, output_dir: Path,
                            allow_overwrite=False, company_default="", user_login_default="",
                            force=False, report_type=REPORT_TYPE_ALL):
    """Generate a weekly report (Mon-Fri) for the week containing target_date."""
    monday, friday = get_week_dates(target_date)
    year, month = monday.year, monday.month

    if report_type not in VALID_REPORT_TYPES:
        raise ValueError(f"Invalid report_type: {report_type}. Must be one of {VALID_REPORT_TYPES}")

    records, issues, daily_files = collect_weekly_records(attendance_root, monday, friday, force=force)

    # Filter records based on report type
    filtered_records = _filter_records_by_type(records, report_type)

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)

    week_num = monday.isocalendar()[1]

    # Output filename reflects report type
    if report_type == REPORT_TYPE_ALL:
        output_path = output_dir / f"{year}-W{week_num:02d}-weekly-report.xlsx"
        report_label = "WEEKLY TIME CLOCK REPORT"
    elif report_type == REPORT_TYPE_LATE:
        output_path = output_dir / f"{year}-W{week_num:02d}-weekly-late-report.xlsx"
        report_label = "WEEKLY LATE REPORT"
    else:
        output_path = output_dir / f"{year}-W{week_num:02d}-weekly-absent-report.xlsx"
        report_label = "WEEKLY TIME CLOCK REPORT — ABSENTEES"

    if output_path.exists() and not allow_overwrite:
        raise FileExistsError(
            f"Weekly output already exists: {output_path}. Set allow_overwrite=True to replace it."
        )

    if not Path(template_path).exists():
        raise FileNotFoundError(f"Template not found: {template_path}")

    wb = load_workbook(template_path)
    if "Time Clock Report" not in wb.sheetnames:
        wb.close()
        raise ValueError("Template must contain a 'Time Clock Report' worksheet.")

    time_ws = wb["Time Clock Report"]

    if report_type == REPORT_TYPE_LATE:
        attendance_last_row, data_rows, remarks_data = _populate_late_report(
            time_ws, filtered_records, records, monday, friday,
            target_date.year, target_date.month,
        )
    else:
        attendance_last_row, data_rows = _populate_time_clock(
            time_ws, filtered_records, company_default, user_login_default
        )

    time_ws["A1"] = f"{report_label} — {monday.isoformat()} to {friday.isoformat()}"

    # Populate Payroll Summary sheet (second sheet, same as monthly report) —
    # skip for late reports, which use Remarks sheet instead.
    if report_type != REPORT_TYPE_LATE and "Payroll Summary" in wb.sheetnames:
        payroll_ws = wb["Payroll Summary"]
        payroll_total_row = _populate_payroll(payroll_ws, filtered_records, attendance_last_row)
        payroll_ws["A1"] = f"EMPLOYEES PAYROLL SUMMARY — {year}-{month:02d}"
    elif report_type == REPORT_TYPE_LATE:
        # Create Remarks sheet for late reports and remove Payroll Summary if present
        if "Payroll Summary" in wb.sheetnames:
            del wb["Payroll Summary"]
        if "Remarks" not in wb.sheetnames:
            wb.create_sheet("Remarks")
        remarks_ws = wb["Remarks"]
        _populate_remarks_sheet(remarks_ws, remarks_data, monday, friday)
        payroll_total_row = None
    else:
        payroll_total_row = None

    set_auto_recalc(wb)
    atomic_save(wb, output_path)
    wb.close()

    return {
        "output": output_path,
        "week_start": monday,
        "week_end": friday,
        "daily_files_found": len(daily_files),
        "records": len(filtered_records),
        "total_records": len(records),
        "employees": len({r["employee_id"] for r in filtered_records}),
        "attendance_last_row": attendance_last_row,
        "payroll_total_row": payroll_total_row,
        "issues": issues,
        "report_type": report_type,
    }


def load_monthly_late_counts(year: int, month: int, attendance_root: Path = ATTENDANCE_DIR) -> dict:
    """Load emp_late.json and return dict with both id-based and name-based lookups.
    
    Returns all lates for the given month (cumulative till month end).
    
    Returns:
        {
            "by_id": {emp_id: count},
            "by_name": {employee_name: count}
        }
    """
    emp_late_file = attendance_root / "emp_late.json"
    if not emp_late_file.exists():
        return {"by_id": {}, "by_name": {}}
    try:
        import json
        data = json.loads(emp_late_file.read_text(encoding="utf-8"))
        employees = data.get("employees", {})
        prefix = f"{year:04d}-{month:02d}-"
        by_id = {}
        by_name = {}
        for emp_id, emp_data in employees.items():
            lates = emp_data.get("lates", [])
            month_lates = [e for e in lates if str(e.get("date", "")).startswith(prefix)]
            if month_lates:
                count = len(month_lates)
                by_id[emp_id] = count
                name = str(emp_data.get("name", "")).strip()
                if name:
                    by_name[name] = count
        return {"by_id": by_id, "by_name": by_name}
    except (json.JSONDecodeError, OSError):
        return {"by_id": {}, "by_name": {}}


def load_employee_shifts() -> dict[str, dict]:
    """Load employee shift mappings from employee_shifts.json."""
    if not EMPLOYEE_SHIFTS_FILE.exists():
        return {}
    try:
        import json
        data = json.loads(EMPLOYEE_SHIFTS_FILE.read_text(encoding="utf-8"))
        return data
    except (json.JSONDecodeError, OSError):
        return {}


def _compute_minutes_late(check_in, employee_shift: str, grace_minutes: int = DEFAULT_GRACE_MINUTES) -> int:
    """Compute minutes late based on check-in time vs expected shift start from employee's assigned shift."""
    if not employee_shift:
        return 0
    # Normalize check_in to a time object
    if isinstance(check_in, datetime):
        check_in_time = check_in.time()
    elif isinstance(check_in, time):
        check_in_time = check_in
    elif isinstance(check_in, str):
        try:
            check_in_time = datetime.strptime(str(check_in), "%H:%M:%S").time()
        except ValueError:
            try:
                check_in_time = datetime.strptime(str(check_in), "%H:%M").time()
            except ValueError:
                return 0
    else:
        return 0

    shift_start_map = {
        "7pm–4am": time(19, 0),
        "9pm–6am": time(21, 0),
    }
    shift_start = shift_start_map.get(employee_shift)
    if shift_start is None:
        return 0
    # Use the check_in's date if available, otherwise today
    if isinstance(check_in, datetime):
        expected = datetime.combine(check_in.date(), shift_start)
        delta = check_in - expected
    else:
        # No date info, assume same day
        expected = datetime.combine(date.today(), shift_start)
        check_in_dt = datetime.combine(date.today(), check_in_time)
        delta = check_in_dt - expected
    minutes = int(delta.total_seconds() // 60)
    return max(0, minutes)


def _populate_late_report(
    ws, late_records: list[dict], all_records: list[dict], monday: date, friday: date, year: int, month: int,
    grace_minutes: int = DEFAULT_GRACE_MINUTES,
):
    """Populate Time Clock Report sheet with late comers format.

    Columns: Date, Department, Employee Name, Employee ID, Expected Start,
    Actual Clock-in, Minutes Late, Minutes After Grace, Shift,
    Total Late, Total Late This Month, Average Late in Minutes.
    """
    LATE_HEADERS = [
        "Date", "Department", "Employee Name", "Employee ID", "Expected Start",
        "Actual Clock-in", "Minutes Late", "Minutes After Grace", "Shift",
        "Total Late", "Total Late This Month", "Average Late in Minutes",
    ]

    # Clear the sheet completely (values and styles)
    max_row = ws.max_row
    max_col = ws.max_column
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row, col)
            cell.value = None
            cell.fill = PatternFill()
            cell.font = Font()
            cell.border = Border()
            cell.alignment = Alignment()
            cell.number_format = "General"

    # Write title - merged across all columns
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(LATE_HEADERS))
    title_cell = ws.cell(1, 1, f"WEEKLY LATE REPORT — {monday.isoformat()} to {friday.isoformat()}")
    title_cell.font = Font(bold=True, size=12)
    title_cell.fill = PatternFill("solid", fgColor="1E3A8A")
    title_cell.font = Font(bold=True, size=12, color="FFFFFF")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    # Write headers
    for col, header in enumerate(LATE_HEADERS, 1):
        cell = ws.cell(2, col, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E3A8A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )

    # Load monthly late counts (supports both ID and name lookups)
    monthly_lates = load_monthly_late_counts(year, month)
    by_id = monthly_lates.get("by_id", {})
    by_name = monthly_lates.get("by_name", {})

    # Load employee shifts from config
    employee_shifts = load_employee_shifts()

    # Build a name-to-shift lookup as fallback (records may have PBS-prefixed IDs)
    employee_shifts_by_name = {}
    for emp_id, info in employee_shifts.items():
        name = str(info.get("name", "")).strip()
        if name:
            employee_shifts_by_name[name.casefold()] = info

    # Sort late records globally by date (early to late), then by employee name
    sorted_late_records = sorted(
        late_records,
        key=lambda r: (
            r.get("work_date") or date.min,
            str(r["employee_name"] or "").strip().casefold(),
        ),
    )

    # Sort all records for complete employee list in Remarks sheet
    sorted_all_records = sorted(
        all_records,
        key=lambda r: (
            r.get("work_date") or date.min,
            str(r["employee_name"] or "").strip().casefold(),
        ),
    )

    # Build complete employee list from ALL records (including zero-late employees)
    all_employee_list = []
    seen_ids = set()
    for rec in sorted_all_records:
        employee_name = str(rec["employee_name"] or "").strip()
        if not employee_name:
            continue
        employee_id = str(rec["employee_id"] or "").strip()
        dept = str(rec["department"] or "").strip()
        if employee_id not in seen_ids:
            seen_ids.add(employee_id)
            all_employee_list.append({
                "employee_name": employee_name,
                "employee_id": employee_id,
                "department": dept,
            })

    current_row = 3
    first_data_row = current_row
    all_employee_ids = []
    all_employee_minutes = {}  # emp_id -> list of minutes_late
    all_employee_week_counts = {}  # emp_id -> count of late records this week
    all_employee_depts = {}  # emp_id -> department
    all_employee_month_counts = {}  # emp_id -> total late this month
    remarks_data = []

    for rec in sorted_late_records:
        employee_name = str(rec["employee_name"] or "").strip()
        if not employee_name:
            continue
        employee_id = str(rec["employee_id"] or "").strip()
        dept = str(rec["department"] or "").strip()

        # Track per-employee week late count
        if employee_id not in all_employee_ids:
            all_employee_ids.append(employee_id)
            all_employee_minutes[employee_id] = []
            all_employee_week_counts[employee_id] = 0
            all_employee_depts[employee_id] = dept
        all_employee_week_counts[employee_id] += 1
        # Get employee's assigned shift from config (try ID first, then name)
        shift_info = employee_shifts.get(employee_id)
        if not shift_info and employee_name:
            shift_info = employee_shifts_by_name.get(employee_name.casefold())
        shift_name = shift_info.get("shift", "") if shift_info else ""
        expected_start = shift_info.get("expected_start", "") if shift_info else ""

        # Calculate minutes late using assigned shift
        clock_in = rec.get("clock_in")
        minutes_late = _compute_minutes_late(clock_in, shift_name, grace_minutes)
        minutes_after_grace = max(0, minutes_late - grace_minutes) if minutes_late > grace_minutes else 0

        # Track minutes for average computation
        all_employee_minutes[employee_id].append(minutes_late)

        # Compute average late in minutes (in Python, not Excel formula, to avoid #DIV/0!)
        minutes_list = all_employee_minutes[employee_id]
        avg_late = round(sum(minutes_list) / len(minutes_list), 2) if minutes_list else 0

        date_str = rec["work_date"].isoformat() if rec.get("work_date") else ""
        actual_clock_in = clock_in.strftime("%H:%M:%S") if isinstance(clock_in, datetime) else ""

        ws.cell(current_row, 1, date_str)
        ws.cell(current_row, 2, dept)
        ws.cell(current_row, 3, employee_name)
        ws.cell(current_row, 4, employee_id)
        ws.cell(current_row, 5, expected_start)
        ws.cell(current_row, 6, actual_clock_in)
        ws.cell(current_row, 7, minutes_late)
        ws.cell(current_row, 8, minutes_after_grace)
        ws.cell(current_row, 9, shift_name)

        # Total Late: running count per employee (Excel formula)
        ws.cell(current_row, 10, f'=COUNTIF($D${first_data_row}:D{current_row},D{current_row})')

        # Total Late This Month: try ID first, then name
        total_late_this_month = by_id.get(employee_id)
        if total_late_this_month is None:
            total_late_this_month = by_name.get(employee_name, 0)
        all_employee_month_counts[employee_id] = total_late_this_month
        ws.cell(current_row, 11, total_late_this_month)

        # Average Late in Minutes: Python-computed value (avoids #DIV/0!)
        ws.cell(current_row, 12, avg_late)

        # Apply borders to data cells
        for col in range(1, len(LATE_HEADERS) + 1):
            cell = ws.cell(current_row, col)
            cell.border = Border(
                left=Side(style="thin", color="000000"),
                right=Side(style="thin", color="000000"),
                top=Side(style="thin", color="000000"),
                bottom=Side(style="thin", color="000000"),
            )

        current_row += 1

    last_data_row = current_row - 1

    # Set column widths
    widths = [12, 20, 25, 15, 15, 18, 12, 15, 12, 12, 18, 18]
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.auto_filter.ref = f"A1:L{last_data_row}"
    ws.freeze_panes = "A3"

    # Build per-employee remarks data — include ALL employees from all records
    for emp_info in all_employee_list:
        emp_id = emp_info["employee_id"]
        emp_name = emp_info["employee_name"]
        dept = emp_info["department"]
        week_count = all_employee_week_counts.get(emp_id, 0)
        month_count = all_employee_month_counts.get(emp_id, 0)
        minutes_list = all_employee_minutes.get(emp_id, [])
        avg_late = round(sum(minutes_list) / len(minutes_list), 2) if minutes_list else 0

        # Generate remark
        if week_count == 0:
            remark = "No late records this week"
        elif week_count == 1:
            remark = f"Late {week_count} time this week"
        else:
            remark = f"Late {week_count} times this week"

        if month_count > 5:
            remark += " | High monthly lateness"
        elif month_count > 2:
            remark += " | Moderate monthly lateness"

        remarks_data.append({
            "employee_name": emp_name,
            "employee_id": emp_id,
            "department": dept,
            "total_late_this_week": week_count,
            "total_late_this_month": month_count,
            "average_late_minutes": avg_late,
            "remark": remark,
        })

    return last_data_row, all_employee_ids, remarks_data


def _populate_remarks_sheet(
    ws, remarks_data: list[dict], monday: date, friday: date,
):
    """Populate Remarks sheet with per-employee summary for late reports.

    Columns: Employee Name, Employee ID, Total Late This Week,
    Total Late This Month, Remarks.
    """
    REMARKS_HEADERS = [
        "Employee Name", "Employee ID", "Total Late This Week",
        "Total Late This Month", "Remarks",
    ]

    # Clear the sheet completely (values and styles)
    max_row = ws.max_row
    max_col = ws.max_column
    for row in range(1, max_row + 1):
        for col in range(1, max_col + 1):
            cell = ws.cell(row, col)
            cell.value = None
            cell.fill = PatternFill()
            cell.font = Font()
            cell.border = Border()
            cell.alignment = Alignment()
            cell.number_format = "General"

    # Write title - merged across all columns
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(REMARKS_HEADERS))
    title_cell = ws.cell(1, 1, f"WEEKLY LATE REMARKS — {monday.isoformat()} to {friday.isoformat()}")
    title_cell.font = Font(bold=True, size=12)
    title_cell.fill = PatternFill("solid", fgColor="1E3A8A")
    title_cell.font = Font(bold=True, size=12, color="FFFFFF")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")

    # Write headers
    for col, header in enumerate(REMARKS_HEADERS, 1):
        cell = ws.cell(2, col, header)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1E3A8A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )

    # Write data rows
    current_row = 3
    for entry in remarks_data:
        ws.cell(current_row, 1, entry["employee_name"])
        ws.cell(current_row, 2, entry["employee_id"])
        ws.cell(current_row, 3, entry["total_late_this_week"])
        ws.cell(current_row, 4, entry["total_late_this_month"])
        ws.cell(current_row, 5, entry["remark"])

        # Apply borders
        for col in range(1, len(REMARKS_HEADERS) + 1):
            cell = ws.cell(current_row, col)
            cell.border = Border(
                left=Side(style="thin", color="000000"),
                right=Side(style="thin", color="000000"),
                top=Side(style="thin", color="000000"),
                bottom=Side(style="thin", color="000000"),
            )

        current_row += 1

    last_data_row = current_row - 1

    # Summary row: total employees late
    summary_row = current_row + 1
    ws.merge_cells(start_row=summary_row, start_column=1, end_row=summary_row, end_column=2)
    ws.cell(summary_row, 1, "TOTAL")
    total_employees = len([e for e in remarks_data if e["total_late_this_week"] > 0])
    ws.cell(summary_row, 3, f"Employees Late: {total_employees}")
    total_week_lates = sum(e["total_late_this_week"] for e in remarks_data)
    ws.cell(summary_row, 4, f"Total Late Incidents: {total_week_lates}")

    # Style the summary row
    for col in range(1, len(REMARKS_HEADERS) + 1):
        cell = ws.cell(summary_row, col)
        cell.font = Font(bold=True)
        cell.fill = PatternFill("solid", fgColor="F2F2F2")
        cell.border = Border(
            left=Side(style="thin", color="000000"),
            right=Side(style="thin", color="000000"),
            top=Side(style="thin", color="000000"),
            bottom=Side(style="thin", color="000000"),
        )

    # Set column widths
    widths = [25, 15, 18, 18, 50]
    for col, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.auto_filter.ref = f"A1:E{last_data_row}"
    ws.freeze_panes = "A3"