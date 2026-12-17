from __future__ import annotations

from collections import defaultdict
from copy import copy
from datetime import datetime, date
from pathlib import Path
import logging
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from scripts.excel_utils import atomic_save, copy_row_style, set_auto_recalc

DAILY_HEADERS = [
    "Department", "Employee Name", "Employee ID", "Clock In", "Clock Out",
    "Duration", "Duration Decimal", "Type", "Clock In Note", "Clock Out Note",
]


def _read_daily_file(path: Path, expected_year: int, expected_month: int):
    wb = load_workbook(path, data_only=True, read_only=False)
    if "Time Clock Report" not in wb.sheetnames:
        wb.close()
        raise ValueError(f"{path.name}: worksheet 'Time Clock Report' is missing.")
    ws = wb["Time Clock Report"]
    headers = [ws.cell(1, c).value for c in range(1, 11)]
    if headers != DAILY_HEADERS:
        wb.close()
        raise ValueError(f"{path.name}: unexpected daily report headers: {headers}")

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

        if emp_id is None and name:
            dept = compute_department(name)
            emp_id = compute_employee_id(dept, name)
        dept_val = ws.cell(row, 1).value
        if dept_val is None and name:
            dept_val = compute_department(name)

        anchor = clock_in or clock_out
        if isinstance(anchor, datetime):
            work_date = anchor.date()
        elif isinstance(anchor, date):
            work_date = anchor
        else:
            match = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", path.stem)
            if not match:
                raise ValueError(f"{path.name}: cannot determine date for status-only record.")
            work_date = date(*map(int, match.groups()))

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


def collect_monthly_records(daily_folder: Path, year: int, month: int):
    if not daily_folder.exists():
        raise FileNotFoundError(f"Daily report folder not found: {daily_folder}")
    files = sorted(daily_folder.glob("????-??-??.xlsx"))
    records, issues = [], []
    for path in files:
        try:
            records.extend(_read_daily_file(path, year, month))
        except Exception as exc:
            issues.append(f"{path.name}: {exc}")

    # Exact duplicate key: employee ID + work date + clock-in + clock-out + type.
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
    return unique, issues, files


def _copy_template_record_style(ws, row: int, template_row: int = 3):
    copy_row_style(ws, template_row, row, 12)


def _populate_time_clock(ws, records, company_default="", user_login_default=""):
    """Write one contiguous section per employee, followed by that employee's subtotals."""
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

    # The source template contains preformatted rows below the report area.
    # Remove those unused rows completely so borders, fills, and other cell
    # formatting stop immediately after the grand-total row.
    trailing_rows = ws.max_row - grand_total_row
    if trailing_rows > 0:
        ws.delete_rows(grand_total_row + 1, trailing_rows)
    for row_idx in list(ws.row_dimensions):
        if row_idx > grand_total_row:
            del ws.row_dimensions[row_idx]

    return grand_total_row, all_data_rows


def _copy_payroll_input_values(old_ws, old_name_to_row):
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


def _populate_payroll(ws, records, attendance_last_row, preserve_inputs):
    preserved = _copy_payroll_input_values(ws, {}) if preserve_inputs else {}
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

    # The source template may contain a preformatted total/blank row below
    # the dynamically positioned total. Remove all trailing rows so no
    # orphaned colored row remains after the actual payroll total.
    if ws.max_row > total_row:
        ws.delete_rows(total_row + 1, ws.max_row - total_row)
    return total_row


def generate_monthly_report(year: int, month: int, attendance_root: Path,
                             template_path: Path, output_dir: Path,
                             allow_overwrite=False, preserve_payroll_inputs=True,
                             company_default="", user_login_default=""):
    folder = Path(attendance_root) / f"{month:02d}-{year}-daily-reports"
    records, issues, daily_files = collect_monthly_records(folder, year, month)

    output_dir = Path(output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"{year}-{month:02d}-monthly-payroll.xlsx"
    if output_path.exists() and not allow_overwrite:
        raise FileExistsError(
            f"Monthly output already exists: {output_path}. Set ALLOW_MONTHLY_OVERWRITE=True to replace it."
        )

    if not Path(template_path).exists():
        raise FileNotFoundError(f"Monthly template not found: {template_path}")

    wb = load_workbook(template_path)
    if wb.sheetnames != ["Time Clock Report", "Payroll Summary"]:
        raise ValueError(
            "Monthly template must contain exactly these worksheets in this order: "
            "'Time Clock Report', 'Payroll Summary'."
        )
    time_ws = wb["Time Clock Report"]
    payroll_ws = wb["Payroll Summary"]

    attendance_last_row, data_rows = _populate_time_clock(
        time_ws, records, company_default, user_login_default
    )
    payroll_total_row = _populate_payroll(
        payroll_ws, records, attendance_last_row, preserve_payroll_inputs
    )

    # Update title with reporting month without changing its style.
    payroll_ws["A1"] = f"EMPLOYEES PAYROLL SUMMARY — {year}-{month:02d}"
    set_auto_recalc(wb)
    atomic_save(wb, output_path)
    wb.close()

    return {
        "output": output_path,
        "daily_files_found": len(daily_files),
        "records": len(records),
        "employees": len({r["employee_id"] for r in records}),
        "attendance_last_row": attendance_last_row,
        "payroll_total_row": payroll_total_row,
        "issues": issues,
    }
