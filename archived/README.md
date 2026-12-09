# Automated Daily Attendance & Monthly Payroll Generator

Python + `openpyxl` automation for Windows/local/cloud execution.

## What the supplied workbooks actually contain

- `3 dec report-updated.xlsx` is a **monthly calendar-style source workbook**. Its `Sheet1` contains a reporting-period header and repeated employee blocks. Each block contains employee metadata, day-number columns, Check-in1, Check-out1 and Status rows.
- `hours_payroll_2026-11.xlsx` is the **monthly output template**. It contains exactly `Time Clock Report` and `Payroll Summary`.

The daily output does not have a separate supplied template. The daily sheet uses the monthly `Time Clock Report` sheet as its style reference, while using the requested 10-column daily schema.

## Project layout

```text
attendance-payroll/
├── attendance/
├── payroll/
├── input/
│   └── 3 dec report-updated.xlsx
├── templates/
│   └── hours_payroll_2026-11.xlsx
├── logs/
├── config/
│   └── config.py
├── scripts/
│   ├── daily_report.py
│   ├── monthly_report.py
│   └── excel_utils.py
├── main.py
└── requirements.txt
```

Copy the two supplied workbooks into `input/` and `templates/`. Rename the monthly template to `hours_payroll_2026-11.xlsx` or update `MONTHLY_TEMPLATE_FILE` in `config/config.py`.

## Installation (Windows)

```powershell
cd attendance-payroll
py -3 -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

## Daily execution

Generate a daily workbook for every date in the source workbook's reporting month:

```powershell
python main.py daily
```

Generate only one selected day:

```powershell
python main.py daily --date 2026-12-03
```

When exactly one punch is missing, the report copies the existing punch's
exact date/time into the missing field and adds a `Clock-in Missing` or
`Clock-out Missing` note. If both punches are missing, neither is changed.
Each daily workbook also includes a `Remarks` sheet listing employees with
one missing punch. Existing daily files are skipped under the default
`DAILY_DUPLICATE_POLICY=skip`; set it to `update` or `replace` in
`config/config.py` to regenerate them.

With the horizontal format, the script reads the month and year from cell A4
of the source workbook. With the vertical format, it uses the dates in the
export rows. For the supplied sample it creates:

```text
attendance/12-2026-daily-reports/
├── 2026-12-01.xlsx
├── 2026-12-02.xlsx
└── ...
```

Daily output worksheets: `Time Clock Report` and `Remarks`.

Columns:
A Department, B Employee Name, C Employee ID, D Clock In, E Clock Out,
F Duration, G Duration Decimal, H Type, I Clock In Note, J Clock Out Note.

The source only provides one Check-in1 and one Check-out1 pair per employee/day. The script cannot infer additional clock events that are not present in the source.

### Converting a daily attendance export

For a daily export workbook with columns such as `Person ID`, `Name`,
`Department`, `Date`, `Check-in`, `Check-out`, and `Status`, use:

```powershell
python main.py daily
```

Set `DAILY_REPORT_FORMAT = "vertical"` and `DAILY_EXPORT_SOURCE_FILE` in
`config/config.py`. The `daily` command then uses the vertical export parser
instead of the horizontal monthly-calendar parser. Both formats create the
same `Time Clock Report` workbook under
`attendance/<MM>-<year>-daily-reports/`, and share `--date`,
and `DAILY_DUPLICATE_POLICY`.

The export parser can also be run directly. It defaults to
`DAILY_EXPORT_SOURCE_FILE`; an optional source path overrides that setting:

```powershell
python -m scripts.daily_export_report
python -m scripts.daily_export_report "C:\path\to\report.xlsx" --date 2026-12-03
```

### Duplicate daily file policy

In `config/config.py`:
- `skip`: do not touch an existing daily file.
- `update`: regenerate the existing daily file from the current source.
- `replace`: same overwrite behavior as update.

The default is `skip`.
When a daily workbook already exists, the command reports its path instead of failing. Missing input files are reported as `File not found` and the command stops without a traceback.

## Monthly execution

Generate the month detected from the source workbook:

```powershell
python main.py monthly
```

Or select a month explicitly:

```powershell
python main.py monthly --month 2026-12

for employee:
python main.py employee --date 2026-12-03

for inspection:
python inspection.py --date 2026-12-03
```

The script reads every matching `YYYY-MM-DD.xlsx` workbook from that month's daily folder, validates its headers, consolidates records, removes exact duplicate attendance records, and populates the monthly template in employee sections. Each employee gets one section containing all of that employee's daily records for the month, followed by a formula-based subtotal row.

Output example:

```text
payroll/2026-12-monthly-payroll.xlsx
```

If that monthly workbook already exists and overwriting is disabled, the command prints `File already exists: <path>` and stops. Set `ALLOW_MONTHLY_OVERWRITE=True` in `config/config.py` to replace it.

The monthly template's original 12-column `Time Clock Report` structure is retained:
- A Department
- B employee_name
- C employee_id
- D clock_in
- E clock_out
- F duration
- G duration_decimal
- H work_day
- I type
- J clock_in_Note
- K clock_out_note
- L user_login

The monthly `Payroll Summary` retains only its original A:K payroll fields. No extra Employee ID, Department, or Attendance Days columns are added. Formula references use the actual last attendance row rather than a fixed row 163.

## Payroll input values

The source attendance workbook does not contain pay rates, deductions, extra-day compensation, tax amounts, payment type or remarks. The script does not invent these values.

When `PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME=True`, it carries C/D/E/J/K values from the supplied template only for exact employee-name matches. New employees receive blank rate/deduction/extra-day cells and default `Direct` / `-` for payment type and remarks. Review these fields before payroll approval.

The template itself has no Employee ID or Department columns in Payroll Summary, so the generated workbook does not add them.

## Data interpretation notes

- The raw source `Status` code is copied unchanged to daily `Type`. Codes such as `L-W`, `L-A`, `A`, `-` and `#` have not been mapped because their definitions were not supplied.
- Clock-in/out notes are blank because the source does not contain notes.
- Missing one side of a clock pair is retained as an incomplete record; duration formulas return blank.
- If checkout is earlier than check-in, checkout is assigned to the following calendar day (overnight shift).
- Status-only records are retained when the status is not blank or `-`.
- The script currently supports the single Check-in1/Check-out1 pair shown in the source layout. A source format with multiple pairs needs an explicit multi-shift rule.

## Formula behavior

Daily and monthly duration:
```excel
=IF(OR(D2="",E2=""),"",E2-D2)
```

Daily and monthly decimal hours:
```excel
=IF(F2="","",F2*24)
```

Monthly payroll keeps the template logic:
```excel
=SUMIF('Time Clock Report'!$B$2:$B$LAST,'Payroll Summary'!A3,'Time Clock Report'!$G$2:$G$LAST)
=B3*C3-D3+E3
=SUM(F3)
=SUM(G3:H3)
```

The payroll formula uses employee names, matching the original template. If duplicate employee names are possible in your organization, switch payroll aggregation to Employee ID for stronger matching. Each employee section in Time Clock Report also has `SUBTOTAL` formulas for duration (column F) and decimal hours (column G), plus a final grand-total row.

`openpyxl` writes formulas but does not calculate them. The generated workbook requests automatic/full recalculation when opened in Excel. If a downstream system needs cached calculated values without opening Excel, install LibreOffice and use its headless conversion/recalculation workflow.

## Scheduling

For unattended daily processing, use Windows Task Scheduler:
1. Create a task.
2. Set the working directory to the project folder.
3. Program: the project's `.venv\Scripts\python.exe`.
4. Arguments: `main.py daily --date YYYY-MM-DD` (or configure an external wrapper that supplies the date).
5. Set the trigger to the time attendance data is finalized.

For monthly payroll, schedule `main.py monthly --month YYYY-MM` on the first day of the following month, after daily data has been finalized. The monthly output will not be overwritten unless `ALLOW_MONTHLY_OVERWRITE=True`; if it already exists, the command prints its path and stops.

## Validation checklist

1. Confirm A4 in the source workbook contains the correct reporting period.
2. Confirm every employee section contains Person ID, Employee Name, Department, Date, Check-in1, Check-out1 and Status.
3. Run daily generation and inspect at least one overnight shift and one incomplete/status-only record.
4. Confirm each daily file has exactly one worksheet and 10 columns.
5. Run monthly generation and confirm exactly two worksheets.
6. Check dynamic formulas in the final attendance row and payroll employee rows.
7. Enter/verify hourly pay, deductions, extra day, tax and payment details before approving payroll.
8. Review `logs/automation.log` and console warnings.

## Important limitations

- The source does not define the meaning of attendance status codes.
- The source has no notes, company, login or payroll rates.
- The monthly template has no separate daily template. Its attendance styles are reused as the daily style reference.
- Advanced Excel objects (for example pivot caches, slicers, certain external data connections and some drawing objects) may not round-trip perfectly through openpyxl. Keep backups and validate the generated workbook in desktop Excel.
- PostgreSQL is not required for this first version. It can later provide employee master data, company/login fields, or payroll rates if the database schema and authoritative mappings are supplied.

### Monthly report weekend and formula rules

- Saturday and Sunday are treated as regular days off. A weekend row is excluded when it has no clock-in and no clock-out value (status-only weekend markers are not treated as worked attendance).
- If a Saturday or Sunday contains an actual clock-in or clock-out punch, that record is included in the employee's monthly section.
- The monthly `Duration` and `Duration Decimal` columns are Excel formulas. Blank punches produce blank calculated durations; valid overnight shifts are calculated from the full clock-in and clock-out datetimes.
- The `Payroll Summary` ends at its dynamic `Total` row. Any preformatted rows below that total are removed to prevent a stray colored row.

## Individual employee daily reports

Split one generated daily report into a separate Excel workbook for each employee:

```powershell
python main.py employee --date 2026-12-03
```

The command reads the matching file from `attendance/<MM>-<year>-daily-reports/` and creates one workbook per employee. For example:

```text
attendance/
└── 12-2026-employee-reports/
    └── 2026-12-03/
        ├── Rafay Sheikh_SLS008_2026-12-03.xlsx
        ├── Sheryar_SLS010_2026-12-03.xlsx
        ├── Noman_SLS011_2026-12-03.xlsx
        └── ...
```

Each employee workbook keeps the same `Time Clock Report` worksheet, 10 columns, header, cell formatting, column widths, date/time formats, and duration formulas as the daily report. Employees are matched using both Employee ID and Employee Name. Existing individual files are skipped by default with a `File already exists` message; add `--overwrite` to regenerate them.

You can also run the splitter directly with a full input path:

```powershell
python -m scripts.employee_report "attendance/12-2026-daily-reports/2026-12-03.xlsx"
```

Optional custom output root:

```powershell
python -m scripts.employee_report "attendance/12-2026-daily-reports/2026-12-03.xlsx" --output-root "attendance"
```
