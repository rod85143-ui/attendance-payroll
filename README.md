# Automated Daily Attendance & Monthly Payroll Generator

Python + `openpyxl` automation for local/Windows execution. Converts monthly or daily attendance exports into daily time-clock workbooks, per-employee daily files, monthly payroll, and an inspection/late-tracking layer with optional Gmail reminders.

---

## Features

| Area | What it does |
|------|----------------|
| **Daily reports** | Builds one Excel workbook per day (`Time Clock Report` + `Remarks`) from a monthly calendar source or a vertical daily export |
| **Employee reports** | Splits one daily report by employee, or consolidates one employee's rows across all daily reports in a month |
| **Monthly payroll** | Consolidates all daily files for a month into the payroll template (`Time Clock Report` + `Payroll Summary`) |
| **Inspection** | Checks missing punches, incomplete hours, and lateness against two night shifts |
| **Late tracking** | Persistent `emp_late.json` with monthly and rolling-window counts |
| **Reminders** | Soft reminder at **2** monthly lates; formal warning at **3** monthly lates |
| **Email (optional)** | Sends those notices via Gmail (`--send-emails` / `--dry-run`) |

---

## Project layout

```text
attendance-payroll/
├── main.py                      # CLI: daily / employee / monthly / weekly
├── inspection.py                # CLI: inspection, late log, reminders, email
├── config/
│   ├── config.py                # Paths, format switch, policies
│   ├── employee_emails.json     # emp_id → name + email for alerts
│   └── .env                     # Optional Gmail address / app password notes
├── scripts/
│   ├── daily_report.py          # Horizontal (monthly calendar) parser
│   ├── daily_export_report.py   # Vertical (row-per-punch) parser
│   ├── employee_report.py
│   ├── monthly_report.py
│   ├── weekly_report.py
│   └── excel_utils.py
├── input/                       # Source attendance workbooks
├── templates/                   # Monthly/weekly payroll template
├── attendance/
│   ├── MM-YYYY-daily-reports/   # e.g. 12-2026-daily-reports/
│   ├── MM-YYYY-employee-reports/
│   ├── employee-reports/consolidated/ # all-date employee consolidations
│   ├── MM-YYYY-inspections/     # inspection + reminder text files
│   ├── emp_late.json            # Persistent late history
│   └── notification_history.json
├── payroll/                     # Monthly payroll outputs
├── weekly/                      # Weekly report outputs
├── logs/
├── diagram/                     # Workflow diagrams (optional)
├── credentials.json             # Gmail OAuth client secrets (optional)
└── requirements.txt
```

---

## Installation

```powershell
cd attendance-payroll
py -3 -m venv .venv
.venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
```

**Dependencies**

- `openpyxl` — Excel read/write  
- `google-api-python-client`, `google-auth-httplib2`, `google-auth-oauthlib` — only needed for Gmail alerts

Place source workbooks in `input/` and the payroll template in `templates/`. Update paths in `config/config.py` if names differ.

---

## Configuration (`config/config.py`)

| Setting | Purpose |
|---------|---------|
| `SOURCE_FILE` | Horizontal monthly-calendar workbook |
| `DAILY_EXPORT_SOURCE_FILE` | Vertical daily-export workbook |
| `DAILY_REPORT_FORMAT` | `"vertical"` or `"horizontal"` — which source `main.py daily` uses |
| `MONTHLY_TEMPLATE_FILE` | Payroll template path |
| `WEEKLY_TEMPLATE_FILE` | Weekly report template path (same as monthly by default) |
| `WEEKLY_DIR` | Output directory for weekly reports |
| `DAILY_DUPLICATE_POLICY` | `"skip"` (default), `"update"`, or `"replace"` |
| `ALLOW_MONTHLY_OVERWRITE` | `False` by default |
| `ALLOW_WEEKLY_OVERWRITE` | `False` by default |
| `PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME` | Carry rates/deductions from template by exact name match |

Folder naming uses **`MM-YYYY`** (e.g. `12-2026-daily-reports`), not month abbreviations.

---

## Daily execution

### Generate daily workbooks

```powershell
python main.py daily
python main.py daily --date 2026-12-03
```

- **Horizontal format** (`DAILY_REPORT_FORMAT = "horizontal"`): reads the monthly calendar layout; period from cell A4.  
- **Vertical format** (`DAILY_REPORT_FORMAT = "vertical"`): reads a row-per-punch export; dates come from the data rows.

Output example:

```text
attendance/12-2026-daily-reports/
├── 2026-12-01.xlsx
├── 2026-12-02.xlsx
└── ...
```

Each file has:

- **Time Clock Report** — columns: Department, Employee Name, Employee ID, Clock In, Clock Out, Duration, Duration Decimal, Type, Clock In Note, Clock Out Note  
- **Remarks** — employees with exactly one missing punch  

When only one punch is missing, the existing punch’s date/time is copied into the empty side and a `Clock-in Missing` / `Clock-out Missing` note is added. Overnight shifts (checkout earlier than check-in) move checkout to the next calendar day.

You can also run the vertical parser directly:

```powershell
python -m scripts.daily_export_report
python -m scripts.daily_export_report "C:\path\to\report.xlsx" --date 2026-12-03
```

### Split into per-employee files

```powershell
python main.py employee --date 2026-12-03
python main.py employee --date 2026-12-03 --overwrite
```

Creates:

```text
attendance/12-2026-employee-reports/2026-12-03/
├── Rafay Sheikh_PBS-SLS-008_2026-12-03.xlsx
└── ...
```

Existing files are skipped unless `--overwrite` is used.

### Consolidate one employee for a month

```powershell
python main.py employee --employee-id PBS-SLS-008
python main.py employee --month 2026-12 --employee-id PBS-SLS-008
python main.py employee --month 2026-12 --id PBS-SLS-008 --overwrite
```

Reads every daily workbook across all `MM-YYYY-daily-reports` folders and writes
one workbook containing only the selected employee's records. Use optional
`--month YYYY-MM` to limit the consolidation to one month. It keeps the standard
ten **Time Clock Report** columns and orders rows by report date. All-date output
is saved under `attendance/employee-reports/consolidated/`; month-filtered output
is saved under `MM-YYYY-employee-reports/consolidated/`. An existing file is
skipped unless `--overwrite` is provided.

---

## Monthly execution

```powershell
python main.py monthly
python main.py monthly --month 2026-12
```

Reads every `YYYY-MM-DD.xlsx` in that month’s daily folder, consolidates records, removes exact duplicates, and fills the template. Each employee gets a section with daily rows plus formula subtotals.

Output:

```text
payroll/2026-12-monthly-payroll.xlsx
```

Sheets: **Time Clock Report** (12 columns) and **Payroll Summary**.  
Pay rates, deductions, tax, and payment type are **not** invented; they are preserved from the template by employee name when `PRESERVE_PAYROLL_INPUTS_BY_EMPLOYEE_NAME=True`. Review them before approval.

If the monthly file already exists and overwrite is disabled, the command reports the path and stops.

---

## Weekly execution

```powershell
python main.py weekly --date 2026-12-03
python main.py weekly --date 2026-12-09
```

Generates a **Monday–Friday** weekly report for the week containing the given date. Reads daily workbooks from the corresponding `MM-YYYY-daily-reports` folder, consolidates Mon–Fri records (weekend files are ignored), removes exact duplicates, and fills the template. Each employee gets a section with daily rows plus formula subtotals and a grand total.

Output:

```text
weekly/2026-W49-weekly-report.xlsx
```

Sheet: **Time Clock Report** (12 columns, same format/style as monthly).  
No Payroll Summary sheet is generated.

Uses the same template (`templates/hours_payroll_2026-11.xlsx`) and styling as the monthly report:
- Employee sections with "Sales Person: <Name>" headers
- Duration formulas (`E-D`) and decimal hours (`F*24`)
- Per-employee SUBTOTAL rows for duration and decimal hours
- Grand total SUBTOTAL row
- Auto-filter on `A1:L<last>`, freeze panes at `A2`
- All row styles cloned from template rows (header, data, subtotal, grand total)

If the weekly file already exists and overwrite is disabled (`ALLOW_WEEKLY_OVERWRITE=False` in `config/config.py`), the command reports the path and stops.

---

## Inspection & late tracking

```powershell
python inspection.py --date 2026-12-03
python inspection.py --date 2026-12-03 --days 60
python inspection.py --date 2026-12-03 --grace 15 --tolerance 0.25
python inspection.py --date 2026-12-03 --dry-run
python inspection.py --date 2026-12-03 --send-emails
```

### What it checks (per employee)

1. **Missing check-in** / **missing check-out**  
2. **Completed hours** against the detected shift  
3. **Lateness** against the shift start (with configurable grace)

### Shifts (current defaults in `inspection.py`)

| Shift | Window | Expected hours |
|-------|--------|----------------|
| 7pm–4am | check-in roughly 18:00–20:30 | 9.0 |
| 9pm–6am | check-in roughly 20:30–23:00 | 9.0 |

- Default **grace**: 15 minutes after shift start before counting as late  
- Default **hours tolerance**: 0.25 h short still counts as complete  

### Persistent late log

`attendance/emp_late.json` stores every late event (date, minutes late, shift, check-in). Re-running the same date updates the entry instead of duplicating it.

The inspection report shows:

- Lates **this month** (from the 1st)  
- Optionally lates in the **last N days** (`--days N`)

### Reminders & formal warnings

| Monthly lates | Action |
|---------------|--------|
| **2** | Soft late reminder |
| **3+** | Formal late warning |

Text files are written under:

```text
attendance/12-2026-inspections/
├── 2026-12-03-inspection.txt
├── 2026-12-03-late-reminders.txt
├── 2026-12-03-formal-warning.txt
└── 2026-12-03-missing-punches.txt   # when applicable
```

### Optional Gmail alerts

1. Put employee addresses in `config/employee_emails.json`:

```json
{
  "PBS-SLS-008": { "name": "Rafay Sheikh", "email": "rafay@example.com" }
}
```

2. Place Gmail OAuth client secrets as `credentials.json` in the project root (Desktop app type from Google Cloud Console).  
3. First real send will open a browser for OAuth; token is stored for later runs.

```powershell
# Preview only — no send, no history update for successful delivery
python inspection.py --date 2026-12-03 --dry-run

# Send eligible soft reminders / formal warnings
python inspection.py --date 2026-12-03 --send-emails
```

Already-sent notices are skipped via `attendance/notification_history.json`.  
`--dry-run` takes precedence if both flags are given.

---

## Formula behavior

Duration and decimal hours are written as Excel formulas (not calculated by openpyxl):

```excel
=IF(OR(D2="",E2=""),"",E2-D2)
=IF(F2="","",F2*24)
```

Open the workbook in Excel (or LibreOffice) so values recalculate. Monthly payroll uses `SUMIF` / subtotals against employee name; switch to Employee ID if names can collide.

---

## Scheduling (Windows Task Scheduler)

1. Working directory = project folder  
2. Program = `.venv\Scripts\python.exe`  
3. Examples:  
  - `main.py daily --date YYYY-MM-DD`  
  - `inspection.py --date YYYY-MM-DD`  
  - `main.py monthly --month YYYY-MM` (after the month is closed)  

---

## Validation checklist

1. Confirm source period / dates are correct (A4 for horizontal; row dates for vertical).  
2. Confirm employee blocks include Person ID, Name, Department, Check-in, Check-out, Status.  
3. Run daily generation; check overnight shifts and one-sided missing punches.  
4. Confirm daily files use folder `MM-YYYY-daily-reports` and expected sheets/columns.  
5. Run monthly generation; confirm two sheets and dynamic formula ranges.  
6. Run inspection for a day; confirm late log and optional reminder files.  
7. Enter/verify pay rates and deductions in Payroll Summary before approval.  
8. Review `logs/automation.log`.

---

## Important limitations

- Status codes (`L-W`, `L-A`, `A`, `-`, `#`, …) are copied as-is; meanings are not mapped.  
- Source has no notes, company, login, or pay rates — those are not invented.  
- Only one check-in / check-out pair per employee per day is supported.  
- Advanced Excel objects may not round-trip perfectly through openpyxl; validate in desktop Excel.  
- Gmail features require optional Google libraries and OAuth setup; core attendance/payroll works without them.

---

## Quick command reference

```powershell
# Daily (all days or one day)
python main.py daily
python main.py daily --date 2026-12-07

# Per-employee split
python main.py employee --date 2026-12-07
python main.py employee --date 2026-12-07 --overwrite

# Consolidate one employee's daily reports
python main.py employee --employee-id PBS-SLS-008
python main.py employee --month 2026-12 --employee-id PBS-SLS-008
python main.py employee --month 2026-12 --employee-id PBS-SLS-008 --overwrite

# Monthly payroll
python main.py monthly
python main.py monthly --month 2026-12

# Weekly report (Mon-Fri)
python main.py weekly --date 2026-12-03
python main.py weekly --date 2026-12-09

# Inspection + late tracking
python inspection.py --date 2026-12-07
python inspection.py --date 2026-12-07 --days 60
python inspection.py --date 2026-12-07 --grace 15
python inspection.py --date 2026-12-07 --dry-run
python inspection.py --date 2026-12-07 --send-emails
```