
from __future__ import annotations

import argparse
import datetime
import html
import math
from pathlib import Path
from typing import Any

import openpyxl
import weasyprint

from scripts.audit_trail import log_pdf_report, log_error

BRAND_NAME = "Premium BPO Solutions"


def format_timedelta(td: datetime.timedelta) -> str:
    """Format timedelta as [h]:mm:ss."""
    total_seconds = int(round(td.total_seconds()))
    sign = "-" if total_seconds < 0 else ""
    total_seconds = abs(total_seconds)
    hours = total_seconds // 3600
    minutes = (total_seconds % 3600) // 60
    seconds = total_seconds % 60
    return f"{sign}{hours}:{minutes:02d}:{seconds:02d}"


def format_cell_value(value: Any, num_format: str | None = None) -> tuple[str, str]:
    """Return (display_text, css_class) for a cell."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return "—", "cell-muted cell-center"

    if isinstance(value, datetime.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S"), "cell-mono cell-nowrap"

    if isinstance(value, datetime.date):
        return value.strftime("%Y-%m-%d"), "cell-mono cell-nowrap"

    if isinstance(value, datetime.timedelta):
        return format_timedelta(value), "cell-mono cell-right"

    if isinstance(value, bool):
        return ("Yes" if value else "No"), "cell-center"

    if isinstance(value, (int, float)):
        if num_format and "0.00" in num_format:
            return f"{float(value):.2f}", "cell-mono cell-right"
        if isinstance(value, float) and not value.is_integer():
            return f"{value:.2f}", "cell-mono cell-right"
        return str(value), "cell-mono cell-right"

    text = str(value).strip()
    if not text:
        return "—", "cell-muted cell-center"

    if "missing" in text.lower():
        return text, "cell-warn"
    if len(text) <= 12 and any(ch.isdigit() for ch in text):
        return text, "cell-mono cell-center"
    return text, "cell-left"


def load_workbook_sheets(xlsx_path: Path) -> list[dict[str, Any]]:
    """Read sheets directly with their original columns and formatted values."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    sheets_data: list[dict[str, Any]] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        headers: list[str] = []
        rows: list[list[tuple[str, str]]] = []

        # Pre-load Time Clock Report data for Remarks sheet ID lookup
        tcr_names = []
        tcr_ids = []
        if "Time Clock Report" in wb.sheetnames and sheet_name == "Remarks":
            tcr_ws = wb["Time Clock Report"]
            for r in range(2, tcr_ws.max_row + 1):
                name = tcr_ws.cell(r, 2).value
                emp_id = tcr_ws.cell(r, 3).value
                if name:
                    tcr_names.append(name.strip())
                    tcr_ids.append(emp_id if emp_id is not None else "")

        for r in range(1, ws.max_row + 1):
            raw_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            if all(v is None or str(v).strip() == "" for v in raw_vals):
                continue

            if not headers:
                headers = [
                    str(v).strip() if v is not None else f"Column {idx + 1}"
                    for idx, v in enumerate(raw_vals)
                ]
            else:
                formatted_row = [
                    format_cell_value(ws.cell(r, c).value, ws.cell(r, c).number_format)
                    for c in range(1, ws.max_column + 1)
                ]

                # Handle Time Clock Report sheet: compute Duration (col F, index 5) and Duration Decimal (col G, index 6)
                # from Clock In (col D, index 3) and Clock Out (col E, index 4) if formulas uncalculated
                if sheet_name == "Time Clock Report":
                    clock_in = ws.cell(r, 4).value
                    clock_out = ws.cell(r, 5).value
                    
                    if clock_in is not None and clock_out is not None:
                        if isinstance(clock_in, datetime.datetime) and isinstance(clock_out, datetime.datetime):
                            duration = clock_out - clock_in
                            duration_seconds = int(round(duration.total_seconds()))
                            if duration_seconds >= 0:
                                hours = duration_seconds // 3600
                                minutes = (duration_seconds % 3600) // 60
                                seconds = duration_seconds % 60
                                duration_str = f"{hours}:{minutes:02d}:{seconds:02d}"
                                decimal_str = f"{duration_seconds / 3600:.2f}"
                                
                                if formatted_row[5][0] == "—":
                                    formatted_row[5] = (duration_str, "cell-mono cell-right")
                                if formatted_row[6][0] == "—":
                                    formatted_row[6] = (decimal_str, "cell-mono cell-right")

                # Handle Remarks sheet: lookup Employee ID from Time Clock Report by Name
                elif sheet_name == "Remarks":
                    name = ws.cell(r, 1).value
                    emp_id = ws.cell(r, 2).value
                    if emp_id is None and name:
                        name_stripped = name.strip()
                        if name_stripped in tcr_names:
                            idx = tcr_names.index(name_stripped)
                            emp_id = tcr_ids[idx]
                    if emp_id is not None and len(formatted_row) > 1 and formatted_row[1][0] == "—":
                        formatted_row[1] = (str(emp_id), "cell-mono cell-center")

                rows.append(formatted_row)

        sheets_data.append(
            {
                "name": sheet_name,
                "headers": headers,
                "rows": rows,
            }
        )

    return sheets_data


def build_html_document(source_name: str, sheets: list[dict[str, Any]]) -> str:
    """Build a clean, well-proportioned A4 HTML document with single-place brand header."""
    sections_html: list[str] = []

    for idx, sheet in enumerate(sheets):
        sheet_title = html.escape(sheet["name"])
        headers = sheet["headers"]
        rows = sheet["rows"]
        page_break_cls = " sheet-section--break" if idx > 0 else ""

        th_cells = "".join(f"<th>{html.escape(h)}</th>" for h in headers)
        tr_list: list[str] = []
        for row in rows:
            tds = "".join(
                f'<td class="{html.escape(css_cls)}">{html.escape(text)}</td>'
                for text, css_cls in row
            )
            tr_list.append(f"<tr>{tds}</tr>")

        tbody_html = (
            "\n".join(tr_list)
            if tr_list
            else (
                f'<tr><td colspan="{max(len(headers), 1)}" '
                'class="cell-muted cell-center">No records</td></tr>'
            )
        )

        sections_html.append(
            f"""
            <section class="sheet-section{page_break_cls}">
                <h2 class="sheet-title">{sheet_title}</h2>
                <table class="data-table">
                    <thead>
                        <tr>{th_cells}</tr>
                    </thead>
                    <tbody>
                        {tbody_html}
                    </tbody>
                </table>
            </section>
            """
        )

    all_sections = "\n".join(sections_html)
    safe_brand = html.escape(BRAND_NAME)
    safe_source = html.escape(source_name)

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>{safe_brand} — {safe_source}</title>
<style>
    @page {{
        size: A4 portrait;
        margin: 13mm 9mm 13mm 9mm;
        @bottom-left {{
            content: "{safe_source}";
            font-family: "DejaVu Sans", Arial, sans-serif;
            font-size: 6.5pt;
            color: #64748b;
            border-top: 0.5pt solid #cbd5e1;
            padding-top: 2.5pt;
        }}
        @bottom-right {{
            content: "Page " counter(page) " of " counter(pages);
            font-family: "DejaVu Sans", Arial, sans-serif;
            font-size: 6.5pt;
            font-weight: 600;
            color: #334155;
            border-top: 0.5pt solid #cbd5e1;
            padding-top: 2.5pt;
        }}
    }}

    * {{
        box-sizing: border-box;
    }}

    body {{
        margin: 0;
        padding: 0;
        font-family: "DejaVu Sans", Arial, sans-serif;
        font-size: 7pt;
        line-height: 1.25;
        color: #0f172a;
        background: #ffffff;
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
    }}

    .report-header {{
        display: flex;
        justify-content: space-between;
        align-items: baseline;
        border-left: 3pt solid #1e3a8a;
        background: #f8fafc;
        padding: 6pt 9pt;
        margin-bottom: 9pt;
        border-top: 0.5pt solid #e2e8f0;
        border-right: 0.5pt solid #e2e8f0;
        border-bottom: 0.5pt solid #e2e8f0;
    }}

    .brand-title {{
        margin: 0;
        font-size: 10.5pt;
        font-weight: 700;
        color: #0f172a;
    }}

    .report-sub {{
        margin: 0;
        font-size: 6.8pt;
        color: #475569;
    }}

    .sheet-section {{
        margin-bottom: 10pt;
    }}

    .sheet-section--break {{
        page-break-before: always;
        break-before: page;
    }}

    .sheet-title {{
        margin: 0 0 4.5pt 0;
        font-size: 8.5pt;
        font-weight: 700;
        color: #1e3a8a;
        border-bottom: 1pt solid #1e3a8a;
        padding-bottom: 2pt;
    }}

    table.data-table {{
        width: 100%;
        border-collapse: collapse;
        table-layout: auto;
        font-size: 6.2pt;
        line-height: 1.22;
    }}

    thead {{
        display: table-header-group;
    }}

    tr {{
        break-inside: avoid;
        page-break-inside: avoid;
    }}

    th {{
        background-color: #1e3a8a;
        color: #ffffff;
        font-weight: 600;
        text-align: left;
        padding: 3.2pt 3.2pt;
        border: 0.5pt solid #1e3a8a;
        word-wrap: break-word;
        overflow-wrap: anywhere;
    }}

    td {{
        padding: 3pt 3.2pt;
        border: 0.5pt solid #cbd5e1;
        vertical-align: middle;
        word-wrap: break-word;
        overflow-wrap: anywhere;
    }}

    tbody tr:nth-child(even) td {{
        background-color: #f8fafc;
    }}

    .cell-left {{ text-align: left; }}
    .cell-center {{ text-align: center; }}
    .cell-right {{ text-align: right; }}
    .cell-nowrap {{ white-space: nowrap; }}
    .cell-mono {{
        font-family: "DejaVu Sans Mono", monospace;
        font-size: 5.9pt;
    }}
    .cell-muted {{ color: #94a3b8; }}
    .cell-warn {{
        color: #991b1b;
        background-color: #fef2f2 !important;
        font-weight: 600;
    }}
</style>
</head>
<body>
    <header class="report-header">
        <h1 class="brand-title">{safe_brand}</h1>
        <p class="report-sub">{safe_source}</p>
    </header>
    {all_sections}
</body>
</html>
"""


def convert_xlsx_to_a4_pdf(xlsx_path: Path, pdf_path: Path) -> Path:
    """Convert an .xlsx file into a clean, consistent A4 PDF."""
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Input file not found: {xlsx_path}")

    sheets = load_workbook_sheets(xlsx_path)
    html_content = build_html_document(xlsx_path.name, sheets)

    pdf_path.parent.mkdir(parents=True, exist_ok=True)
    weasyprint.HTML(string=html_content, base_url=str(xlsx_path.parent.resolve())).write_pdf(
        str(pdf_path)
    )
    return pdf_path


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Convert an .xlsx workbook into a clean A4 PDF."
    )
    parser.add_argument("input_xlsx", type=Path, help="Path to source .xlsx file")
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Output .pdf path (default: <input_stem>_A4.pdf)",
    )
    args = parser.parse_args()

    out_pdf = args.output or Path(f"{args.input_xlsx.stem}_A4.pdf")
    try:
        result = convert_xlsx_to_a4_pdf(args.input_xlsx, out_pdf)
        log_pdf_report(
            source_file=str(args.input_xlsx),
            target_file=str(result),
            status="written",
        )
        print(f"Generated A4 PDF: {result.resolve()}")
    except Exception as exc:
        log_pdf_report(
            source_file=str(args.input_xlsx),
            target_file=str(out_pdf),
            status="failed",
        )
        log_error(
            error_message=str(exc),
            context={"source_file": str(args.input_xlsx), "target_file": str(out_pdf)},
        )
        raise


if __name__ == "__main__":
    main()