from __future__ import annotations

from copy import copy
from datetime import date, datetime, time
from pathlib import Path
import os
import tempfile

from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Font, PatternFill, Border, Alignment, Protection


def atomic_save(workbook, output_path: Path) -> None:
    """Save to a temporary XLSX in the destination folder, then atomically replace."""
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(
        prefix=f".{output_path.stem}_", suffix=".xlsx", dir=output_path.parent
    )
    os.close(fd)
    try:
        workbook.save(temp_name)
        os.replace(temp_name, output_path)
    except Exception:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise


def copy_cell_style(source, target) -> None:
    if isinstance(source, MergedCell) or isinstance(target, MergedCell):
        return
    if source.has_style:
        target._style = copy(source._style)
    if source.number_format:
        target.number_format = source.number_format
    if source.alignment:
        target.alignment = copy(source.alignment)
    if source.protection:
        target.protection = copy(source.protection)


def copy_row_style(ws, source_row: int, target_row: int, max_col: int) -> None:
    for col in range(1, max_col + 1):
        copy_cell_style(ws.cell(source_row, col), ws.cell(target_row, col))
    if ws.row_dimensions[source_row].height:
        ws.row_dimensions[target_row].height = ws.row_dimensions[source_row].height


def set_auto_recalc(workbook) -> None:
    """Ask Excel/compatible spreadsheet software to recalculate formulas on open."""
    try:
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcMode = "auto"
    except AttributeError:
        # Older openpyxl versions expose calculation properties differently.
        pass


def load_xlsx(path: Path, *, data_only: bool = False):
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")
    return load_workbook(path, data_only=data_only)


def parse_date_value(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        return int(value)
    if isinstance(value, str):
        value = value.strip()
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y", "%Y/%m/%d"):
            try:
                return datetime.strptime(value, fmt).date()
            except ValueError:
                continue
    return None


def parse_time_value(value):
    """Return datetime.time or None; supports Excel time, datetime, and HH:MM:SS text."""
    if value in (None, "", "-"):
        return None
    if isinstance(value, datetime):
        return value.time()
    if isinstance(value, time):
        return value
    if isinstance(value, (int, float)):
        # Excel time fraction of a day
        seconds = round(float(value) * 86400) % 86400
        return time(seconds // 3600, (seconds % 3600) // 60, seconds % 60)
    if isinstance(value, str):
        raw = value.strip()
        if raw in ("", "-"):
            return None
        for fmt in ("%H:%M:%S", "%H:%M"):
            try:
                return datetime.strptime(raw, fmt).time()
            except ValueError:
                continue
    raise ValueError(f"Unsupported time value: {value!r}")


def parse_month_from_header(text: str):
    import re
    match = re.search(
        r"From:\s*(\d{4}-\d{2}-\d{2}).*?To:\s*(\d{4}-\d{2}-\d{2})",
        str(text or ""),
        flags=re.IGNORECASE,
    )
    if not match:
        raise ValueError("Could not read the reporting period from the source header.")
    start = datetime.strptime(match.group(1), "%Y-%m-%d").date()
    end = datetime.strptime(match.group(2), "%Y-%m-%d").date()
    if start.year != end.year or start.month != end.month:
        raise ValueError("Source reporting range must belong to one calendar month.")
    return start.year, start.month, start, end


def safe_sheet_value(ws, row: int, col: int):
    value = ws.cell(row, col).value
    return value
