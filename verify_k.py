from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
wb = load_workbook('attendance/weekly/2026-W49-weekly-late-report.xlsx')
ws = wb['Time Clock Report']
print("=== Time Clock Report ===")
for row in range(1, ws.max_row + 1):
    vals = []
    for col in range(1, ws.max_column + 1):
        v = ws.cell(row, col).value
        if v is not None:
            vals.append(f'{get_column_letter(col)}{row}={v}')
    if vals:
        print(f'Row {row}: {" | ".join(vals)}')

print()
ws2 = wb['Remarks']
print("=== Remarks Sheet ===")
for row in range(1, ws2.max_row + 1):
    vals = []
    for col in range(1, ws2.max_column + 1):
        v = ws2.cell(row, col).value
        if v is not None:
            vals.append(str(v))
    if vals:
        print(f'Row {row}: {" | ".join(vals)}')
