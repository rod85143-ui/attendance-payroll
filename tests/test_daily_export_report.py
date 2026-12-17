from datetime import datetime
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook

from scripts.daily_export_report import parse_daily_export


class DailyExportReportTests(unittest.TestCase):
    def test_parses_export_rows_with_overnight_times_and_formatted_ids(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            source_path = Path(temp_dir) / "attendance.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["Attendance Daily Report"])
            ws.append([
                "No.", "Person ID", "Name", "Department", "Date",
                "Check-in", "Check-out", "Status",
            ])
            ws.append([
                1, 13, "Noor Hassan", "Sales", datetime(2026, 12, 9),
                "19:00:00.000", "04:00:00.000", "Present",
            ])
            ws.append([2, 14, "Short Row", "Sales", datetime(2026, 12, 9)])
            ws["B3"].number_format = "00000000"
            wb.save(source_path)
            wb.close()

            records, issues = parse_daily_export(source_path)

        self.assertEqual(issues, [])
        self.assertEqual(len(records), 1)
        self.assertEqual(records[0]["employee_id"], "00000013")
        self.assertEqual(records[0]["clock_in"], datetime(2026, 12, 9, 19))
        self.assertEqual(records[0]["clock_out"], datetime(2026, 12, 10, 4))


if __name__ == "__main__":
    unittest.main()
