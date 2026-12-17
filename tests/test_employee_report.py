from datetime import datetime
from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook, load_workbook

from scripts.employee_report import (
    EXPECTED_HEADERS,
    generate_consolidated_employee_report,
)


class ConsolidatedEmployeeReportTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.attendance_root = Path(self.temp_dir.name)
        self.daily_folder = self.attendance_root / "12-2026-daily-reports"
        self.daily_folder.mkdir()

    def tearDown(self):
        self.temp_dir.cleanup()

    def _write_daily_report(self, report_date, rows):
        wb = Workbook()
        ws = wb.active
        ws.title = "Time Clock Report"
        ws.append(EXPECTED_HEADERS)
        for values in rows:
            ws.append(values)
        wb.save(self.daily_folder / f"{report_date}.xlsx")
        wb.close()

    def test_consolidates_selected_employee_and_preserves_report_columns(self):
        self._write_daily_report("2026-12-02", [
            [
                "Sales", "Other Employee", "PBS-SLS-011",
                datetime(2026, 12, 2, 19), datetime(2026, 12, 3, 4),
                None, None, "Work", "", "",
            ],
            [
                "Sales", "Noor Hassan", "PBS-OPS-013",
                datetime(2026, 12, 2, 21), datetime(2026, 12, 3, 6),
                None, None, "Work", "Clock-in Note", "Clock-out Note",
            ],
        ])
        self._write_daily_report("2026-12-01", [[
            "Sales", "Noor Hassan", "PBS-OPS-013",
            datetime(2026, 12, 1, 21), datetime(2026, 12, 2, 6),
            None, None, "Work", "", "Clock-out Missing",
        ]])

        wb = load_workbook(self.daily_folder / "2026-12-02.xlsx")
        wb["Time Clock Report"]["C3"].number_format = "00000000"
        wb.save(self.daily_folder / "2026-12-02.xlsx")
        wb.close()

        result = generate_consolidated_employee_report(
            self.attendance_root, "PBS-OPS-013", 2026, 12
        )

        self.assertEqual(result["record_count"], 2)
        self.assertEqual(result["status"], "written")
        report_wb = load_workbook(result["output"], data_only=False)
        ws = report_wb["Time Clock Report"]
        self.assertEqual(
            [ws.cell(1, col).value for col in range(1, 11)],
            EXPECTED_HEADERS,
        )
        self.assertEqual(ws.max_row, 3)
        self.assertEqual([ws.cell(row, 3).value for row in (2, 3)], [
            "PBS-OPS-013", "PBS-OPS-013",
        ])
        self.assertEqual(ws.cell(2, 1).value, "Sales")
        self.assertEqual(ws.cell(2, 2).value, "Noor Hassan")
        self.assertIn(ws.cell(2, 9).value, (None, ""))
        self.assertEqual(ws.cell(2, 10).value, "Clock-out Missing")
        self.assertEqual(ws.cell(3, 9).value, "Clock-in Note")
        self.assertEqual(ws.cell(3, 10).value, "Clock-out Note")
        self.assertEqual(ws.cell(2, 6).value, '=IF(OR(D2="",E2=""),"",E2-D2)')
        self.assertEqual(ws.cell(3, 7).value, '=IF(F3="","",F3*24)')
        report_wb.close()

    def test_raises_when_employee_has_no_records(self):
        self._write_daily_report("2026-12-01", [[
            "Sales", "Other Employee", "PBS-SLS-011",
            datetime(2026, 12, 1, 19), datetime(2026, 12, 2, 4),
            None, None, "Work", "", "",
        ]])

        with self.assertRaisesRegex(ValueError, "No daily attendance records"):
            generate_consolidated_employee_report(
                self.attendance_root, "PBS-SLS-008", 2026, 12
            )

    def test_employee_id_alone_includes_reports_from_multiple_months(self):
        self._write_daily_report("2026-12-31", [[
            "Sales", "Noor Hassan", "00000013",
            datetime(2026, 12, 31, 21), datetime(2027, 1, 1, 6),
            None, None, "Work", "", "",
        ]])
        january_folder = self.attendance_root / "01-2027-daily-reports"
        january_folder.mkdir()
        wb = Workbook()
        ws = wb.active
        ws.title = "Time Clock Report"
        ws.append(EXPECTED_HEADERS)
        ws.append([
            "Sales", "Noor Hassan", "00000013",
            datetime(2027, 1, 1, 21), datetime(2027, 1, 2, 6),
            None, None, "Work", "", "",
        ])
        wb.save(january_folder / "2027-01-01.xlsx")
        wb.close()

        result = generate_consolidated_employee_report(
            self.attendance_root, "00000013"
        )

        self.assertEqual(result["report_month"], "all-dates")
        self.assertEqual(result["record_count"], 2)
        self.assertEqual(result["output"].parent.name, "consolidated")
        report_wb = load_workbook(result["output"], data_only=False)
        ws = report_wb["Time Clock Report"]
        self.assertEqual(ws.cell(2, 4).value, datetime(2026, 12, 31, 21))
        self.assertEqual(ws.cell(3, 4).value, datetime(2027, 1, 1, 21))
        report_wb.close()


if __name__ == "__main__":
    unittest.main()
