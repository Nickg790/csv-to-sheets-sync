import contextlib
import importlib.util
import io
import json
import os
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

import sync  # noqa: E402

MESSY = ROOT / "fixtures" / "orders_messy.csv"
MESSY_EXCEL = ROOT / "fixtures" / "orders_messy.xlsx"
EXPECTED = ROOT / "fixtures" / "orders_expected.csv"


class FakeWorksheet:
    """Stands in for a Google Sheets tab: a grid of cells plus a count of writes."""

    title = "Orders"

    def __init__(self, table=(), row_count=5):
        self.table = [list(row) for row in table]
        self.row_count = row_count
        self.writes = []

    def get_all_values(self, value_render_option):
        assert value_render_option == "UNFORMATTED_VALUE"
        return [list(row) for row in self.table] or [[]]

    def add_rows(self, rows):
        self.row_count += rows

    def batch_update(self, data, value_input_option):
        assert value_input_option == "RAW"
        self.writes.append(data)
        for block in data:
            first = int("".join(filter(str.isdigit, block["range"].split(":")[0])))
            for offset, values in enumerate(block["values"]):
                index = first - 1 + offset
                assert index < self.row_count, "wrote past the end of the sheet"
                while len(self.table) <= index:
                    self.table.append([])
                self.table[index][: len(values)] = values


class SyncCase(unittest.TestCase):
    """Shared setup and helpers."""

    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)
        self.out = self.folder / "clean.csv"
        self.rejected = self.folder / "rejected.csv"
        self.rules = sync.load_rules(ROOT / "rules.json")

    def sync(self, target=None, source=MESSY, write=True):
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            sync.run(source, self.rules, target or sync.CsvTarget(self.out), self.rejected, write)
        return output.getvalue()

    def rows(self, path):
        return sync.CsvTarget(path).read()

    def source_with(self, *lines):
        path = self.folder / "source.csv"
        header = "Order ID,Order Date,Customer,Email,Phone,Amount,Status"
        path.write_text("\n".join([header, *lines]), encoding="utf-8")
        return path


class SyncTest(SyncCase):
    def test_clean_output_matches_the_expected_file(self):
        self.sync()
        self.assertEqual(self.rows(self.out), self.rows(EXPECTED))

    def test_every_source_row_is_accounted_for(self):
        result = sync.clean_file(MESSY, self.rules)
        sorted_rows = sum(len(result[name]) for name in ("clean", "duplicates", "rejected"))
        self.assertEqual(result["read"], sorted_rows + result["blank"])
        self.assertEqual(result["read"], 24)

    def test_bad_rows_are_saved_with_line_and_reason(self):
        self.sync()
        rejected = self.rows(self.rejected)[1:]
        self.assertEqual([row[0] for row in rejected], ["7", "9", "14", "15", "20"])
        self.assertEqual(rejected[0][1], "order_id is missing")
        self.assertIn("Tom Becker", rejected[0])

    def test_dry_run_saves_nothing(self):
        self.assertIn("15 to add", self.sync(write=False))
        self.assertFalse(self.out.exists())
        self.assertFalse(self.rejected.exists())

    def test_second_run_adds_nothing(self):
        self.sync()
        before = self.out.read_bytes()
        self.assertIn("0 to add, 0 to update, 15 unchanged", self.sync())
        self.assertEqual(self.out.read_bytes(), before)

    def test_changed_row_is_updated_and_other_rows_stay(self):
        self.sync()
        source = self.source_with(
            "ORD-1009,2026-11-08,Sofia Lindqvist,sofia.lindqvist@example.com,,$64.00,Shipped"
        )
        self.assertIn("0 to add, 1 to update, 0 unchanged", self.sync(source=source))
        table = self.rows(self.out)
        self.assertEqual(len(table), 16)
        self.assertEqual(table[7][0], "ORD-1009")
        self.assertEqual(table[7][6], "Shipped")

    def test_unexpected_target_header_is_not_overwritten(self):
        self.out.write_text("something,else\n1,2\n", encoding="utf-8")
        with self.assertRaisesRegex(sync.SyncError, "nothing was changed"):
            self.sync()
        self.assertEqual(self.out.read_text(encoding="utf-8"), "something,else\n1,2\n")

    def test_missing_source_column_stops_the_run(self):
        source = self.folder / "short.csv"
        source.write_text("Order ID,Customer\nORD-1,Dana\n", encoding="utf-8")
        with self.assertRaisesRegex(sync.SyncError, "Order Date"):
            self.sync(source=source)

    def test_formulas_and_uneven_rows_are_rejected(self):
        source = self.source_with(
            "ORD-1,2026-11-02,=HYPERLINK(0),a@example.com,,$1.00,Pending",
            "ORD-2,2026-11-02,Dana,a@example.com,,$1,000.00,Pending",
        )
        reasons = [reason for _, reason, _ in sync.clean_file(source, self.rules)["rejected"]]
        self.assertIn("formula", reasons[0])
        self.assertIn("8 columns", reasons[1])

    def test_money_formats(self):
        for raw, clean in {
            "$1,240.5": "1240.50", "(45)": "-45.00", "-$3": "-3.00", "($0)": "0.00",
        }.items():
            self.assertEqual(sync.clean_money(raw, {}), clean)
        for raw in ("1.240,00", "12,40", "(-45)", "1.999", "free"):
            with self.assertRaises(ValueError, msg=raw):
                sync.clean_money(raw, {})

    def test_sheet_gets_numbers_and_a_second_run_writes_nothing(self):
        worksheet = FakeWorksheet()
        self.sync(sync.SheetsTarget(worksheet))
        self.assertEqual(len(worksheet.table), 16)
        self.assertEqual(worksheet.table[1][5], 49.9)
        self.assertIn("15 unchanged", self.sync(sync.SheetsTarget(worksheet)))
        self.assertEqual(len(worksheet.writes), 1)

    def test_sheet_notes_beside_the_data_survive_an_update(self):
        header = list(self.rules["columns"])
        old = ["ORD-1001", "2026-11-02", "Dana Whitfield", "dana.whitfield@example.com",
               "212-555-0101", 49.9, "Pending"]
        worksheet = FakeWorksheet([header + ["notes"], old + ["call back"]])
        self.sync(sync.SheetsTarget(worksheet))
        self.assertEqual(worksheet.table[1][6:], ["Shipped", "call back"])
        self.assertEqual(len(worksheet.table), 16)


@unittest.skipUnless(importlib.util.find_spec("openpyxl"), "openpyxl is not installed")
class ExcelTest(SyncCase):
    def workbook_with(self, *rows, extra_sheet=None):
        import openpyxl

        workbook = openpyxl.Workbook()
        workbook.active.title = "Orders"
        workbook.active.append([spec["from"] for spec in self.rules["columns"].values()])
        for row in rows:
            workbook.active.append(row)
        if extra_sheet:
            workbook.create_sheet(extra_sheet)
        path = self.folder / "source.xlsx"
        workbook.save(path)
        workbook.close()
        return path

    def test_excel_sample_gives_the_same_result_as_the_csv(self):
        self.sync(source=MESSY_EXCEL)
        self.assertEqual(self.rows(self.out), self.rows(EXPECTED))
        lines = [row[0] for row in self.rows(self.rejected)[1:]]
        self.assertEqual(lines, ["7", "9", "14", "15", "20"])

    def test_excel_dates_and_numbers_are_read_correctly(self):
        day = datetime(2026, 3, 4)
        path = self.workbook_with(
            [1001.0, day, "Dana", "a@example.com", 2125550101, 0.1 + 0.2, "Pending"],
            [1002, day, "#N/A", "a@example.com", None, 5, "Pending"],
            [1003, datetime(2026, 3, 4, 9, 30), "Dana", "a@example.com", None, 5, "Pending"],
            ["", None, "", None, None, None, ""],
        )
        result = sync.clean_file(path, self.rules)
        self.assertEqual(list(result["clean"][0].values()), [
            "1001", "2026-03-04", "Dana", "a@example.com", "212-555-0101", "0.30", "Pending",
        ])
        reasons = [reason for _, reason, _ in result["rejected"]]
        self.assertIn("spreadsheet error", reasons[0])
        self.assertIn("2026-03-04 09:30:00", reasons[1])
        self.assertEqual(result["read"], 3)

    def test_several_tabs_need_a_sheet_name(self):
        row = [1001, "2026-03-04", "Dana", "a@example.com", None, 5, "Pending"]
        path = self.workbook_with(row, extra_sheet="Notes")
        with self.assertRaisesRegex(sync.SyncError, "Orders, Notes"):
            sync.clean_file(path, self.rules)
        self.rules["sheet"] = "Orders"
        self.assertEqual(len(sync.clean_file(path, self.rules)["clean"]), 1)

    def test_unreadable_excel_file_gives_a_clear_message(self):
        path = self.folder / "broken.xlsx"
        path.write_bytes(b"not a workbook")
        with self.assertRaisesRegex(sync.SyncError, "damaged or protected"):
            sync.clean_file(path, self.rules)


@unittest.skipUnless(importlib.util.find_spec("gspread"), "gspread is not installed")
class GoogleErrorTest(SyncCase):
    EMAIL = "robot@demo.iam.gserviceaccount.com"

    def message_for(self, error, during="batch_update"):
        """Run the real command with Google failing at one step, and return what the user sees."""
        key_file = self.folder / "key.json"
        key_file.write_text(json.dumps({"client_email": self.EMAIL}), encoding="utf-8")
        settings = {"GOOGLE_APPLICATION_CREDENTIALS": str(key_file), "SHEET_TAB": "Orders"}
        worksheet = FakeWorksheet()
        setattr(worksheet, during, mock.Mock(side_effect=error))
        shown = io.StringIO()
        with (
            mock.patch.dict(os.environ, settings),
            mock.patch.object(sync, "open_sheet", return_value=worksheet),
            contextlib.redirect_stdout(io.TextIOWrapper(io.BytesIO())),
            contextlib.redirect_stderr(shown),
        ):
            arguments = [str(MESSY), "--target", "sheets", "--write", "--out", str(self.out)]
            self.assertEqual(sync.main(arguments), 1)
        self.assertEqual(len(shown.getvalue().splitlines()), 1)
        return shown.getvalue()

    def google_says(self, code, message):
        from gspread.exceptions import APIError

        answer = {"error": {"code": code, "message": message, "status": "ERROR"}}
        return APIError(mock.Mock(json=lambda: answer))

    def test_refused_access_names_the_address_to_share_with(self):
        refused = self.google_says(403, "The caller does not have permission")
        hidden = PermissionError()  # gspread raises this when it can't open the sheet
        hidden.__cause__ = refused
        self.assertIn(self.EMAIL, self.message_for(refused))
        self.assertIn(self.EMAIL, self.message_for(hidden, during="get_all_values"))

    def test_api_that_is_turned_off_is_not_reported_as_a_sharing_problem(self):
        error = self.google_says(403, "Google Sheets API has not been used or it is disabled.")
        message = self.message_for(error, during="get_all_values")
        self.assertIn("Turn on the Google Sheets API", message)
        self.assertNotIn(self.EMAIL, message)

    def test_dropped_connection_is_explained(self):
        import google.auth.exceptions
        import requests

        for error in (requests.ConnectionError("reset"), google.auth.exceptions.TransportError("reset")):
            for step in ("get_all_values", "batch_update"):
                self.assertIn("Can't reach Google", self.message_for(error, during=step))

    def test_other_google_errors_show_what_google_said(self):
        error = self.google_says(429, "Quota exceeded.")
        self.assertIn("Google answered: Quota exceeded.", self.message_for(error))

    def test_bugs_in_the_script_are_not_hidden(self):
        with self.assertRaises(ZeroDivisionError):
            self.message_for(ZeroDivisionError())


if __name__ == "__main__":
    unittest.main()
