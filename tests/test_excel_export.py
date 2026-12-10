"""Excel row-formatting and COM-adapter tests for excel_export.py.

unittest discovery calls these tests with fake Excel objects, so no running
Excel installation is needed.
"""

import sys
import types
import unittest
from unittest.mock import patch

from excel_export import (
    EXPORT_HEADERS,
    ExportResult,
    export_programs_to_open_excel,
)
from task_storage import PROGRAM_INFO_FIELDS, PROGRAM_MILESTONES


class FakeRange:
    def __init__(self, discard_values=False):
        self.Font = types.SimpleNamespace(Bold=False)
        self.NumberFormat = None
        self._value = None
        self.size = None
        self.discard_values = discard_values
        self.selected = False

    @property
    def Value(self):
        return self._value

    @Value.setter
    def Value(self, value):
        if not self.discard_values:
            self._value = value

    def Resize(self, rows, columns):
        self.size = (rows, columns)
        return self

    def Select(self):
        self.selected = True


class FakeSheet:
    def __init__(self, name, discard_values=False):
        self.Name = name
        self.cleared = False
        self.activated = False
        self.discard_values = discard_values
        self.ranges = []
        self.UsedRange = types.SimpleNamespace(
            ClearContents=self.clear_contents
        )
        self.Columns = types.SimpleNamespace(AutoFit=lambda: None)

    def clear_contents(self):
        self.cleared = True

    def Range(self, address):
        result = FakeRange(self.discard_values)
        self.ranges.append(result)
        return result

    def Activate(self):
        self.activated = True


class FakeWorksheets:
    def __init__(self, sheets):
        self.sheets = sheets

    @property
    def Count(self):
        return len(self.sheets)

    def __call__(self, index):
        return self.sheets[index - 1]

    def Add(self):
        sheet = FakeSheet("")
        self.sheets.append(sheet)
        return sheet


class FakeWorkbook:
    def __init__(self, sheets, name="Book2.xlsx"):
        self.Name = name
        self.Worksheets = FakeWorksheets(sheets)
        self.activated = False

    def Activate(self):
        self.activated = True


class ExcelExportTests(unittest.TestCase):
    def setUp(self):
        self.com_error = type("ComError", (Exception,), {})
        self.pywintypes = types.ModuleType("pywintypes")
        self.pywintypes.com_error = self.com_error
        self.client = types.ModuleType("win32com.client")
        self.win32com = types.ModuleType("win32com")
        self.win32com.__path__ = []
        self.win32com.client = self.client
        self.modules = patch.dict(
            sys.modules,
            {
                "pywintypes": self.pywintypes,
                "win32com": self.win32com,
                "win32com.client": self.client,
            },
        )
        self.modules.start()
        self.addCleanup(self.modules.stop)

    def program_data(self):
        info = {field: "" for field in PROGRAM_INFO_FIELDS}
        info.update({"Type": "FC", "Gage": "Gage 1", "Math": "Math 1"})
        milestones = {milestone: "" for milestone in PROGRAM_MILESTONES}
        milestones["RFQ"] = "2026-12-02"
        return [
            {
                "id": "program-1",
                "name": "Program 1",
                "selected_gage_id": "gage-1",
                "gages": [
                    {
                        "id": "gage-1",
                        "info": info,
                        "milestones": milestones,
                        "notes": "First gage notes",
                    },
                    {
                        "id": "gage-2",
                        "info": {**info, "Gage": "Gage 2"},
                        "milestones": {milestone: "" for milestone in PROGRAM_MILESTONES},
                        "notes": "Second gage notes",
                    },
                ],
            }
        ]

    def test_writes_all_gages_and_replaces_the_named_worksheet(self):
        sheet = FakeSheet("Gage Summary")
        workbook = FakeWorkbook([sheet])
        excel = types.SimpleNamespace(ActiveWorkbook=workbook)
        self.client.GetActiveObject = lambda name: excel

        result = export_programs_to_open_excel(self.program_data())

        self.assertEqual(result, ExportResult(2, "Book2.xlsx"))
        self.assertTrue(sheet.cleared)
        self.assertTrue(workbook.activated)
        self.assertTrue(sheet.activated)
        output = sheet.ranges[0]
        self.assertEqual(output.size, (3, len(EXPORT_HEADERS)))
        self.assertEqual(output.Value[0], EXPORT_HEADERS)
        self.assertEqual(output.Value[1][0], "Program 1")
        self.assertEqual(output.Value[1][4], "Gage 1")
        self.assertEqual(output.Value[1][9], "2026-12-02")
        self.assertEqual(output.Value[1][-1], "First gage notes")
        self.assertEqual(output.Value[2][4], "Gage 2")
        self.assertEqual(output.Value[2][-1], "Second gage notes")
        self.assertTrue(sheet.ranges[1].Font.Bold)
        self.assertTrue(sheet.ranges[2].selected)

    def test_creates_gage_summary_worksheet_if_missing(self):
        workbook = FakeWorkbook([])
        excel = types.SimpleNamespace(ActiveWorkbook=workbook)
        self.client.GetActiveObject = lambda name: excel

        result = export_programs_to_open_excel(self.program_data())

        self.assertEqual(workbook.Worksheets.Count, 1)
        self.assertEqual(workbook.Worksheets(1).Name, "Gage Summary")
        self.assertEqual(result.rows_written, 2)

    def test_refuses_to_report_success_when_excel_does_not_store_the_data(self):
        sheet = FakeSheet("Gage Summary", discard_values=True)
        workbook = FakeWorkbook([sheet])
        self.client.GetActiveObject = lambda name: types.SimpleNamespace(
            ActiveWorkbook=workbook
        )

        with self.assertRaisesRegex(RuntimeError, "did not confirm"):
            export_programs_to_open_excel(self.program_data())

    def test_does_not_clear_a_worksheet_when_no_saved_gages_exist(self):
        self.client.GetActiveObject = lambda name: self.fail(
            "Excel should not be contacted when there are no gages."
        )
        programs = [{"id": "program-1", "name": "Program 1", "gages": []}]

        with self.assertRaisesRegex(RuntimeError, "no saved gage records"):
            export_programs_to_open_excel(programs)

    def test_reports_when_excel_is_not_running(self):
        self.client.GetActiveObject = lambda name: (_ for _ in ()).throw(
            self.com_error("not running")
        )

        with self.assertRaisesRegex(RuntimeError, "Start Excel"):
            export_programs_to_open_excel(self.program_data())

    def test_reports_when_excel_has_no_active_workbook(self):
        self.client.GetActiveObject = lambda name: types.SimpleNamespace(
            ActiveWorkbook=None
        )

        with self.assertRaisesRegex(RuntimeError, "Open an Excel workbook"):
            export_programs_to_open_excel(self.program_data())


if __name__ == "__main__":
    unittest.main()
