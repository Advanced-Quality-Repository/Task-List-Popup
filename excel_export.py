"""Format program records and write them to an open Excel workbook.

program_management.py calls export_programs_to_open_excel only after the user
chooses Write to Excel. This module reads schemas from task_storage.py and does
not import UI code.
"""

from typing import NamedTuple

from task_storage import PROGRAM_MILESTONES, PROGRAM_TABLE_FIELDS, Program

SHEET_NAME = "Gage Summary"
EXPORT_HEADERS = tuple(label for label, _ in PROGRAM_TABLE_FIELDS) + (
    *PROGRAM_MILESTONES,
    "Notes",
)


class ExportResult(NamedTuple):
    rows_written: int
    workbook_name: str


def build_export_rows(programs: list[Program]) -> list[tuple[str, ...]]:
    rows = []
    for program in programs:
        for gage in program["gages"]:
            values = [program["name"]]
            values.extend(
                gage["info"][field] for _, field in PROGRAM_TABLE_FIELDS[1:]
            )
            values.extend(
                gage["milestones"][milestone] for milestone in PROGRAM_MILESTONES
            )
            values.append(gage["notes"])
            rows.append(tuple(values))
    return rows


def export_programs_to_open_excel(
    programs: list[Program], sheet_name: str = SHEET_NAME
) -> ExportResult:
    try:
        import pywintypes
        from win32com.client import GetActiveObject
    except ImportError as error:
        raise RuntimeError(
            "Excel integration is unavailable. Install the app dependencies first."
        ) from error

    rows = build_export_rows(programs)
    if not rows:
        raise RuntimeError("There are no saved gage records to write to Excel.")

    data = [EXPORT_HEADERS, *rows]
    try:
        excel = GetActiveObject("Excel.Application")
    except pywintypes.com_error as error:
        raise RuntimeError(
            "Start Excel and open a workbook before writing gage data."
        ) from error

    try:
        workbook = excel.ActiveWorkbook
        if workbook is None:
            raise RuntimeError("Open an Excel workbook before writing gage data.")

        worksheets = workbook.Worksheets
        worksheet = None
        for index in range(1, worksheets.Count + 1):
            candidate = worksheets(index)
            if candidate.Name == sheet_name:
                worksheet = candidate
                break
        if worksheet is None:
            worksheet = worksheets.Add()
            worksheet.Name = sheet_name

        workbook.Activate()
        worksheet.Activate()
        worksheet.UsedRange.ClearContents()
        destination = worksheet.Range("A1").Resize(len(data), len(EXPORT_HEADERS))
        destination.NumberFormat = "@"
        destination.Value = tuple(data)
        written_data = destination.Value
        if (
            not isinstance(written_data, tuple)
            or len(written_data) != len(data)
            or any(
                not isinstance(written_row, tuple)
                or len(written_row) != len(EXPORT_HEADERS)
                or any(
                    expected_value
                    and actual_value != expected_value
                    for actual_value, expected_value in zip(
                        written_row, expected_row
                    )
                )
                for written_row, expected_row in zip(written_data, data)
            )
        ):
            raise RuntimeError(
                f"Excel did not confirm the gage data in '{workbook.Name}'."
            )

        worksheet.Range("A1").Resize(1, len(EXPORT_HEADERS)).Font.Bold = True
        worksheet.Columns.AutoFit()
        worksheet.Range("A1").Select()
    except pywintypes.com_error as error:
        raise RuntimeError(
            f"Excel could not update the '{sheet_name}' worksheet."
        ) from error
    return ExportResult(len(rows), workbook.Name)
