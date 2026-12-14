
from __future__ import annotations

import re
import math
from dataclasses import dataclass
from pathlib import Path

import pythoncom
import win32com.client


# ============================================================
# DATA CLASSES
# ============================================================

@dataclass
class MappingRule:
    source_file: str
    source_sheet: str
    source_range: str
    destination_file: str
    destination_sheet: str
    destination_cell: str


@dataclass
class RunReport:
    output_files: list[Path]
    messages: list[str]
    affected_cells: list[str]


# ============================================================
# ADDRESS VALIDATION
# ============================================================

CELL_PATTERN = re.compile(
    r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$",
    re.IGNORECASE
)


def normalize_cell(cell: str) -> str:
    if not isinstance(cell, str):
        raise ValueError("Cell address must be text.")

    cell = cell.strip().replace("$", "").upper()

    match = CELL_PATTERN.fullmatch(cell)

    if not match:
        raise ValueError(f"Invalid Excel cell address: {cell}")

    column, row = match.groups()

    column_number = 0

    for char in column:
        column_number = column_number * 26 + ord(char) - 64

    if column_number > 16384 or int(row) > 1048576:
        raise ValueError(f"Cell outside Excel limits: {cell}")

    return f"{column}{row}"


def normalize_range(address: str) -> str:
    if not isinstance(address, str):
        raise ValueError("Source range must be text.")

    address = address.strip().replace(" ", "").upper()

    parts = address.split(":")

    if len(parts) not in (1, 2):
        raise ValueError(f"Invalid Excel range: {address}")

    start = normalize_cell(parts[0])
    end = normalize_cell(parts[-1])

    def position(cell):
        match = CELL_PATTERN.fullmatch(cell)
        column, row = match.groups()

        column_number = 0

        for char in column:
            column_number = column_number * 26 + ord(char) - 64

        return int(row), column_number

    start_row, start_col = position(start)
    end_row, end_col = position(end)

    if end_row < start_row or end_col < start_col:
        raise ValueError(f"Invalid range order: {address}")

    if start == end:
        return start

    return f"{start}:{end}"


# ============================================================
# COLUMN NUMBER TO EXCEL LETTER
# ============================================================

def column_letter(number: int) -> str:
    result = ""

    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result

    return result


def cell_address(row: int, column: int) -> str:
    return f"{column_letter(column)}{row}"


# ============================================================
# READ SOURCE RANGE
# ============================================================

def read_source_range(
    source_ws,
    start_row: int,
    start_column: int,
    row_count: int,
    column_count: int,
    messages: list[str]
):
    """
    Read the source using absolute worksheet coordinates.

    This deliberately does not use source.Cells.Item().
    Every cell is addressed directly on the worksheet.
    """

    matrix = []

    for row_offset in range(row_count):

        row_values = []

        for column_offset in range(column_count):

            actual_row = start_row + row_offset
            actual_column = start_column + column_offset

            source_cell = source_ws.Cells.Item(
                actual_row,
                actual_column
            )

            value = source_cell.Value2

            row_values.append(value)

        matrix.append(tuple(row_values))

    return tuple(matrix)


# ============================================================
# VALUE COMPARISON
# ============================================================

def values_equal(expected, actual) -> bool:

    if expected is None and actual is None:
        return True

    if isinstance(expected, float) and isinstance(actual, float):

        if math.isnan(expected) and math.isnan(actual):
            return True

    return expected == actual


# ============================================================
# WRITE DESTINATION RANGE
# ============================================================

def write_and_verify(
    destination_ws,
    matrix,
    row_count: int,
    column_count: int,
    destination_start_row: int,
    destination_start_column: int,
    messages: list[str]
):
    """
    Write each cell using absolute worksheet coordinates.

    Does not use clipboard or PasteSpecial.
    Does not overwrite destination formatting.
    """

    written_count = 0

    for row_offset in range(row_count):

        for column_offset in range(column_count):

            expected = matrix[row_offset][column_offset]

            actual_row = destination_start_row + row_offset
            actual_column = destination_start_column + column_offset

            address = cell_address(
                actual_row,
                actual_column
            )

            # Address the destination cell directly on the worksheet.
            destination_cell = destination_ws.Cells.Item(
                actual_row,
                actual_column
            )

            # Write the value.
            try:

                destination_cell.Value2 = expected

            except Exception as exc:

                raise ValueError(
                    f"Could not write destination cell {address}: {exc}"
                ) from exc

            # Read back and verify.
            actual = destination_cell.Value2

            if not values_equal(expected, actual):

                raise ValueError(
                    f"Verification failed at destination cell {address}.\n"
                    f"Expected: {expected!r}\n"
                    f"Received: {actual!r}"
                )

            written_count += 1

    messages.append(
        f"Successfully wrote and verified {written_count} cells."
    )

    return written_count


# ============================================================
# MAIN AUTOMATION ENGINE
# ============================================================

def run_mappings(
    workbook_paths: list[Path],
    rules: list[MappingRule]
) -> RunReport:

    if not workbook_paths:
        raise ValueError("Please select Excel workbooks.")

    if not rules:
        raise ValueError("Please add at least one mapping.")

    # --------------------------------------------------------
    # WORKBOOK PATHS
    # --------------------------------------------------------

    by_name = {
        Path(path).name: Path(path).resolve()
        for path in workbook_paths
    }

    if len(by_name) != len(workbook_paths):
        raise ValueError(
            "Multiple selected workbooks have the same filename."
        )

    # --------------------------------------------------------
    # VALIDATE WORKBOOKS
    # --------------------------------------------------------

    for name, path in by_name.items():

        if not path.exists():
            raise FileNotFoundError(
                f"Workbook not found: {path}"
            )

        if path.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
            raise ValueError(
                f"Unsupported Excel file: {name}"
            )

    # --------------------------------------------------------
    # VALIDATE MAPPINGS
    # --------------------------------------------------------

    for index, rule in enumerate(rules, start=1):

        if rule.source_file not in by_name:
            raise ValueError(
                f"Mapping {index}: source workbook not selected."
            )

        if rule.destination_file not in by_name:
            raise ValueError(
                f"Mapping {index}: destination workbook not selected."
            )

        rule.source_range = normalize_range(rule.source_range)

        rule.destination_cell = normalize_cell(
            rule.destination_cell
        )

        if not rule.source_sheet or not rule.destination_sheet:
            raise ValueError(
                f"Mapping {index}: worksheet selection is missing."
            )

    # --------------------------------------------------------
    # INITIALIZE EXCEL
    # --------------------------------------------------------

    pythoncom.CoInitialize()

    excel = None
    books = {}
    opened_books = []

    messages = []
    affected_cells = []
    saved_paths = []

    old_screen_updating = None
    old_display_alerts = None
    old_enable_events = None

    try:

        excel = win32com.client.DispatchEx(
            "Excel.Application"
        )

        old_screen_updating = excel.ScreenUpdating
        old_display_alerts = excel.DisplayAlerts
        old_enable_events = excel.EnableEvents

        excel.Visible = False
        excel.ScreenUpdating = False
        excel.DisplayAlerts = False

        # Keep Excel's existing calculation mode.
        # Do not force full-workbook recalculation.

        # ----------------------------------------------------
        # OPEN WORKBOOKS
        # ----------------------------------------------------

        for name, path in by_name.items():

            workbook = excel.Workbooks.Open(
                Filename=str(path),
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
                AddToMru=False
            )

            if workbook.ReadOnly:

                workbook.Close(SaveChanges=False)

                raise PermissionError(
                    f"{name} opened as read-only. "
                    "Close other Excel instances using this file."
                )

            books[name] = workbook
            opened_books.append(workbook)

            messages.append(
                f"Opened workbook: {name}"
            )

        # ----------------------------------------------------
        # EXECUTE MAPPINGS
        # ----------------------------------------------------

        for index, rule in enumerate(rules, start=1):

            messages.append("")
            messages.append(
                f"========== MAPPING {index} =========="
            )

            source_wb = books[rule.source_file]
            destination_wb = books[rule.destination_file]

            # Get source worksheet.
            try:

                source_ws = source_wb.Worksheets.Item(
                    rule.source_sheet
                )

            except Exception as exc:

                raise ValueError(
                    f"Mapping {index}: source sheet "
                    f"'{rule.source_sheet}' not found."
                ) from exc

            # Get destination worksheet.
            try:

                destination_ws = destination_wb.Worksheets.Item(
                    rule.destination_sheet
                )

            except Exception as exc:

                raise ValueError(
                    f"Mapping {index}: destination sheet "
                    f"'{rule.destination_sheet}' not found."
                ) from exc

            # ------------------------------------------------
            # SOURCE RANGE
            # ------------------------------------------------

            source = source_ws.Range(
                rule.source_range
            )

            source_start_row = int(source.Row)
            source_start_column = int(source.Column)

            row_count = int(source.Rows.Count)
            column_count = int(source.Columns.Count)

            source_address = source.Address

            messages.append(
                f"Source: {rule.source_file} | "
                f"{rule.source_sheet}!{source_address}"
            )

            messages.append(
                f"Source starting position: "
                f"{cell_address(source_start_row, source_start_column)}"
            )

            messages.append(
                f"Source dimensions: {row_count} x {column_count}"
            )

            # ------------------------------------------------
            # DESTINATION STARTING CELL
            # ------------------------------------------------

            destination_start = destination_ws.Range(
                rule.destination_cell
            )

            destination_start_row = int(destination_start.Row)
            destination_start_column = int(destination_start.Column)

            # Check Excel row limit.
            if destination_start_row + row_count - 1 > 1048576:

                raise ValueError(
                    "Destination exceeds Excel row limit."
                )

            # Check Excel column limit.
            if destination_start_column + column_count - 1 > 16384:

                raise ValueError(
                    "Destination exceeds Excel column limit."
                )

            destination_end_row = (
                destination_start_row + row_count - 1
            )

            destination_end_column = (
                destination_start_column + column_count - 1
            )

            destination_start_address = cell_address(
                destination_start_row,
                destination_start_column
            )

            destination_end_address = cell_address(
                destination_end_row,
                destination_end_column
            )

            destination_address = (
                f"{destination_start_address}:"
                f"{destination_end_address}"
            )

            messages.append(
                f"Destination: {rule.destination_file} | "
                f"{rule.destination_sheet}!{destination_address}"
            )

            messages.append(
                f"Destination starting position: "
                f"{destination_start_address}"
            )

            messages.append(
                f"Expected destination dimensions: "
                f"{row_count} x {column_count}"
            )

            # ------------------------------------------------
            # READ COMPLETE SOURCE BEFORE WRITING
            # ------------------------------------------------

            messages.append(
                "Reading source cells using absolute coordinates..."
            )

            matrix = read_source_range(
                source_ws=source_ws,
                start_row=source_start_row,
                start_column=source_start_column,
                row_count=row_count,
                column_count=column_count,
                messages=messages
            )

            messages.append(
                f"Read {row_count * column_count} source cells."
            )

            messages.append(
                f"First source value: {matrix[0][0]!r}"
            )

            messages.append(
                f"Last source value: {matrix[-1][-1]!r}"
            )

            # ------------------------------------------------
            # WRITE DESTINATION
            # ------------------------------------------------

            messages.append(
                "Writing destination cells using absolute coordinates..."
            )

            write_and_verify(
                destination_ws=destination_ws,
                matrix=matrix,
                row_count=row_count,
                column_count=column_count,
                destination_start_row=destination_start_row,
                destination_start_column=destination_start_column,
                messages=messages
            )

            affected_cells.append(
                f"{rule.destination_file}: "
                f"{rule.destination_sheet}!"
                f"{destination_address}"
            )

        # ----------------------------------------------------
        # SAVE ORIGINAL WORKBOOKS
        # ----------------------------------------------------

        for name, workbook in books.items():

            workbook.Save()

            saved_paths.append(
                by_name[name]
            )

            messages.append(
                f"Saved original workbook: {name}"
            )

        messages.append(
            "Existing Excel calculation mode retained."
        )

        messages.append(
            "No forced full-workbook recalculation performed."
        )

        messages.append(
            "All mappings completed successfully."
        )

        return RunReport(
            output_files=saved_paths,
            messages=messages,
            affected_cells=sorted(set(affected_cells))
        )

    finally:

        # ----------------------------------------------------
        # CLOSE WORKBOOKS
        # ----------------------------------------------------

        for workbook in reversed(opened_books):

            try:
                workbook.Close(SaveChanges=False)

            except Exception:
                pass

        # ----------------------------------------------------
        # RESTORE EXCEL SETTINGS
        # ----------------------------------------------------

        if excel is not None:

            try:

                if old_enable_events is not None:
                    excel.EnableEvents = old_enable_events

                if old_display_alerts is not None:
                    excel.DisplayAlerts = old_display_alerts

                if old_screen_updating is not None:
                    excel.ScreenUpdating = old_screen_updating

            except Exception:
                pass

            try:
                excel.Quit()

            except Exception:
                pass

            excel = None

        pythoncom.CoUninitialize()
