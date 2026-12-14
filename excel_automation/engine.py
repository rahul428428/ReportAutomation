from __future__ import annotations

import math
import re
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import pythoncom
import win32com.client


CELL_PATTERN = re.compile(r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$", re.I)


@dataclass
class AutomationStep:
    name: str
    operation_type: str  # "value" or "copy"
    destination_file: str
    destination_sheet: str
    destination_cell: str
    value: Optional[str] = None
    source_file: Optional[str] = None
    source_sheet: Optional[str] = None
    source_range: Optional[str] = None


@dataclass
class RunReport:
    output_files: list[Path]
    messages: list[str]
    affected_cells: list[str]


def normalize_cell(cell: str) -> str:
    if not isinstance(cell, str):
        raise ValueError("Cell address must be text.")
    cell = cell.strip().replace("$", "").upper()
    match = CELL_PATTERN.fullmatch(cell)
    if not match:
        raise ValueError(f"Invalid Excel cell address: {cell}")
    col, row = match.groups()
    col_num = 0
    for char in col:
        col_num = col_num * 26 + ord(char) - 64
    if col_num > 16384 or int(row) > 1048576:
        raise ValueError(f"Cell outside Excel limits: {cell}")
    return f"{col}{row}"


def normalize_range(address: str) -> str:
    if not isinstance(address, str):
        raise ValueError("Source range must be text.")
    parts = address.strip().replace("$", "").replace(" ", "").upper().split(":")
    if len(parts) not in (1, 2):
        raise ValueError(f"Invalid Excel range: {address}")
    start = normalize_cell(parts[0])
    end = normalize_cell(parts[-1])
    sr, sc = cell_to_position(start)
    er, ec = cell_to_position(end)
    if er < sr or ec < sc:
        raise ValueError(f"Invalid range order: {address}")
    return start if start == end else f"{start}:{end}"


def cell_to_position(cell: str) -> tuple[int, int]:
    match = CELL_PATTERN.fullmatch(normalize_cell(cell))
    col, row = match.groups()
    col_num = 0
    for char in col:
        col_num = col_num * 26 + ord(char) - 64
    return int(row), col_num


def column_letter(number: int) -> str:
    result = ""
    while number:
        number, rem = divmod(number - 1, 26)
        result = chr(65 + rem) + result
    return result


def cell_address(row: int, col: int) -> str:
    return f"{column_letter(col)}{row}"


def calculate_destination_range(source_range: str, destination_cell: str) -> str:
    source_range = normalize_range(source_range)
    destination_cell = normalize_cell(destination_cell)
    start, end = (source_range.split(":") + [source_range.split(":")[-1]])[:2]
    sr, sc = cell_to_position(start)
    er, ec = cell_to_position(end)
    dr, dc = cell_to_position(destination_cell)
    rows, cols = er - sr + 1, ec - sc + 1
    end_row, end_col = dr + rows - 1, dc + cols - 1
    if end_row > 1048576 or end_col > 16384:
        raise ValueError("Destination exceeds Excel worksheet limits.")
    return f"{destination_cell}:{cell_address(end_row, end_col)}"


def _wait_for_calculation(excel, messages: list[str], timeout: int = 120) -> None:
    """Run Excel's normal calculation and wait for its calculation state."""
    try:
        # xlCalculationState: 0 = Done, 1 = Calculating, 2 = Pending
        excel.Calculate()
        deadline = time.monotonic() + timeout
        while int(excel.CalculationState) != 0:
            if time.monotonic() > deadline:
                raise TimeoutError(
                    f"Excel calculation did not finish within {timeout} seconds."
                )
            pythoncom.PumpWaitingMessages()
            time.sleep(0.1)
        messages.append("Excel calculation completed; calculation state is Done.")
    except Exception as exc:
        raise RuntimeError(f"Excel calculation failed or timed out: {exc}") from exc


def _ensure_no_formula(destination_range, label: str) -> None:
    """Protect existing formulas from accidental replacement."""
    try:
        has_formula = destination_range.HasFormula
        if has_formula is True:
            raise ValueError(
                f"{label} contains formula(s). This step was stopped to protect "
                "existing formulas. Choose a non-formula destination cell/range."
            )
        # Mixed formula/non-formula ranges return None in Excel COM.
        if has_formula is None:
            formulas = destination_range.Formula
            if isinstance(formulas, tuple):
                for row in formulas:
                    if isinstance(row, tuple):
                        if any(isinstance(v, str) and v.startswith("=") for v in row):
                            raise ValueError(
                                f"{label} contains formula(s). This step was stopped "
                                "to protect existing formulas."
                            )
                    elif isinstance(row, str) and row.startswith("="):
                        raise ValueError(
                            f"{label} contains formula(s). This step was stopped "
                            "to protect existing formulas."
                        )
            elif isinstance(formulas, str) and formulas.startswith("="):
                raise ValueError(
                    f"{label} contains a formula. This step was stopped to protect it."
                )
    except ValueError:
        raise
    except Exception as exc:
        raise RuntimeError(f"Could not check formulas in {label}: {exc}") from exc


def _read_matrix(ws, source_range):
    rng = ws.Range(source_range)
    rows = int(rng.Rows.Count)
    cols = int(rng.Columns.Count)
    raw = rng.Value2
    if rows == 1 and cols == 1:
        matrix = ((raw,),)
    elif rows == 1:
        matrix = (tuple(raw),)
    elif cols == 1:
        matrix = tuple((row[0] if isinstance(row, tuple) else row,) for row in raw)
    else:
        matrix = tuple(tuple(row) for row in raw)
    if len(matrix) != rows or any(len(row) != cols for row in matrix):
        raise ValueError(
            f"Excel returned an unexpected source shape for {source_range}; "
            f"expected {rows} x {cols}."
        )
    return matrix, rows, cols


def _values_equal(a, b):
    if a is None and b is None:
        return True
    if isinstance(a, float) and isinstance(b, float):
        if math.isnan(a) and math.isnan(b):
            return True
    return a == b


def _write_matrix(ws, start_cell: str, matrix, rows: int, cols: int, label: str):
    dest_start = ws.Range(start_cell)
    start_row, start_col = int(dest_start.Row), int(dest_start.Column)
    end_row, end_col = start_row + rows - 1, start_col + cols - 1
    if end_row > 1048576 or end_col > 16384:
        raise ValueError(f"{label} exceeds Excel worksheet limits.")
    end_cell = cell_address(end_row, end_col)
    dest_range = ws.Range(start_cell, end_cell)
    _ensure_no_formula(dest_range, label)

    # A 2-D tuple assignment is fast and preserves destination formatting.
    payload = matrix
    if rows == 1 and cols == 1:
        dest_range.Value2 = payload[0][0]
    elif rows == 1:
        dest_range.Value2 = (payload[0],)
    elif cols == 1:
        dest_range.Value2 = tuple((r[0],) for r in payload)
    else:
        dest_range.Value2 = payload

    # Verify dimensions and values after writing.
    actual, actual_rows, actual_cols = _read_matrix(ws, f"{start_cell}:{end_cell}")
    if (actual_rows, actual_cols) != (rows, cols):
        raise ValueError(f"Destination verification failed for {label}: wrong dimensions.")
    for r in range(rows):
        for c in range(cols):
            if not _values_equal(matrix[r][c], actual[r][c]):
                raise ValueError(
                    f"Verification failed at {cell_address(start_row+r, start_col+c)}. "
                    f"Expected {matrix[r][c]!r}, received {actual[r][c]!r}."
                )
    return f"{start_cell}:{end_cell}", rows * cols


def run_automation(workbook_paths: list[Path], steps: list[AutomationStep]) -> RunReport:
    if not workbook_paths:
        raise ValueError("Please add at least one workbook.")
    if not steps:
        raise ValueError("Please add at least one automation step.")

    by_name = {Path(p).name: Path(p).resolve() for p in workbook_paths}
    if len(by_name) != len(workbook_paths):
        raise ValueError("Two selected workbooks have the same filename.")
    for name, path in by_name.items():
        if not path.exists():
            raise FileNotFoundError(f"Workbook not found: {path}")
        if path.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
            raise ValueError(f"Unsupported Excel file: {name}")

    # Validate all steps before opening Excel.
    for i, step in enumerate(steps, 1):
        if not step.name.strip():
            raise ValueError(f"Step {i}: operation name is required.")
        if step.operation_type not in ("value", "copy"):
            raise ValueError(f"Step {i}: unsupported operation type.")
        if step.destination_file not in by_name:
            raise ValueError(f"Step {i}: destination workbook is not loaded.")
        if not step.destination_sheet:
            raise ValueError(f"Step {i}: destination worksheet is missing.")
        step.destination_cell = normalize_cell(step.destination_cell)
        if step.operation_type == "copy":
            if step.source_file not in by_name:
                raise ValueError(f"Step {i}: source workbook is not loaded.")
            if not step.source_sheet:
                raise ValueError(f"Step {i}: source worksheet is missing.")
            step.source_range = normalize_range(step.source_range or "")

    pythoncom.CoInitialize()
    excel = None
    books = {}
    opened = []
    messages = []
    affected = []
    saved = []
    old_settings = {}

    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        for prop in ("ScreenUpdating", "DisplayAlerts", "EnableEvents"):
            old_settings[prop] = getattr(excel, prop)
        excel.Visible = False
        excel.ScreenUpdating = False
        excel.DisplayAlerts = False

        for name, path in by_name.items():
            wb = excel.Workbooks.Open(
                Filename=str(path),
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
                AddToMru=False,
            )
            if wb.ReadOnly:
                wb.Close(SaveChanges=False)
                raise PermissionError(
                    f"{name} opened read-only. Close other Excel instances using it."
                )
            books[name] = wb
            opened.append(wb)
            messages.append(f"Opened workbook: {name}")

        for index, step in enumerate(steps, 1):
            messages.extend(["", f"========== STEP {index}: {step.name} =========="])
            dest_wb = books[step.destination_file]
            try:
                dest_ws = dest_wb.Worksheets.Item(step.destination_sheet)
            except Exception as exc:
                raise ValueError(
                    f"Step {index}: destination sheet '{step.destination_sheet}' "
                    f"not found in {step.destination_file}."
                ) from exc

            if step.operation_type == "value":
                dest = dest_ws.Range(step.destination_cell)
                _ensure_no_formula(dest, f"{step.destination_file}!{step.destination_sheet}!{step.destination_cell}")
                # Text entry is literal text; numeric-looking input is converted to a number.
                raw = step.value if step.value is not None else ""
                if raw == "":
                    value = ""
                else:
                    try:
                        value = float(raw) if "." in raw else int(raw)
                    except (TypeError, ValueError):
                        value = raw
                dest.Value2 = value
                actual = dest.Value2
                if not _values_equal(value, actual):
                    raise ValueError(
                        f"Verification failed at {step.destination_cell}: "
                        f"expected {value!r}, received {actual!r}."
                    )
                destination_address = step.destination_cell
                messages.append(
                    f"Entered value {value!r} into "
                    f"{step.destination_file}!{step.destination_sheet}!{destination_address}."
                )
                affected.append(
                    f"{step.destination_file}: {step.destination_sheet}!{destination_address}"
                )

            else:
                src_wb = books[step.source_file]
                try:
                    src_ws = src_wb.Worksheets.Item(step.source_sheet)
                except Exception as exc:
                    raise ValueError(
                        f"Step {index}: source sheet '{step.source_sheet}' "
                        f"not found in {step.source_file}."
                    ) from exc

                matrix, rows, cols = _read_matrix(src_ws, step.source_range)
                destination_address, count = _write_matrix(
                    dest_ws, step.destination_cell, matrix, rows, cols,
                    f"{step.destination_file}!{step.destination_sheet}!{step.destination_cell}",
                )
                messages.append(
                    f"Copied {step.source_file}!{step.source_sheet}!{step.source_range} "
                    f"to {step.destination_file}!{step.destination_sheet}!{destination_address} "
                    f"({rows} x {cols}, {count} cells)."
                )
                affected.append(
                    f"{step.destination_file}: {step.destination_sheet}!{destination_address}"
                )

            # Critical sequencing: calculate and wait before starting the next step.
            _wait_for_calculation(excel, messages)

        for name, wb in books.items():
            wb.Save()
            saved.append(by_name[name])
            messages.append(f"Saved original workbook: {name}")

        messages.append("All automation steps completed in the configured order.")
        return RunReport(saved, messages, affected)

    finally:
        for wb in reversed(opened):
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            for prop, value in old_settings.items():
                try:
                    setattr(excel, prop, value)
                except Exception:
                    pass
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


# Backwards-compatible alias for older imports.
def run_mappings(workbook_paths: list[Path], rules: list[AutomationStep]) -> RunReport:
    return run_automation(workbook_paths, rules)
