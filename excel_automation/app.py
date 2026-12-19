from __future__ import annotations

import json
from dataclasses import replace
import re
from difflib import SequenceMatcher
import sys
from pathlib import Path

from PySide6.QtCore import Qt, QStandardPaths
from PySide6.QtWidgets import (
    QApplication, QComboBox, QFileDialog, QGridLayout, QGroupBox,
    QHBoxLayout, QLabel, QLineEdit, QListWidget, QListWidgetItem,
    QMainWindow, QMessageBox, QPushButton, QTableWidget,
    QTableWidgetItem, QTextEdit, QVBoxLayout, QWidget, QStackedWidget,
    QAbstractItemView,
)

from openpyxl import load_workbook

from .engine import (
    AutomationStep, normalize_cell, normalize_range,
    calculate_destination_range, run_automation,
)


def workbook_key(name):
    stem = Path(name).stem.casefold()
    stem = re.sub(r"\b(?:\d{1,2}[.\-_/]\d{1,2}[.\-_/]\d{2,4}|\d{4}[.\-_/]\d{1,2}[.\-_/]\d{1,2})\b", " ", stem)
    stem = re.sub(r"\b(?:rev(?:ision)?|serial|sr|ver(?:sion)?)[\s_(-]*\d+\)?", " ", stem)
    stem = re.sub(r"\b\d{1,2}[-_:]\d{2}[-_:]\d{2}\b", " ", stem)
    return " ".join(re.findall(r"[a-z0-9]+", stem))


def workbook_score(old, new):
    if old.casefold() == new.casefold():
        return 1.0
    a, b = workbook_key(old), workbook_key(new)
    if not a or not b:
        return 0.0
    return SequenceMatcher(None, a, b, autojunk=False).ratio()


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Automation Studio")
        self.resize(1350, 900)

        self.workbook_paths: dict[str, Path] = {}
        self.steps: list[AutomationStep] = []
        self.editing_index: int | None = None
        self._updating_preview = False
        self._restoring = True
        self._state_path = Path(QStandardPaths.writableLocation(QStandardPaths.GenericDataLocation)) / "ExcelAutomationStudio" / "sequence_state.json"

        root = QWidget()
        self.setCentralWidget(root)
        layout = QVBoxLayout(root)

        header = QLabel("Excel Automation Studio")
        header.setStyleSheet("font-size: 24px; font-weight: 700;")
        subtitle = QLabel(
            "Build ordered Excel operations. Excel recalculates between steps "
            "before the next operation starts."
        )
        subtitle.setStyleSheet("color: #64748b;")
        layout.addWidget(header)
        layout.addWidget(subtitle)

        # Workbooks
        files_group = QGroupBox("1. Excel workbooks")
        files_layout = QHBoxLayout(files_group)
        self.file_list = QListWidget()
        files_layout.addWidget(self.file_list, 1)
        file_buttons = QVBoxLayout()
        add_files = QPushButton("Add workbooks")
        add_files.clicked.connect(self.add_workbooks)
        remove_file = QPushButton("Remove selected")
        remove_file.clicked.connect(self.remove_selected_workbook)
        file_buttons.addWidget(add_files)
        file_buttons.addWidget(remove_file)
        self.clear_workbooks_button = QPushButton("Clear All Workbooks")
        self.clear_workbooks_button.clicked.connect(self.clear_all_workbooks)
        file_buttons.addWidget(self.clear_workbooks_button)
        file_buttons.addStretch()
        files_layout.addLayout(file_buttons)
        files_group.setMaximumHeight(155)
        layout.addWidget(files_group, 1)

        # Step editor
        editor_group = QGroupBox("2. Create / edit automation step")
        editor = QGridLayout(editor_group)

        self.operation_type = QComboBox()
        self.operation_type.addItem("Enter Value", "value")
        self.operation_type.addItem("Copy Range", "copy")
        self.operation_name = QLineEdit()
        self.operation_name.setPlaceholderText("GUI label, e.g. Update Meter Reading")

        editor.addWidget(QLabel("Operation type"), 0, 0)
        editor.addWidget(self.operation_type, 0, 1)
        editor.addWidget(QLabel("Operation name (GUI only)"), 0, 2)
        editor.addWidget(self.operation_name, 0, 3, 1, 3)

        # Enter-value fields
        self.value_group = QWidget()
        value_grid = QGridLayout(self.value_group)
        value_grid.setContentsMargins(0, 0, 0, 0)
        self.value_dst_file = QComboBox()
        self.value_dst_sheet = QComboBox()
        self.value_dst_cell = QLineEdit("A1")
        self.value_text = QLineEdit()
        self.value_text.setPlaceholderText("Enter a number or text value")
        value_grid.addWidget(QLabel("Workbook"), 0, 0)
        value_grid.addWidget(self.value_dst_file, 0, 1)
        value_grid.addWidget(QLabel("Worksheet"), 0, 2)
        value_grid.addWidget(self.value_dst_sheet, 0, 3)
        value_grid.addWidget(QLabel("Destination cell"), 1, 0)
        value_grid.addWidget(self.value_dst_cell, 1, 1)
        value_grid.addWidget(QLabel("Value to enter"), 1, 2)
        value_grid.addWidget(self.value_text, 1, 3)

        # Copy-range fields
        self.copy_group = QWidget()
        copy_grid = QGridLayout(self.copy_group)
        copy_grid.setContentsMargins(0, 0, 0, 0)
        self.src_file = QComboBox()
        self.src_sheet = QComboBox()
        self.src_range = QLineEdit("A1:D3")
        self.dst_file = QComboBox()
        self.dst_sheet = QComboBox()
        self.dst_cell = QLineEdit("E1")
        copy_grid.addWidget(QLabel("Source workbook"), 0, 0)
        copy_grid.addWidget(self.src_file, 0, 1)
        copy_grid.addWidget(QLabel("Source worksheet"), 0, 2)
        copy_grid.addWidget(self.src_sheet, 0, 3)
        copy_grid.addWidget(QLabel("Source range"), 0, 4)
        copy_grid.addWidget(self.src_range, 0, 5)
        copy_grid.addWidget(QLabel("Destination workbook"), 1, 0)
        copy_grid.addWidget(self.dst_file, 1, 1)
        copy_grid.addWidget(QLabel("Destination worksheet"), 1, 2)
        copy_grid.addWidget(self.dst_sheet, 1, 3)
        copy_grid.addWidget(QLabel("Destination starting cell"), 1, 4)
        copy_grid.addWidget(self.dst_cell, 1, 5)
        self.destination_preview = QLabel("Expected destination range: —")
        self.destination_preview.setStyleSheet(
            "font-weight: 600; color: #15803d; padding: 4px;"
        )
        copy_grid.addWidget(self.destination_preview, 2, 0, 1, 6)

        self.editor_stack = QStackedWidget()
        self.editor_stack.addWidget(self.value_group)
        self.editor_stack.addWidget(self.copy_group)
        editor.addWidget(self.editor_stack, 1, 0, 1, 6)

        editor_buttons = QHBoxLayout()
        self.add_step_button = QPushButton("Add step to sequence")
        self.add_step_button.clicked.connect(self.add_or_update_step)
        self.clear_editor_button = QPushButton("Clear fields")
        self.clear_editor_button.clicked.connect(self.clear_editor)
        editor_buttons.addStretch()
        editor_buttons.addWidget(self.clear_editor_button)
        editor_buttons.addWidget(self.add_step_button)
        editor.addLayout(editor_buttons, 2, 0, 1, 6)
        layout.addWidget(editor_group)

        # Ordered steps
        steps_group = QGroupBox("3. Automation sequence — steps run from top to bottom")
        steps_layout = QVBoxLayout(steps_group)
        name_row = QHBoxLayout()
        name_row.addWidget(QLabel("Automation Sequence Name"))
        self.sequence_name = QLineEdit("Untitled sequence")
        name_row.addWidget(self.sequence_name)
        steps_layout.addLayout(name_row)
        self.steps_table = QTableWidget(0, 7)
        self.steps_table.setHorizontalHeaderLabels([
            "Order", "Operation name", "Type", "Source / Value",
            "Destination workbook", "Destination sheet", "Destination cell / range",
        ])
        self.steps_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.steps_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.steps_table.setAlternatingRowColors(True)
        self.steps_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        steps_layout.addWidget(QLabel("Edit input values directly in the text boxes below. Other fields are read-only."))
        self.steps_table.horizontalHeader().setStretchLastSection(True)
        steps_layout.addWidget(self.steps_table)

        step_buttons = QHBoxLayout()
        self.load_step_button = QPushButton("Load selected to editor")
        self.load_step_button.clicked.connect(self.load_selected_step)
        self.up_button = QPushButton("Move up")
        self.up_button.clicked.connect(lambda: self.move_step(-1))
        self.down_button = QPushButton("Move down")
        self.down_button.clicked.connect(lambda: self.move_step(1))
        self.remove_step_button = QPushButton("Remove selected step")
        self.remove_step_button.clicked.connect(self.remove_selected_step)
        for button in (self.load_step_button, self.up_button,
                       self.down_button, self.remove_step_button):
            step_buttons.addWidget(button)
        self.clear_all_button = QPushButton("Clear All Operations")
        self.clear_all_button.clicked.connect(self.clear_all_operations)
        step_buttons.addWidget(self.clear_all_button)
        steps_layout.addLayout(step_buttons)

        sequence_file_buttons = QHBoxLayout()
        self.save_sequence_button = QPushButton("Save Sequence File")
        self.save_sequence_button.clicked.connect(self.save_sequence_file)
        self.upload_sequence_button = QPushButton("Upload Sequence File")
        self.upload_sequence_button.clicked.connect(self.upload_sequence_file)
        sequence_file_buttons.addStretch()
        sequence_file_buttons.addWidget(self.save_sequence_button)
        sequence_file_buttons.addWidget(self.upload_sequence_button)
        steps_layout.addLayout(sequence_file_buttons)

        layout.addWidget(steps_group, 7)

        # Run
        run_row = QHBoxLayout()
        self.run_button = QPushButton("Run automation sequence")
        self.run_button.setStyleSheet("font-weight: 700; padding: 10px 20px;")
        self.run_button.clicked.connect(self.run_automation)
        run_row.addStretch()
        run_row.addWidget(self.run_button)
        layout.addLayout(run_row)

        log_group = QGroupBox("Execution log")
        log_layout = QVBoxLayout(log_group)
        self.log = QTextEdit()
        self.log.setReadOnly(True)
        log_layout.addWidget(self.log)
        self.log.setMinimumHeight(55)
        log_group.setMaximumHeight(145)
        layout.addWidget(log_group, 1)

        # Signals
        self.operation_type.currentIndexChanged.connect(self.update_operation_view)
        self.value_dst_file.currentTextChanged.connect(
            lambda _: self.refresh_sheets("value_destination")
        )
        self.src_file.currentTextChanged.connect(lambda _: self.refresh_sheets("source"))
        self.dst_file.currentTextChanged.connect(
            lambda _: self.refresh_sheets("copy_destination")
        )
        self.src_range.textChanged.connect(self.update_destination_preview)
        self.dst_cell.textChanged.connect(self.update_destination_preview)
        self.update_operation_view()
        self.sequence_name.textChanged.connect(self.autosave_sequence)
        self.restore_sequence()
        self._restoring = False

    def update_operation_view(self):
        self.editor_stack.setCurrentIndex(
            0 if self.operation_type.currentData() == "value" else 1
        )

    def add_workbooks(self):
        paths, _ = QFileDialog.getOpenFileNames(
            self, "Select Excel workbooks", "",
            "Excel workbooks (*.xlsx *.xlsm *.xls)"
        )
        added = 0
        selected = {}
        for raw in paths:
            path = Path(raw).resolve()
            name = path.name
            try:
                wb = load_workbook(
                    path, read_only=True, data_only=False,
                    keep_vba=path.suffix.lower() == ".xlsm"
                )
                sheet_names = list(wb.sheetnames)
                wb.close()
            except Exception as exc:
                QMessageBox.warning(self, "Cannot read workbook", f"{name}: {exc}")
                continue
            if name in selected and selected[name][0] != path:
                QMessageBox.warning(self, "Duplicate filename", f"Select only one file named {name}.")
                return
            selected[name] = (path, set(sheet_names))
        if not selected:
            return
        for name, (path, sheet_names) in selected.items():
            if name in self.workbook_paths:
                if self.workbook_paths[name] != path:
                    if QMessageBox.question(self, "Replace workbook path?", f"{self.workbook_paths[name]}\n→ {path}", QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
                        continue
                    self.workbook_paths[name] = path
                added += 1
                continue
            self.workbook_paths[name] = path
            item = QListWidgetItem(f"{name} ({len(sheet_names)} sheets)")
            item.setData(Qt.UserRole, name)
            self.file_list.addItem(item)
            added += 1
        if added:
            self.match_workbooks({n: sheets for n, (p, sheets) in selected.items() if self.workbook_paths.get(n) == p})
            self.refresh_file_combos()
            self.autosave_sequence()

    def required_workbooks(self):
        required = {}
        for step in self.steps:
            required.setdefault(step.destination_file, set()).add(step.destination_sheet)
            if step.source_file:
                required.setdefault(step.source_file, set()).add(step.source_sheet)
        return required

    def match_workbooks(self, candidates):
        self.sync_inline_values()
        required = self.required_workbooks()
        proposals = {}
        reserved = set(required) & set(candidates)
        for old, sheets in required.items():
            if old in candidates:
                if not sheets <= candidates[old]:
                    self.log.append(f"Required sheets missing in {old}")
                continue
            ranked = sorted(((workbook_score(old, new), new) for new, available in candidates.items()
                             if new not in reserved and sheets <= available), reverse=True)
            if not ranked or ranked[0][0] < 0.78:
                self.log.append(f"No confident new match: {old}")
                continue
            score, new = ranked[0]
            if len(ranked) > 1 and score - ranked[1][0] < 0.08:
                self.log.append(f"Ambiguous workbook match: {old}")
                QMessageBox.warning(self, "Ambiguous workbook", f"{old}\nSeveral files match. Add only the intended replacement file or use Load selected to editor.")
                continue
            proposals[old] = new
        collisions = {n for n in proposals.values() if list(proposals.values()).count(n) > 1}
        proposals = {o: n for o, n in proposals.items() if n not in collisions}
        if collisions:
            QMessageBox.warning(self, "Conflicting matches", "Multiple old workbooks match the same new workbook. These replacements were skipped.")
        if not proposals:
            return
        details = "\n\n".join(f"{o}\n→ {n}" for o, n in proposals.items())
        if QMessageBox.question(self, "Confirm workbook replacements", details + "\n\nUpdate every source and destination reference?", QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        for step in self.steps:
            step.destination_file = proposals.get(step.destination_file, step.destination_file)
            if step.source_file:
                step.source_file = proposals.get(step.source_file, step.source_file)
        for old, new in proposals.items():
            self.workbook_paths.pop(old, None)
            for row in range(self.file_list.count() - 1, -1, -1):
                if self.file_list.item(row).data(Qt.UserRole) == old:
                    self.file_list.takeItem(row)
            self.log.append(f"Workbook matched: {old} -> {new}")
        self.clear_editor()
        self.refresh_steps_table()
        self.autosave_sequence()

    def remove_selected_workbook(self):
        item = self.file_list.currentItem()
        if not item:
            return
        name = item.data(Qt.UserRole)
        self.workbook_paths.pop(name, None)
        self.file_list.takeItem(self.file_list.row(item))
        self.steps = [
            s for s in self.steps
            if s.destination_file != name and s.source_file != name
        ]
        self.editing_index = None
        self.refresh_steps_table()
        self.refresh_file_combos()

    def clear_all_workbooks(self):
        if not self.workbook_paths:
            QMessageBox.information(self, "No workbooks", "No workbooks are currently added.")
            return
        if QMessageBox.question(
            self, "Clear all workbooks?",
            "Remove all added workbooks from the active list?\n\n"
            "Your automation sequence and original Excel files will be preserved.",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        ) != QMessageBox.Yes:
            return
        self.workbook_paths.clear()
        self.file_list.clear()
        self.clear_editor()
        self.refresh_file_combos()
        self.autosave_sequence()
        self.log.append("All workbooks cleared. Automation sequence preserved. Add new workbooks to match existing references.")

    def refresh_file_combos(self):
        names = list(self.workbook_paths)
        combos = (self.value_dst_file, self.src_file, self.dst_file)
        for combo in combos:
            current = combo.currentText()
            combo.blockSignals(True)
            combo.clear()
            combo.addItems(names)
            if current in names:
                combo.setCurrentText(current)
            combo.blockSignals(False)
        self.refresh_sheets("value_destination")
        self.refresh_sheets("source")
        self.refresh_sheets("copy_destination")

    def refresh_sheets(self, side):
        if side == "value_destination":
            file_combo, sheet_combo = self.value_dst_file, self.value_dst_sheet
        elif side == "source":
            file_combo, sheet_combo = self.src_file, self.src_sheet
        else:
            file_combo, sheet_combo = self.dst_file, self.dst_sheet
        name = file_combo.currentText()
        sheet_combo.clear()
        if name not in self.workbook_paths:
            return
        try:
            path = self.workbook_paths[name]
            wb = load_workbook(
                path, read_only=True, data_only=False,
                keep_vba=path.suffix.lower() == ".xlsm"
            )
            sheet_combo.addItems(wb.sheetnames)
            wb.close()
        except Exception as exc:
            self.log.append(f"Could not read sheets for {name}: {exc}")

    def update_destination_preview(self):
        if self._updating_preview:
            return
        self._updating_preview = True
        try:
            source = self.src_range.text().strip()
            destination = self.dst_cell.text().strip()
            if not source or not destination:
                self.destination_preview.setText("Expected destination range: —")
            else:
                self.destination_preview.setText(
                    "Expected destination range: "
                    + calculate_destination_range(source, destination)
                )
        except Exception:
            self.destination_preview.setText("Expected destination range: Invalid input")
        finally:
            self._updating_preview = False

    def add_or_update_step(self):
        try:
            name = self.operation_name.text().strip()
            if not name:
                raise ValueError("Enter an operation name. This name is for the GUI only.")
            op_type = self.operation_type.currentData()
            if op_type == "value":
                workbook = self.value_dst_file.currentText()
                sheet = self.value_dst_sheet.currentText()
                cell = normalize_cell(self.value_dst_cell.text())
                if not workbook or not sheet:
                    raise ValueError("Select a destination workbook and worksheet.")
                step = AutomationStep(
                    name=name, operation_type="value",
                    destination_file=workbook, destination_sheet=sheet,
                    destination_cell=cell, value=self.value_text.text()
                )
            else:
                src_file = self.src_file.currentText()
                src_sheet = self.src_sheet.currentText()
                dst_file = self.dst_file.currentText()
                dst_sheet = self.dst_sheet.currentText()
                source_range = normalize_range(self.src_range.text())
                destination_cell = normalize_cell(self.dst_cell.text())
                if not all((src_file, src_sheet, dst_file, dst_sheet)):
                    raise ValueError("Select source and destination workbooks and worksheets.")
                step = AutomationStep(
                    name=name, operation_type="copy",
                    source_file=src_file, source_sheet=src_sheet,
                    source_range=source_range,
                    destination_file=dst_file, destination_sheet=dst_sheet,
                    destination_cell=destination_cell
                )
            if self.editing_index is None:
                self.steps.append(step)
                action = "Added"
            else:
                self.steps[self.editing_index] = step
                action = "Updated"
                self.editing_index = None
                self.add_step_button.setText("Add step to sequence")
            self.refresh_steps_table()
            self.log.append(f"{action} operation: {name}")
            self.clear_editor()
        except Exception as exc:
            QMessageBox.warning(self, "Invalid operation", str(exc))

    def refresh_steps_table(self):
        self.sync_inline_values()
        for row in range(self.steps_table.rowCount()):
            self.steps_table.removeCellWidget(row, 3)
        self.steps_table.clearContents()
        self.steps_table.setRowCount(len(self.steps))
        for row, step in enumerate(self.steps):
            if step.operation_type == "value":
                source_value = "" if step.value is None else str(step.value)
                dest_range = step.destination_cell
                type_label = "Enter Value"
            else:
                source_value = (
                    f"{step.source_file} | {step.source_sheet}!{step.source_range}"
                )
                dest_range = calculate_destination_range(
                    step.source_range, step.destination_cell
                )
                type_label = "Copy Range"
            values = [
                str(row + 1), step.name, type_label, source_value,
                step.destination_file, step.destination_sheet, dest_range
            ]
            for col, value in enumerate(values):
                item = QTableWidgetItem(str(value))
                item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.steps_table.setItem(row, col, item)
            if step.operation_type == "value":
                editor = QLineEdit(source_value)
                editor.setMinimumWidth(130)
                editor.setPlaceholderText("Enter value")
                editor.setStyleSheet("QLineEdit { border: 1px solid #64748b; border-radius: 3px; padding: 3px; }")
                editor.setToolTip("This value will be written to the destination cell when automation runs.")
                editor._automation_step = step
                editor.textChanged.connect(
                    lambda text, operation=step: self.update_inline_value(operation, text)
                )
                self.steps_table.setCellWidget(row, 3, editor)
                self.steps_table.setRowHeight(row, max(32, editor.sizeHint().height() + 4))
        self.steps_table.resizeColumnsToContents()
        self.steps_table.setColumnWidth(3, max(160, self.steps_table.columnWidth(3)))
        self.autosave_sequence()

    def selected_step_index(self):
        row = self.steps_table.currentRow()
        return row if 0 <= row < len(self.steps) else None

    def load_selected_step(self):
        self.sync_inline_values()
        index = self.selected_step_index()
        if index is None:
            return
        step = self.steps[index]
        self.editing_index = index
        self.operation_name.setText(step.name)
        if step.operation_type == "value":
            self.operation_type.setCurrentIndex(0)
            self.value_dst_file.setCurrentText(step.destination_file)
            self.refresh_sheets("value_destination")
            self.value_dst_sheet.setCurrentText(step.destination_sheet)
            self.value_dst_cell.setText(step.destination_cell)
            self.value_text.setText("" if step.value is None else str(step.value))
        else:
            self.operation_type.setCurrentIndex(1)
            self.src_file.setCurrentText(step.source_file or "")
            self.refresh_sheets("source")
            self.src_sheet.setCurrentText(step.source_sheet or "")
            self.src_range.setText(step.source_range or "")
            self.dst_file.setCurrentText(step.destination_file)
            self.refresh_sheets("copy_destination")
            self.dst_sheet.setCurrentText(step.destination_sheet)
            self.dst_cell.setText(step.destination_cell)
        self.add_step_button.setText("Save changes to selected step")

    def sync_inline_values(self):
        """Read live inputs by operation identity, never by stale row index."""
        current = {id(step): step for step in self.steps}
        for row in range(self.steps_table.rowCount()):
            editor = self.steps_table.cellWidget(row, 3)
            if isinstance(editor, QLineEdit):
                step = getattr(editor, "_automation_step", None)
                if id(step) in current and step.operation_type == "value":
                    step.value = editor.text()

    def update_inline_value(self, operation, text):
        if not any(step is operation for step in self.steps):
            return
        operation.value = text
        # Keep the underlying table item consistent with the live input.
        for row, step in enumerate(self.steps):
            if step is operation:
                item = self.steps_table.item(row, 3)
                if item is not None:
                    item.setText(text)
                break
        if (self.editing_index is not None
                and 0 <= self.editing_index < len(self.steps)
                and self.steps[self.editing_index] is operation):
            self.value_text.setText(text)
        self.autosave_sequence()

    def move_step(self, direction):
        index = self.selected_step_index()
        if index is None:
            return
        target = index + direction
        if not 0 <= target < len(self.steps):
            return
        self.steps[index], self.steps[target] = self.steps[target], self.steps[index]
        if self.editing_index == index:
            self.editing_index = target
        elif self.editing_index == target:
            self.editing_index = index
        self.refresh_steps_table()
        self.steps_table.selectRow(target)

    def remove_selected_step(self):
        index = self.selected_step_index()
        if index is None:
            return
        self.steps.pop(index)
        if self.editing_index == index:
            self.clear_editor()
        elif self.editing_index is not None and self.editing_index > index:
            self.editing_index -= 1
        self.refresh_steps_table()

    def clear_editor(self):
        self.editing_index = None
        self.operation_name.clear()
        self.value_text.clear()
        self.add_step_button.setText("Add step to sequence")

    def sequence_payload(self):
        payload = {
            "format": "excel-automation-studio-sequence",
            "version": 1,
            "sequence_name": self.sequence_name.text(),
            "steps": []
        }
        for step in self.steps:
            payload["steps"].append({
                "name": step.name,
                "operation_type": step.operation_type,
                "destination_file": Path(step.destination_file).name,
                "destination_sheet": step.destination_sheet,
                "destination_cell": step.destination_cell,
                "value": step.value,
                "source_file": Path(step.source_file).name if step.source_file else None,
                "source_sheet": step.source_sheet,
                "source_range": step.source_range,
            })

        return payload

    def parse_sequence(self, payload):
        if not isinstance(payload, dict):
            raise ValueError("Invalid sequence file structure.")
        if payload.get("format") != "excel-automation-studio-sequence":
            raise ValueError("This is not an Excel Automation Studio sequence file.")
        if payload.get("version") != 1:
            raise ValueError(f"Unsupported sequence version: {payload.get('version')!r}")
        raw_steps = payload.get("steps")
        if not isinstance(raw_steps, list):
            raise ValueError("The sequence file contains no operations.")

        imported = []
        required = ("name", "operation_type", "destination_file",
                    "destination_sheet", "destination_cell")
        for n, item in enumerate(raw_steps, 1):
            if not isinstance(item, dict):
                raise ValueError(f"Operation {n} is invalid.")
            missing = [key for key in required if item.get(key) is None]
            if missing:
                raise ValueError(f"Operation {n} is missing: {', '.join(missing)}")

            name = str(item["name"]).strip()
            op = str(item["operation_type"]).strip().lower()
            if not name:
                raise ValueError(f"Operation {n} has an empty name.")
            if op not in ("value", "copy"):
                raise ValueError(f"Operation {n} has an invalid type.")

            dst_file = Path(str(item["destination_file"])).name
            dst_sheet = str(item["destination_sheet"])
            dst_cell = normalize_cell(str(item["destination_cell"]))

            if op == "value":
                value = "" if item.get("value") is None else str(item.get("value"))
                imported.append(AutomationStep(
                    name=name, operation_type="value",
                    destination_file=dst_file, destination_sheet=dst_sheet,
                    destination_cell=dst_cell, value=value
                ))
            else:
                src_file = item.get("source_file")
                src_sheet = item.get("source_sheet")
                src_range = item.get("source_range")
                if not all((src_file, src_sheet, src_range)):
                    raise ValueError(f"Copy operation {n} is missing source details.")
                imported.append(AutomationStep(
                    name=name, operation_type="copy",
                    source_file=Path(str(src_file)).name,
                    source_sheet=str(src_sheet),
                    source_range=normalize_range(str(src_range)),
                    destination_file=dst_file, destination_sheet=dst_sheet,
                    destination_cell=dst_cell
                ))

        return imported

    def autosave_sequence(self, *_):
        if self._restoring:
            return
        try:
            payload = self.sequence_payload()
            payload["workbook_paths"] = [str(p) for p in self.workbook_paths.values()]
            self._state_path.parent.mkdir(parents=True, exist_ok=True)
            temp = self._state_path.with_suffix(".tmp")
            temp.write_text(json.dumps(payload, indent=4, ensure_ascii=False), encoding="utf-8")
            temp.replace(self._state_path)
        except Exception as exc:
            self.log.append(f"Auto-save failed: {exc}")

    def restore_sequence(self):
        if not self._state_path.exists():
            return
        try:
            payload = json.loads(self._state_path.read_text(encoding="utf-8"))
            imported = self.parse_sequence(payload)
            self.sequence_name.setText(str(payload.get("sequence_name", "Untitled sequence")))
            self.steps = imported
            for raw in payload.get("workbook_paths", []):
                path = Path(raw)
                if not path.is_file():
                    self.log.append(f"Workbook unavailable; add it again: {path}")
                    continue
                self.workbook_paths[path.name] = path
                item = QListWidgetItem(path.name)
                item.setData(Qt.UserRole, path.name)
                self.file_list.addItem(item)
            self.refresh_file_combos()
            self.refresh_steps_table()
            self.log.append(f"Restored {len(self.steps)} saved operations.")
        except Exception as exc:
            self.log.append(f"Could not restore sequence: {exc}")

    def clear_all_operations(self):
        if not self.steps:
            return
        if QMessageBox.question(self, "Clear all operations?",
                "Remove all operations from the current and automatically saved sequence?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No) != QMessageBox.Yes:
            return
        self.steps.clear()
        self.clear_editor()
        self.refresh_steps_table()
        self.log.append("All operations cleared.")

    def save_sequence_file(self):
        self.sync_inline_values()
        self.autosave_sequence()
        if not self.steps:
            QMessageBox.information(self, "No sequence",
                                    "Add at least one operation before saving.")
            return
        file_path, _ = QFileDialog.getSaveFileName(
            self, "Save automation sequence", "".join(c for c in self.sequence_name.text() if c not in '<>:"/\\|?*').strip() + ".json",
            "Excel Automation Sequence (*.json)"
        )
        if not file_path:
            return
        if not file_path.lower().endswith(".json"):
            file_path += ".json"

        payload = self.sequence_payload()

        try:
            with open(file_path, "w", encoding="utf-8") as f:
                json.dump(payload, f, indent=4, ensure_ascii=False)
            self.log.append(f"Saved sequence: {Path(file_path).name} ({len(self.steps)} steps)")
            QMessageBox.information(
                self, "Sequence saved",
                f"Saved {len(self.steps)} operations successfully.\n\n{file_path}"
            )
        except Exception as exc:
            QMessageBox.critical(self, "Save failed", str(exc))

    def upload_sequence_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, "Upload automation sequence", "",
            "Excel Automation Sequence (*.json)"
        )
        if not file_path:
            return

        try:
            with open(file_path, "r", encoding="utf-8") as f:
                payload = json.load(f)
            imported = self.parse_sequence(payload)
            if not imported:
                raise ValueError("The sequence file contains no operations.")

            answer = QMessageBox.question(
                self, "Replace current sequence?",
                f"Import {len(imported)} operations from {Path(file_path).name}?\n\n"
                "The currently displayed sequence will be replaced.",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No
            )
            if answer != QMessageBox.Yes:
                return

            self.steps = imported
            self.sequence_name.setText(str(payload.get("sequence_name", Path(file_path).stem)))
            self.editing_index = None
            self.clear_editor()
            self.refresh_steps_table()

            candidates = {}
            for name, path in self.workbook_paths.items():
                try:
                    wb = load_workbook(path, read_only=True)
                    try:
                        candidates[name] = set(wb.sheetnames)
                    finally:
                        wb.close()
                except Exception:
                    continue
            self.match_workbooks(candidates)
            self.refresh_file_combos()
            needed = set()
            for step in imported:
                needed.add(step.destination_file)
                if step.source_file:
                    needed.add(step.source_file)
            missing_books = sorted(needed - set(self.workbook_paths.keys()))

            self.log.append(f"Uploaded sequence: {Path(file_path).name} ({len(imported)} steps)")
            message = f"Imported {len(imported)} operations."
            if missing_books:
                message += (
                    "\n\nAdd these workbook files before running (filenames must match):\n"
                    + "\n".join(missing_books)
                )
                QMessageBox.warning(self, "Sequence uploaded", message)
            else:
                QMessageBox.information(self, "Sequence uploaded", message)

        except Exception as exc:
            QMessageBox.critical(self, "Upload failed", str(exc))

    def run_automation(self):
        self.sync_inline_values()
        self.autosave_sequence()
        if not self.steps:
            QMessageBox.information(self, "No steps", "Add at least one automation step.")
            return

        required = self.required_workbooks()
        active_paths = []
        for name, sheets in required.items():
            path = self.workbook_paths.get(name)
            if path is None or not path.is_file():
                QMessageBox.warning(self, "Missing workbook", f"Add the required workbook: {name}")
                return
            try:
                wb = load_workbook(path, read_only=True)
                try:
                    missing = sheets - set(wb.sheetnames)
                finally:
                    wb.close()
                if missing:
                    raise ValueError(f"Missing worksheets: {', '.join(sorted(missing))}")
            except Exception as exc:
                QMessageBox.warning(self, "Workbook validation failed", f"{path}: {exc}")
                return
            active_paths.append(path)
        formula_warning = (
            "Existing formula cells in destination locations are protected. "
            "If a step targets a formula cell, execution will stop at that step.\n\n"
        )
        confirmation = QMessageBox.question(
            self, "Confirm automation",
            "This will modify and save the ORIGINAL selected workbooks.\n\n"
            "Steps run in the displayed order. Excel calculation is triggered and "
            "allowed to finish after every step, before the next step begins.\n\n"
            + formula_warning
            + "Files used in this run:\n" + "\n".join(str(p) for p in active_paths) + "\n\n"
            + "No backup copies will be created. Continue?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        )
        if confirmation != QMessageBox.Yes:
            return

        run_steps = [replace(step) for step in self.steps]
        self.run_button.setEnabled(False)
        try:
            self.log.append("\n========== STARTING SEQUENTIAL AUTOMATION ==========")
            for i, step in enumerate(run_steps, 1):
                self.log.append(f"{i}. {step.name} [{step.operation_type}]")
                if step.operation_type == "value":
                    self.log.append(f"  GUI input: {step.value!r} -> {self.workbook_paths[step.destination_file]} | {step.destination_sheet}!{step.destination_cell}")
            report = run_automation(active_paths, run_steps)
            self.log.append("\n========== RUN COMPLETED ==========")
            for message in report.messages:
                self.log.append(message)
            QMessageBox.information(
                self, "Automation finished",
                f"Successfully completed and saved {len(report.output_files)} workbook(s)."
            )
        except Exception as exc:
            self.log.append(f"\nERROR: {exc}")
            QMessageBox.critical(self, "Automation failed", str(exc))
        finally:
            self.run_button.setEnabled(True)


def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
