from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import Qt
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


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Excel Automation Studio")
        self.resize(1350, 900)

        self.workbook_paths: dict[str, Path] = {}
        self.steps: list[AutomationStep] = []
        self.editing_index: int | None = None
        self._updating_preview = False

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
        file_buttons.addStretch()
        files_layout.addLayout(file_buttons)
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
        self.steps_table = QTableWidget(0, 7)
        self.steps_table.setHorizontalHeaderLabels([
            "Order", "Operation name", "Type", "Source / Value",
            "Destination workbook", "Destination sheet", "Destination cell / range",
        ])
        self.steps_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.steps_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.steps_table.setAlternatingRowColors(True)
        self.steps_table.horizontalHeader().setStretchLastSection(True)
        steps_layout.addWidget(self.steps_table)

        step_buttons = QHBoxLayout()
        self.edit_step_button = QPushButton("Load selected to editor")
        self.edit_step_button.clicked.connect(self.load_selected_step)
        self.up_button = QPushButton("Move up")
        self.up_button.clicked.connect(lambda: self.move_step(-1))
        self.down_button = QPushButton("Move down")
        self.down_button.clicked.connect(lambda: self.move_step(1))
        self.remove_step_button = QPushButton("Remove selected step")
        self.remove_step_button.clicked.connect(self.remove_selected_step)
        for button in (self.edit_step_button, self.up_button,
                       self.down_button, self.remove_step_button):
            step_buttons.addWidget(button)
        steps_layout.addLayout(step_buttons)
        layout.addWidget(steps_group, 2)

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
        layout.addWidget(log_group, 2)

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
        for raw in paths:
            path = Path(raw).resolve()
            name = path.name
            if name in self.workbook_paths:
                continue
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
            self.workbook_paths[name] = path
            item = QListWidgetItem(f"{name} ({len(sheet_names)} sheets)")
            item.setData(Qt.UserRole, name)
            self.file_list.addItem(item)
            added += 1
        if added:
            self.refresh_file_combos()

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
        self.steps_table.setRowCount(len(self.steps))
        for row, step in enumerate(self.steps):
            if step.operation_type == "value":
                source_value = f"Value: {step.value!r}"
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
                self.steps_table.setItem(row, col, QTableWidgetItem(str(value)))
        self.steps_table.resizeColumnsToContents()

    def selected_step_index(self):
        row = self.steps_table.currentRow()
        return row if 0 <= row < len(self.steps) else None

    def load_selected_step(self):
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
            self.value_text.setText(step.value or "")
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

    def move_step(self, direction):
        index = self.selected_step_index()
        if index is None:
            return
        target = index + direction
        if not 0 <= target < len(self.steps):
            return
        self.steps[index], self.steps[target] = self.steps[target], self.steps[index]
        self.refresh_steps_table()
        self.steps_table.selectRow(target)

    def remove_selected_step(self):
        index = self.selected_step_index()
        if index is None:
            return
        self.steps.pop(index)
        self.editing_index = None
        self.refresh_steps_table()

    def clear_editor(self):
        self.editing_index = None
        self.operation_name.clear()
        self.value_text.clear()
        self.add_step_button.setText("Add step to sequence")

    def run_automation(self):
        if not self.steps:
            QMessageBox.information(self, "No steps", "Add at least one automation step.")
            return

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
            + "No backup copies will be created. Continue?",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No
        )
        if confirmation != QMessageBox.Yes:
            return

        self.run_button.setEnabled(False)
        try:
            self.log.append("\n========== STARTING SEQUENTIAL AUTOMATION ==========")
            for i, step in enumerate(self.steps, 1):
                self.log.append(f"{i}. {step.name} [{step.operation_type}]")
            report = run_automation(list(self.workbook_paths.values()), self.steps)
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
