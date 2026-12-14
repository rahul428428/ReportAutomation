
from __future__ import annotations

import sys
import re
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QFileDialog,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QGridLayout,
    QWidget,
)

from openpyxl import load_workbook

from .engine import (
    MappingRule,
    normalize_cell,
    normalize_range,
    run_mappings,
)


# ============================================================
# EXCEL ADDRESS HELPERS
# ============================================================

CELL_PATTERN = re.compile(
    r"^\$?([A-Z]{1,3})\$?([1-9][0-9]*)$",
    re.IGNORECASE,
)


def cell_to_position(cell):

    cell = normalize_cell(cell)

    match = CELL_PATTERN.fullmatch(cell)

    column, row = match.groups()

    column_number = 0

    for char in column:
        column_number = column_number * 26 + ord(char) - 64

    return int(row), column_number


def position_to_column(column_number):

    result = ""

    while column_number:

        column_number, remainder = divmod(
            column_number - 1,
            26
        )

        result = chr(65 + remainder) + result

    return result


def calculate_destination_range(source_range, destination_cell):

    source_range = normalize_range(source_range)
    destination_cell = normalize_cell(destination_cell)

    parts = source_range.split(":")

    source_start = parts[0]
    source_end = parts[-1]

    start_row, start_column = cell_to_position(source_start)
    end_row, end_column = cell_to_position(source_end)

    destination_row, destination_column = cell_to_position(
        destination_cell
    )

    row_count = end_row - start_row + 1
    column_count = end_column - start_column + 1

    destination_end_row = destination_row + row_count - 1
    destination_end_column = destination_column + column_count - 1

    if destination_end_row > 1048576:
        raise ValueError("Destination exceeds Excel row limit.")

    if destination_end_column > 16384:
        raise ValueError("Destination exceeds Excel column limit.")

    end_column_letter = position_to_column(
        destination_end_column
    )

    return (
        f"{destination_cell}:"
        f"{end_column_letter}{destination_end_row}"
    )


# ============================================================
# MAIN WINDOW
# ============================================================

class MainWindow(QMainWindow):

    def __init__(self):

        super().__init__()

        self.setWindowTitle("Excel Automation Studio")
        self.resize(1200, 820)

        self.workbook_paths: dict[str, Path] = {}
        self.rules: list[MappingRule] = []

        self._updating_preview = False

        root = QWidget()
        self.setCentralWidget(root)

        layout = QVBoxLayout(root)

        # ----------------------------------------------------
        # HEADER
        # ----------------------------------------------------

        header = QLabel("Excel Automation Studio")

        header.setStyleSheet(
            "font-size: 23px; font-weight: 700;"
        )

        subtitle = QLabel(
            "Transfer Excel ranges, preserve destination formatting, "
            "and use Microsoft Excel for formula calculations."
        )

        subtitle.setStyleSheet(
            "color: #64748b;"
        )

        layout.addWidget(header)
        layout.addWidget(subtitle)

        # ----------------------------------------------------
        # 1. WORKBOOKS
        # ----------------------------------------------------

        files_group = QGroupBox("1. Excel workbooks")

        files_layout = QHBoxLayout(files_group)

        self.file_list = QListWidget()

        files_layout.addWidget(
            self.file_list,
            1
        )

        file_buttons = QVBoxLayout()

        add_button = QPushButton("Add workbooks")
        add_button.clicked.connect(self.add_workbooks)

        remove_button = QPushButton("Remove selected")
        remove_button.clicked.connect(self.remove_selected)

        file_buttons.addWidget(add_button)
        file_buttons.addWidget(remove_button)
        file_buttons.addStretch()

        files_layout.addLayout(file_buttons)

        layout.addWidget(files_group, 1)

        # ----------------------------------------------------
        # 2. MAPPING RULE
        # ----------------------------------------------------

        mapping_group = QGroupBox("2. Range mapping rule")

        grid = QGridLayout(mapping_group)

        self.src_file = QComboBox()
        self.src_sheet = QComboBox()
        self.src_range = QLineEdit("A1:D3")

        self.dst_file = QComboBox()
        self.dst_sheet = QComboBox()
        self.dst_cell = QLineEdit("E1")

        self.src_range.setPlaceholderText(
            "Example: C5:L104"
        )

        self.dst_cell.setPlaceholderText(
            "Example: C7"
        )

        grid.addWidget(QLabel("Source workbook"), 0, 0)
        grid.addWidget(self.src_file, 0, 1)

        grid.addWidget(QLabel("Source sheet"), 0, 2)
        grid.addWidget(self.src_sheet, 0, 3)

        grid.addWidget(QLabel("Source range"), 0, 4)
        grid.addWidget(self.src_range, 0, 5)

        grid.addWidget(QLabel("Destination workbook"), 1, 0)
        grid.addWidget(self.dst_file, 1, 1)

        grid.addWidget(QLabel("Destination sheet"), 1, 2)
        grid.addWidget(self.dst_sheet, 1, 3)

        grid.addWidget(QLabel("Destination starting cell"), 1, 4)
        grid.addWidget(self.dst_cell, 1, 5)

        # Destination preview

        self.destination_preview = QLabel(
            "Expected destination range: —"
        )

        self.destination_preview.setStyleSheet(
            "font-weight: 600; color: #15803d; padding: 5px;"
        )

        grid.addWidget(
            self.destination_preview,
            2,
            0,
            1,
            6
        )

        add_rule_button = QPushButton("Add mapping")
        add_rule_button.clicked.connect(self.add_mapping)

        grid.addWidget(
            add_rule_button,
            3,
            5
        )

        layout.addWidget(mapping_group)

        # ----------------------------------------------------
        # 3. MAPPING RULES TABLE
        # ----------------------------------------------------

        rules_group = QGroupBox("3. Mapping rules")

        rules_layout = QVBoxLayout(rules_group)

        self.rules_table = QTableWidget(0, 7)

        self.rules_table.setHorizontalHeaderLabels([
            "Source workbook",
            "Source sheet",
            "Source range",
            "Destination workbook",
            "Destination sheet",
            "Destination start",
            "Destination range",
        ])

        self.rules_table.horizontalHeader().setStretchLastSection(
            True
        )

        self.rules_table.setAlternatingRowColors(True)

        rules_layout.addWidget(self.rules_table)

        remove_rule_button = QPushButton(
            "Remove selected mapping"
        )

        remove_rule_button.clicked.connect(
            self.remove_mapping
        )

        rules_layout.addWidget(
            remove_rule_button,
            alignment=Qt.AlignRight
        )

        layout.addWidget(rules_group, 2)

        # ----------------------------------------------------
        # 4. EXECUTION
        # ----------------------------------------------------

        bottom = QHBoxLayout()

        self.run_button = QPushButton(
            "Run automation"
        )

        self.run_button.setStyleSheet(
            "font-weight: 700; padding: 9px 18px;"
        )

        self.run_button.clicked.connect(
            self.run_automation
        )

        bottom.addStretch()
        bottom.addWidget(self.run_button)

        layout.addLayout(bottom)

        # ----------------------------------------------------
        # EXECUTION LOG
        # ----------------------------------------------------

        log_group = QGroupBox("Execution log")

        log_layout = QVBoxLayout(log_group)

        self.log = QTextEdit()
        self.log.setReadOnly(True)

        log_layout.addWidget(self.log)

        layout.addWidget(log_group, 2)

        # ----------------------------------------------------
        # SIGNALS
        # ----------------------------------------------------

        self.src_file.currentTextChanged.connect(
            lambda _: self.refresh_sheets("source")
        )

        self.dst_file.currentTextChanged.connect(
            lambda _: self.refresh_sheets("destination")
        )

        self.src_range.textChanged.connect(
            self.update_destination_preview
        )

        self.dst_cell.textChanged.connect(
            self.update_destination_preview
        )

    # ========================================================
    # WORKBOOK MANAGEMENT
    # ========================================================

    def add_workbooks(self):

        paths, _ = QFileDialog.getOpenFileNames(
            self,
            "Select Excel workbooks",
            "",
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
                    path,
                    read_only=True,
                    data_only=False,
                    keep_vba=path.suffix.lower() == ".xlsm"
                )

                sheets = list(wb.sheetnames)

                wb.close()

            except Exception as exc:

                QMessageBox.warning(
                    self,
                    "Cannot read workbook",
                    f"{name}: {exc}"
                )

                continue

            self.workbook_paths[name] = path

            item = QListWidgetItem(
                f"{name} ({len(sheets)} sheets)"
            )

            item.setData(
                Qt.UserRole,
                name
            )

            self.file_list.addItem(item)

            added += 1

        if added:
            self.refresh_file_combos()

    def remove_selected(self):

        item = self.file_list.currentItem()

        if not item:
            return

        name = item.data(Qt.UserRole)

        self.workbook_paths.pop(name, None)

        self.file_list.takeItem(
            self.file_list.row(item)
        )

        self.rules = [
            rule for rule in self.rules
            if rule.source_file != name
            and rule.destination_file != name
        ]

        self.refresh_rules_table()
        self.refresh_file_combos()

    def refresh_file_combos(self):

        names = list(self.workbook_paths)

        for combo in (
            self.src_file,
            self.dst_file
        ):

            current = combo.currentText()

            combo.blockSignals(True)

            combo.clear()
            combo.addItems(names)

            if current in names:
                combo.setCurrentText(current)

            combo.blockSignals(False)

        self.refresh_sheets("source")
        self.refresh_sheets("destination")

    def refresh_sheets(self, side):

        if side == "source":

            combo = self.src_file
            sheet_combo = self.src_sheet

        else:

            combo = self.dst_file
            sheet_combo = self.dst_sheet

        name = combo.currentText()

        sheet_combo.clear()

        if name not in self.workbook_paths:
            return

        try:

            path = self.workbook_paths[name]

            wb = load_workbook(
                path,
                read_only=True,
                data_only=False,
                keep_vba=path.suffix.lower() == ".xlsm"
            )

            sheet_combo.addItems(wb.sheetnames)

            wb.close()

        except Exception as exc:

            self.log.append(
                f"Could not read sheets for {name}: {exc}"
            )

    # ========================================================
    # DESTINATION RANGE PREVIEW
    # ========================================================

    def update_destination_preview(self):

        if self._updating_preview:
            return

        self._updating_preview = True

        try:

            source_range = self.src_range.text().strip()
            destination_cell = self.dst_cell.text().strip()

            if not source_range or not destination_cell:

                self.destination_preview.setText(
                    "Expected destination range: —"
                )

                return

            destination_range = calculate_destination_range(
                source_range,
                destination_cell
            )

            self.destination_preview.setText(
                f"Expected destination range: {destination_range}"
            )

        except Exception:

            self.destination_preview.setText(
                "Expected destination range: Invalid input"
            )

        finally:

            self._updating_preview = False

    # ========================================================
    # MAPPING MANAGEMENT
    # ========================================================

    def add_mapping(self):

        if not self.workbook_paths:

            QMessageBox.information(
                self,
                "Add workbooks",
                "Load at least one workbook first."
            )

            return

        try:

            # Capture the actual text entered by the user.

            raw_source_range = self.src_range.text()
            raw_destination = self.dst_cell.text()

            normalized_source = normalize_range(
                raw_source_range
            )

            normalized_destination = normalize_cell(
                raw_destination
            )

            calculated_destination = calculate_destination_range(
                normalized_source,
                normalized_destination
            )

            rule = MappingRule(
                source_file=self.src_file.currentText(),
                source_sheet=self.src_sheet.currentText(),
                source_range=normalized_source,
                destination_file=self.dst_file.currentText(),
                destination_sheet=self.dst_sheet.currentText(),
                destination_cell=normalized_destination,
            )

            if not all([
                rule.source_file,
                rule.source_sheet,
                rule.destination_file,
                rule.destination_sheet
            ]):

                raise ValueError(
                    "Select source and destination workbooks and sheets."
                )

            self.rules.append(rule)

            self.refresh_rules_table()

            self.log.append("")
            self.log.append(
                "========== MAPPING CREATED =========="
            )

            self.log.append(
                f"Destination field entered: {raw_destination!r}"
            )

            self.log.append(
                f"Destination stored in rule: "
                f"{rule.destination_cell!r}"
            )

            self.log.append(
                f"Source range: {rule.source_range}"
            )

            self.log.append(
                f"Calculated destination range: "
                f"{calculated_destination}"
            )

        except Exception as exc:

            QMessageBox.warning(
                self,
                "Invalid mapping",
                str(exc)
            )

    def refresh_rules_table(self):

        self.rules_table.setRowCount(
            len(self.rules)
        )

        for row, rule in enumerate(self.rules):

            destination_range = calculate_destination_range(
                rule.source_range,
                rule.destination_cell
            )

            values = [
                rule.source_file,
                rule.source_sheet,
                rule.source_range,
                rule.destination_file,
                rule.destination_sheet,
                rule.destination_cell,
                destination_range,
            ]

            for col, value in enumerate(values):

                item = QTableWidgetItem(
                    str(value)
                )

                self.rules_table.setItem(
                    row,
                    col,
                    item
                )

    def remove_mapping(self):

        row = self.rules_table.currentRow()

        if row < 0:
            return

        self.rules.pop(row)

        self.refresh_rules_table()

    # ========================================================
    # RUN AUTOMATION
    # ========================================================

    def run_automation(self):

        if not self.rules:

            QMessageBox.information(
                self,
                "No mappings",
                "Add at least one mapping rule."
            )

            return

        confirmation = QMessageBox.question(
            self,
            "Confirm automation",

            "This operation will modify and save the ORIGINAL "
            "Excel workbooks.\n\n"
            "No separate output copies or automatic backups "
            "will be created.\n\n"
            "Do you want to continue?",

            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No
        )

        if confirmation != QMessageBox.Yes:
            return

        self.run_button.setEnabled(False)

        try:

            self.log.append(
                "\n========== Starting automation =========="
            )

            self.log.append(
                "Using Microsoft Excel COM automation."
            )

            # -----------------------------------------------
            # DIAGNOSTIC: SHOW ALL MAPPINGS BEING SENT
            # -----------------------------------------------

            self.log.append(
                "\n========== MAPPINGS BEING SENT =========="
            )

            for i, rule in enumerate(
                self.rules,
                start=1
            ):

                calculated_range = calculate_destination_range(
                    rule.source_range,
                    rule.destination_cell
                )

                self.log.append(
                    f"Mapping {i}:"
                )

                self.log.append(
                    f"  Source workbook: {rule.source_file}"
                )

                self.log.append(
                    f"  Source sheet: {rule.source_sheet}"
                )

                self.log.append(
                    f"  Source range: {rule.source_range}"
                )

                self.log.append(
                    f"  Destination workbook: {rule.destination_file}"
                )

                self.log.append(
                    f"  Destination sheet: {rule.destination_sheet}"
                )

                self.log.append(
                    f"  Destination starting cell: "
                    f"{rule.destination_cell!r}"
                )

                self.log.append(
                    f"  Expected destination range: "
                    f"{calculated_range}"
                )

            # -----------------------------------------------
            # RUN ENGINE
            # -----------------------------------------------

            report = run_mappings(
                list(self.workbook_paths.values()),
                self.rules
            )

            self.log.append(
                "\n========== RUN COMPLETED =========="
            )

            for message in report.messages:

                self.log.append(message)

            if report.affected_cells:

                self.log.append(
                    "\nDestination ranges updated:"
                )

                for cell in report.affected_cells:

                    self.log.append(
                        f"  • {cell}"
                    )

            self.log.append(
                "\nOriginal workbooks saved successfully."
            )

            QMessageBox.information(
                self,
                "Automation finished",

                f"Successfully saved "
                f"{len(report.output_files)} original workbook(s)."
            )

        except Exception as exc:

            self.log.append(
                f"\nERROR: {exc}"
            )

            QMessageBox.critical(
                self,
                "Automation failed",
                str(exc)
            )

        finally:

            self.run_button.setEnabled(True)


# ============================================================
# APPLICATION ENTRY POINT
# ============================================================

def main():

    app = QApplication(sys.argv)

    app.setStyle("Fusion")

    window = MainWindow()

    window.show()

    sys.exit(app.exec())


if __name__ == "__main__":

    main()
