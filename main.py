import sys
import os
import logging
import traceback
from datetime import date
import calendar

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QFormLayout,
    QDateEdit, QPushButton, QMessageBox, QFileDialog, QLabel, QLineEdit,
    QTableWidget, QTableWidgetItem, QHeaderView, QFrame
)
from PyQt6.QtCore import QDate, Qt
from PyQt6.QtGui import QFont

import dbf
import openpyxl
from openpyxl.styles import Font as OpenpyxlFont
from openpyxl.utils import get_column_letter

# ==============================================================================
# --- STYLESHEET with hover disabled on table ---
# ==============================================================================
STYLESHEET = """
QWidget {
    font-family: Segoe UI, sans-serif;
    font-size: 10pt;
}
QMainWindow {
    background-color: #f0f0f0;
}
QFrame#mainFrame, QWidget#mainWidget {
    background-color: #ffffff;
    border-radius: 5px;
}
QLabel {
    background-color: transparent;
    padding: 5px;
}
QLineEdit, QDateEdit {
    padding: 8px;
    border: 1px solid #cccccc;
    border-radius: 4px;
    background-color: #fdfdfd;
}
QLineEdit:focus, QDateEdit:focus {
    border: 1px solid #3498db;
}
QDateEdit::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 20px;
    border-left-width: 1px;
    border-left-color: #cccccc;
    border-left-style: solid;
    border-top-right-radius: 3px;
    border-bottom-right-radius: 3px;
}
QPushButton {
    background-color: #3498db;
    color: white;
    padding: 10px;
    border: none;
    border-radius: 4px;
    font-weight: bold;
}
QPushButton:hover {
    background-color: #2980b9;
}
QPushButton:pressed {
    background-color: #1f618d;
}
QPushButton:disabled {
    background-color: #bdc3c7;
    color: #7f8c8d;
}
QPushButton#secondaryButton {
    background-color: #7f8c8d;
}
QPushButton#secondaryButton:hover {
    background-color: #95a5a6;
}
QPushButton#dangerButton {
    background-color: #e74c3c;
}
QPushButton#dangerButton:hover {
    background-color: #c0392b;
}

QTableWidget {
    border: 1px solid #e0e0e0;
    gridline-color: #e0e0e0;
    background-color: #ffffff;
}
QHeaderView::section {
    background-color: #f7f7f7;
    padding: 8px;
    border: none;
    border-bottom: 1px solid #e0e0e0;
    font-weight: bold;
}
QTableWidget::item {
    padding-left: 5px;
}
QTableWidget::item:selected {
    background-color: #e8f4fd;
    color: #2c3e50;
}
QTableWidget::item:hover {
    background-color: transparent;
}
/* Calendar Fix Styles */
QCalendarWidget QWidget#qt_calendar_navigationbar { background-color: #e1e8ed; border-bottom: 1px solid #d0d6db; }
QCalendarWidget QToolButton { color: #2c3e50; background-color: transparent; border: none; padding: 8px; margin: 2px; border-radius: 3px; font-size: 11pt; }
QCalendarWidget QToolButton:hover { background-color: #d4dce2; }
QCalendarWidget QToolButton:pressed { background-color: #c0c8ce; }
QCalendarWidget QLabel#qt_calendar_monthbutton, QCalendarWidget QLabel#qt_calendar_yearbutton { color: #1f618d; font-weight: bold; padding: 5px; }
QCalendarWidget QTableView { border: none; selection-background-color: #3498db; selection-color: white; }
QCalendarWidget QTableView QHeaderView::section { background-color: #fdfdfd; padding: 5px; color: #7f8c8d; font-weight: normal; }
"""

# ==============================================================================
# --- LOGGING AND ERROR HANDLING ---
# ==============================================================================
logging.basicConfig(filename='error_log.txt', level=logging.ERROR, filemode='a',
                    format='%(asctime)s - %(levelname)s\n%(message)s\n' + '-' * 80)


def handle_exception(exc_type, exc_value, exc_traceback):
    if issubclass(exc_type, KeyboardInterrupt):
        sys.__excepthook__(exc_type, exc_value, exc_traceback)
        return
    error_details = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
    logging.error(f"Unhandled Exception:\n{error_details}")
    QMessageBox.critical(None, "Application Error", "An unexpected error occurred. See error_log.txt for details.")


sys.excepthook = handle_exception
# ==============================================================================

# --- UPDATED DEFAULT DATABASE PATH ---
DEFAULT_DB_FOLDER = r'\\system-server\C\SIMS 2015\databaseiu  '


class ReportExporter(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Invoice Summary Exporter")
        self.report_data = []

        central_widget = QWidget()
        central_widget.setObjectName("mainWidget")
        self.setCentralWidget(central_widget)

        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(10, 10, 10, 10)
        main_layout.setSpacing(10)

        controls_frame = QFrame()
        controls_frame.setObjectName("mainFrame")
        controls_layout = QFormLayout(controls_frame)
        controls_layout.setContentsMargins(15, 15, 15, 15)

        db_folder_layout = QHBoxLayout()
        self.db_path_edit = QLineEdit(DEFAULT_DB_FOLDER)
        self.browse_button = QPushButton("Browse...")
        db_folder_layout.addWidget(self.db_path_edit)
        db_folder_layout.addWidget(self.browse_button)
        controls_layout.addRow(QLabel("<b>Database Folder:</b>"), db_folder_layout)

        self.start_date_edit = QDateEdit(calendarPopup=True)
        self.start_date_edit.setDate(QDate.currentDate().addMonths(-1))
        self.end_date_edit = QDateEdit(calendarPopup=True)
        self.update_end_date()
        controls_layout.addRow(QLabel("<b>Start Date:</b>"), self.start_date_edit)
        controls_layout.addRow(QLabel("<b>End Date:</b>"), self.end_date_edit)

        button_layout = QHBoxLayout()
        self.generate_button = QPushButton("Generate Report")
        self.export_button = QPushButton("Export to Excel")
        self.export_button.setEnabled(False)
        self.reset_button = QPushButton("Reset")
        self.reset_button.setObjectName("secondaryButton")
        self.close_button = QPushButton("Close Program")
        self.close_button.setObjectName("dangerButton")

        button_layout.addWidget(self.generate_button)
        button_layout.addWidget(self.export_button)
        button_layout.addStretch()
        button_layout.addWidget(self.reset_button)
        button_layout.addWidget(self.close_button)

        self.table = QTableWidget()
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setAlternatingRowColors(True)

        main_layout.addWidget(controls_frame)
        main_layout.addLayout(button_layout)
        main_layout.addWidget(self.table)

        self.browse_button.clicked.connect(self.browse_for_folder)
        self.start_date_edit.dateChanged.connect(self.update_end_date)
        self.generate_button.clicked.connect(self.generate_preview)
        self.export_button.clicked.connect(self.export_to_excel)
        self.reset_button.clicked.connect(self.reset_form)
        self.close_button.clicked.connect(self.close)

    def update_end_date(self):
        start_date = self.start_date_edit.date()
        days_in_month = calendar.monthrange(start_date.year(), start_date.month())[1]
        end_date = QDate(start_date.year(), start_date.month(), days_in_month)
        self.end_date_edit.setDate(end_date)

    def reset_form(self):
        self.table.setRowCount(0)
        self.table.setHorizontalHeaderLabels([])
        self.report_data = []
        self.export_button.setEnabled(False)
        self.start_date_edit.setDate(QDate.currentDate().addMonths(-1))
        self.update_end_date()

    def browse_for_folder(self):
        folder_path = QFileDialog.getExistingDirectory(self, "Select Database Folder", self.db_path_edit.text())
        if folder_path: self.db_path_edit.setText(folder_path)

    def generate_preview(self):
        self.reset_form()
        start_date = self.start_date_edit.date().toPyDate()
        end_date = self.end_date_edit.date().toPyDate()
        db_folder = self.db_path_edit.text()

        inv01_path = os.path.join(db_folder, 'TBL_INV01.dbf')
        inv02_path = os.path.join(db_folder, 'TBL_INV02.dbf')

        for path in [inv01_path, inv02_path]:
            if not os.path.exists(path):
                QMessageBox.critical(self, "Error", f"File not found:\n{path}")
                return

        try:
            invoices_data = {}
            with dbf.Table(inv01_path) as inv01_table:
                for record in inv01_table:
                    if not record.t_deleted and record.t_invdate and start_date <= record.t_invdate <= end_date:
                        if record.t_invnum is not None:
                            inv_num_clean = str(record.t_invnum).strip()
                            invoices_data[inv_num_clean] = {
                                "header": (
                                inv_num_clean, record.t_invdate, record.t_customer, record.t_add1, record.t_add2,
                                record.t_tin),
                                "gross_amount": record.t_vzero or 0, "total_sales": 0.0, "total_exempt": 0.0
                            }

            with dbf.Table(inv02_path) as inv02_table:
                for item in inv02_table:
                    if item.t_invnum is not None:
                        inv_num_item_clean = str(item.t_invnum).strip()
                        if inv_num_item_clean in invoices_data:
                            invoices_data[inv_num_item_clean]["total_sales"] += (item.t_ext or 0)
                            invoices_data[inv_num_item_clean]["total_exempt"] += (item.t_vexempt or 0)

            results = [
                data["header"] + (data["total_sales"], data["gross_amount"], data["total_exempt"])
                for inv_num, data in invoices_data.items()
            ]

        except dbf.DbfError as e:
            QMessageBox.critical(self, "Database Error", f"Failed to read DBF file.\nError: {e}")
            return

        if not results:
            QMessageBox.information(self, "No Data", "No items found for the selected date range.")
            return

        try:
            results.sort(key=lambda row: (int(row[0]), row[2]))
        except (ValueError, TypeError):
            results.sort(key=lambda row: (row[0], row[2]))

        self.report_data = results
        self.populate_table()
        self.export_button.setEnabled(True)

    def populate_table(self):
        headers = [
            'INV NO', 'DATE', 'CUSTOMER', 'ADDRESS-1', 'ADDRESS-2', 'TIN',
            'TOTAL', 'GROSS AMOUNT', '0 VAT AMOUNT PAYABLE'
        ]
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)

        self.table.setRowCount(len(self.report_data))
        for row_idx, row_data in enumerate(self.report_data):
            for col_idx, cell_data in enumerate(row_data):
                item = None
                if isinstance(cell_data, date):
                    item = QTableWidgetItem(cell_data.strftime('%Y-%m-%d'))
                elif isinstance(cell_data, (int, float)):
                    item = QTableWidgetItem(f"{cell_data:,.2f}")
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                else:
                    item = QTableWidgetItem(str(cell_data))
                self.table.setItem(row_idx, col_idx, item)

        self.table.resizeColumnsToContents()
        self.table.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)

    def export_to_excel(self):
        if not self.report_data:
            QMessageBox.warning(self, "No Data", "There is no data to export. Please generate a report first.")
            return

        start_date = self.start_date_edit.date().toPyDate()
        end_date = self.end_date_edit.date().toPyDate()
        default_filename = f"Invoice_Summary_{start_date.strftime('%Y%m%d')}_{end_date.strftime('%Y%m%d')}.xlsx"

        file_path, _ = QFileDialog.getSaveFileName(self, "Save Excel Report", default_filename, "Excel Files (*.xlsx)")
        if not file_path: return

        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Invoice Summary"

            ws['A1'] = 'MASTERBATCH PHILS., INC.'
            ws.merge_cells('A1:I1')
            ws['A1'].font = OpenpyxlFont(bold=True, size=14)
            ws['A1'].alignment = openpyxl.styles.Alignment(horizontal='center')

            date_range_str = f"INVOICE SUMMARY FROM {start_date.strftime('%m/%d/%Y')} - {end_date.strftime('%m/%d/%Y')}"
            ws['A2'] = date_range_str
            ws.merge_cells('A2:I2')
            ws['A2'].alignment = openpyxl.styles.Alignment(horizontal='center')

            headers = [
                'INV NO', 'DATE', 'CUSTOMER', 'ADDRESS-1', 'ADDRESS-2', 'TIN',
                'TOTAL', 'GROSS AMOUNT', '0 VAT AMOUNT PAYABLE'
            ]
            ws.append([])
            ws.append(headers)
            for cell in ws[4]: cell.font = OpenpyxlFont(bold=True)

            for row_data in self.report_data:
                ws.append(row_data)

            for i, column_cells in enumerate(ws.columns):
                max_length = 0
                column_letter = get_column_letter(i + 1)
                for cell in column_cells:
                    if isinstance(cell, openpyxl.cell.cell.MergedCell) or not cell.value:
                        continue
                    max_length = max(max_length, len(str(cell.value)))
                ws.column_dimensions[column_letter].width = (max_length + 2)

            wb.save(file_path)
            QMessageBox.information(self, "Success", f"Report successfully exported to:\n{file_path}")

        except Exception as e:
            QMessageBox.critical(self, "Export Error", f"An error occurred while saving the Excel file.\nError: {e}")


if __name__ == '__main__':
    app = QApplication(sys.argv)
    app.setStyleSheet(STYLESHEET)
    window = ReportExporter()
    window.showMaximized()
    sys.exit(app.exec())