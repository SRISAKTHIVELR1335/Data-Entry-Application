# -*- coding: utf-8 -*-
"""
Created on Thu May 22 12:48:45 2025
@author: Sri.Sakthivel
"""

import sys
import pandas as pd
import io
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QLineEdit, QPushButton,
    QComboBox, QRadioButton, QVBoxLayout, QHBoxLayout, QFormLayout,
    QTableWidget, QTableWidgetItem, QMessageBox, QGroupBox, QSplitter, QScrollArea
)
from PyQt5.QtCore import Qt, QTimer
from office365.runtime.auth.authentication_context import AuthenticationContext
from office365.sharepoint.client_context import ClientContext

class DataEntryApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.data_records = []
        self.next_id = 1
        self.sharepoint_client = None
        self._init_ui()
        self._connect_to_sharepoint()

    def _init_ui(self):
        self.setWindowTitle("Data Entry Application")
        self.setGeometry(100, 100, 1000, 750)
        central = QWidget()
        self.setCentralWidget(central)
        layout = QHBoxLayout(central)
        splitter = QSplitter(Qt.Horizontal)
        layout.addWidget(splitter)

        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setSpacing(15)
        left_layout.setContentsMargins(10, 10, 10, 10)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(left_widget)
        scroll.setMinimumWidth(400)
        splitter.addWidget(scroll)

        left_layout.addWidget(self._create_input_group())
        left_layout.addWidget(self._create_controls_group())
        left_layout.addWidget(self._create_action_buttons_group())
        left_layout.addWidget(self._create_sharepoint_group())
        left_layout.addStretch()

        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(10, 10, 10, 10)
        right_layout.addWidget(self._create_table_group())
        splitter.addWidget(right_widget)
        splitter.setSizes([400, 600])

        self.setStyleSheet("""
            QMainWindow { background-color: #e6f5f4; }
            QGroupBox { font-weight: bold; border: 2px solid #ccc; border-radius: 6px; 
                        margin-top: 15px; background: #ffffff; }
            QGroupBox::title { subcontrol-origin: margin; subcontrol-position: top center; 
                               padding: 5px 15px; background: #e0e0e0; border-radius: 4px; font-size: 14px; }
            QLineEdit, QComboBox { font: 14px; padding: 8px; border: 2px solid #ccc; 
                                   border-radius: 5px; margin: 5px 0; }
            QLineEdit:focus, QComboBox:focus { border: 2px solid #0078d4; }
            QPushButton { font-weight: bold; padding: 10px; border-radius: 5px; color: white; 
                          background: #0078d4; margin: 5px; }
            QPushButton:hover { background: #005a9e; }
            QTableWidget { font: 12px; border: 2px solid #ccc; border-radius: 5px; background: #ffffff; }
            QHeaderView::section { background: #e0e0e0; padding: 6px; border: 1px solid #ccc; 
                                   font-weight: bold; font-size: 12px; }
            QRadioButton { font: 12px; margin: 5px; }
            QPushButton#CreateButton { background: #007bff; }
            QPushButton#CreateButton:hover { background: #007bff; }
            QPushButton#UpdateButton { background: #ff6f00; }
            QPushButton#UpdateButton:hover { background: #ef6c00; }
            QPushButton#DeleteButton { background: #DC3545; }
            QPushButton#DeleteButton:hover { background: #e74c3c; }
            QPushButton#ViewButton { background: #95a5a6; }
            QPushButton#ViewButton:hover { background: #7f8c8d; }
            QPushButton#SaveButton { background: #2ecc71; }
            QPushButton#SaveButton:hover { background: #27ae60; }
        """)

    def _create_input_group(self):
        group = QGroupBox("Data Fields")
        layout = QFormLayout(group)
        layout.setLabelAlignment(Qt.AlignRight)
        layout.setSpacing(10)
        self.id_edit = QLineEdit()
        self.id_edit.setPlaceholderText("Enter ID (mandatory, unique)")
        self.name_edit = QLineEdit()
        self.name_edit.setPlaceholderText("Enter full name")
        self.email_edit = QLineEdit()
        self.email_edit.setPlaceholderText("Enter email address")
        self.age_edit = QLineEdit()
        self.age_edit.setPlaceholderText("Enter age")
        layout.addRow("ID:", self.id_edit)
        layout.addRow("Full Name:", self.name_edit)
        layout.addRow("Email:", self.email_edit)
        layout.addRow("Age:", self.age_edit)
        return group

    def _create_controls_group(self):
        group = QGroupBox("Selections")
        layout = QFormLayout(group)
        layout.setLabelAlignment(Qt.AlignRight)
        layout.setSpacing(10)
        self.department_combo = QComboBox()
        self.department_combo.addItems(["Engineering", "HR", "Sales", "Marketing", "Finance"])
        layout.addRow("Department:", self.department_combo)
        self.emp_type_fulltime = QRadioButton("Full-time")
        self.emp_type_parttime = QRadioButton("Part-time")
        self.emp_type_contract = QRadioButton("Contract")
        self.emp_type_fulltime.setChecked(True)
        radio_layout = QHBoxLayout()
        radio_layout.addWidget(self.emp_type_fulltime)
        radio_layout.addWidget(self.emp_type_parttime)
        radio_layout.addWidget(self.emp_type_contract)
        layout.addRow("Employment Type:", radio_layout)
        return group

    def _create_action_buttons_group(self):
        group = QGroupBox("Record Actions")
        layout = QHBoxLayout(group)
        layout.setSpacing(10)
        layout.setContentsMargins(10, 10, 10, 10)
        self.create_button = QPushButton("CREATE/UPLOAD", objectName="CreateButton")
        self.update_button = QPushButton("UPDATE", objectName="UpdateButton")
        self.delete_button = QPushButton("DELETE", objectName="DeleteButton")
        self.view_button = QPushButton("VIEW", objectName="ViewButton")
        self.create_button.clicked.connect(self._create_or_upload_record)
        self.update_button.clicked.connect(self._update_record)
        self.delete_button.clicked.connect(self._delete_record)
        self.view_button.clicked.connect(self._view_record)
        layout.addWidget(self.create_button)
        layout.addWidget(self.update_button)
        layout.addWidget(self.delete_button)
        layout.addWidget(self.view_button)
        return group

    def _create_table_group(self):
        group = QGroupBox("Stored Data Records")
        layout = QVBoxLayout(group)
        layout.setContentsMargins(10, 10, 10, 10)
        self.table_widget = QTableWidget()
        self.columns = ["ID", "Name", "Email", "Age", "Department", "Employment Type"]
        self.table_widget.setColumnCount(len(self.columns))
        self.table_widget.setHorizontalHeaderLabels(self.columns)
        self.table_widget.setEditTriggers(QTableWidget.NoEditTriggers)
        self.table_widget.horizontalHeader().setStretchLastSection(True)
        layout.addWidget(self.table_widget)
        return group

    def _create_sharepoint_group(self):
        group = QGroupBox("SharePoint Configuration")
        layout = QFormLayout(group)
        layout.setContentsMargins(10, 10, 10, 10)
        btn_layout = QHBoxLayout()
        btn_layout.setSpacing(10)
        self.save_button = QPushButton("SAVE DATA", objectName="SaveButton")
        self.save_button.clicked.connect(self._upload_csv_to_sharepoint)
        btn_layout.addWidget(self.save_button)
        layout.addRow(btn_layout)
        return group

    def _load_data_from_sharepoint(self):
        if not self.sharepoint_client:
            self.data_records = []
            self.next_id = 1
            self._refresh_tableview()
            return
        try:
            target_folder_url = "/sites/ControllerTechnologyTraceability2-DailyworkManagement/Shared Documents/Data Entry"
            file_url = f"{target_folder_url}/data_records.csv"
            file_object = io.BytesIO()
            self.sharepoint_client.web.get_file_by_server_relative_url(file_url).download(file_object).execute_query()
            file_object.seek(0)
            df = pd.read_csv(file_object)
            for col in self.columns:
                if col not in df.columns:
                    df[col] = None
            self.data_records = df.to_dict(orient="records")
            for record in self.data_records:
                record['ID'] = int(pd.to_numeric(record['ID'], errors='coerce') or 0)
            self.next_id = max((r['ID'] for r in self.data_records), default=0) + 1
            self._refresh_tableview()
        except Exception as e:
            print(f"Error loading from SharePoint: {e}")
            self.data_records = []
            self.next_id = 1
            self._refresh_tableview()

    def _refresh_tableview(self):
        self.table_widget.setRowCount(0)
        self.table_widget.setRowCount(len(self.data_records))
        for row_idx, record in enumerate(self.data_records):
            for col_idx, key in enumerate(self.columns):
                self.table_widget.setItem(row_idx, col_idx, QTableWidgetItem(str(record.get(key, ""))))

    def _clear_fields(self):
        self.id_edit.clear()
        self.name_edit.clear()
        self.email_edit.clear()
        self.age_edit.clear()
        self.department_combo.setCurrentIndex(0)
        self.emp_type_fulltime.setChecked(True)

    def _get_record_by_id(self, id_str):
        try:
            record_id = int(id_str)
            return next((r for r in self.data_records if r["ID"] == record_id), None)
        except ValueError:
            return None

    def _validate_inputs(self, id_str, name, email, age, check_id_exists=False):
        if not id_str:
            QMessageBox.warning(self, "Input Error", "ID is mandatory.")
            return False
        try:
            record_id = int(id_str)
        except ValueError:
            QMessageBox.warning(self, "Invalid ID", "ID must be a number.")
            return False
        if not name or not email or not age.isdigit():
            QMessageBox.warning(self, "Input Error", "Please enter valid Name, Email, and numeric Age.")
            return False
        if check_id_exists and self._get_record_by_id(id_str):
            QMessageBox.warning(self, "Duplicate ID", "ID already exists. Use UPDATE to modify.")
            return False
        if not check_id_exists and not self._get_record_by_id(id_str):
            QMessageBox.warning(self, "Not Found", f"No record found with ID {id_str}.")
            return False
        return True

    def _create_or_upload_record(self):
        id_str = self.id_edit.text().strip()
        name = self.name_edit.text().strip()
        email = self.email_edit.text().strip()
        age = self.age_edit.text().strip()
        dept = self.department_combo.currentText()
        emp_type = self._get_selected_emp_type()

        if not self._validate_inputs(id_str, name, email, age, check_id_exists=True):
            return

        record_id = int(id_str)
        if any(r["Email"] == email for r in self.data_records):
            QMessageBox.warning(self, "Duplicate Email", "Email already exists.")
            return

        self.data_records.append({
            "ID": record_id,
            "Name": name,
            "Email": email,
            "Age": int(age),
            "Department": dept,
            "Employment Type": emp_type
        })
        self.next_id = max(self.next_id, record_id + 1)
        self._upload_csv_to_sharepoint()
        self._load_data_from_sharepoint()
        self._clear_fields()
        QMessageBox.information(self, "Success", f"Record ID {record_id} created and uploaded.")

    def _get_selected_emp_type(self):
        for rb, text in [(self.emp_type_fulltime, "Full-time"), 
                         (self.emp_type_parttime, "Part-time"), 
                         (self.emp_type_contract, "Contract")]:
            if rb.isChecked():
                return text
        return ""

    def _update_record(self):
        id_str = self.id_edit.text().strip()
        name = self.name_edit.text().strip()
        email = self.email_edit.text().strip()
        age = self.age_edit.text().strip()
        dept = self.department_combo.currentText()
        emp_type = self._get_selected_emp_type()

        if not self._validate_inputs(id_str, name, email, age, check_id_exists=False):
            return

        record_id = int(id_str)
        if any(r["Email"] == email and r["ID"] != record_id for r in self.data_records):
            QMessageBox.warning(self, "Duplicate Email", "Email already exists.")
            return

        self.data_records = [r for r in self.data_records if r["ID"] != record_id]
        self.data_records.append({
            "ID": record_id,
            "Name": name,
            "Email": email,
            "Age": int(age),
            "Department": dept,
            "Employment Type": emp_type
        })
        self._upload_csv_to_sharepoint()
        self._load_data_from_sharepoint()
        self._clear_fields()
        QMessageBox.information(self, "Success", f"Record ID {id_str} updated.")

    def _delete_record(self):
        id_str = self.id_edit.text().strip()
        if not id_str:
            QMessageBox.warning(self, "No ID", "Please enter an ID to delete.")
            return

        record_id = self._get_record_by_id(id_str)
        if not record_id:
            QMessageBox.warning(self, "Not Found", f"No record found with ID {id_str}.")
            return

        if QMessageBox.question(self, "Confirm Delete", f"Delete record ID {id_str}?") == QMessageBox.Yes:
            self.data_records = [r for r in self.data_records if r["ID"] != int(id_str)]
            self._upload_csv_to_sharepoint()
            self._load_data_from_sharepoint()
            self._clear_fields()
            QMessageBox.information(self, "Deleted", f"Record ID {id_str} deleted.")

    def _view_record(self):
        id_str = self.id_edit.text().strip()
        if not id_str:
            QMessageBox.warning(self, "No ID", "Please enter an ID to view.")
            return

        record = self._get_record_by_id(id_str)
        if not record:
            QMessageBox.warning(self, "Not Found", f"No record found with ID {id_str}.")
            return

        self.name_edit.setText(record["Name"])
        self.email_edit.setText(str(record["Email"]))
        self.age_edit.setText(str(record["Age"]))
        self.department_combo.setCurrentIndex(self.department_combo.findText(record["Department"]))
        for rb, text in [(self.emp_type_fulltime, "Full-time"), 
                         (self.emp_type_parttime, "Part-time"), 
                         (self.emp_type_contract, "Contract")]:
            rb.setChecked(text == record["Employment Type"])

        details = f"ID: {record['ID']}\nName: {record['Name']}\nEmail: {record['Email']}\n" \
                  f"Age: {record['Age']}\nDepartment: {record['Department']}\nEmployment Type: {record['Employment Type']}"
        QMessageBox.information(self, "Record Details", details)

    def _connect_to_sharepoint(self):
        username = "sri.sakthivel@tvsmotor.com"
        password = "journey@feb123!"
        site_url = "https://tvshosur.sharepoint.com/sites/ControllerTechnologyTraceability2-DailyworkManagement"
        try:
            ctx_auth = AuthenticationContext(site_url)
            if not ctx_auth.acquire_token_for_user(username, password):
                QMessageBox.warning(self, "Authentication Failed", "Could not authenticate with SharePoint.")
                self.sharepoint_client = None
                return
            self.sharepoint_client = ClientContext(site_url, ctx_auth)
            self.sharepoint_client.web.get().execute_query()
            msg = QMessageBox(self)
            msg.setWindowTitle("Connection Status")
            msg.setText("Successfully connected to SharePoint.")
            msg.setStandardButtons(QMessageBox.NoButton)
            QTimer.singleShot(3000, msg.accept)
            msg.show()
            self._load_data_from_sharepoint()
        except Exception as e:
            QMessageBox.critical(self, "Connection Error", f"Error connecting to SharePoint: {str(e)}")
            self.sharepoint_client = None

    def _upload_csv_to_sharepoint(self):
        if not self.sharepoint_client or not self.data_records:
            return
        try:
            target_folder_url = "/sites/ControllerTechnologyTraceability2-DailyworkManagement/Shared Documents/Data Entry"
            file_url = f"{target_folder_url}/data_records.csv"
            current_df = pd.DataFrame(self.data_records).drop_duplicates(subset=['ID'], keep='last')
            current_df['ID'] = pd.to_numeric(current_df['ID'], errors='coerce').astype(int)
            csv_content = current_df[self.columns].sort_values(by='ID').to_csv(index=False)
            target_folder = self.sharepoint_client.web.get_folder_by_server_relative_url(target_folder_url)
            target_folder.upload_file("data_records.csv", csv_content.encode('utf-8')).execute_query()
        except Exception as e:
            QMessageBox.critical(self, "Upload Error", f"Failed to upload to SharePoint: {str(e)}")

    def closeEvent(self, event):
        event.accept()

if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = DataEntryApp()
    window.show()
    QTimer.singleShot(100, window._connect_to_sharepoint)
    sys.exit(app.exec_())