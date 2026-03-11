import json
import os
import sys
import traceback
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException
from PySide6.QtCore import QDate, Qt
from PySide6.QtGui import QColor, QFont, QPalette
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDateEdit,
    QFileDialog,
    QFrame,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)


APP_TITLE = "Shipment Report Updater"
CONFIG_FILE_NAME = "shipment_updater_config.json"
LOG_FILE_NAME = "shipment_updater.log"
CANDIDATE_WORKBOOKS = [
    Path(r"C:\Users\vihangak\OneDrive - McLarens Holdings Limited\Desktop\DAILY SHIPMENT REPORT.xlsx"),
    Path(r"E:\downloads\DAILY SHIPMENT REPORT.xlsx"),
]
SEARCH_SHEETS = ("MCO", "GAC")
COL_HBL = 2
COL_CB_RECEIVED_DATE = 16
COL_MDO = 17
COL_AGENT_PAYMENT = 18
COL_INVOICE_GENERATED = 19
DATE_FORMAT = "dd-mmm-yyyy"
MDO_OPTIONS = ("Pending", "Done", "NA")
AGENT_PAYMENT_OPTIONS = ("Pending", "Done", "Not")
INVOICE_OPTIONS = ("Pending", "Done")


@dataclass
class ShipmentMatch:
    sheet_name: str
    row_number: int
    shipment_no: str


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip().casefold()


def get_app_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def get_storage_dir() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    candidate_dirs: list[Path] = []
    if local_app_data:
        candidate_dirs.append(Path(local_app_data) / "ShipmentReportUpdater")
    candidate_dirs.append(get_app_root())

    for storage_dir in candidate_dirs:
        try:
            storage_dir.mkdir(parents=True, exist_ok=True)
            return storage_dir
        except OSError:
            continue

    return get_app_root()


def get_config_path() -> Path:
    return get_storage_dir() / CONFIG_FILE_NAME


def get_log_path() -> Path:
    return get_storage_dir() / LOG_FILE_NAME


def write_error_log(
    action: str,
    exc: BaseException,
    exc_info: tuple[type[BaseException], BaseException, object] | None = None,
) -> str | None:
    exception_info = exc_info or (type(exc), exc, exc.__traceback__)
    entry = (
        f"[{datetime.now().isoformat(timespec='seconds')}] {action}\n"
        + "".join(traceback.format_exception(*exception_info))
        + "\n"
    )

    for log_path in (get_log_path(), get_app_root() / LOG_FILE_NAME):
        try:
            log_path.parent.mkdir(parents=True, exist_ok=True)
            with log_path.open("a", encoding="utf-8") as log_file:
                log_file.write(entry)
            return str(log_path)
        except OSError:
            continue

    return None


def build_logged_error_message(summary: str, action: str, exc: BaseException) -> str:
    log_path = write_error_log(action, exc)
    if log_path:
        return f"{summary}\n\n{exc}\n\nDetails saved to:\n{log_path}"
    return f"{summary}\n\n{exc}"


def load_saved_workbook_path() -> str:
    config_path = get_config_path()
    if config_path.exists():
        try:
            data = json.loads(config_path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            data = {}
        saved_path = data.get("workbook_path", "")
        if saved_path:
            return saved_path

    for candidate in [*CANDIDATE_WORKBOOKS, get_app_root() / "DAILY SHIPMENT REPORT.xlsx"]:
        if candidate.exists():
            return str(candidate)
    return ""


def save_workbook_path(workbook_path: str) -> str | None:
    payload = {"workbook_path": workbook_path}
    try:
        get_config_path().write_text(json.dumps(payload, indent=2), encoding="utf-8")
    except OSError as exc:
        log_path = write_error_log("save workbook path", exc)
        if log_path:
            return f"Could not save the workbook path for next time. Details saved to {log_path}."
        return "Could not save the workbook path for next time."
    return None


def find_shipment_matches(workbook_path: str, shipment_no: str) -> list[ShipmentMatch]:
    lookup = normalize_text(shipment_no)
    if not lookup:
        return []

    workbook = load_workbook(workbook_path, read_only=True, data_only=False)
    matches: list[ShipmentMatch] = []

    try:
        for sheet_name in SEARCH_SHEETS:
            if sheet_name not in workbook.sheetnames:
                continue

            sheet = workbook[sheet_name]
            for row_number, row in enumerate(
                sheet.iter_rows(min_row=2, min_col=COL_HBL, max_col=COL_HBL, values_only=True),
                start=2,
            ):
                if normalize_text(row[0]) == lookup:
                    matches.append(
                        ShipmentMatch(
                            sheet_name=sheet_name,
                            row_number=row_number,
                            shipment_no=str(row[0]).strip(),
                        )
                    )
    finally:
        workbook.close()

    return matches


def update_shipment_record(
    workbook_path: str,
    match: ShipmentMatch,
    cb_received_date: date,
    mdo_status: str,
    agent_payment_status: str,
    invoice_status: str,
) -> None:
    workbook = load_workbook(workbook_path)
    try:
        sheet = workbook[match.sheet_name]
        current_value = sheet.cell(row=match.row_number, column=COL_HBL).value
        if normalize_text(current_value) != normalize_text(match.shipment_no):
            raise ValueError("The shipment row changed before saving. Search again and retry.")

        date_cell = sheet.cell(row=match.row_number, column=COL_CB_RECEIVED_DATE)
        date_cell.value = cb_received_date
        date_cell.number_format = DATE_FORMAT
        sheet.cell(row=match.row_number, column=COL_MDO).value = mdo_status
        sheet.cell(row=match.row_number, column=COL_AGENT_PAYMENT).value = agent_payment_status
        sheet.cell(row=match.row_number, column=COL_INVOICE_GENERATED).value = invoice_status
        workbook.save(workbook_path)
    finally:
        workbook.close()


class ShipmentUpdaterWindow(QWidget):
    def __init__(self) -> None:
        super().__init__()
        self.current_match: ShipmentMatch | None = None

        self.setWindowTitle(APP_TITLE)
        self.resize(900, 560)
        self.setMinimumSize(820, 520)

        self._build_ui()
        self._apply_palette()
        self._apply_styles()
        self.date_edit.setDate(QDate.currentDate())
        self.workbook_input.setText(load_saved_workbook_path())
        self.status_label.setText("Choose the workbook, search an HBL number, then update columns P to S.")

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(24, 24, 24, 24)
        root.setSpacing(16)

        title = QLabel(APP_TITLE)
        title.setObjectName("titleLabel")
        subtitle = QLabel("Search HBL in MCO and GAC, then update the same row in Excel.")
        subtitle.setObjectName("subtitleLabel")

        header_layout = QVBoxLayout()
        header_layout.setSpacing(4)
        header_layout.addWidget(title)
        header_layout.addWidget(subtitle)
        root.addLayout(header_layout)

        workbook_card = self._make_card()
        workbook_layout = QHBoxLayout(workbook_card)
        workbook_layout.setContentsMargins(18, 18, 18, 18)
        workbook_layout.setSpacing(12)
        workbook_label = QLabel("Workbook")
        workbook_label.setObjectName("fieldLabel")
        workbook_label.setFixedWidth(90)
        self.workbook_input = QLineEdit()
        self.workbook_input.setPlaceholderText("Select DAILY SHIPMENT REPORT.xlsx")
        browse_button = QPushButton("Browse")
        browse_button.setObjectName("secondaryButton")
        browse_button.clicked.connect(self.browse_workbook)
        workbook_layout.addWidget(workbook_label)
        workbook_layout.addWidget(self.workbook_input, 1)
        workbook_layout.addWidget(browse_button)
        root.addWidget(workbook_card)

        content_layout = QHBoxLayout()
        content_layout.setSpacing(16)
        root.addLayout(content_layout, 1)

        form_card = self._make_card()
        form_layout = QVBoxLayout(form_card)
        form_layout.setContentsMargins(22, 22, 22, 22)
        form_layout.setSpacing(20)

        form_title = QLabel("Shipment Details")
        form_title.setObjectName("sectionTitle")
        form_layout.addWidget(form_title)

        grid = QGridLayout()
        grid.setHorizontalSpacing(16)
        grid.setVerticalSpacing(14)

        self.shipment_input = QLineEdit()
        self.shipment_input.setPlaceholderText("Enter HBL number")
        self.shipment_input.returnPressed.connect(self.search_shipment)

        self.date_edit = QDateEdit()
        self.date_edit.setCalendarPopup(True)
        self.date_edit.setDisplayFormat("dd-MMM-yyyy")

        self.mdo_combo = self._build_combo(MDO_OPTIONS)
        self.agent_payment_combo = self._build_combo(AGENT_PAYMENT_OPTIONS)
        self.invoice_combo = self._build_combo(INVOICE_OPTIONS)

        fields = [
            ("HBL Number", self.shipment_input),
            ("CB Received Date", self.date_edit),
            ("MDO", self.mdo_combo),
            ("Agent Payment", self.agent_payment_combo),
            ("Invoice Generated", self.invoice_combo),
        ]

        for row_index, (label_text, widget) in enumerate(fields):
            label = QLabel(label_text)
            label.setObjectName("fieldLabel")
            grid.addWidget(label, row_index, 0)
            grid.addWidget(widget, row_index, 1)

        form_layout.addLayout(grid)

        button_row = QHBoxLayout()
        button_row.setSpacing(12)
        search_button = QPushButton("Search Shipment")
        search_button.setObjectName("secondaryButton")
        search_button.clicked.connect(self.search_shipment)
        update_button = QPushButton("Update Workbook")
        update_button.setObjectName("primaryButton")
        update_button.clicked.connect(self.update_workbook)
        button_row.addWidget(search_button)
        button_row.addWidget(update_button)
        form_layout.addLayout(button_row)

        content_layout.addWidget(form_card, 3)

        side_card = self._make_card()
        side_layout = QVBoxLayout(side_card)
        side_layout.setContentsMargins(22, 22, 22, 22)
        side_layout.setSpacing(18)

        selected_group = QGroupBox("Selected Shipment")
        selected_layout = QVBoxLayout(selected_group)
        self.location_label = QLabel("No shipment selected")
        self.location_label.setWordWrap(True)
        self.location_label.setObjectName("valueLabel")
        selected_layout.addWidget(self.location_label)
        side_layout.addWidget(selected_group)

        help_group = QGroupBox("How It Works")
        help_layout = QVBoxLayout(help_group)
        help_text = QLabel(
            "1. Choose the workbook.\n"
            "2. Enter the HBL number.\n"
            "3. Search across MCO and GAC.\n"
            "4. Pick the date and statuses.\n"
            "5. Save the update back to Excel."
        )
        help_text.setWordWrap(True)
        help_text.setObjectName("mutedLabel")
        help_layout.addWidget(help_text)
        side_layout.addWidget(help_group)

        status_group = QGroupBox("Status")
        status_layout = QVBoxLayout(status_group)
        self.status_label = QLabel()
        self.status_label.setWordWrap(True)
        self.status_label.setObjectName("mutedLabel")
        status_layout.addWidget(self.status_label)
        side_layout.addWidget(status_group)
        side_layout.addStretch(1)

        content_layout.addWidget(side_card, 2)

        footer = QLabel("Tip: keep the workbook closed in Excel while saving to avoid file lock errors.")
        footer.setObjectName("footerLabel")
        root.addWidget(footer)

    def _apply_palette(self) -> None:
        palette = self.palette()
        palette.setColor(QPalette.Window, QColor("#eef3f8"))
        palette.setColor(QPalette.Base, QColor("#f8fbff"))
        palette.setColor(QPalette.AlternateBase, QColor("#ffffff"))
        palette.setColor(QPalette.Text, QColor("#15324b"))
        palette.setColor(QPalette.WindowText, QColor("#15324b"))
        palette.setColor(QPalette.ButtonText, QColor("#15324b"))
        palette.setColor(QPalette.Highlight, QColor("#0f6cbd"))
        palette.setColor(QPalette.HighlightedText, QColor("#ffffff"))
        self.setPalette(palette)

    def _apply_styles(self) -> None:
        self.setStyleSheet(
            """
            QWidget {
                background: #eef3f8;
                color: #15324b;
                font-family: "Segoe UI";
                font-size: 10pt;
            }
            QFrame[card="true"] {
                background: #ffffff;
                border: 1px solid #d7e2ef;
                border-radius: 18px;
            }
            QGroupBox {
                background: #ffffff;
                border: 1px solid #e2ebf4;
                border-radius: 14px;
                margin-top: 10px;
                padding-top: 12px;
                font-weight: 600;
            }
            QGroupBox::title {
                subcontrol-origin: margin;
                left: 14px;
                padding: 0 4px;
                color: #0d2b45;
            }
            QLineEdit, QDateEdit, QComboBox {
                background: #f8fbff;
                border: 1px solid #bfd0e4;
                border-radius: 10px;
                padding: 10px 12px;
                min-height: 20px;
            }
            QLineEdit:focus, QDateEdit:focus, QComboBox:focus {
                border: 2px solid #0f6cbd;
            }
            QPushButton {
                border: none;
                border-radius: 12px;
                font-weight: 600;
                min-height: 42px;
                padding: 0 18px;
            }
            QPushButton#primaryButton {
                background: #0f6cbd;
                color: #ffffff;
            }
            QPushButton#primaryButton:hover {
                background: #0a5a9c;
            }
            QPushButton#secondaryButton {
                background: #dce7f5;
                color: #15324b;
            }
            QPushButton#secondaryButton:hover {
                background: #cad9ec;
            }
            QLabel#titleLabel {
                font-size: 20pt;
                font-weight: 700;
                color: #10233d;
            }
            QLabel#subtitleLabel {
                color: #59718a;
                font-size: 10pt;
            }
            QLabel#sectionTitle {
                color: #10233d;
                font-size: 12pt;
                font-weight: 700;
            }
            QLabel#fieldLabel {
                color: #1c3954;
                font-weight: 600;
            }
            QLabel#valueLabel {
                color: #0d2b45;
                font-size: 11pt;
                font-weight: 600;
            }
            QLabel#mutedLabel {
                color: #5b7186;
            }
            QLabel#footerLabel {
                color: #6b8094;
            }
            """
        )

    def _make_card(self) -> QFrame:
        card = QFrame()
        card.setProperty("card", True)
        card.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
        return card

    def _build_combo(self, values: tuple[str, ...]) -> QComboBox:
        combo = QComboBox()
        combo.addItems(values)
        combo.setCurrentIndex(0)
        return combo

    def browse_workbook(self) -> None:
        selected_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select DAILY SHIPMENT REPORT workbook",
            self.workbook_input.text().strip() or str(Path.home()),
            "Excel Workbook (*.xlsx)",
        )
        if selected_path:
            self.workbook_input.setText(selected_path)
            warning = save_workbook_path(selected_path)
            if warning:
                self.status_label.setText(
                    "Workbook path updated for this session, but the app could not remember it for next time."
                )
            else:
                self.status_label.setText("Workbook path updated.")
            self.clear_match()

    def validate_inputs(self) -> str | None:
        workbook_path = self.workbook_input.text().strip()
        if not workbook_path:
            return "Select the Excel workbook first."
        if not Path(workbook_path).exists():
            return "Workbook path does not exist."
        if Path(workbook_path).suffix.lower() != ".xlsx":
            return "Select a valid .xlsx workbook."
        if not self.shipment_input.text().strip():
            return "Enter the HBL number."
        return None

    def search_shipment(self) -> None:
        error = self.validate_inputs()
        if error:
            QMessageBox.critical(self, APP_TITLE, error)
            self.status_label.setText(error)
            return

        workbook_path = self.workbook_input.text().strip()
        shipment_no = self.shipment_input.text().strip()

        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            matches = find_shipment_matches(workbook_path, shipment_no)
        except PermissionError:
            QMessageBox.critical(self, APP_TITLE, "The workbook could not be opened. Close Excel and try again.")
            self.status_label.setText("Workbook read failed because the file is locked.")
            self.clear_match()
            return
        except (BadZipFile, InvalidFileException) as exc:
            QMessageBox.critical(
                self,
                APP_TITLE,
                build_logged_error_message(
                    "The selected file is not a valid Excel .xlsx workbook.",
                    "read workbook",
                    exc,
                ),
            )
            self.status_label.setText("Workbook read failed because the file is not a valid .xlsx workbook.")
            self.clear_match()
            return
        except Exception as exc:
            QMessageBox.critical(
                self,
                APP_TITLE,
                build_logged_error_message("Unable to read workbook.", "read workbook", exc),
            )
            self.status_label.setText("Workbook read failed.")
            self.clear_match()
            return
        finally:
            QApplication.restoreOverrideCursor()

        if not matches:
            self.clear_match()
            self.status_label.setText(f"Shipment {shipment_no} was not found in MCO or GAC.")
            QMessageBox.critical(self, APP_TITLE, f"Shipment not found:\n{shipment_no}")
            return

        if len(matches) > 1:
            self.clear_match()
            detail = "\n".join(f"{match.sheet_name} - Row {match.row_number}" for match in matches)
            QMessageBox.critical(
                self,
                APP_TITLE,
                "Multiple matches found for this HBL.\nCheck the workbook before updating.\n\n" + detail,
            )
            self.status_label.setText("Multiple matches found. Update stopped to avoid writing to the wrong row.")
            return

        self.current_match = matches[0]
        remember_warning = save_workbook_path(workbook_path)
        self.location_label.setText(
            f"{self.current_match.shipment_no}\nSheet: {self.current_match.sheet_name}\nRow: {self.current_match.row_number}"
        )
        if remember_warning:
            self.status_label.setText(
                f"Shipment found in {self.current_match.sheet_name}. The workbook path could not be remembered for next time."
            )
        else:
            self.status_label.setText(
                f"Shipment found in {self.current_match.sheet_name}. You can update columns P to S now."
            )

    def update_workbook(self) -> None:
        error = self.validate_inputs()
        if error:
            QMessageBox.critical(self, APP_TITLE, error)
            self.status_label.setText(error)
            return

        shipment_no = self.shipment_input.text().strip()
        if self.current_match is None or normalize_text(self.current_match.shipment_no) != normalize_text(shipment_no):
            self.search_shipment()
            if self.current_match is None:
                return

        selected_date = self.date_edit.date().toPython()
        workbook_path = self.workbook_input.text().strip()

        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            update_shipment_record(
                workbook_path=workbook_path,
                match=self.current_match,
                cb_received_date=selected_date,
                mdo_status=self.mdo_combo.currentText(),
                agent_payment_status=self.agent_payment_combo.currentText(),
                invoice_status=self.invoice_combo.currentText(),
            )
        except PermissionError:
            QMessageBox.critical(self, APP_TITLE, "The workbook is locked. Close the Excel file and try again.")
            self.status_label.setText("Save failed because the workbook is open in Excel or locked by OneDrive.")
            return
        except (BadZipFile, InvalidFileException) as exc:
            QMessageBox.critical(
                self,
                APP_TITLE,
                build_logged_error_message(
                    "The selected file is not a valid Excel .xlsx workbook.",
                    "save workbook",
                    exc,
                ),
            )
            self.status_label.setText("Save failed because the selected file is not a valid .xlsx workbook.")
            return
        except Exception as exc:
            QMessageBox.critical(
                self,
                APP_TITLE,
                build_logged_error_message("Unable to save workbook.", "save workbook", exc),
            )
            self.status_label.setText("Save failed.")
            return
        finally:
            QApplication.restoreOverrideCursor()

        QMessageBox.information(
            self,
            APP_TITLE,
            (
                "Shipment updated successfully.\n\n"
                f"Sheet: {self.current_match.sheet_name}\n"
                f"Row: {self.current_match.row_number}"
            ),
        )
        self.status_label.setText(
            f"Saved {self.current_match.shipment_no} in {self.current_match.sheet_name} row {self.current_match.row_number}."
        )
        self.shipment_input.clear()
        self.clear_match()

    def clear_match(self) -> None:
        self.current_match = None
        self.location_label.setText("No shipment selected")


def build_application() -> QApplication:
    app = QApplication(sys.argv)
    app.setApplicationDisplayName(APP_TITLE)
    app.setStyle("Fusion")
    font = QFont("Segoe UI", 10)
    app.setFont(font)
    return app


def handle_uncaught_exception(
    exc_type: type[BaseException],
    exc_value: BaseException,
    exc_traceback: object,
) -> None:
    if issubclass(exc_type, KeyboardInterrupt):
        sys.__excepthook__(exc_type, exc_value, exc_traceback)
        return

    log_path = write_error_log(
        "unhandled exception",
        exc_value,
        (exc_type, exc_value, exc_traceback),
    )
    message = "An unexpected error stopped the application."
    if log_path:
        message += f"\n\nDetails saved to:\n{log_path}"
    else:
        message += f"\n\n{exc_value}"

    try:
        QMessageBox.critical(None, APP_TITLE, message)
    except Exception:
        print(message, file=sys.stderr)

    sys.__excepthook__(exc_type, exc_value, exc_traceback)


def main() -> int:
    sys.excepthook = handle_uncaught_exception
    app = build_application()
    window = ShipmentUpdaterWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
