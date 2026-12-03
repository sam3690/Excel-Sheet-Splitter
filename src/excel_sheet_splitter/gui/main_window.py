"""Desktop workspace for selecting and inspecting Excel workbooks."""

from __future__ import annotations

from pathlib import Path
from time import perf_counter

from PySide6.QtCore import QThread, Signal, Qt
from PySide6.QtWidgets import (
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QSplitter,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from excel_sheet_splitter.core.workbooks.exceptions import InspectionCancelledError
from excel_sheet_splitter.core.workbooks.inspector import WorksheetInspector
from excel_sheet_splitter.core.workbooks.models import (
    WorkbookInspectionResult,
    WorksheetAdvancedInfo,
    WorksheetInfo,
)


class WorkbookInspectionWorker(QThread):
    """Run one cancellable workbook inspection away from the GUI thread."""

    completed = Signal(object)
    failed = Signal(str)
    cancelled = Signal()
    progress = Signal(int, int, str)

    def __init__(
        self,
        path: str | Path,
        inspector: WorksheetInspector,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self._path = path
        self._inspector = inspector

    def run(self) -> None:
        try:
            result = self._inspector.inspect_workbook(
                self._path,
                progress_callback=self.progress.emit,
                is_cancelled=self.isInterruptionRequested,
            )
        except InspectionCancelledError:
            self.cancelled.emit()
            return
        except Exception as exc:  # Surface domain and file errors in the UI.
            self.failed.emit(str(exc))
            return
        self.completed.emit(result)


class MainWindow(QMainWindow):
    """Workbook selection and worksheet-inspection interface."""

    def __init__(self, inspector: WorksheetInspector | None = None) -> None:
        super().__init__()
        self._inspector = inspector or WorksheetInspector()
        self._worker: WorkbookInspectionWorker | None = None
        self._advanced_by_name: dict[str, WorksheetAdvancedInfo] = {}
        self._worksheets_by_name: dict[str, WorksheetInfo] = {}
        self._closing = False

        self.setWindowTitle("Excel Sheet Splitter")
        self.resize(1180, 760)
        self.setMinimumSize(900, 620)
        self.setObjectName("mainWindow")
        self.setStyleSheet(self._style_sheet())

        central = QWidget(self)
        root = QVBoxLayout(central)
        root.setContentsMargins(32, 28, 32, 28)
        root.setSpacing(18)

        heading = QLabel("Excel Sheet Splitter")
        heading.setObjectName("pageTitle")
        subtitle = QLabel(
            "Open a workbook to review its worksheets and structural details."
        )
        subtitle.setObjectName("pageSubtitle")
        subtitle.setWordWrap(True)
        root.addWidget(heading)
        root.addWidget(subtitle)

        file_row = QHBoxLayout()
        file_row.setSpacing(10)
        self.path_edit = QLineEdit()
        self.path_edit.setObjectName("workbookPathEdit")
        self.path_edit.setReadOnly(True)
        self.path_edit.setPlaceholderText("Choose an .xlsx or .xlsm workbook")
        self.browse_button = QPushButton("Browse")
        self.browse_button.setObjectName("browseButton")
        self.browse_button.clicked.connect(self._browse_for_workbook)
        self.inspect_button = QPushButton("Inspect workbook")
        self.inspect_button.setObjectName("inspectButton")
        self.inspect_button.setEnabled(False)
        self.inspect_button.clicked.connect(self._inspect_selected_workbook)
        self.cancel_button = QPushButton("Cancel inspection")
        self.cancel_button.setObjectName("cancelButton")
        self.cancel_button.setEnabled(False)
        self.cancel_button.clicked.connect(self._cancel_inspection)
        file_row.addWidget(self.path_edit, 1)
        file_row.addWidget(self.browse_button)
        file_row.addWidget(self.inspect_button)
        file_row.addWidget(self.cancel_button)
        root.addLayout(file_row)

        self.status_label = QLabel("No workbook selected.")
        self.status_label.setObjectName("statusLabel")
        root.addWidget(self.status_label)

        self.progress_bar = QProgressBar()
        self.progress_bar.setObjectName("inspectionProgress")
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setFormat("%p%")
        self.progress_bar.hide()
        root.addWidget(self.progress_bar)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setObjectName("inspectionSplitter")

        self.worksheet_table = QTableWidget(0, 7)
        self.worksheet_table.setObjectName("worksheetTable")
        self.worksheet_table.setHorizontalHeaderLabels(
            [
                "Worksheet",
                "Visibility",
                "Dimension",
                "Has data",
                "Tables",
                "Merged ranges",
                "Formulas",
            ]
        )
        self.worksheet_table.setSelectionBehavior(
            QTableWidget.SelectionBehavior.SelectRows
        )
        self.worksheet_table.setSelectionMode(
            QTableWidget.SelectionMode.SingleSelection
        )
        self.worksheet_table.setEditTriggers(
            QTableWidget.EditTrigger.NoEditTriggers
        )
        self.worksheet_table.setAlternatingRowColors(True)
        self.worksheet_table.verticalHeader().setVisible(False)
        self.worksheet_table.horizontalHeader().setStretchLastSection(True)
        self.worksheet_table.itemSelectionChanged.connect(
            self._show_selected_worksheet_details
        )

        self.details_panel = QPlainTextEdit()
        self.details_panel.setObjectName("worksheetDetails")
        self.details_panel.setReadOnly(True)
        self.details_panel.setPlaceholderText(
            "Select a worksheet to see its headers, tables, filters, merged ranges, "
            "and formulas."
        )

        splitter.addWidget(self.worksheet_table)
        splitter.addWidget(self.details_panel)
        splitter.setStretchFactor(0, 3)
        splitter.setStretchFactor(1, 2)
        root.addWidget(splitter, 1)

        self.setCentralWidget(central)

    def _browse_for_workbook(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Excel workbook",
            "",
            "Excel workbooks (*.xlsx *.xlsm)",
        )
        if not path:
            return
        self.path_edit.setText(path)
        self.inspect_button.setEnabled(True)
        self.status_label.setText("Workbook selected. Ready to inspect.")
        self.worksheet_table.setRowCount(0)
        self.details_panel.clear()
        self._advanced_by_name.clear()
        self._worksheets_by_name.clear()

    def _inspect_selected_workbook(self) -> None:
        path = self.path_edit.text().strip()
        if not path:
            return
        if self._worker is not None and self._worker.isRunning():
            return

        self.inspect_button.setEnabled(False)
        self.browse_button.setEnabled(False)
        self.cancel_button.setEnabled(True)
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setValue(0)
        self.progress_bar.setFormat("Loading workbook…")
        self.progress_bar.show()
        self.status_label.setText("Opening workbook…")
        self.details_panel.clear()

        worker = WorkbookInspectionWorker(path, self._inspector, self)
        worker.completed.connect(self._inspection_succeeded)
        worker.failed.connect(self._inspection_failed)
        worker.cancelled.connect(self._inspection_cancelled)
        worker.progress.connect(self._inspection_progress)
        worker.finished.connect(self._inspection_worker_finished)
        self._worker = worker
        worker.start()

    def _cancel_inspection(self) -> None:
        if self._worker is None or not self._worker.isRunning():
            return
        self._worker.requestInterruption()
        self.cancel_button.setEnabled(False)
        self.status_label.setText("Cancelling inspection safely…")

    def _inspection_progress(self, current: int, total: int, sheet_name: str) -> None:
        self.progress_bar.setRange(0, max(total, 1))
        self.progress_bar.setValue(current)
        self.progress_bar.setFormat(f"Worksheet {current} of {total}")
        self.status_label.setText(f"Inspecting: {sheet_name}")

    def _inspection_succeeded(self, result: WorkbookInspectionResult) -> None:
        ui_started = perf_counter()
        worksheets = result.worksheets
        advanced = result.advanced
        self._advanced_by_name = {item.name: item for item in advanced}
        self._worksheets_by_name = {item.name: item for item in worksheets}

        self.worksheet_table.setUpdatesEnabled(False)
        self.worksheet_table.setRowCount(len(worksheets))
        for row, worksheet in enumerate(worksheets):
            advanced_info = self._advanced_by_name.get(worksheet.name)
            values = (
                worksheet.name,
                worksheet.visibility,
                worksheet.dimension,
                "Yes" if worksheet.has_values else "No",
                str(len(advanced_info.tables)) if advanced_info else "0",
                str(len(advanced_info.merged_ranges)) if advanced_info else "0",
                str(len(advanced_info.formulas)) if advanced_info else "0",
            )
            for column, value in enumerate(values):
                item = QTableWidgetItem(value)
                if column in (1, 2, 3, 4, 5, 6):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.worksheet_table.setItem(row, column, item)
        self.worksheet_table.setUpdatesEnabled(True)
        # Fixed widths avoid a full content-size scan across every row.
        for column, width in enumerate((190, 90, 130, 85, 75, 110, 80)):
            self.worksheet_table.setColumnWidth(column, width)

        ui_elapsed = perf_counter() - ui_started
        if worksheets:
            self.worksheet_table.selectRow(0)
            slowest = sorted(
                result.worksheet_timings,
                key=lambda item: item.elapsed_seconds,
                reverse=True,
            )[:3]
            slowest_summary = ", ".join(
                f"{item.name} ({item.elapsed_seconds:.2f}s)" for item in slowest
            )
            self.status_label.setText(
                f"Inspection complete · {len(worksheets)} worksheet(s) · "
                f"processing {result.elapsed_seconds:.2f}s · "
                f"UI {ui_elapsed:.2f}s · slowest: {slowest_summary}"
            )
        else:
            self.status_label.setText(
                f"Inspection complete · no worksheets found · "
                f"processing {result.elapsed_seconds:.2f}s · UI {ui_elapsed:.2f}s"
            )

    def _inspection_failed(self, message: str) -> None:
        self.status_label.setText(f"Could not inspect workbook: {message}")
        self.worksheet_table.setRowCount(0)
        self.details_panel.clear()
        self._advanced_by_name.clear()
        self._worksheets_by_name.clear()

    def _inspection_cancelled(self) -> None:
        self.status_label.setText("Inspection cancelled. The workbook was not modified.")
        self.progress_bar.hide()

    def _inspection_worker_finished(self) -> None:
        self.inspect_button.setEnabled(bool(self.path_edit.text().strip()))
        self.browse_button.setEnabled(True)
        self.cancel_button.setEnabled(False)
        self._worker = None
        if self._closing:
            self.close()

    def _show_selected_worksheet_details(self) -> None:
        row = self.worksheet_table.currentRow()
        if row < 0:
            self.details_panel.clear()
            return

        name_item = self.worksheet_table.item(row, 0)
        if name_item is None:
            return
        name = name_item.text()
        info = self._advanced_by_name.get(name)
        basic_info = self._worksheets_by_name.get(name)
        if info is None:
            self.details_panel.setPlainText("No advanced metadata is available.")
            return

        # Keep the detail panel bounded: very wide sheets and formula-heavy
        # worksheets must not freeze the GUI while rendering thousands of lines.
        display_limit = 100
        lines = [
            f"Worksheet: {name}",
            f"Dimension: {self.worksheet_table.item(row, 2).text()}",
            f"Visibility: {basic_info.visibility if basic_info else 'Unknown'}",
            "",
            f"Headers ({len(basic_info.headers) if basic_info else 0})",
        ]
        headers = basic_info.headers if basic_info else ()
        lines.extend(
            f"• {item.coordinate}: {item.value!r}"
            for item in headers[:display_limit]
        )
        if not headers:
            lines.append("None")
        elif len(headers) > display_limit:
            lines.append(f"… {len(headers) - display_limit} more header(s) not shown")

        lines.extend(["", f"Tables ({len(info.tables)})"])
        for table in info.tables[:display_limit]:
            columns = ", ".join(table.column_names) or "No column names"
            lines.append(
                f"• {table.name} · {table.reference}\n"
                f"  Columns: {columns}\n"
                f"  Header rows: {table.header_row_count} · "
                f"Totals rows: {table.totals_row_count}"
            )
        if not info.tables:
            lines.append("None")
        elif len(info.tables) > display_limit:
            lines.append(f"… {len(info.tables) - display_limit} more table(s) not shown")

        lines.extend(["", f"Merged ranges ({len(info.merged_ranges)})"])
        lines.extend(
            f"• {item.reference} · anchor {item.anchor_coordinate}"
            for item in info.merged_ranges[:display_limit]
        )
        if not info.merged_ranges:
            lines.append("None")
        elif len(info.merged_ranges) > display_limit:
            lines.append(
                f"… {len(info.merged_ranges) - display_limit} more range(s) not shown"
            )

        lines.extend(["", "Filters"])
        if info.auto_filter is not None:
            lines.append(
                f"Worksheet filter: {info.auto_filter.reference or 'No range'}"
            )
        for item in info.table_filters[:display_limit]:
            lines.append(
                f"Table filter ({item.table_name}): "
                f"{item.reference or 'No range'}"
            )
        if info.auto_filter is None and not info.table_filters:
            lines.append("None")

        lines.extend(["", f"Formulas ({len(info.formulas)})"])
        lines.extend(
            f"• {item.coordinate}: {item.formula}"
            for item in info.formulas[:display_limit]
        )
        if not info.formulas:
            lines.append("None")
        elif len(info.formulas) > display_limit:
            lines.append(
                f"… {len(info.formulas) - display_limit} more formula(s) not shown"
            )

        self.details_panel.setPlainText("\n".join(lines))

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt API naming.
        if self._worker is not None and self._worker.isRunning():
            self._closing = True
            self._worker.requestInterruption()
            self.hide()
            event.ignore()
            return
        super().closeEvent(event)

    @staticmethod
    def _style_sheet() -> str:
        return """
        QMainWindow#mainWindow {
            background: #f4f6fa;
        }
        QLabel#pageTitle {
            color: #17243a;
            font-size: 27px;
            font-weight: 700;
        }
        QLabel#pageSubtitle {
            color: #66758b;
            font-size: 13px;
        }
        QLineEdit {
            background: #ffffff;
            border: 1px solid #d9e0ea;
            border-radius: 8px;
            padding: 11px 13px;
            color: #25344b;
            selection-background-color: #2457c5;
        }
        QPushButton {
            background: #ffffff;
            color: #26364d;
            border: 1px solid #d5deea;
            border-radius: 8px;
            padding: 10px 16px;
            font-weight: 600;
        }
        QPushButton:hover:enabled {
            background: #edf2fb;
            border-color: #aebed8;
        }
        QPushButton:disabled {
            color: #9aa6b6;
            background: #edf0f5;
        }
        QPushButton#inspectButton {
            background: #2457c5;
            border-color: #2457c5;
            color: #ffffff;
        }
        QPushButton#inspectButton:hover:enabled {
            background: #1d48a6;
        }
        QLabel#statusLabel {
            color: #52637a;
            font-size: 12px;
            padding: 2px 0;
        }
        QProgressBar {
            background: #e8edf5;
            border: none;
            border-radius: 5px;
            height: 9px;
            color: transparent;
        }
        QProgressBar::chunk {
            background: #2457c5;
            border-radius: 5px;
        }
        QTableWidget, QPlainTextEdit {
            background: #ffffff;
            border: 1px solid #dfe5ee;
            border-radius: 10px;
            color: #25344b;
            gridline-color: #edf0f5;
        }
        QTableWidget {
            alternate-background-color: #f8faff;
        }
        QHeaderView::section {
            background: #f0f3f8;
            color: #53647c;
            border: none;
            border-bottom: 1px solid #dfe5ee;
            padding: 10px 7px;
            font-weight: 600;
        }
        QTableWidget::item {
            padding: 7px;
        }
        QTableWidget::item:selected {
            background: #e6edfb;
            color: #173f91;
        }
        QPlainTextEdit {
            padding: 12px;
            selection-background-color: #2457c5;
        }
        """
