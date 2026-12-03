from openpyxl import Workbook
from openpyxl.worksheet.table import Table

from excel_sheet_splitter.gui.main_window import MainWindow


def _create_workbook(path):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Participants"
    worksheet.append(["Participant ID", "Name"])
    worksheet.append([1, "Ayesha"])
    worksheet["C1"] = "=COUNTA(A2:A2)"
    worksheet.merge_cells("E1:F1")

    table = Table(displayName="ParticipantsTable", ref="A1:B2")
    worksheet.add_table(table)

    hidden = workbook.create_sheet("Archive")
    hidden.sheet_state = "hidden"
    hidden["A1"] = "Archived"
    workbook.save(path)
    workbook.close()


def test_main_window_inspects_workbook_and_displays_worksheet_details(
    qtbot, tmp_path
):
    path = tmp_path / "participants.xlsx"
    _create_workbook(path)

    window = MainWindow()
    qtbot.addWidget(window)
    window.path_edit.setText(str(path))
    window.inspect_button.setEnabled(True)
    window.show()

    window._inspect_selected_workbook()
    qtbot.waitUntil(lambda: window._worker is None, timeout=5000)

    assert window.worksheet_table.rowCount() == 2
    assert window.worksheet_table.item(0, 0).text() == "Participants"
    assert window.worksheet_table.item(0, 1).text() == "visible"
    assert window.worksheet_table.item(0, 4).text() == "1"
    assert window.worksheet_table.item(0, 5).text() == "1"
    assert window.worksheet_table.item(0, 6).text() == "1"

    details = window.details_panel.toPlainText()
    assert "ParticipantsTable" in details
    assert "Merged ranges (1)" in details
    assert "C1: =COUNTA(A2:A2)" in details


def test_main_window_reports_inspection_error(qtbot, tmp_path):
    path = tmp_path / "invalid.xlsx"
    path.write_text("not an Excel workbook", encoding="utf-8")

    window = MainWindow()
    qtbot.addWidget(window)
    window.path_edit.setText(str(path))
    window.inspect_button.setEnabled(True)

    window._inspect_selected_workbook()
    qtbot.waitUntil(lambda: window._worker is None, timeout=5000)

    assert window.worksheet_table.rowCount() == 0
    assert window.status_label.text().startswith("Could not inspect workbook:")
    assert window.browse_button.isEnabled()
    assert window.inspect_button.isEnabled()


def test_main_window_does_not_start_duplicate_inspection(qtbot, tmp_path):
    path = tmp_path / "participants.xlsx"
    _create_workbook(path)

    window = MainWindow()
    qtbot.addWidget(window)
    window.path_edit.setText(str(path))
    window.inspect_button.setEnabled(True)

    window._inspect_selected_workbook()
    first_worker = window._worker
    window._inspect_selected_workbook()

    assert window._worker is first_worker
    qtbot.waitUntil(lambda: window._worker is None, timeout=5000)
