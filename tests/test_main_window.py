from openpyxl import Workbook

from excel_sheet_splitter.gui.main_window import MainWindow


def _create_workbook(path):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Participants"
    worksheet.append(["Name", "Score"])
    worksheet.append(["Ada", "=1+1"])
    worksheet.merge_cells("D1:E1")
    worksheet["D1"] = "Notes"
    workbook.save(path)
    workbook.close()


def test_window_starts_without_a_selected_workbook(qtbot):
    window = MainWindow()
    qtbot.addWidget(window)

    assert window.windowTitle() == "Excel Sheet Splitter"
    assert window.path_edit.text() == ""
    assert not window.inspect_button.isEnabled()
    assert window.worksheet_table.rowCount() == 0


def test_browse_selects_workbook_and_enables_inspection(qtbot, monkeypatch, tmp_path):
    path = tmp_path / "participants.xlsx"
    path.write_bytes(b"placeholder")
    monkeypatch.setattr(
        "excel_sheet_splitter.gui.main_window.QFileDialog.getOpenFileName",
        lambda *args, **kwargs: (str(path), "Excel workbooks (*.xlsx *.xlsm)"),
    )

    window = MainWindow()
    qtbot.addWidget(window)
    window.browse_button.click()

    assert window.path_edit.text() == str(path)
    assert window.inspect_button.isEnabled()
    assert window.status_label.text() == "Workbook selected. Ready to inspect."


def test_inspects_workbook_and_shows_worksheet_details(qtbot, tmp_path):
    path = tmp_path / "participants.xlsx"
    _create_workbook(path)

    window = MainWindow()
    qtbot.addWidget(window)
    window.path_edit.setText(str(path))
    window.inspect_button.setEnabled(True)
    window.inspect_button.click()

    qtbot.waitUntil(
        lambda: window.status_label.text().startswith("Inspection complete")
        and window._worker is None,
        timeout=10000,
    )

    assert window.worksheet_table.rowCount() == 1
    assert window.worksheet_table.item(0, 0).text() == "Participants"
    assert window.worksheet_table.item(0, 1).text() == "visible"
    assert window.worksheet_table.item(0, 3).text() == "Yes"
    assert window.worksheet_table.item(0, 5).text() == "1"
    details = window.details_panel.toPlainText()
    assert "Headers (5)" in details
    assert "A1: 'Name'" in details
    assert "Merged ranges (1)" in details
    assert "Formulas (1)" in details
    assert "B2: =1+1" in details
    assert window.inspect_button.isEnabled()
    assert window.browse_button.isEnabled()


def test_inspection_error_is_shown_and_controls_are_restored(qtbot, tmp_path):
    path = tmp_path / "broken.xlsx"
    path.write_bytes(b"not an Excel workbook")

    window = MainWindow()
    qtbot.addWidget(window)
    window.path_edit.setText(str(path))
    window.inspect_button.setEnabled(True)
    window.inspect_button.click()

    qtbot.waitUntil(
        lambda: window.status_label.text().startswith("Could not inspect workbook")
        and window._worker is None,
        timeout=10000,
    )

    assert window.worksheet_table.rowCount() == 0
    assert window.inspect_button.isEnabled()
    assert window.browse_button.isEnabled()


def test_inspects_workbook_with_more_than_one_hundred_sheets(qtbot, tmp_path):
    path = tmp_path / "many-sheets.xlsx"
    workbook = Workbook()
    workbook.active.title = "Sheet 001"
    workbook.active["A1"] = "Header"
    for index in range(2, 121):
        worksheet = workbook.create_sheet(f"Sheet {index:03d}")
        worksheet["A1"] = f"Header {index}"
    workbook.save(path)
    workbook.close()

    window = MainWindow()
    qtbot.addWidget(window)
    window.path_edit.setText(str(path))
    window.inspect_button.setEnabled(True)
    window.inspect_button.click()

    qtbot.waitUntil(
        lambda: window._worker is None
        and window.status_label.text().startswith("Inspection complete"),
        timeout=30000,
    )

    assert window.worksheet_table.rowCount() == 120
    assert window.worksheet_table.item(0, 0).text() == "Sheet 001"
    assert window.worksheet_table.item(119, 0).text() == "Sheet 120"
    assert window.progress_bar.value() == 120
    assert "processing" in window.status_label.text()
    assert "UI" in window.status_label.text()
    assert "slowest:" in window.status_label.text()
    assert window.inspect_button.isEnabled()
    assert window.browse_button.isEnabled()


def test_cancel_button_stops_cooperative_inspection(qtbot):
    from time import sleep

    from excel_sheet_splitter.core.workbooks.exceptions import InspectionCancelledError

    class SlowInspector:
        def inspect_workbook(self, path, *, progress_callback, is_cancelled):
            progress_callback(1, 1, "Waiting")
            while not is_cancelled():
                sleep(0.005)
            raise InspectionCancelledError("Cancelled")

    window = MainWindow(inspector=SlowInspector())
    qtbot.addWidget(window)
    window.path_edit.setText("placeholder.xlsx")
    window.inspect_button.setEnabled(True)
    window.inspect_button.click()

    qtbot.waitUntil(lambda: window.cancel_button.isEnabled(), timeout=3000)
    window.cancel_button.click()
    qtbot.waitUntil(lambda: window._worker is None, timeout=3000)

    assert window.status_label.text().startswith("Inspection cancelled")
    assert window.inspect_button.isEnabled()
    assert window.browse_button.isEnabled()


def test_closing_window_requests_cancellation_without_blocking_gui(qtbot):
    from time import sleep

    from excel_sheet_splitter.core.workbooks.exceptions import InspectionCancelledError

    class SlowInspector:
        def inspect_workbook(self, path, *, progress_callback, is_cancelled):
            progress_callback(1, 1, "Waiting")
            while not is_cancelled():
                sleep(0.005)
            raise InspectionCancelledError("Cancelled")

    window = MainWindow(inspector=SlowInspector())
    qtbot.addWidget(window)
    window.show()
    window.path_edit.setText("placeholder.xlsx")
    window.inspect_button.setEnabled(True)
    window.inspect_button.click()
    qtbot.waitUntil(lambda: window.cancel_button.isEnabled(), timeout=3000)

    window.close()

    assert not window.isVisible()
    qtbot.waitUntil(lambda: window._worker is None, timeout=3000)
