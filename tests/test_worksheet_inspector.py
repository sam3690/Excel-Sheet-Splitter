import hashlib

import pytest
from openpyxl import Workbook
from openpyxl.styles import Font

from excel_sheet_splitter.core.workbooks import WorksheetInspector, WorksheetNotFoundError


def _save(workbook, path):
    workbook.save(path)
    workbook.close()


def _sha256(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(8192), b""):
            digest.update(chunk)
    return digest.hexdigest()


def test_inspects_multiple_worksheets_in_workbook_order(tmp_path):
    path = tmp_path / "multiple.xlsx"
    workbook = Workbook()
    first = workbook.active
    first.title = "First"
    first["A1"] = "Name"
    first["A2"] = "Ada"
    second = workbook.create_sheet("Second")
    second["B1"] = "Amount"
    _save(workbook, path)

    result = WorksheetInspector().inspect(path)

    assert [sheet.name for sheet in result] == ["First", "Second"]
    assert [sheet.index for sheet in result] == [0, 1]
    assert result[0].has_values is True
    assert result[0].headers[0].value == "Name"
    assert result[1].headers[0].value is None
    assert result[1].headers[1].value == "Amount"


def test_inspects_empty_worksheet_without_inventing_headers(tmp_path):
    path = tmp_path / "empty.xlsx"
    _save(Workbook(), path)
    result = WorksheetInspector().inspect(path)
    assert len(result) == 1
    assert result[0].has_values is False
    assert result[0].headers == ()
    assert result[0].visibility == "visible"


@pytest.mark.parametrize(("state", "expected"), [("hidden", "hidden"), ("veryHidden", "veryHidden")])
def test_preserves_hidden_worksheet_visibility(tmp_path, state, expected):
    path = tmp_path / f"{state}.xlsx"
    workbook = Workbook()
    workbook.active.sheet_state = state
    # openpyxl/Excel requires at least one visible sheet in a saved workbook.
    workbook.create_sheet("Visible")
    _save(workbook, path)
    assert WorksheetInspector().inspect(path)[0].visibility == expected


def test_preserves_blank_and_duplicate_header_values(tmp_path):
    path = tmp_path / "headers.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = "Code"
    worksheet["C1"] = "Code"
    worksheet["D2"] = "data"
    _save(workbook, path)
    result = WorksheetInspector().inspect(path)[0]
    assert [header.value for header in result.headers] == ["Code", None, "Code", None]
    assert [header.coordinate for header in result.headers] == ["A1", "B1", "C1", "D1"]


def test_header_row_can_be_disabled_or_changed(tmp_path):
    path = tmp_path / "custom.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "Title"
    workbook.active["A3"] = "Actual header"
    _save(workbook, path)
    inspector = WorksheetInspector()
    assert inspector.inspect(path, header_row=None)[0].headers == ()
    assert inspector.inspect(path, header_row=3)[0].headers[0].value == "Actual header"


@pytest.mark.parametrize("header_row", [0, -1, True, 1.5, "1"])
def test_rejects_invalid_header_row(tmp_path, header_row):
    path = tmp_path / "invalid.xlsx"
    _save(Workbook(), path)
    with pytest.raises(ValueError, match="header_row"):
        WorksheetInspector().inspect(path, header_row=header_row)


def test_reports_dimensions_separately_from_actual_values(tmp_path):
    path = tmp_path / "formatted.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = "Value"
    worksheet["Z100"].font = Font(bold=True)
    _save(workbook, path)
    result = WorksheetInspector().inspect(path)[0]
    assert result.max_row == 100
    assert result.max_column == 26
    assert result.has_values is True
    assert len(result.headers) == 26


def test_sparse_sheet_does_not_scan_full_rectangle(tmp_path):
    path = tmp_path / "sparse.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = "Header"
    worksheet["XFD1048576"] = "Far away"
    _save(workbook, path)
    result = WorksheetInspector().inspect(path, header_row=None)[0]
    assert result.max_row == 1048576
    assert result.max_column == 16384
    assert result.has_values is True


def test_inspects_explicit_cell_range_including_blanks_and_formula(tmp_path):
    path = tmp_path / "cells.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = "Name"
    worksheet["B2"] = 42
    worksheet["C2"] = "=1+1"
    _save(workbook, path)
    cells = WorksheetInspector().inspect_cells(
        path, sheet_name="Sheet", cell_range="A1:C2"
    )
    assert len(cells) == 6
    assert cells[0].coordinate == "A1"
    assert cells[0].value == "Name"
    assert cells[4].value == 42
    assert cells[5].value == "=1+1"
    assert cells[5].data_type == "f"


def test_inspect_cells_rejects_unknown_worksheet(tmp_path):
    path = tmp_path / "missing.xlsx"
    _save(Workbook(), path)
    with pytest.raises(WorksheetNotFoundError):
        WorksheetInspector().inspect_cells(path, sheet_name="Missing", cell_range="A1:B2")


@pytest.mark.parametrize("cell_range", ["", "A:A", "1:2", "A1:", "not-a-range"])
def test_inspect_cells_requires_bounded_range(tmp_path, cell_range):
    path = tmp_path / "range.xlsx"
    _save(Workbook(), path)
    with pytest.raises(ValueError):
        WorksheetInspector().inspect_cells(path, sheet_name="Sheet", cell_range=cell_range)


def test_inspection_does_not_modify_source_workbook(tmp_path):
    path = tmp_path / "unchanged.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "Original"
    _save(workbook, path)
    before = _sha256(path)
    inspector = WorksheetInspector()
    inspector.inspect(path)
    inspector.inspect_cells(path, sheet_name="Sheet", cell_range="A1:B2")
    assert _sha256(path) == before


def test_combined_inspection_returns_basic_and_advanced_metadata_once(tmp_path):
    path = tmp_path / "combined.xlsx"
    workbook = Workbook()
    first = workbook.active
    first.title = "First"
    first["A1"] = "Name"
    first["A2"] = "=1+1"
    second = workbook.create_sheet("Second")
    second["A1"] = "Value"
    _save(workbook, path)

    progress = []
    result = WorksheetInspector().inspect_workbook(
        path,
        progress_callback=lambda current, total, name: progress.append(
            (current, total, name)
        ),
    )

    assert [item.name for item in result.worksheets] == ["First", "Second"]
    assert result.worksheets[0].headers[0].value == "Name"
    assert result.advanced[0].formulas[0].formula == "=1+1"
    assert progress == [(1, 2, "First"), (2, 2, "Second")]
    assert result.elapsed_seconds >= 0
    assert [item.name for item in result.worksheet_timings] == ["First", "Second"]
    assert all(item.elapsed_seconds >= 0 for item in result.worksheet_timings)


def test_combined_inspection_can_be_cancelled_between_worksheets(tmp_path):
    from excel_sheet_splitter.core.workbooks import InspectionCancelledError

    path = tmp_path / "cancel.xlsx"
    workbook = Workbook()
    workbook.active["A1"] = "First"
    workbook.create_sheet("Second")["A1"] = "Second"
    _save(workbook, path)

    inspected = []
    with pytest.raises(InspectionCancelledError):
        WorksheetInspector().inspect_workbook(
            path,
            progress_callback=lambda current, total, name: inspected.append(name),
            is_cancelled=lambda: len(inspected) >= 1,
        )

    assert inspected == ["Sheet", "Second"][:1]
