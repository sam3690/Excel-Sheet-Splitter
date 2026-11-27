import hashlib
from unittest.mock import MagicMock

import pytest
from openpyxl import Workbook

from excel_sheet_splitter.core.workbooks import (
    WorkbookLoadError,
    WorkbookLoader,
)


def create_workbook(path, value="Test value"):
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = value
    workbook.save(path)
    workbook.close()


def calculate_hash(path):
    digest = hashlib.sha256()

    with path.open("rb") as file:
        for chunk in iter(lambda: file.read(8192), b""):
            digest.update(chunk)

    return digest.hexdigest()


def test_loads_real_xlsx_workbook(tmp_path):
    path = tmp_path / "valid.xlsx"
    create_workbook(path)

    loader = WorkbookLoader()

    with loader.open(path) as workbook:
        assert "Sheet" in workbook.sheetnames
        assert workbook["Sheet"]["A1"].value == "Test value"


def test_preserves_formula_expressions(tmp_path):
    path = tmp_path / "formula.xlsx"

    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = 10
    worksheet["A2"] = 20
    worksheet["A3"] = "=SUM(A1:A2)"
    workbook.save(path)
    workbook.close()

    loader = WorkbookLoader()

    with loader.open(path) as loaded_workbook:
        cell = loaded_workbook["Sheet"]["A3"]

        assert cell.value == "=SUM(A1:A2)"
        assert cell.data_type == "f"


def test_uses_vba_aware_loading_for_xlsm(tmp_path, monkeypatch):
    path = tmp_path / "macro_workbook.xlsm"

    # This is a loading-option test, not a real VBA preservation test.
    create_workbook(path)

    mock_workbook = MagicMock()
    captured_arguments = {}

    def fake_load_workbook(**kwargs):
        captured_arguments.update(kwargs)
        return mock_workbook

    monkeypatch.setattr(
        "excel_sheet_splitter.core.workbooks.loader.load_workbook",
        fake_load_workbook,
    )

    loader = WorkbookLoader()

    with loader.open(path):
        pass

    assert captured_arguments["keep_vba"] is True
    assert captured_arguments["data_only"] is False
    assert captured_arguments["read_only"] is False
    assert captured_arguments["keep_links"] is True

    mock_workbook.close.assert_called_once()


def test_corrupt_excel_package_raises_load_error(tmp_path):
    path = tmp_path / "corrupt.xlsx"
    path.write_bytes(b"This is not a valid Excel workbook")

    loader = WorkbookLoader()

    with pytest.raises(WorkbookLoadError):
        with loader.open(path):
            pass


def test_loading_does_not_modify_original_file(tmp_path):
    path = tmp_path / "unchanged.xlsx"
    create_workbook(path)

    original_hash = calculate_hash(path)

    loader = WorkbookLoader()

    with loader.open(path) as workbook:
        assert workbook["Sheet"]["A1"].value == "Test value"

    assert calculate_hash(path) == original_hash


def test_workbook_is_closed_after_normal_context_exit(
    tmp_path,
    monkeypatch,
):
    path = tmp_path / "normal_exit.xlsx"
    create_workbook(path)

    mock_workbook = MagicMock()

    monkeypatch.setattr(
        "excel_sheet_splitter.core.workbooks.loader.load_workbook",
        lambda **kwargs: mock_workbook,
    )

    loader = WorkbookLoader()

    with loader.open(path):
        pass

    mock_workbook.close.assert_called_once()


def test_workbook_is_closed_when_context_consumer_raises(
    tmp_path,
    monkeypatch,
):
    path = tmp_path / "exception_exit.xlsx"
    create_workbook(path)

    mock_workbook = MagicMock()

    monkeypatch.setattr(
        "excel_sheet_splitter.core.workbooks.loader.load_workbook",
        lambda **kwargs: mock_workbook,
    )

    loader = WorkbookLoader()

    with pytest.raises(RuntimeError, match="Inspection failed"):
        with loader.open(path):
            raise RuntimeError("Inspection failed")

    mock_workbook.close.assert_called_once()