import pytest

from excel_sheet_splitter.core.workbooks.exceptions import (
    EmptyWorkbookFileError,
    WorkbookNotAFileError,
    WorkbookNotFoundError,
    UnsupportedWorkbookFormatError,
)
from excel_sheet_splitter.core.workbooks.models import WorkbookFile
from excel_sheet_splitter.core.workbooks.validator import WorkbookValidator


@pytest.mark.parametrize("suffix", [".xlsx", ".xlsm"])
def test_accepts_supported_extensions_case_insensitively(tmp_path, suffix):
    path = tmp_path / f"report{suffix.upper()}"
    path.write_bytes(b"placeholder")

    result = WorkbookValidator().validate(path)

    assert isinstance(result, WorkbookFile)
    assert result.path == path.resolve()
    assert result.file_name == path.name
    assert result.extension == suffix
    assert result.size_bytes == len(b"placeholder")


def test_accepts_string_path(tmp_path):
    path = tmp_path / "report.xlsx"
    path.write_bytes(b"content")

    assert WorkbookValidator().validate(str(path)).path == path.resolve()


def test_missing_file_raises_domain_error(tmp_path):
    with pytest.raises(WorkbookNotFoundError):
        WorkbookValidator().validate(tmp_path / "missing.xlsx")


def test_directory_is_not_accepted_as_workbook(tmp_path):
    directory = tmp_path / "folder.xlsx"
    directory.mkdir()

    with pytest.raises(WorkbookNotAFileError):
        WorkbookValidator().validate(directory)


@pytest.mark.parametrize("name", ["legacy.xls", "notes.csv", "no_extension"])
def test_rejects_unsupported_extensions(tmp_path, name):
    path = tmp_path / name
    path.write_bytes(b"content")

    with pytest.raises(UnsupportedWorkbookFormatError):
        WorkbookValidator().validate(path)


def test_empty_file_raises_domain_error(tmp_path):
    path = tmp_path / "empty.xlsx"
    path.touch()

    with pytest.raises(EmptyWorkbookFileError):
        WorkbookValidator().validate(path)


def test_validation_does_not_modify_file(tmp_path):
    path = tmp_path / "unchanged.xlsx"
    original = b"not parsed in milestone one"
    path.write_bytes(original)

    WorkbookValidator().validate(path)

    assert path.read_bytes() == original


def test_invalid_extension_is_rejected_even_when_file_exists(tmp_path):
    path = tmp_path / "workbook.xls"
    path.write_bytes(b"not an xlsx")

    with pytest.raises(UnsupportedWorkbookFormatError):
        WorkbookValidator().validate(path)
