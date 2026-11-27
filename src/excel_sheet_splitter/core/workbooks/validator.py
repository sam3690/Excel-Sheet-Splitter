"""Filesystem and extension validation for supported Excel workbooks."""

from pathlib import Path

from .exceptions import (
    EmptyWorkbookFileError,
    WorkbookAccessError,
    WorkbookNotAFileError,
    WorkbookNotFoundError,
    WorkbookPathError,
    UnsupportedWorkbookFormatError,
)
from .models import SUPPORTED_WORKBOOK_EXTENSIONS, WorkbookFile


class WorkbookValidator:
    """Validate a candidate workbook without parsing or modifying its contents.

    OOXML/package integrity is deliberately left to the workbook loader in
    the next milestone. A filename extension alone cannot prove a file is a
    valid Excel workbook.
    """

    def validate(self, path: str | Path) -> WorkbookFile:
        """Return normalized file metadata or raise a domain-specific error."""
        try:
            candidate = Path(path).expanduser()
        except (TypeError, ValueError) as exc:
            raise WorkbookPathError("A valid workbook file path is required.") from exc

        try:
            exists = candidate.exists()
        except (OSError, ValueError) as exc:
            raise WorkbookPathError(f"The workbook path is invalid: {candidate}") from exc

        if not exists:
            raise WorkbookNotFoundError(f"Workbook file was not found: {candidate}")

        try:
            if not candidate.is_file():
                raise WorkbookNotAFileError(
                    f"The selected path is not a file: {candidate}"
                )
            extension = candidate.suffix.lower()
        except OSError as exc:
            raise WorkbookAccessError(
                f"Unable to inspect the selected path: {candidate}"
            ) from exc

        if extension not in SUPPORTED_WORKBOOK_EXTENSIONS:
            supported = ", ".join(sorted(SUPPORTED_WORKBOOK_EXTENSIONS))
            raise UnsupportedWorkbookFormatError(
                f"Unsupported workbook format '{extension or '[no extension]'}'. "
                f"Supported formats: {supported}."
            )

        try:
            workbook = WorkbookFile.from_path(candidate)
            # Opening in binary read mode checks practical read access without
            # loading the workbook or changing its contents.
            with workbook.path.open("rb") as file_handle:
                file_handle.read(1)
        except FileNotFoundError as exc:
            raise WorkbookNotFoundError(
                f"Workbook file was not found: {candidate}"
            ) from exc
        except (PermissionError, OSError) as exc:
            raise WorkbookAccessError(
                f"Unable to read the selected workbook: {candidate}"
            ) from exc

        if workbook.size_bytes == 0:
            raise EmptyWorkbookFileError(
                f"The selected workbook is empty: {candidate}"
            )

        return workbook
