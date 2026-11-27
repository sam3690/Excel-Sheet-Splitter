from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from openpyxl import load_workbook

from .exceptions import WorkbookLoadError
from .models import WorkbookFile
from .validator import WorkbookValidator


class WorkbookLoader:
    """
    Loads Excel workbooks while keeping workbook handling
    independent of the GUI.

    Workbooks are opened in a context manager and closed
    automatically when the context exits.
    """

    def __init__(
        self,
        validator: WorkbookValidator | None = None,
    ) -> None:
        self._validator = validator or WorkbookValidator()

    @contextmanager
    def open(self, path: str | Path) -> Iterator[Any]:
        """
        Validate and open an Excel workbook.

        Formula expressions are preserved because data_only=False.
        VBA content is retained in memory for .xlsm files.

        The original workbook is never saved or modified.
        """

        file_info: WorkbookFile = self._validator.validate(path)

        try:
            workbook = load_workbook(
                filename=file_info.path,
                read_only=False,
                data_only=False,
                keep_vba=file_info.extension == ".xlsm",
                keep_links=True,
            )
        except Exception as exc:
            raise WorkbookLoadError(
                f"Unable to load workbook: {file_info.file_name}"
            ) from exc

        try:
            yield workbook
        finally:
            workbook.close()