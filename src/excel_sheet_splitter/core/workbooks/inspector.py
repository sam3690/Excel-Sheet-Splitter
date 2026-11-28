"""Worksheet metadata inspection without GUI dependencies or file writes."""

from pathlib import Path
from typing import Any

from openpyxl.utils.cell import range_boundaries, get_column_letter

from .exceptions import WorksheetNotFoundError
from .loader import WorkbookLoader
from .models import WorksheetCellInfo, WorksheetHeader, WorksheetInfo


class WorksheetInspector:
    """Inspect worksheet structure through the existing safe workbook loader.

    Reported dimensions may include formatting-only cells. ``has_values`` is
    calculated independently from instantiated cells to avoid scanning a
    potentially enormous rectangle in sparse worksheets.
    """

    def __init__(self, loader: WorkbookLoader | None = None) -> None:
        self._loader = loader or WorkbookLoader()

    def inspect(
        self, path: str | Path, *, header_row: int | None = 1
    ) -> tuple[WorksheetInfo, ...]:
        """Return all worksheet metadata, preserving workbook order.

        Set ``header_row=None`` to skip headers. Blank and duplicate headers
        are preserved from column A through the reported last column.
        """
        if header_row is not None and (
            isinstance(header_row, bool)
            or not isinstance(header_row, int)
            or header_row < 1
        ):
            raise ValueError("header_row must be a positive integer or None.")

        with self._loader.open(path) as workbook:
            results = []
            for index, worksheet in enumerate(workbook.worksheets):
                has_values = bool(self._populated_cells(worksheet))
                headers = self._read_headers(worksheet, header_row, has_values)
                results.append(
                    WorksheetInfo(
                        name=worksheet.title,
                        index=index,
                        visibility=worksheet.sheet_state,
                        max_row=worksheet.max_row,
                        max_column=worksheet.max_column,
                        dimension=worksheet.calculate_dimension(),
                        has_values=has_values,
                        header_row=header_row,
                        headers=headers,
                    )
                )
            return tuple(results)

    def inspect_cells(
        self,
        path: str | Path,
        *,
        sheet_name: str,
        cell_range: str,
    ) -> tuple[WorksheetCellInfo, ...]:
        """Snapshot a caller-bounded range, including blank cells."""
        if not isinstance(sheet_name, str) or not sheet_name:
            raise ValueError("sheet_name must be a non-empty string.")
        if not isinstance(cell_range, str) or not cell_range.strip():
            raise ValueError("cell_range must be a non-empty Excel range.")

        try:
            min_col, min_row, max_col, max_row = range_boundaries(
                cell_range.replace("$", "")
            )
        except (TypeError, ValueError) as exc:
            raise ValueError(f"Invalid Excel cell range: {cell_range!r}") from exc

        if None in (min_col, min_row, max_col, max_row):
            raise ValueError("cell_range must specify a bounded cell or range.")
        if min_col < 1 or min_row < 1 or max_col < min_col or max_row < min_row:
            raise ValueError(f"Invalid Excel cell range: {cell_range!r}")

        with self._loader.open(path) as workbook:
            if sheet_name not in workbook.sheetnames:
                raise WorksheetNotFoundError(
                    f"Worksheet not found in workbook: {sheet_name}"
                )
            worksheet = workbook[sheet_name]
            return tuple(
                WorksheetCellInfo(
                    coordinate=cell.coordinate,
                    row=cell.row,
                    column=cell.column,
                    value=cell.value,
                    data_type=cell.data_type,
                    number_format=cell.number_format,
                )
                for row in worksheet.iter_rows(
                    min_row=min_row,
                    max_row=max_row,
                    min_col=min_col,
                    max_col=max_col,
                )
                for cell in row
            )

    @staticmethod
    def _populated_cells(worksheet: Any) -> tuple[Any, ...]:
        """Get non-empty instantiated cells without a rectangular scan.

        The isolated ``_cells`` access is an intentional openpyxl-specific
        optimization; it avoids materializing up to 17 billion blank cells.
        """
        cells = getattr(worksheet, "_cells", None)
        if cells is None:
            # Compatible fallback; implementations without sparse cell
            # storage should provide their own efficient populated-cell API.
            raise RuntimeError("Worksheet implementation lacks sparse cell storage.")
        return tuple(cell for cell in cells.values() if cell.value is not None)

    @staticmethod
    def _read_headers(
        worksheet: Any, header_row: int | None, has_values: bool
    ) -> tuple[WorksheetHeader, ...]:
        if header_row is None or not has_values:
            return ()
        return tuple(
            WorksheetHeader(
                column_index=column_index,
                column_letter=get_column_letter(column_index),
                coordinate=f"{get_column_letter(column_index)}{header_row}",
                value=worksheet.cell(row=header_row, column=column_index).value,
            )
            for column_index in range(1, worksheet.max_column + 1)
        )
