"""Worksheet metadata inspection without GUI dependencies or file writes."""

from pathlib import Path
from typing import Any

from openpyxl.utils.cell import range_boundaries, get_column_letter

from .exceptions import WorksheetNotFoundError
from .loader import WorkbookLoader
from .models import (
    MergedRangeInfo,
    WorksheetAdvancedInfo,
    WorksheetCellInfo,
    WorksheetFilterInfo,
    WorksheetFormulaInfo,
    WorksheetHeader,
    WorksheetInfo,
    WorksheetTableInfo,
)


class WorksheetInspector:
    """Inspect worksheet structure through the existing safe workbook loader."""

    def __init__(self, loader: WorkbookLoader | None = None) -> None:
        self._loader = loader or WorkbookLoader()

    def inspect(
        self, path: str | Path, *, header_row: int | None = 1
    ) -> tuple[WorksheetInfo, ...]:
        """Return all worksheet metadata, preserving workbook order."""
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

    def inspect_advanced(self, path: str | Path) -> tuple[WorksheetAdvancedInfo, ...]:
        """Return advanced structural metadata for every worksheet.

        Formula discovery inspects instantiated cells, not the full worksheet
        rectangle, so sparse worksheets remain efficient.
        """
        with self._loader.open(path) as workbook:
            results = []
            for worksheet in workbook.worksheets:
                tables = tuple(
                    WorksheetTableInfo(
                        name=table.displayName,
                        reference=table.ref,
                        column_names=tuple(
                            column.name for column in (table.tableColumns or ())
                        ),
                        header_row_count=table.headerRowCount,
                        totals_row_count=table.totalsRowCount or 0,
                        totals_row_shown=table.totalsRowShown,
                    )
                    for table in worksheet.tables.values()
                )
                merged_ranges = tuple(
                    MergedRangeInfo(
                        reference=str(merged_range),
                        anchor_coordinate=merged_range.start_cell.coordinate,
                    )
                    for merged_range in sorted(worksheet.merged_cells.ranges, key=str)
                )
                auto_filter = self._filter_info(
                    worksheet.auto_filter, scope="worksheet"
                )
                table_filters = tuple(
                    info
                    for table in worksheet.tables.values()
                    if (info := self._filter_info(
                        table.autoFilter,
                        scope="table",
                        table_name=table.displayName,
                    )) is not None
                )
                cells = getattr(worksheet, "_cells", None)
                if cells is None:
                    raise RuntimeError(
                        "Worksheet implementation lacks sparse cell storage."
                    )
                formulas = tuple(
                    WorksheetFormulaInfo(
                        coordinate=cell.coordinate,
                        formula=cell.value,
                    )
                    for cell in sorted(
                        (cell for cell in cells.values() if cell.data_type == "f"),
                        key=lambda cell: (cell.row, cell.column),
                    )
                )
                results.append(
                    WorksheetAdvancedInfo(
                        name=worksheet.title,
                        tables=tables,
                        merged_ranges=merged_ranges,
                        auto_filter=auto_filter,
                        table_filters=table_filters,
                        formulas=formulas,
                    )
                )
            return tuple(results)

    @staticmethod
    def _filter_info(
        auto_filter: Any,
        *,
        scope: str,
        table_name: str | None = None,
    ) -> WorksheetFilterInfo | None:
        if auto_filter is None:
            return None
        reference = auto_filter.ref
        filter_columns = tuple(
            column.colId for column in (auto_filter.filterColumn or ())
        )
        if not reference and not filter_columns:
            return None
        return WorksheetFilterInfo(
            scope=scope,
            reference=reference,
            filter_column_ids=filter_columns,
            table_name=table_name,
        )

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
        """Get non-empty instantiated cells without a rectangular scan."""
        cells = getattr(worksheet, "_cells", None)
        if cells is None:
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
