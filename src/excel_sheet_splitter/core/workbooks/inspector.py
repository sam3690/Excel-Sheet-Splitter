"""Worksheet metadata inspection without GUI dependencies or file writes."""

from pathlib import Path
from time import perf_counter
from typing import Any, Callable

from openpyxl.utils.cell import range_boundaries, get_column_letter

from .exceptions import InspectionCancelledError, WorksheetNotFoundError
from .loader import WorkbookLoader
from .models import (
    MergedRangeInfo,
    WorkbookInspectionResult,
    WorksheetAdvancedInfo,
    WorksheetCellInfo,
    WorksheetFilterInfo,
    WorksheetFormulaInfo,
    WorksheetHeader,
    WorksheetInfo,
    WorksheetTableInfo,
    WorksheetInspectionTiming,
)


ProgressCallback = Callable[[int, int, str], None]
CancellationCheck = Callable[[], bool]


class WorksheetInspector:
    """Inspect worksheet structure through the existing safe workbook loader."""

    def __init__(self, loader: WorkbookLoader | None = None) -> None:
        self._loader = loader or WorkbookLoader()

    def inspect_workbook(
        self,
        path: str | Path,
        *,
        header_row: int | None = 1,
        progress_callback: ProgressCallback | None = None,
        is_cancelled: CancellationCheck | None = None,
    ) -> WorkbookInspectionResult:
        """Inspect basic and advanced metadata in one workbook read.

        Callbacks are optional and keep this core service independent of Qt.
        Cancellation is cooperative: it is checked between worksheets and
        periodically while scanning instantiated cells.
        """
        self._validate_header_row(header_row)
        inspection_started = perf_counter()
        worksheet_timings: list[WorksheetInspectionTiming] = []
        with self._loader.open(path) as workbook:
            worksheets: list[WorksheetInfo] = []
            advanced_results: list[WorksheetAdvancedInfo] = []
            total = len(workbook.worksheets)

            for index, worksheet in enumerate(workbook.worksheets):
                sheet_started = perf_counter()
                self._raise_if_cancelled(is_cancelled)

                cells = getattr(worksheet, "_cells", None)
                if cells is None:
                    raise RuntimeError(
                        "Worksheet implementation lacks sparse cell storage."
                    )

                has_values = False
                formulas: list[tuple[int, int, WorksheetFormulaInfo]] = []
                for cell_index, cell in enumerate(cells.values()):
                    if cell.value is not None:
                        has_values = True
                    if cell.data_type == "f":
                        formulas.append(
                            (
                                cell.row,
                                cell.column,
                                WorksheetFormulaInfo(
                                    coordinate=cell.coordinate,
                                    formula=cell.value,
                                ),
                            )
                        )
                    if cell_index and cell_index % 2048 == 0:
                        self._raise_if_cancelled(is_cancelled)

                headers = self._read_headers(worksheet, header_row, has_values)
                worksheets.append(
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
                formulas.sort(key=lambda item: (item[0], item[1]))
                advanced_results.append(
                    WorksheetAdvancedInfo(
                        name=worksheet.title,
                        tables=tables,
                        merged_ranges=merged_ranges,
                        auto_filter=auto_filter,
                        table_filters=table_filters,
                        formulas=tuple(item[2] for item in formulas),
                    )
                )

                worksheet_timings.append(
                    WorksheetInspectionTiming(
                        name=worksheet.title,
                        elapsed_seconds=perf_counter() - sheet_started,
                    )
                )
                if progress_callback is not None:
                    progress_callback(index + 1, total, worksheet.title)

            self._raise_if_cancelled(is_cancelled)
            return WorkbookInspectionResult(
                worksheets=tuple(worksheets),
                advanced=tuple(advanced_results),
                elapsed_seconds=perf_counter() - inspection_started,
                worksheet_timings=tuple(worksheet_timings),
            )

    def inspect(
        self, path: str | Path, *, header_row: int | None = 1
    ) -> tuple[WorksheetInfo, ...]:
        """Return basic worksheet metadata, preserving workbook order."""
        return self.inspect_workbook(path, header_row=header_row).worksheets

    def inspect_advanced(self, path: str | Path) -> tuple[WorksheetAdvancedInfo, ...]:
        """Return advanced worksheet metadata, preserving workbook order."""
        return self.inspect_workbook(path, header_row=None).advanced

    @staticmethod
    def _validate_header_row(header_row: int | None) -> None:
        if header_row is not None and (
            isinstance(header_row, bool)
            or not isinstance(header_row, int)
            or header_row < 1
        ):
            raise ValueError("header_row must be a positive integer or None.")

    @staticmethod
    def _raise_if_cancelled(is_cancelled: CancellationCheck | None) -> None:
        if is_cancelled is not None and is_cancelled():
            raise InspectionCancelledError("Workbook inspection was cancelled.")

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
    def _read_headers(
        worksheet: Any, header_row: int | None, has_values: bool
    ) -> tuple[WorksheetHeader, ...]:
        if header_row is None or not has_values:
            return ()
        cells = getattr(worksheet, "_cells", None)
        if cells is None:
            raise RuntimeError("Worksheet implementation lacks sparse cell storage.")
        return tuple(
            WorksheetHeader(
                column_index=column_index,
                column_letter=get_column_letter(column_index),
                coordinate=f"{get_column_letter(column_index)}{header_row}",
                value=(
                    cells[(header_row, column_index)].value
                    if (header_row, column_index) in cells
                    else None
                ),
            )
            for column_index in range(1, worksheet.max_column + 1)
        )
