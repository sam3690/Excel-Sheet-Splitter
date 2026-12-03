"""Immutable, GUI-independent models for workbook inspection."""

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

SUPPORTED_WORKBOOK_EXTENSIONS = frozenset({".xlsx", ".xlsm"})
WorksheetVisibility = Literal["visible", "hidden", "veryHidden"]
FilterScope = Literal["worksheet", "table"]


@dataclass(frozen=True, slots=True)
class WorkbookFile:
    """Validated file metadata; contains no openpyxl or Qt objects."""

    path: Path
    file_name: str
    extension: str
    size_bytes: int

    @classmethod
    def from_path(cls, path: Path) -> "WorkbookFile":
        resolved_path = path.resolve(strict=True)
        stat = resolved_path.stat()
        return cls(resolved_path, resolved_path.name, resolved_path.suffix.lower(), stat.st_size)


@dataclass(frozen=True, slots=True)
class WorksheetHeader:
    """Header value and position; blank and duplicate values are preserved."""

    column_index: int
    column_letter: str
    coordinate: str
    value: Any


@dataclass(frozen=True, slots=True)
class WorksheetCellInfo:
    """Detached snapshot of a cell, without retaining an openpyxl object."""

    coordinate: str
    row: int
    column: int
    value: Any
    data_type: str
    number_format: str


@dataclass(frozen=True, slots=True)
class WorksheetInfo:
    """Detached metadata describing one worksheet in workbook order."""

    name: str
    index: int
    visibility: WorksheetVisibility
    max_row: int
    max_column: int
    dimension: str
    has_values: bool
    header_row: int | None
    headers: tuple[WorksheetHeader, ...]


@dataclass(frozen=True, slots=True)
class WorksheetTableInfo:
    """Detached metadata for an Excel table on a worksheet."""

    name: str
    reference: str
    column_names: tuple[str, ...]
    header_row_count: int
    totals_row_count: int
    totals_row_shown: bool | None


@dataclass(frozen=True, slots=True)
class MergedRangeInfo:
    """A merged cell range and the coordinate that stores its value."""

    reference: str
    anchor_coordinate: str


@dataclass(frozen=True, slots=True)
class WorksheetFilterInfo:
    """Filter metadata, distinguishing worksheet and table filter scopes."""

    scope: FilterScope
    reference: str | None
    filter_column_ids: tuple[int, ...]
    table_name: str | None = None


@dataclass(frozen=True, slots=True)
class WorksheetFormulaInfo:
    """A formula cell's coordinate and formula expression."""

    coordinate: str
    formula: str


@dataclass(frozen=True, slots=True)
class WorksheetAdvancedInfo:
    """Advanced structural metadata for one worksheet."""

    name: str
    tables: tuple[WorksheetTableInfo, ...]
    merged_ranges: tuple[MergedRangeInfo, ...]
    auto_filter: WorksheetFilterInfo | None
    table_filters: tuple[WorksheetFilterInfo, ...]
    formulas: tuple[WorksheetFormulaInfo, ...]


@dataclass(frozen=True, slots=True)
class WorksheetInspectionTiming:
    """Elapsed inspection time for one worksheet, in seconds."""

    name: str
    elapsed_seconds: float


@dataclass(frozen=True, slots=True)
class WorkbookInspectionResult:
    """Combined basic and advanced metadata from one workbook read."""

    worksheets: tuple[WorksheetInfo, ...]
    advanced: tuple[WorksheetAdvancedInfo, ...]
    elapsed_seconds: float
    worksheet_timings: tuple[WorksheetInspectionTiming, ...]
