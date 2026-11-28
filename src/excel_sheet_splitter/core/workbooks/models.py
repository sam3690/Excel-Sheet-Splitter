"""Immutable, GUI-independent models for workbook inspection."""

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

SUPPORTED_WORKBOOK_EXTENSIONS = frozenset({".xlsx", ".xlsm"})
WorksheetVisibility = Literal["visible", "hidden", "veryHidden"]


@dataclass(frozen=True, slots=True)
class WorkbookFile:
    """Validated file metadata; contains no openpyxl or Qt objects."""

    path: Path
    file_name: str
    extension: str
    size_bytes: int

    @classmethod
    def from_path(cls, path: Path) -> "WorkbookFile":
        """Build metadata from an existing regular file path."""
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
