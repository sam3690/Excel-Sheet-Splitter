"""Plain Python data models for workbook-related operations."""

from dataclasses import dataclass
from pathlib import Path


SUPPORTED_WORKBOOK_EXTENSIONS = frozenset({".xlsx", ".xlsm"})


@dataclass(frozen=True, slots=True)
class WorkbookFile:
    """Validated file metadata; contains no openpyxl or Qt objects.

    ``path`` is an absolute, resolved path. ``extension`` is lowercase so
    callers can make format decisions without repeating normalization.
    """

    path: Path
    file_name: str
    extension: str
    size_bytes: int

    @classmethod
    def from_path(cls, path: Path) -> "WorkbookFile":
        """Build metadata from an existing regular file path."""
        resolved_path = path.resolve(strict=True)
        stat = resolved_path.stat()
        return cls(
            path=resolved_path,
            file_name=resolved_path.name,
            extension=resolved_path.suffix.lower(),
            size_bytes=stat.st_size,
        )
