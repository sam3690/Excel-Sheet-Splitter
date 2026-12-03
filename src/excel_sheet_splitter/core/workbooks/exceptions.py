"""Domain exceptions raised during workbook validation and inspection."""


class WorkbookError(Exception):
    """Base exception for expected workbook-related failures."""


class WorkbookPathError(WorkbookError):
    """Raised when a supplied path cannot identify a valid file path."""


class WorkbookNotFoundError(WorkbookError):
    """Raised when the selected workbook does not exist."""


class WorkbookNotAFileError(WorkbookError):
    """Raised when the selected path is not a regular file."""


class UnsupportedWorkbookFormatError(WorkbookError):
    """Raised when the file extension is not supported."""


class EmptyWorkbookFileError(WorkbookError):
    """Raised when the selected file is empty."""


class WorkbookAccessError(WorkbookError):
    """Raised when the selected file cannot be opened for reading."""


class WorkbookLoadError(WorkbookError):
    """Raised when a workbook cannot be loaded or parsed."""


class WorksheetNotFoundError(WorkbookError):
    """Raised when a requested worksheet name does not exist."""


class InspectionCancelledError(WorkbookError):
    """Raised when a caller cancels an in-progress workbook inspection."""
