"""Centralized rotating application logging."""
from __future__ import annotations

import logging
from logging.handlers import RotatingFileHandler
from pathlib import Path


def configure_logging(log_dir: Path | str, *, level: int = logging.INFO) -> Path:
    directory = Path(log_dir)
    directory.mkdir(parents=True, exist_ok=True)
    log_path = directory / "application.log"
    root = logging.getLogger()
    root.setLevel(level)
    # Avoid duplicate handlers when the app is initialized more than once in tests.
    for handler in list(root.handlers):
        if getattr(handler, "_excel_sheet_splitter", False):
            root.removeHandler(handler)
            handler.close()
    handler = RotatingFileHandler(log_path, maxBytes=2_000_000, backupCount=5, encoding="utf-8")
    handler._excel_sheet_splitter = True  # type: ignore[attr-defined]
    handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    root.addHandler(handler)
    return log_path
