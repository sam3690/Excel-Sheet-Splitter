"""Qt application composition root."""
from __future__ import annotations

import logging
import sys
from pathlib import Path

from PySide6.QtWidgets import QApplication

from excel_sheet_splitter.gui.main_window import MainWindow
from excel_sheet_splitter.infrastructure.config import ConfigManager
from excel_sheet_splitter.infrastructure.logging_config import configure_logging


def main(argv: list[str] | None = None) -> int:
    config = ConfigManager()
    settings = config.load()
    log_dir = Path.home() / ".local" / "state" / "excel-sheet-splitter" / "logs"
    if sys.platform == "win32":
        import os
        log_dir = Path(os.environ.get("LOCALAPPDATA", Path.home())) / "ExcelSheetSplitter" / "logs"
    configure_logging(log_dir)
    logger = logging.getLogger(__name__)
    logger.info("Starting Excel Sheet Splitter %s", settings["application"]["version"])

    app = QApplication(sys.argv if argv is None else argv)
    app.setApplicationName("Excel Sheet Splitter")
    app.setOrganizationName("Excel Sheet Splitter")
    window = MainWindow()
    window.resize(settings["ui"].get("window_width", 1100), settings["ui"].get("window_height", 720))
    window.show()
    return app.exec()
