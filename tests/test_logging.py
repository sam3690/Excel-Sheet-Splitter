import logging

from excel_sheet_splitter.infrastructure.logging_config import configure_logging


def test_configure_logging_writes_file(tmp_path):
    path = configure_logging(tmp_path)
    logger = logging.getLogger("excel_sheet_splitter.test")
    logger.info("foundation logging test")
    for handler in logging.getLogger().handlers:
        if getattr(handler, "_excel_sheet_splitter", False):
            handler.flush()
    assert path.exists()
    assert "foundation logging test" in path.read_text(encoding="utf-8")
