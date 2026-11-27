# Excel Sheet Splitter

Cross-platform Windows/Linux desktop application for splitting Excel workbooks.

## Requirements

- Python 3.12 or newer
- Windows 10+ or a supported modern Linux distribution

## Development setup

### Windows (PowerShell)

```powershell
py -3.12 -m venv .venv
.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
pip install -e ".[dev]"
pytest
python -m excel_sheet_splitter.main
```

### Linux

```bash
python3.12 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -e ".[dev]"
pytest
python -m excel_sheet_splitter.main
```

## Build

Run `scripts/build_windows.bat` on Windows or `scripts/build_linux.sh` on Linux. Build artifacts are written to `dist/`.

## Architecture

- `core/`: GUI-independent workbook and business logic.
- `gui/`: PySide6 windows, widgets, styles, and resources.
- `infrastructure/`: configuration, logging, and OS integrations.
- `app.py`: application composition root.

Excel processing must remain independent of Qt. Phase 1 provides the application foundation only; workbook splitting is intentionally not implemented yet.
