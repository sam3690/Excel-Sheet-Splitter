# Excel Sheet Splitter

Cross-platform Windows/Linux desktop application for inspecting and splitting Excel workbooks.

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

## Current capabilities

- Validate and load `.xlsx` and `.xlsm` workbooks without modifying the source.
- Inspect worksheet order, visibility, dimensions, populated state, and headers.
- Inspect bounded cell ranges, including blank cells and formulas.
- Inspect Excel tables, merged ranges, worksheet/table filters, and formula expressions.
- Select a workbook in the desktop interface and review worksheet summaries and details.
- Inspect basic and advanced worksheet metadata in one workbook read instead of loading the same workbook twice.
- Run inspection outside the Qt UI thread with per-worksheet progress, cooperative cancellation, and safe window shutdown.
- Display total processing time, per-worksheet timings, the three slowest worksheets, and GUI rendering time.
- Bound the amount of worksheet detail rendered in the GUI so unusually wide or formula-heavy sheets do not overwhelm the interface.

Initial split planning is implemented in the GUI-independent core. It supports sequential grouping by a fixed worksheet count and balanced distribution across a fixed number of output workbooks. The planner preserves selected worksheet order and produces a previewable plan; reading source workbooks and exporting the planned files are the next implementation steps.

## Build

Run `scripts/build_windows.bat` on Windows or `scripts/build_linux.sh` on Linux. Build artifacts are written to `dist/`.

## Architecture

- `core/`: GUI-independent workbook models, validation, loading, and inspection.
- `gui/`: PySide6 windows, widgets, and styles.
- `core/splitting/`: deterministic worksheet grouping and split planning, independent of Excel I/O and Qt.
- `infrastructure/`: configuration, logging, and OS integrations.
- `app.py`: application composition root.

Excel processing must remain independent of Qt. The GUI calls the core inspection services; the core does not import GUI modules.
