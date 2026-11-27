@echo off
setlocal
cd /d "%~dp0\.."
if not exist ".venv\Scripts\python.exe" (
  py -3.12 -m venv .venv || exit /b 1
)
call ".venv\Scripts\activate.bat"
python -m pip install --upgrade pip
python -m pip install -r requirements-dev.txt
python -m PyInstaller --noconfirm --clean --windowed --name ExcelSheetSplitter --paths src src\excel_sheet_splitter\main.py
if errorlevel 1 exit /b 1
echo Build complete: dist\ExcelSheetSplitter\
endlocal
