@echo off
cd /d "%~dp0"
python map_overview_rows_columns.py
if errorlevel 1 (
    echo.
    echo Script ended with an error. Check that Python and dependencies are installed.
    pause
) else (
    echo.
    echo Done. Close this window or press a key.
    pause
)
